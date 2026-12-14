"""열연 일일 생산·품질 대시보드 생성기.

사용법: python 도구/make_dashboard.py 2026-11-24
- 데이터/ 의 엑셀을 읽기만 한다 (쓰기 없음).
- 지표 정의와 이상값 규칙은 prd.md §5~§8 을 따른다.
"""
import html
import math
import sys
import warnings
from datetime import datetime
from pathlib import Path

import pandas as pd

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"

RATE_LIMIT = 150  # 로트 달성률 이상값 기준(%)

# 이상값 규칙: 'exclude' = 집계에서 제외 + 표시, 'flag' = 표시만 (prd.md §6)
RULE_OVER = "달성률 150% 초과"
RULE_BLANK = "생산량 빈칸"
RULE_DUP = "같은 로트 중복"
RULE_NO_PROD = "불량이력 로트가 생산실적에 없음"
RULE_NO_INSP = "검사결과 없음"
RULE_SPEC = "판정이 강종별규격과 불일치"


# ---------------------------------------------------------------- 읽기
def load():
    prod = pd.read_excel(DATA / "생산실적_2026-11.xlsx", dtype={"일자": str, "로트번호": str})
    insp = pd.read_excel(DATA / "품질검사_2026-11.xlsx", sheet_name="검사결과",
                         dtype={"검사일": str, "로트번호": str})
    spec = pd.read_excel(DATA / "품질검사_2026-11.xlsx", sheet_name="강종별규격")
    defect = pd.read_excel(DATA / "불량이력_2026-11.xlsx", dtype={"발생일시": str, "로트번호": str})
    limits = pd.read_excel(DATA / "관리기준.xlsx")
    return prod, insp, spec, defect, limits


def parse_date(arg, prod):
    try:
        d = datetime.strptime(arg, "%Y-%m-%d").strftime("%Y-%m-%d")
    except ValueError:
        sys.exit(f"오류: 기준일 형식은 YYYY-MM-DD 입니다 (입력: {arg})")
    if d not in set(prod["일자"]):
        sys.exit(f"오류: 생산실적에 {d} 데이터가 없습니다 "
                 f"(범위 {prod['일자'].min()} ~ {prod['일자'].max()})")
    return d


# ---------------------------------------------------------------- 이상값
def find_anomalies(date, prod, insp, spec, defect):
    """[{규칙, 처리, 로트번호, 원본(dict)}] 목록. 값은 원본 그대로 둔다."""
    out = []
    day = prod[prod["일자"] == date]

    def add(rule, action, row):
        out.append({"규칙": rule, "처리": action, "로트번호": row["로트번호"],
                    "원본": row.to_dict()})

    # 확정 규칙 → 집계 제외
    for _, r in day.iterrows():
        if pd.isna(r["생산량(톤)"]):
            add(RULE_BLANK, "exclude", r)
        elif r["생산량(톤)"] / r["계획량(톤)"] * 100 > RATE_LIMIT:
            add(RULE_OVER, "exclude", r)
    dup_lots = set(prod.loc[prod["로트번호"].duplicated(keep=False), "로트번호"])
    for _, r in day[day["로트번호"].isin(dup_lots)].iterrows():
        add(RULE_DUP, "exclude", r)

    # 참고 규칙 → 표시만
    prod_lots = set(prod["로트번호"])
    for _, r in defect[defect["발생일시"].str[:10] == date].iterrows():
        if r["로트번호"] not in prod_lots:
            add(RULE_NO_PROD, "flag", r)
    insp_lots = set(insp["로트번호"])
    for _, r in day.drop_duplicates("로트번호").iterrows():
        if r["로트번호"] not in insp_lots:
            add(RULE_NO_INSP, "flag", r)
    q = insp[insp["로트번호"].isin(set(day["로트번호"]))].merge(spec, on="강종", how="left")
    for _, r in q.iterrows():
        thick_ok = abs(r["실측두께(mm)"] - r["목표두께(mm)"]) <= r["두께공차(±mm)"] + 1e-9
        tens_ok = r["인장강도_하한(MPa)"] <= r["인장강도(MPa)"] <= r["인장강도_상한(MPa)"]
        spec_result = "합격" if (thick_ok and tens_ok) else "불합격"
        if spec_result != r["판정"]:
            add(RULE_SPEC, "flag", r[list(insp.columns)])
    return out


# ---------------------------------------------------------------- 집계
def _rate(num, den):
    return None if den == 0 else num / den * 100


def _metrics(p, insp, defect):
    lots = set(p["로트번호"])
    i = insp[insp["로트번호"].isin(lots)]
    d = defect[defect["로트번호"].isin(lots)]
    plan, made = p["계획량(톤)"].sum(), p["생산량(톤)"].sum()
    passed, checked, bad = int((i["판정"] == "합격").sum()), len(i), d["불량중량(톤)"].sum()
    return {
        "로트수": len(p), "계획량": plan, "생산량": made, "달성률": _rate(made, plan),
        "검사수": checked, "합격수": passed, "합격률": _rate(passed, checked),
        "불량중량": bad, "불량률": _rate(bad, made), "비가동": int(p["비가동(분)"].sum()),
    }


def aggregate(date, prod, insp, defect, limits, anomalies):
    excluded = {a["로트번호"] for a in anomalies if a["처리"] == "exclude"}
    day = prod[prod["일자"] == date]
    target = day[~day["로트번호"].isin(excluded)]
    total = _metrics(target, insp, defect)
    lines = {ln: _metrics(target[target["라인"] == ln], insp, defect) for ln in limits["라인"]}
    return target, total, lines, sorted(excluded)


def check_limits(target, lines, limits):
    out = []
    for _, lim in limits.iterrows():
        ln, m = lim["라인"], lines[lim["라인"]]
        if m["달성률"] is not None and m["달성률"] < lim["목표달성률(%)"]:
            out.append({"라인": ln, "항목": "달성률", "실적": m["달성률"], "기준": f"≥ {lim['목표달성률(%)']}%", "로트번호": ""})
        if m["합격률"] is not None and m["합격률"] < lim["목표합격률(%)"]:
            out.append({"라인": ln, "항목": "합격률", "실적": m["합격률"], "기준": f"≥ {lim['목표합격률(%)']}%", "로트번호": ""})
        if m["불량률"] is not None and m["불량률"] > lim["불량률관리한계(%)"]:
            out.append({"라인": ln, "항목": "불량률", "실적": m["불량률"], "기준": f"≤ {lim['불량률관리한계(%)']}%", "로트번호": ""})
        need = lim["비가동사유필수(분)"]
        miss = target[(target["라인"] == ln) & (target["비가동(분)"] >= need) & target["비가동사유"].isna()]
        for _, r in miss.iterrows():
            out.append({"라인": ln, "항목": "비가동 사유 누락", "실적": r["비가동(분)"],
                        "기준": f"{need}분 이상이면 사유 필수", "로트번호": r["로트번호"]})
    return out


# ---------------------------------------------------------------- 출력
def _fmt(v, nd=2):
    return "-" if v is None else f"{v:,.{nd}f}"


def print_report(date, total, lines, excluded, anomalies, breaches):
    print(f"■ 기준일 {date}")
    print(f"  생산량 {_fmt(total['생산량'])}톤 | 달성률 {_fmt(total['달성률'])}% | "
          f"합격률 {_fmt(total['합격률'])}% ({total['합격수']}/{total['검사수']}) | "
          f"불량률 {_fmt(total['불량률'])}% ({_fmt(total['불량중량'])}톤)")
    print(f"  집계 대상 {total['로트수']}행, 집계 제외 로트: {', '.join(excluded) or '없음'}")
    print("\n■ 라인별")
    print(f"  {'라인':<6} {'로트':>4} {'계획량':>8} {'생산량':>8} {'달성률':>7} {'검사':>4} "
          f"{'합격률':>7} {'불량t':>6} {'불량률':>6} {'비가동':>5}")
    for ln, m in lines.items():
        print(f"  {ln:<6} {m['로트수']:>4} {_fmt(m['계획량']):>8} {_fmt(m['생산량']):>8} "
              f"{_fmt(m['달성률']):>7} {m['검사수']:>4} {_fmt(m['합격률']):>7} "
              f"{_fmt(m['불량중량']):>6} {_fmt(m['불량률']):>6} {m['비가동']:>5}")
    print("\n■ 데이터 확인 필요")
    for a in anomalies:
        tag = "집계제외" if a["처리"] == "exclude" else "표시만"
        print(f"  [{tag}] {a['규칙']} — {a['로트번호']} {a['원본']}")
    print("\n■ 관리기준 이탈")
    for b in breaches or [{"라인": "없음", "항목": "", "실적": None, "기준": "", "로트번호": ""}]:
        print(f"  {b['라인']} {b['항목']} {b['로트번호']} 실적 {_fmt(b['실적'])} / 기준 {b['기준']}")


# ---------------------------------------------------------------- HTML
OUT = ROOT / "docs" / "index.html"

# 이상값 규칙별로 눈에 띄게 할 원본 열
HIGHLIGHT = {
    RULE_OVER: {"계획량(톤)", "생산량(톤)"}, RULE_BLANK: {"생산량(톤)"}, RULE_DUP: {"로트번호"},
    RULE_NO_PROD: {"로트번호"}, RULE_NO_INSP: {"로트번호"},
    RULE_SPEC: {"목표두께(mm)", "실측두께(mm)", "인장강도(MPa)", "판정"},
}

CSS = """
.viz-root{color-scheme:light;--surface-0:#f6f6f4;--surface-1:#ffffff;--border:#e2e2de;
--text-primary:#191919;--text-secondary:#666666;--series-1:#257de0;--grid:#ececea;
--critical:#dc3c3d;--warn-bg:#fff4e0;--warn-border:#f2a600;--warn-text:#7a4b00;--mark-bg:#ffe08a}
@media (prefers-color-scheme:dark){.viz-root{color-scheme:dark;--surface-0:#111111;--surface-1:#191919;
--border:#333333;--text-primary:#efefef;--text-secondary:#9c9c9c;--series-1:#338ced;--grid:#2a2a2a;
--critical:#eb6263;--warn-bg:#2d2310;--warn-border:#d28e05;--warn-text:#f5cf7a;--mark-bg:#6b4e00}}
*{box-sizing:border-box}
body{margin:0;font-family:"Malgun Gothic","Apple SD Gothic Neo","Noto Sans KR",sans-serif}
.viz-root{background:var(--surface-0);color:var(--text-primary);min-height:100vh;padding:24px}
.wrap{max-width:1100px;margin:0 auto}
h1{font-size:22px;margin:0 0 4px}
h2{font-size:16px;margin:0 0 12px}
.sub{color:var(--text-secondary);font-size:13px}
.panel{background:var(--surface-1);border:1px solid var(--border);border-radius:8px;padding:16px 20px;margin-top:16px}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-top:16px}
.card{background:var(--surface-1);border:1px solid var(--border);border-radius:8px;padding:14px 16px}
.card .k{color:var(--text-secondary);font-size:13px}
.card .v{font-size:28px;font-weight:700;margin:4px 0 2px;font-variant-numeric:tabular-nums}
.card .v small{font-size:15px;font-weight:400;margin-left:2px}
.card .d{color:var(--text-secondary);font-size:12px}
table{border-collapse:collapse;width:100%;font-size:14px}
th,td{padding:7px 10px;border-bottom:1px solid var(--border);text-align:right;white-space:nowrap}
th{color:var(--text-secondary);font-weight:600;font-size:12px}
th:first-child,td:first-child,.l{text-align:left}
td{font-variant-numeric:tabular-nums}
.breach{color:var(--critical);font-weight:700}
.charts{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.charts .panel{margin-top:16px}
svg text{font-family:inherit}
.alert{background:var(--warn-bg);border:2px solid var(--warn-border);border-radius:8px;padding:16px 20px;margin-top:16px}
.alert h2{color:var(--warn-text)}
.alert .lead{font-size:13px;color:var(--warn-text);margin:-6px 0 12px}
.alert table{background:var(--surface-1)}
.alert td{white-space:normal;text-align:left;vertical-align:top}
.badge{display:inline-block;border-radius:4px;padding:1px 6px;font-size:12px;font-weight:700;border:1px solid}
.badge.ex{color:var(--critical);border-color:var(--critical)}
.badge.fl{color:var(--warn-text);border-color:var(--warn-border)}
.kv{display:inline-block;margin:0 10px 2px 0;font-size:13px}
.kv b{color:var(--text-secondary);font-weight:400}
.kv.hit{background:var(--mark-bg);border-radius:3px;padding:0 4px;font-weight:700}
.foot{color:var(--text-secondary);font-size:12px;margin-top:20px;line-height:1.6}
@media (max-width:800px){.cards{grid-template-columns:1fr 1fr}.charts{grid-template-columns:1fr}}
"""


def _e(v):
    return html.escape(str(v), quote=True)


def _raw(v):
    """원본 값을 고치지 않고 보이기. 빈칸만 '(빈칸)'으로 표기."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return "(빈칸)"
    return str(v)


def _bar_path(x0, y, w, h, r=4):
    """기준선(왼쪽)은 직각, 끝(오른쪽)만 둥근 막대."""
    if w <= r:
        return f'<rect x="{x0:.1f}" y="{y}" width="{max(w, 0):.1f}" height="{h}"/>'
    return (f'<path d="M{x0:.1f},{y} h{w - r:.1f} a{r},{r} 0 0 1 {r},{r} v{h - 2 * r} '
            f'a{r},{r} 0 0 1 -{r},{r} h-{w - r:.1f} z"/>')


def bar_svg(metric, rows, ref_name, limit_kind):
    """rows: [(라인, 값|None, 기준값, 이탈여부)]  limit_kind: 'min' 또는 'max'."""
    W, left, right, top, row_h, bar_h = 500, 78, 110, 30, 46, 22
    plot_w = W - left - right
    vals = [v for _, v, _, _ in rows if v is not None] + [lim for _, _, lim, _ in rows]
    if limit_kind == "min" and max(vals) <= 100:
        step, n = 25, 4
    else:  # 정수 눈금 5칸 안팎
        step = max(1, math.ceil(max(vals) * 1.2 / 5))
        n = math.ceil(max(vals) * 1.2 / step)
    xmax = step * n
    sx = lambda v: left + plot_w * v / xmax
    H = top + row_h * len(rows) + 26
    labels = []
    p = [f'<svg viewBox="0 0 {W} {H}" width="100%" role="img" aria-label="라인별 {metric} 막대그래프">']
    for t in [step * i for i in range(n + 1)]:  # 눈금
        x = sx(t)
        p.append(f'<line x1="{x:.1f}" y1="{top - 6}" x2="{x:.1f}" y2="{H - 22}" stroke="var(--grid)"/>')
        p.append(f'<text x="{x:.1f}" y="{H - 6}" font-size="11" fill="var(--text-secondary)" '
                 f'text-anchor="middle">{t:.0f}%</text>')
    for i, (ln, v, lim, bad) in enumerate(rows):
        y = top + row_h * i + (row_h - bar_h) / 2
        cy = y + bar_h / 2 + 4
        word = ("미달" if limit_kind == "min" else "초과") if bad else ""
        sign = "≥" if limit_kind == "min" else "≤"
        tip = f"{ln} {metric} {_fmt(v)}% (기준 {sign} {lim}%)" + (f" — {word}" if bad else "")
        p.append(f'<g><title>{_e(tip)}</title>')
        p.append(f'<rect x="0" y="{y - 10}" width="{W}" height="{bar_h + 20}" fill="transparent"/>')
        p.append(f'<text x="{left - 10}" y="{cy}" font-size="13" fill="var(--text-primary)" '
                 f'text-anchor="end">{_e(ln)}</text>')
        if v is not None:
            p.append(f'<g fill="var(--series-1)">{_bar_path(sx(0), y, sx(v) - sx(0), bar_h)}</g>')
        lx = (sx(v) if v is not None else sx(0)) + 8
        label = f"{_fmt(v)}%"
        if bad:
            label = (f'<tspan fill="var(--critical)" font-weight="700">⚠ </tspan>{label}'
                     f'<tspan fill="var(--critical)" font-weight="700"> {word}</tspan>')
        labels.append(f'<g><title>{_e(tip)}</title><text x="{lx:.1f}" y="{cy}" font-size="13" '
                      f'fill="var(--text-primary)" stroke="var(--surface-1)" stroke-width="4" '
                      f'paint-order="stroke">{label}</text></g>')
        p.append("</g>")
    lims = {lim for _, _, lim, _ in rows}
    for lim in lims:  # 관리기준선 (막대 위, 값 라벨 아래)
        x = sx(lim)
        p.append(f'<line x1="{x:.1f}" y1="{top - 8}" x2="{x:.1f}" y2="{H - 22}" stroke="var(--text-secondary)" '
                 f'stroke-width="1.5" stroke-dasharray="6 4"/>')
        p.append(f'<text x="{x:.1f}" y="{top - 14}" font-size="11" fill="var(--text-secondary)" '
                 f'text-anchor="middle">{_e(ref_name)} {lim}%</text>')
    p.append(f'<line x1="{sx(0):.1f}" y1="{top - 6}" x2="{sx(0):.1f}" y2="{H - 22}" stroke="var(--text-secondary)"/>')
    p.extend(labels)
    p.append("</svg>")
    return "".join(p)


def render_html(date, total, lines, excluded, anomalies, breaches, limits):
    lim = limits.set_index("라인")
    bad = {(b["라인"], b["항목"]) for b in breaches}
    n_dup_rows = sum(1 for a in anomalies if a["규칙"] == RULE_DUP)

    cards = [
        ("전체 생산량", f"{_fmt(total['생산량'])}<small>톤</small>", f"계획 {_fmt(total['계획량'])}톤 · {total['로트수']}로트"),
        ("달성률", f"{_fmt(total['달성률'])}<small>%</small>", "생산량 ÷ 계획량"),
        ("합격률", f"{_fmt(total['합격률'])}<small>%</small>", f"합격 {total['합격수']} / 검사 {total['검사수']}로트"),
        ("불량률", f"{_fmt(total['불량률'])}<small>%</small>", f"불량 {_fmt(total['불량중량'])}톤 ÷ 생산량"),
    ]
    card_html = "".join(f'<div class="card"><div class="k">{k}</div><div class="v">{v}</div>'
                        f'<div class="d">{d}</div></div>' for k, v, d in cards)

    def cell(ln, item, v):
        if (ln, item) in bad:
            return f'<td class="breach">⚠ {_fmt(v)}</td>'
        return f"<td>{_fmt(v)}</td>"

    rows = []
    for ln, m in lines.items():
        dt_cell = (f'<td class="breach">⚠ {m["비가동"]:,}</td>' if (ln, "비가동 사유 누락") in bad
                   else f'<td>{m["비가동"]:,}</td>')
        rows.append(f'<tr><td>{_e(ln)}</td><td>{m["로트수"]}</td><td>{_fmt(m["계획량"])}</td>'
                    f'<td>{_fmt(m["생산량"])}</td>{cell(ln, "달성률", m["달성률"])}<td>{m["검사수"]}</td>'
                    f'{cell(ln, "합격률", m["합격률"])}<td>{_fmt(m["불량중량"])}</td>'
                    f'{cell(ln, "불량률", m["불량률"])}{dt_cell}</tr>')
    rows.append(f'<tr style="font-weight:700"><td>전체</td><td>{total["로트수"]}</td><td>{_fmt(total["계획량"])}</td>'
                f'<td>{_fmt(total["생산량"])}</td><td>{_fmt(total["달성률"])}</td><td>{total["검사수"]}</td>'
                f'<td>{_fmt(total["합격률"])}</td><td>{_fmt(total["불량중량"])}</td>'
                f'<td>{_fmt(total["불량률"])}</td><td>{total["비가동"]:,}</td></tr>')

    rate_rows = [(ln, m["달성률"], int(lim.loc[ln, "목표달성률(%)"]), (ln, "달성률") in bad) for ln, m in lines.items()]
    bad_rows = [(ln, m["불량률"], int(lim.loc[ln, "불량률관리한계(%)"]), (ln, "불량률") in bad) for ln, m in lines.items()]

    if breaches:
        br = "".join(f'<tr><td>{_e(b["라인"])}</td><td class="l">{_e(b["항목"])}</td><td class="l">{_e(b["로트번호"]) or "-"}</td>'
                     f'<td class="breach">⚠ {f"{int(b["실적"])}분" if b["로트번호"] else f"{_fmt(b["실적"])}%"}</td><td class="l">{_e(b["기준"])}</td></tr>'
                     for b in breaches)
        breach_html = ('<table><tr><th>라인</th><th class="l">항목</th><th class="l">로트번호</th><th>실적</th>'
                       f'<th class="l">기준</th></tr>{br}</table>')
    else:
        breach_html = '<p class="sub">관리기준 이탈 없음</p>'

    if anomalies:
        ar = []
        for a in anomalies:
            hit = HIGHLIGHT.get(a["규칙"], set())
            kvs = "".join(f'<span class="kv{" hit" if k in hit else ""}"><b>{_e(k)}</b> {_e(_raw(v))}</span>'
                          for k, v in a["원본"].items())
            badge = ('<span class="badge ex">집계 제외</span>' if a["처리"] == "exclude"
                     else '<span class="badge fl">표시만</span>')
            ar.append(f'<tr><td style="white-space:nowrap">⚠ {_e(a["규칙"])}</td><td style="white-space:nowrap">{badge}</td>'
                      f'<td style="white-space:nowrap"><b>{_e(a["로트번호"])}</b></td><td>{kvs}</td></tr>')
        anomaly_html = (f'<section class="alert"><h2>⚠ 데이터 확인 필요 ({len(anomalies)}건)</h2>'
                        '<p class="lead">원본 값을 고치지 않고 그대로 보여 줍니다. '
                        '<b>집계 제외</b> 로트는 위 카드·표·그래프 계산에서 빠졌고, <b>표시만</b> 항목은 원본 값 그대로 계산에 들어갔습니다.</p>'
                        '<table><tr><th class="l">규칙</th><th class="l">처리</th><th class="l">로트번호</th>'
                        f'<th class="l">원본 값 (강조: 확인할 열)</th></tr>{"".join(ar)}</table></section>')
    else:
        anomaly_html = ""

    ex_note = (f'집계 제외 {len(excluded)}로트: {", ".join(excluded)} — 아래 \'데이터 확인 필요\' 참고'
               if excluded else "집계 제외 로트 없음")
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
    return f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>열연 생산·품질 현황 {date}</title>
<style>{CSS}</style></head>
<body><div class="viz-root"><div class="wrap">
<h1>열연 생산·품질 일일 현황</h1>
<div class="sub">기준일 <b style="color:var(--text-primary)">{date}</b> · {_e(ex_note)}</div>
<div class="cards">{card_html}</div>
{anomaly_html}
<section class="panel"><h2>라인별 현황</h2>
<table><tr><th>라인</th><th>로트</th><th>계획량(톤)</th><th>생산량(톤)</th><th>달성률(%)</th><th>검사(로트)</th>
<th>합격률(%)</th><th>불량중량(톤)</th><th>불량률(%)</th><th>비가동(분)</th></tr>{"".join(rows)}</table></section>
<div class="charts">
<section class="panel"><h2>라인별 달성률</h2>{bar_svg("달성률", rate_rows, "목표", "min")}</section>
<section class="panel"><h2>라인별 불량률</h2>{bar_svg("불량률", bad_rows, "관리한계", "max")}</section>
</div>
<section class="panel"><h2>관리기준 이탈 ({len(breaches)}건)</h2>{breach_html}</section>
<div class="foot">
집계 기준: 생산실적 일자 = 기준일인 로트. 합격률·불량률은 그 로트의 검사·불량 기록(기준일 이후 기록 포함)으로 계산.<br>
관리기준: 달성률·합격률은 목표 미만, 불량률은 관리한계 초과, 비가동은 {int(lim["비가동사유필수(분)"].iloc[0])}분 이상인데 사유가 없으면 이탈.<br>
가상 데이터로 만든 예시입니다. 생성 {stamp} · make_dashboard.py
</div>
</div></div></body></html>
"""


def main():
    if len(sys.argv) != 2:
        sys.exit("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
    prod, insp, spec, defect, limits = load()
    date = parse_date(sys.argv[1], prod)
    anomalies = find_anomalies(date, prod, insp, spec, defect)
    target, total, lines, excluded = aggregate(date, prod, insp, defect, limits, anomalies)
    breaches = check_limits(target, lines, limits)
    print_report(date, total, lines, excluded, anomalies, breaches)
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(render_html(date, total, lines, excluded, anomalies, breaches, limits), encoding="utf-8")
    print(f"\n→ {OUT.relative_to(ROOT)} 생성")


if __name__ == "__main__":
    main()
