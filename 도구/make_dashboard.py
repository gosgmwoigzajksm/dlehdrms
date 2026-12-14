"""열연 일일 생산·품질 대시보드 생성기.

사용법: python 도구/make_dashboard.py 2026-11-24
- 데이터/ 의 엑셀을 읽기만 한다 (쓰기 없음).
- 지표 정의와 이상값 규칙은 prd.md §5~§8 을 따른다.
"""
import html
import json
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

METRICS = ["달성률", "합격률", "불량률"]
LIMIT_COL = {"달성률": ("목표달성률(%)", "min"), "합격률": ("목표합격률(%)", "min"),
             "불량률": ("불량률관리한계(%)", "max")}
REF_NAME = {"달성률": "목표", "합격률": "목표", "불량률": "관리한계"}


def _e(v):
    return html.escape(str(v), quote=True)


def _isnan(v):
    return v is None or (isinstance(v, float) and math.isnan(v))


def _raw(v):
    """원본 값을 고치지 않고 보이기. 빈칸만 '(빈칸)'으로 표기."""
    return "(빈칸)" if _isnan(v) else str(v)


def _num(v):
    """JSON 용 숫자 (NaN·None → null)."""
    return None if _isnan(v) else float(v)


def nice_axis(vals, lims, zero):
    """보기 좋은 눈금. 눈금 글자도 파이썬이 만든다."""
    vs = [v for v in vals if v is not None] + [float(x) for x in lims]
    lo, hi = (0.0 if zero else min(vs)), max(vs)
    raw = (hi - lo) / 5 or 1
    mag = 10 ** math.floor(math.log10(raw))
    step = next(m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw)
    lo = 0.0 if zero else math.floor(lo / step) * step
    hi = math.ceil(hi / step) * step
    if not zero and hi - max(vs) < step * 0.2:
        hi += step
    n = int(round((hi - lo) / step))
    ticks = [round(lo + i * step, 6) for i in range(n + 1)]
    return {"min": lo, "max": hi, "ticks": ticks, "tick_t": [f"{t:g}" for t in ticks]}


def _metric_view(m, lim_row):
    out = {}
    for k in METRICS:
        col, kind = LIMIT_COL[k]
        L, v = int(lim_row[col]), m[k]
        bad = bool(v is not None and (v < L if kind == "min" else v > L))
        out[k] = {"v": _num(v), "t": _fmt(v), "lim": L, "kind": kind,
                  "lim_t": f"{'≥' if kind == 'min' else '≤'} {L}%",
                  "diff_t": "-" if v is None else f"{v - L:+.2f}%p",
                  "bad": bad, "word": ("미달" if kind == "min" else "초과") if bad else ""}
    return out


def _cards(m, lim_row=None):
    lim = (lambda k: f" · 기준 {_metric_view(m, lim_row)[k]['lim_t']}") if lim_row is not None else (lambda k: "")
    bad = (lambda k: _metric_view(m, lim_row)[k]["bad"]) if lim_row is not None else (lambda k: False)
    return {
        "생산량": {"t": _fmt(m["생산량"]), "d": f"계획 {_fmt(m['계획량'])}톤 · {m['로트수']}로트", "bad": False},
        "달성률": {"t": _fmt(m["달성률"]), "d": "생산량 ÷ 계획량" + lim("달성률"), "bad": bad("달성률")},
        "합격률": {"t": _fmt(m["합격률"]), "d": f"합격 {m['합격수']} / 검사 {m['검사수']}로트" + lim("합격률"), "bad": bad("합격률")},
        "불량률": {"t": _fmt(m["불량률"]), "d": f"불량 {_fmt(m['불량중량'])}톤 ÷ 생산량" + lim("불량률"), "bad": bad("불량률")},
    }


def build_data(date, prod, insp, spec, defect, limits, total, lines, anomalies):
    """JS 가 그릴 모든 값과 표시 문자열 (JS 는 계산하지 않는다)."""
    lim = limits.set_index("라인")
    names = list(limits["라인"])
    d = {"date": date, "lines": names, "metrics": METRICS, "ref_name": REF_NAME,
         "cards": {"전체": _cards(total)}, "line": {}, "basis": {}}
    for ln in names:
        m = lines[ln]
        d["cards"][ln] = _cards(m, lim.loc[ln])
        d["line"][ln] = _metric_view(m, lim.loc[ln])
        d["basis"][ln] = [f"계획 {_fmt(m['계획량'])}톤 · 생산 {_fmt(m['생산량'])}톤 · {m['로트수']}로트",
                          f"검사 {m['검사수']}로트 · 합격 {m['합격수']}로트",
                          f"불량 {_fmt(m['불량중량'])}톤 · 비가동 {m['비가동']:,}분"]
    d["bar_axis"] = {k: nice_axis([d["line"][ln][k]["v"] for ln in names],
                                  [d["line"][ln][k]["lim"] for ln in names], True) for k in METRICS}

    # 월간 추이: 그 달 첫날 ~ 기준일, 날마다 같은 규칙으로 집계
    dates = sorted(x for x in prod["일자"].unique() if x[:7] == date[:7] and x <= date)
    tr = {"dates": dates, "labels": [x[5:] for x in dates], "excluded": [],
          "v": {ln: {k: [] for k in METRICS} for ln in names},
          "t": {ln: {k: [] for k in METRICS} for ln in names},
          "bad": {ln: {k: [] for k in METRICS} for ln in names}}
    for x in dates:
        an = find_anomalies(x, prod, insp, spec, defect)
        _, _, lm, ex = aggregate(x, prod, insp, defect, limits, an)
        tr["excluded"].append(f"집계 제외 {len(ex)}로트: {', '.join(ex)}" if ex else "")
        for ln in names:
            mv = _metric_view(lm[ln], lim.loc[ln])
            for k in METRICS:
                tr["v"][ln][k].append(mv[k]["v"])
                tr["t"][ln][k].append(mv[k]["t"])
                tr["bad"][ln][k].append(mv[k]["bad"])
    d["trend"] = tr
    d["trend_axis"] = {k: nice_axis([v for ln in names for v in tr["v"][ln][k]],
                                    [d["line"][ln][k]["lim"] for ln in names], False) for k in METRICS}

    # 로트별 상세 (기준일, 이상값 로트 포함 · 원본 그대로)
    flags = {}
    for a in anomalies:
        flags.setdefault(a["로트번호"], [])
        if a["규칙"] not in flags[a["로트번호"]]:
            flags[a["로트번호"]].append(a["규칙"])
    excl = {a["로트번호"] for a in anomalies if a["처리"] == "exclude"}
    judge = dict(zip(insp["로트번호"], insp["판정"]))
    bad_by_lot = defect.groupby("로트번호")["불량중량(톤)"].sum().to_dict()
    lots = {ln: [] for ln in names}
    day = prod[prod["일자"] == date]
    for _, r in day.iterrows():
        made, plan = r["생산량(톤)"], r["계획량(톤)"]
        rate = None if _isnan(made) else made / plan * 100
        b = bad_by_lot.get(r["로트번호"])
        no_reason = _isnan(r["비가동사유"])
        need = int(lim.loc[r["라인"], "비가동사유필수(분)"])
        lots[r["라인"]].append({
            "lot": r["로트번호"], "shift": f"{r['교대조']} {r['근무']}", "grade": r["강종"],
            "plan": _raw(plan), "made": _raw(made), "rate_v": _num(rate), "rate_t": _fmt(rate),
            "judge": judge.get(r["로트번호"], "검사 없음"), "bad": "-" if b is None else _fmt(b),
            "dt": int(r["비가동(분)"]), "reason": "" if no_reason else str(r["비가동사유"]),
            "dt_bad": bool(r["비가동(분)"] >= need and no_reason),
            "flags": flags.get(r["로트번호"], []), "excluded": bool(r["로트번호"] in excl),
        })
    # 점 그래프라 0 기준이 아니어도 된다: 집계 대상 로트 값 범위에 맞춘 축, 벗어나면 가장자리에 표시
    ok_rates = [l["rate_v"] for ln in names for l in lots[ln] if not l["excluded"]]
    d["lot_axis"] = nice_axis(ok_rates, [d["line"][ln]["달성률"]["lim"] for ln in names], False)
    for ln in names:
        for l in lots[ln]:
            v = l["rate_v"]
            l["clip"] = ("hi" if v is not None and v > d["lot_axis"]["max"]
                         else "lo" if v is not None and v < d["lot_axis"]["min"] else "")
    d["lots"] = lots
    return d


CSS = """
.viz-root{color-scheme:light;--surface-0:#f6f6f4;--surface-1:#ffffff;--border:#e2e2de;
--text-primary:#191919;--text-secondary:#666666;--grid:#ececea;--c1:#257de0;--c2:#f47230;--c3:#00b894;
--critical:#dc3c3d;--warn-bg:#fff4e0;--warn-border:#f2a600;--warn-text:#7a4b00;--mark-bg:#ffe08a;
--sel-bg:#eaf2fd;--tip-bg:#ffffff;--tip-shadow:0 4px 16px rgba(0,0,0,.14)}
@media (prefers-color-scheme:dark){.viz-root{color-scheme:dark;--surface-0:#111111;--surface-1:#191919;
--border:#333333;--text-primary:#efefef;--text-secondary:#9c9c9c;--grid:#2a2a2a;--c1:#338ced;--c2:#e76624;--c3:#00a888;
--critical:#eb6263;--warn-bg:#2d2310;--warn-border:#d28e05;--warn-text:#f5cf7a;--mark-bg:#6b4e00;
--sel-bg:#1b2a3d;--tip-bg:#232323;--tip-shadow:0 4px 16px rgba(0,0,0,.5)}}
*{box-sizing:border-box}
body{margin:0;font-family:"Malgun Gothic","Apple SD Gothic Neo","Noto Sans KR",sans-serif}
.viz-root{background:var(--surface-0);color:var(--text-primary);min-height:100vh;padding:24px}
.wrap{max-width:1100px;margin:0 auto}
h1{font-size:22px;margin:0 0 4px}
h2{font-size:16px;margin:0 0 12px}
.sub{color:var(--text-secondary);font-size:13px}
.panel{background:var(--surface-1);border:1px solid var(--border);border-radius:8px;padding:16px 20px;margin-top:16px}
.filters{display:flex;flex-wrap:wrap;gap:8px 20px;align-items:center;margin-top:16px}
.filters .lab{font-size:13px;color:var(--text-secondary);margin-right:6px}
.seg{display:inline-flex;border:1px solid var(--border);border-radius:6px;overflow:hidden;background:var(--surface-1)}
.seg button{font:inherit;font-size:13px;border:0;border-right:1px solid var(--border);background:transparent;
color:var(--text-primary);padding:6px 12px;cursor:pointer}
.seg button:last-child{border-right:0}
.seg button[aria-pressed="true"]{background:var(--text-primary);color:var(--surface-1);font-weight:700}
.seg button:focus-visible,.hit:focus-visible,tr[data-line]:focus-visible{outline:2px solid var(--c1);outline-offset:2px}
.sw{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:5px;vertical-align:0}
.scope{font-size:13px;color:var(--text-secondary);margin-top:16px}
.scope b{color:var(--text-primary)}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-top:8px}
.card{background:var(--surface-1);border:1px solid var(--border);border-radius:8px;padding:14px 16px}
.card .k{color:var(--text-secondary);font-size:13px}
.card .v{font-size:28px;font-weight:700;margin:4px 0 2px;font-variant-numeric:tabular-nums}
.card .v small{font-size:15px;font-weight:400;margin-left:2px}
.card .v.breach{color:var(--critical)}
.card .d{color:var(--text-secondary);font-size:12px}
table{border-collapse:collapse;width:100%;font-size:14px}
th,td{padding:7px 10px;border-bottom:1px solid var(--border);text-align:right;white-space:nowrap}
th{color:var(--text-secondary);font-weight:600;font-size:12px}
th:first-child,td:first-child,.l{text-align:left}
td{font-variant-numeric:tabular-nums}
tr[data-line]{cursor:pointer}
tr[data-line]:hover{background:var(--sel-bg)}
tr.sel{background:var(--sel-bg);box-shadow:inset 3px 0 0 var(--c1)}
tr.dim{opacity:.45}
.breach{color:var(--critical);font-weight:700}
.charts{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.charts .panel{margin-top:16px}
.hint{font-size:12px;color:var(--text-secondary);margin:-6px 0 8px}
.legend{font-size:12px;color:var(--text-secondary);margin:-4px 0 6px}
.legend span{margin-right:12px}
svg text{font-family:inherit}
.hit{cursor:pointer;outline:none}
details summary{cursor:pointer;font-size:12px;color:var(--text-secondary);margin-top:6px}
details table{font-size:12px;margin-top:6px}
details th,details td{padding:3px 8px}
.tblwrap{max-height:260px;overflow:auto}
#tip{position:fixed;z-index:10;pointer-events:none;background:var(--tip-bg);color:var(--text-primary);
border:1px solid var(--border);border-radius:8px;box-shadow:var(--tip-shadow);padding:10px 12px;font-size:12px;
line-height:1.55;max-width:300px}
#tip .tt-h{font-weight:700;font-size:13px;margin-bottom:2px}
#tip .tt-v{font-size:13px}
#tip .tt-v b{font-size:15px}
#tip .tt-s{color:var(--text-secondary)}
#tip .tt-bad{color:var(--critical);font-weight:700}
#tip .tt-hint{color:var(--text-secondary);border-top:1px solid var(--border);margin-top:6px;padding-top:4px}
#tip table{font-size:12px;width:auto}
#tip td{padding:1px 6px 1px 0;border:0}
.banner{display:block;margin-top:12px;background:var(--warn-bg);border:2px solid var(--warn-border);border-radius:8px;
padding:10px 16px;color:var(--warn-text);font-size:14px;text-decoration:none}
.banner span{float:right;font-weight:700;text-decoration:underline}
.banner:hover{filter:brightness(.97)}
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
.kv.hit{background:var(--mark-bg);border-radius:3px;padding:0 4px;font-weight:700;cursor:auto}
#lots table td{font-size:13px}
#lots tr.warnrow td{background:var(--warn-bg)}
#lots .flag{color:var(--warn-text);font-weight:700;white-space:normal;text-align:left}
.close{float:right;font:inherit;font-size:12px;border:1px solid var(--border);background:transparent;
color:var(--text-secondary);border-radius:4px;padding:2px 8px;cursor:pointer}
.foot{color:var(--text-secondary);font-size:12px;margin-top:20px;line-height:1.6}
@media (max-width:800px){.cards{grid-template-columns:1fr 1fr}.charts{grid-template-columns:1fr}}
"""

# JS 는 값을 계산하지 않는다: 위치(픽셀) 계산과 보이기/숨기기만 한다.
JS = r"""
(function(){
var D = JSON.parse(document.getElementById('dash-data').textContent);
var LINES = D.lines, ALL = '전체';
var st = {metric: D.metrics[0], line: ALL};
var tip = document.getElementById('tip');
function esc(s){ return String(s).replace(/[&<>"]/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]; }); }
function col(ln){ return 'var(--c' + (LINES.indexOf(ln) + 1) + ')'; }
function sw(ln){ return '<i class="sw" style="background:' + col(ln) + '"></i>'; }

// ---- 툴팁
function placeTip(x, y){
  var p = 14, w = tip.offsetWidth, h = tip.offsetHeight;
  var L = x + p, T = y + p;
  if (L + w > innerWidth - 8) L = x - w - p;
  if (T + h > innerHeight - 8) T = y - h - p;
  tip.style.left = Math.max(8, L) + 'px'; tip.style.top = Math.max(8, T) + 'px';
}
function showTip(html, ev){ tip.innerHTML = html; tip.hidden = false; placeTip(ev.clientX, ev.clientY); }
function showTipAt(html, el){ var r = el.getBoundingClientRect(); tip.innerHTML = html; tip.hidden = false; placeTip(r.right, r.top); }
function hideTip(){ tip.hidden = true; }
function bindHit(el, htmlFn, onAct){
  el.addEventListener('mousemove', function(ev){ showTip(htmlFn(), ev); });
  el.addEventListener('mouseleave', hideTip);
  el.addEventListener('focus', function(){ showTipAt(htmlFn(), el); });
  el.addEventListener('blur', hideTip);
  if (onAct){
    el.addEventListener('click', onAct);
    el.addEventListener('keydown', function(ev){ if (ev.key === 'Enter' || ev.key === ' '){ ev.preventDefault(); onAct(); } });
  }
}
function lineTip(ln){
  var r = D.line[ln][st.metric];
  return '<div class="tt-h">' + sw(ln) + esc(ln) + '</div>' +
    '<div class="tt-v">' + esc(st.metric) + ' <b>' + esc(r.t) + '%</b>' + (r.bad ? ' <span class="tt-bad">⚠ ' + esc(r.word) + '</span>' : '') + '</div>' +
    '<div class="tt-s">기준 ' + esc(r.lim_t) + ' · 차이 ' + esc(r.diff_t) + '</div>' +
    '<div class="tt-s">' + D.basis[ln].map(esc).join('<br>') + '</div>' +
    '<div class="tt-hint">' + (st.line === ln ? '클릭하면 선택 해제' : '클릭하면 로트별 상세') + '</div>';
}
function barPath(x, y, w, h){
  var r = 4;
  if (w <= r) return '<rect x="' + x + '" y="' + y + '" width="' + Math.max(w, 0) + '" height="' + h + '"/>';
  return '<path d="M' + x + ',' + y + 'h' + (w - r) + 'a' + r + ',' + r + ' 0 0 1 ' + r + ',' + r + 'v' + (h - 2 * r) +
    'a' + r + ',' + r + ' 0 0 1 -' + r + ',' + r + 'h-' + (w - r) + 'z"/>';
}

// ---- 상태 변경
function setMetric(m){ st.metric = m; render(); }
function setLine(ln){ st.line = (st.line === ln) ? ALL : ln; render(); }
document.querySelectorAll('[data-set-metric]').forEach(function(b){ b.addEventListener('click', function(){ setMetric(b.dataset.setMetric); }); });
document.querySelectorAll('[data-set-line]').forEach(function(b){ b.addEventListener('click', function(){ st.line = b.dataset.setLine; render(); }); });
document.querySelectorAll('tr[data-line]').forEach(function(tr){
  tr.tabIndex = 0;
  tr.addEventListener('click', function(){ setLine(tr.dataset.line); });
  tr.addEventListener('keydown', function(ev){ if (ev.key === 'Enter' || ev.key === ' '){ ev.preventDefault(); setLine(tr.dataset.line); } });
});
document.getElementById('lots-close').addEventListener('click', function(){ st.line = ALL; render(); });

// ---- 카드·표
function renderCards(){
  var c = D.cards[st.line];
  document.getElementById('scope').innerHTML = '보는 범위: <b>' + (st.line === ALL ? '전체 라인' : sw(st.line) + esc(st.line)) + '</b>';
  document.querySelectorAll('.card[data-card]').forEach(function(el){
    var x = c[el.dataset.card];
    var v = el.querySelector('[data-v]');
    v.textContent = x.t;
    v.parentNode.classList.toggle('breach', !!x.bad);
    el.querySelector('.d').textContent = (x.bad ? '⚠ ' : '') + x.d;
  });
  document.querySelectorAll('[data-set-metric]').forEach(function(b){ b.setAttribute('aria-pressed', b.dataset.setMetric === st.metric); });
  document.querySelectorAll('[data-set-line]').forEach(function(b){ b.setAttribute('aria-pressed', b.dataset.setLine === st.line); });
  document.querySelectorAll('tr[data-line]').forEach(function(tr){
    var on = tr.dataset.line === st.line;
    tr.classList.toggle('sel', on);
    tr.classList.toggle('dim', st.line !== ALL && !on);
    tr.setAttribute('aria-selected', on);
  });
}

// ---- 라인별 막대
function renderBars(){
  var m = st.metric, A = D.bar_axis[m];
  var W = 560, L = 84, R = 150, T = 34, RH = 50, BH = 24, pw = W - L - R, H = T + RH * LINES.length + 28;
  function sx(v){ return L + pw * (Math.min(v, A.max) - A.min) / (A.max - A.min); }
  var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" width="100%" role="img" aria-label="라인별 ' + esc(m) + ' 막대그래프">';
  A.ticks.forEach(function(t, i){
    var x = sx(t);
    s += '<line x1="' + x + '" y1="' + (T - 6) + '" x2="' + x + '" y2="' + (H - 22) + '" stroke="var(--grid)"/>' +
      '<text x="' + x + '" y="' + (H - 6) + '" font-size="11" fill="var(--text-secondary)" text-anchor="middle">' + esc(A.tick_t[i]) + '%</text>';
  });
  var labels = '', lims = {};
  LINES.forEach(function(ln, i){
    var r = D.line[ln][m], y = T + RH * i + (RH - BH) / 2, cy = y + BH / 2 + 4;
    var dim = st.line !== ALL && st.line !== ln;
    lims[r.lim] = 1;
    s += '<g class="hit" data-line="' + esc(ln) + '" tabindex="0" role="button" aria-pressed="' + (st.line === ln) + '" aria-label="' +
      esc(ln + ' ' + m + ' ' + r.t + '%' + (r.bad ? ' ' + r.word : '')) + '" opacity="' + (dim ? 0.3 : 1) + '">' +
      '<rect x="0" y="' + (y - 12) + '" width="' + W + '" height="' + (BH + 24) + '" fill="transparent"/>' +
      '<text x="' + (L - 10) + '" y="' + cy + '" font-size="13" fill="var(--text-primary)" text-anchor="end"' + (st.line === ln ? ' font-weight="700"' : '') + '>' + esc(ln) + '</text>';
    if (r.v !== null) s += '<g fill="' + col(ln) + '">' + barPath(sx(A.min), y, sx(r.v) - sx(A.min), BH) + '</g>';
    s += '</g>';
    var lx = (r.v !== null ? sx(r.v) : sx(A.min)) + 8;
    var lab = esc(r.t) + '%';
    if (r.bad) lab = '<tspan fill="var(--critical)" font-weight="700">⚠ </tspan>' + lab + '<tspan fill="var(--critical)" font-weight="700"> ' + esc(r.word) + '</tspan>';
    labels += '<text x="' + lx + '" y="' + cy + '" font-size="13" fill="var(--text-primary)" stroke="var(--surface-1)" stroke-width="4" paint-order="stroke" pointer-events="none" opacity="' + (dim ? 0.4 : 1) + '">' + lab + '</text>';
  });
  Object.keys(lims).forEach(function(lim){
    var x = sx(+lim);
    s += '<line x1="' + x + '" y1="' + (T - 8) + '" x2="' + x + '" y2="' + (H - 22) + '" stroke="var(--text-secondary)" stroke-width="1.5" stroke-dasharray="6 4" pointer-events="none"/>' +
      '<text x="' + x + '" y="' + (T - 14) + '" font-size="11" fill="var(--text-secondary)" text-anchor="middle">' + esc(D.ref_name[m]) + ' ' + esc(lim) + '%</text>';
  });
  s += '<line x1="' + sx(A.min) + '" y1="' + (T - 6) + '" x2="' + sx(A.min) + '" y2="' + (H - 22) + '" stroke="var(--text-secondary)"/>' + labels + '</svg>';
  var box = document.getElementById('bars');
  box.innerHTML = s;
  document.getElementById('bars-title').textContent = '라인별 ' + m;
  box.querySelectorAll('.hit').forEach(function(g){
    var ln = g.dataset.line;
    bindHit(g, function(){ return lineTip(ln); }, function(){ setLine(ln); });
  });
}

// ---- 월간 추이
var trendIdx = D.trend.dates.length - 1;
function renderTrend(){
  var m = st.metric, A = D.trend_axis[m], TR = D.trend, n = TR.dates.length;
  var W = 560, L = 44, R = 18, T = 22, B = 30, H = 250, pw = W - L - R, ph = H - T - B;
  function sx(i){ return n === 1 ? L + pw / 2 : L + pw * i / (n - 1); }
  function sy(v){ return T + ph * (1 - (v - A.min) / (A.max - A.min)); }
  var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" width="100%" role="img" aria-label="라인별 ' + esc(m) + ' 월간 추이">';
  A.ticks.forEach(function(t, i){
    var y = sy(t);
    s += '<line x1="' + L + '" y1="' + y + '" x2="' + (W - R) + '" y2="' + y + '" stroke="var(--grid)"/>' +
      '<text x="' + (L - 6) + '" y="' + (y + 4) + '" font-size="11" fill="var(--text-secondary)" text-anchor="end">' + esc(A.tick_t[i]) + '%</text>';
  });
  var every = Math.max(1, Math.ceil(n / 8));
  TR.labels.forEach(function(lb, i){
    if (i % every === 0 || i === n - 1)
      s += '<text x="' + sx(i) + '" y="' + (H - 8) + '" font-size="11" fill="var(--text-secondary)" text-anchor="middle">' + esc(lb) + '</text>';
  });
  var lims = {};
  LINES.forEach(function(ln){ lims[D.line[ln][m].lim] = 1; });
  Object.keys(lims).forEach(function(lim){
    var y = sy(+lim);
    s += '<line x1="' + L + '" y1="' + y + '" x2="' + (W - R) + '" y2="' + y + '" stroke="var(--text-secondary)" stroke-width="1.5" stroke-dasharray="6 4"/>' +
      '<text x="' + (W - R) + '" y="' + (y - 5) + '" font-size="11" fill="var(--text-secondary)" text-anchor="end" stroke="var(--surface-1)" stroke-width="3" paint-order="stroke">' + esc(D.ref_name[m]) + ' ' + esc(lim) + '%</text>';
  });
  var order = LINES.slice();
  if (st.line !== ALL){ order.splice(order.indexOf(st.line), 1); order.push(st.line); }
  order.forEach(function(ln){
    var vs = TR.v[ln][m], d = '', pen = false;
    vs.forEach(function(v, i){
      if (v === null){ pen = false; return; }
      d += (pen ? 'L' : 'M') + sx(i) + ',' + sy(v); pen = true;
    });
    var dim = st.line !== ALL && st.line !== ln;
    s += '<path d="' + d + '" fill="none" stroke="' + col(ln) + '" stroke-width="' + (st.line === ln ? 3 : 2) + '" stroke-linejoin="round" stroke-linecap="round" opacity="' + (dim ? 0.2 : 1) + '"/>';
    var last = vs[n - 1];
    if (last !== null) s += '<circle cx="' + sx(n - 1) + '" cy="' + sy(last) + '" r="4" fill="' + col(ln) + '" stroke="var(--surface-1)" stroke-width="2" opacity="' + (dim ? 0.2 : 1) + '"/>';
  });
  s += '<g id="xh" pointer-events="none" visibility="hidden"><line id="xh-l" y1="' + T + '" y2="' + (T + ph) + '" stroke="var(--text-secondary)" stroke-width="1"/><g id="xh-d"></g></g>' +
    '<rect id="xh-hit" class="hit" tabindex="0" aria-label="날짜별 값 보기 (좌우 화살표)" x="' + L + '" y="' + T + '" width="' + pw + '" height="' + ph + '" fill="transparent"/></svg>';
  var box = document.getElementById('trend');
  box.innerHTML = s;
  document.getElementById('trend-title').textContent = '라인별 ' + m + ' 월간 추이 (' + TR.labels[0] + ' ~ ' + TR.labels[n - 1] + ')';
  var svg = box.querySelector('svg'), hit = document.getElementById('xh-hit');
  function point(i, ev){
    trendIdx = i;
    var x = sx(i), dots = '';
    document.getElementById('xh-l').setAttribute('x1', x); document.getElementById('xh-l').setAttribute('x2', x);
    LINES.forEach(function(ln){
      var v = TR.v[ln][m][i];
      if (v !== null && (st.line === ALL || st.line === ln))
        dots += '<circle cx="' + x + '" cy="' + sy(v) + '" r="4.5" fill="' + col(ln) + '" stroke="var(--surface-1)" stroke-width="2"/>';
    });
    document.getElementById('xh-d').innerHTML = dots;
    document.getElementById('xh').setAttribute('visibility', 'visible');
    var rows = LINES.map(function(ln){
      var bad = TR.bad[ln][m][i], dim = st.line !== ALL && st.line !== ln;
      return '<tr style="opacity:' + (dim ? 0.45 : 1) + '"><td>' + sw(ln) + esc(ln) + '</td><td style="text-align:right"><b>' + esc(TR.t[ln][m][i]) + '%</b></td><td>' +
        (bad ? '<span class="tt-bad">⚠</span>' : '') + '</td></tr>';
    }).join('');
    var html = '<div class="tt-h">' + esc(TR.dates[i]) + ' ' + esc(m) + '</div><table>' + rows + '</table>' +
      '<div class="tt-s">기준 ' + esc(D.line[LINES[0]][m].lim_t) + '</div>' +
      (TR.excluded[i] ? '<div class="tt-s">⚠ ' + esc(TR.excluded[i]) + '</div>' : '');
    if (ev) showTip(html, ev); else showTipAt(html, document.getElementById('xh-l'));
  }
  hit.addEventListener('mousemove', function(ev){
    var r = svg.getBoundingClientRect(), x = (ev.clientX - r.left) * W / r.width;
    var i = n === 1 ? 0 : Math.round((x - L) / pw * (n - 1));
    point(Math.max(0, Math.min(n - 1, i)), ev);
  });
  hit.addEventListener('mouseleave', function(){ document.getElementById('xh').setAttribute('visibility', 'hidden'); hideTip(); });
  hit.addEventListener('focus', function(){ point(trendIdx, null); });
  hit.addEventListener('blur', function(){ document.getElementById('xh').setAttribute('visibility', 'hidden'); hideTip(); });
  hit.addEventListener('keydown', function(ev){
    if (ev.key === 'ArrowLeft' || ev.key === 'ArrowRight'){
      ev.preventDefault();
      point(Math.max(0, Math.min(n - 1, trendIdx + (ev.key === 'ArrowLeft' ? -1 : 1))), null);
    }
  });
  // 표로 보기
  var th = '<tr><th class="l">일자</th>' + LINES.map(function(ln){ return '<th>' + esc(ln) + '</th>'; }).join('') + '</tr>';
  var tb = TR.dates.map(function(dt, i){
    return '<tr><td>' + esc(dt) + '</td>' + LINES.map(function(ln){
      var bad = TR.bad[ln][m][i];
      return '<td' + (bad ? ' class="breach"' : '') + '>' + (bad ? '⚠ ' : '') + esc(TR.t[ln][m][i]) + '</td>';
    }).join('') + '</tr>';
  }).join('');
  document.getElementById('trend-table').innerHTML = '<table>' + th + tb + '</table>';
}

// ---- 로트별 상세
function lotTip(l){
  return '<div class="tt-h">' + esc(l.lot) + '</div>' +
    '<div class="tt-v">달성률 <b>' + esc(l.rate_t) + '%</b></div>' +
    '<div class="tt-s">' + esc(l.shift) + ' · ' + esc(l.grade) + '<br>계획 ' + esc(l.plan) + '톤 · 생산 ' + esc(l.made) + '톤<br>판정 ' + esc(l.judge) +
    ' · 불량 ' + esc(l.bad) + '톤 · 비가동 ' + esc(l.dt) + '분' + (l.reason ? ' (' + esc(l.reason) + ')' : '') + '</div>' +
    (l.dt_bad ? '<div class="tt-bad">⚠ 비가동 사유 누락 (관리기준)</div>' : '') +
    (l.flags.length ? '<div class="tt-bad">⚠ 데이터 확인 필요: ' + l.flags.map(esc).join(', ') + (l.excluded ? ' (집계 제외)' : '') + '</div>' : '');
}
function renderLots(){
  var panel = document.getElementById('lots');
  if (st.line === ALL){ panel.hidden = true; return; }
  panel.hidden = false;
  var ln = st.line, lots = D.lots[ln], A = D.lot_axis, lim = D.line[ln]['달성률'].lim;
  document.getElementById('lots-title').innerHTML = sw(ln) + esc(ln) + ' 로트별 상세 (' + esc(D.date) + ' 생산, ' + lots.length + '행)';
  // 점 그래프: 축은 값 구간에 맞춤(0 기준 아님). 축 밖 값은 가장자리 화살표 + 원본 값 글자
  var W = 1040, L = 110, R = 300, T = 30, RH = 30, pw = W - L - R, H = T + RH * lots.length + 26;
  function sx(v){ return L + pw * (Math.max(A.min, Math.min(v, A.max)) - A.min) / (A.max - A.min); }
  var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" width="100%" role="img" aria-label="' + esc(ln) + ' 로트별 달성률">';
  A.ticks.forEach(function(t, i){
    var x = sx(t);
    s += '<line x1="' + x + '" y1="' + (T - 6) + '" x2="' + x + '" y2="' + (H - 22) + '" stroke="var(--grid)"/>' +
      '<text x="' + x + '" y="' + (H - 6) + '" font-size="11" fill="var(--text-secondary)" text-anchor="middle">' + esc(A.tick_t[i]) + '%</text>';
  });
  var x0 = sx(lim);
  s += '<line x1="' + x0 + '" y1="' + (T - 8) + '" x2="' + x0 + '" y2="' + (H - 22) + '" stroke="var(--text-secondary)" stroke-width="1.5" stroke-dasharray="6 4" pointer-events="none"/>' +
    '<text x="' + x0 + '" y="' + (T - 14) + '" font-size="11" fill="var(--text-secondary)" text-anchor="middle">목표 ' + esc(lim) + '%</text>';
  var labels = '', xr = L + pw;
  lots.forEach(function(l, i){
    var cy = T + RH * i + RH / 2;
    s += '<g class="hit" data-i="' + i + '" tabindex="0" aria-label="' + esc(l.lot + ' 달성률 ' + l.rate_t + '%') + '">' +
      '<rect x="0" y="' + (cy - RH / 2) + '" width="' + W + '" height="' + RH + '" fill="transparent"/>' +
      '<line x1="' + L + '" y1="' + cy + '" x2="' + xr + '" y2="' + cy + '" stroke="var(--grid)" stroke-dasharray="2 3"/>' +
      '<text x="' + (L - 10) + '" y="' + (cy + 4) + '" font-size="12" fill="var(--text-primary)" text-anchor="end">' + esc(l.lot) + '</text>';
    var px = null;
    if (l.rate_v !== null){
      px = sx(l.rate_v);
      if (l.clip === 'hi') s += '<path d="M' + (px - 9) + ',' + (cy - 6) + 'L' + px + ',' + cy + 'L' + (px - 9) + ',' + (cy + 6) + 'z" fill="var(--critical)"/>';
      else if (l.clip === 'lo') s += '<path d="M' + (px + 9) + ',' + (cy - 6) + 'L' + px + ',' + cy + 'L' + (px + 9) + ',' + (cy + 6) + 'z" fill="var(--critical)"/>';
      else s += '<circle cx="' + px + '" cy="' + cy + '" r="5" fill="' + (l.excluded ? 'var(--surface-1)' : col(ln)) + '" stroke="' + col(ln) + '" stroke-width="2"/>';
    }
    s += '</g>';
    var lab = esc(l.rate_t) + (l.rate_v !== null ? '%' : '');
    if (l.clip) lab += ' (축 밖)';
    if (l.flags.length) lab = '<tspan fill="var(--critical)" font-weight="700">⚠ </tspan>' + lab + '<tspan fill="var(--critical)"> ' + esc(l.flags.join(', ')) + (l.excluded ? ' · 집계 제외' : '') + '</tspan>';
    labels += '<text x="' + (xr + 14) + '" y="' + (cy + 4) + '" font-size="12" fill="var(--text-primary)" pointer-events="none">' + lab + '</text>';
  });
  s += '<line x1="' + L + '" y1="' + (T - 6) + '" x2="' + L + '" y2="' + (H - 22) + '" stroke="var(--text-secondary)"/>' + labels + '</svg>';
  var box = document.getElementById('lots-chart');
  box.innerHTML = s;
  box.querySelectorAll('.hit').forEach(function(g){ var l = lots[+g.dataset.i]; bindHit(g, function(){ return lotTip(l); }, null); });
  var rows = lots.map(function(l){
    return '<tr class="' + (l.flags.length || l.dt_bad ? 'warnrow' : '') + '"><td>' + esc(l.lot) + '</td><td class="l">' + esc(l.shift) + '</td><td class="l">' + esc(l.grade) +
      '</td><td>' + esc(l.plan) + '</td><td>' + esc(l.made) + '</td><td>' + esc(l.rate_t) + '</td><td class="l">' + esc(l.judge) + '</td><td>' + esc(l.bad) +
      '</td><td' + (l.dt_bad ? ' class="breach"' : '') + '>' + (l.dt_bad ? '⚠ ' : '') + esc(l.dt) + '</td><td class="l">' + esc(l.reason) + '</td><td class="flag">' +
      [l.flags.length ? '⚠ ' + l.flags.map(esc).join(', ') + (l.excluded ? ' (집계 제외)' : '') : '', l.dt_bad ? '⚠ 비가동 사유 누락' : ''].filter(Boolean).join('<br>') + '</td></tr>';
  }).join('');
  document.getElementById('lots-table').innerHTML = '<table><tr><th>로트번호</th><th class="l">교대</th><th class="l">강종</th><th>계획(톤)</th><th>생산(톤)</th><th>달성률(%)</th>' +
    '<th class="l">판정</th><th>불량(톤)</th><th>비가동(분)</th><th class="l">비가동사유</th><th class="l">데이터 확인</th></tr>' + rows + '</table>';
}

function render(){ hideTip(); renderCards(); renderBars(); renderTrend(); renderLots(); }
document.getElementById('js-on').hidden = false;
document.querySelectorAll('.js-only').forEach(function(el){ el.hidden = false; });
render();
})();
"""


def render_html(date, total, lines, excluded, anomalies, breaches, limits, data):
    lim = limits.set_index("라인")
    bad = {(b["라인"], b["항목"]) for b in breaches}
    names = list(limits["라인"])

    cards = [("생산량", "톤"), ("달성률", "%"), ("합격률", "%"), ("불량률", "%")]
    c0 = data["cards"]["전체"]
    card_html = "".join(f'<div class="card" data-card="{k}"><div class="k">{k}</div><div class="v"><span data-v>{c0[k]["t"]}</span>'
                        f'<small>{u}</small></div><div class="d">{_e(c0[k]["d"])}</div></div>' for k, u in cards)

    def cell(ln, item, v):
        if (ln, item) in bad:
            return f'<td class="breach">⚠ {_fmt(v)}</td>'
        return f"<td>{_fmt(v)}</td>"

    rows = []
    for i, (ln, m) in enumerate(lines.items()):
        dt_cell = (f'<td class="breach">⚠ {m["비가동"]:,}</td>' if (ln, "비가동 사유 누락") in bad
                   else f'<td>{m["비가동"]:,}</td>')
        rows.append(f'<tr data-line="{_e(ln)}"><td><i class="sw" style="background:var(--c{i + 1})"></i>{_e(ln)}</td>'
                    f'<td>{m["로트수"]}</td><td>{_fmt(m["계획량"])}</td>'
                    f'<td>{_fmt(m["생산량"])}</td>{cell(ln, "달성률", m["달성률"])}<td>{m["검사수"]}</td>'
                    f'{cell(ln, "합격률", m["합격률"])}<td>{_fmt(m["불량중량"])}</td>'
                    f'{cell(ln, "불량률", m["불량률"])}{dt_cell}</tr>')
    rows.append(f'<tr style="font-weight:700"><td>전체</td><td>{total["로트수"]}</td><td>{_fmt(total["계획량"])}</td>'
                f'<td>{_fmt(total["생산량"])}</td><td>{_fmt(total["달성률"])}</td><td>{total["검사수"]}</td>'
                f'<td>{_fmt(total["합격률"])}</td><td>{_fmt(total["불량중량"])}</td>'
                f'<td>{_fmt(total["불량률"])}</td><td>{total["비가동"]:,}</td></tr>')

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
        n_ex = len({a["로트번호"] for a in anomalies if a["처리"] == "exclude"})
        n_fl = sum(1 for a in anomalies if a["처리"] == "flag")
        banner_html = (f'<a class="banner" href="#anomalies">⚠ <b>데이터 확인 필요 {len(anomalies)}건</b> — '
                       f'집계 제외 {n_ex}로트 · 표시만 {n_fl}건. 원본 값 그대로 아래 목록에 있습니다 <span>목록 보기 ↓</span></a>')
        anomaly_html = (f'<section class="alert" id="anomalies"><h2>⚠ 데이터 확인 필요 ({len(anomalies)}건)</h2>'
                        '<p class="lead">원본 값을 고치지 않고 그대로 보여 줍니다. '
                        '<b>집계 제외</b> 로트는 카드·표·그래프 계산에서 빠졌고, <b>표시만</b> 항목은 원본 값 그대로 계산에 들어갔습니다.</p>'
                        '<table><tr><th class="l">규칙</th><th class="l">처리</th><th class="l">로트번호</th>'
                        f'<th class="l">원본 값 (강조: 확인할 열)</th></tr>{"".join(ar)}</table></section>')
    else:
        anomaly_html = banner_html = ""

    metric_btn = "".join(f'<button type="button" data-set-metric="{k}" aria-pressed="{str(i == 0).lower()}">{k}</button>'
                         for i, k in enumerate(METRICS))
    line_btn = '<button type="button" data-set-line="전체" aria-pressed="true">전체</button>' + "".join(
        f'<button type="button" data-set-line="{_e(ln)}" aria-pressed="false"><i class="sw" style="background:var(--c{i + 1})"></i>{_e(ln)}</button>'
        for i, ln in enumerate(names))
    legend = "".join(f'<span><i class="sw" style="background:var(--c{i + 1})"></i>{_e(ln)}</span>' for i, ln in enumerate(names))
    nojs = '<noscript><p class="sub">그래프는 JavaScript가 필요합니다. 수치는 라인별 현황 표를 보세요.</p></noscript>'

    ex_note = (f'집계 제외 {len(excluded)}로트: {", ".join(excluded)} — 아래 \'데이터 확인 필요\' 참고'
               if excluded else "집계 제외 로트 없음")
    data_json = json.dumps(data, ensure_ascii=False, allow_nan=False).replace("</", "<\\/")
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
    return f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>열연 생산·품질 현황 {date}</title>
<style>{CSS}</style></head>
<body><div class="viz-root"><div class="wrap">
<h1>열연 생산·품질 일일 현황</h1>
<div class="sub">기준일 <b style="color:var(--text-primary)">{date}</b> · {_e(ex_note)}</div>
<div id="js-on" hidden>
<div class="filters" role="toolbar" aria-label="필터">
<span><span class="lab">지표</span><span class="seg">{metric_btn}</span></span>
<span><span class="lab">라인</span><span class="seg">{line_btn}</span></span>
</div>
</div>
<div class="scope" id="scope">보는 범위: <b>전체 라인</b></div>
<div class="cards">{card_html}</div>
{banner_html}
<div class="charts">
<section class="panel"><h2 id="bars-title">라인별 달성률</h2><p class="hint js-only" hidden>막대를 클릭하면 그 라인의 로트별 상세가 열립니다.</p>{nojs}<div id="bars"></div></section>
<section class="panel"><h2 id="trend-title">월간 추이</h2><div class="legend">{legend}</div>{nojs}<div id="trend"></div>
<details class="js-only" hidden><summary>표로 보기</summary><div class="tblwrap" id="trend-table"></div></details></section>
</div>
<section class="panel"><h2>라인별 현황</h2><p class="hint js-only" hidden>행이나 막대를 클릭하면 그 라인의 로트별 상세가 열립니다.</p>
<table><tr><th>라인</th><th>로트</th><th>계획량(톤)</th><th>생산량(톤)</th><th>달성률(%)</th><th>검사(로트)</th>
<th>합격률(%)</th><th>불량중량(톤)</th><th>불량률(%)</th><th>비가동(분)</th></tr>{"".join(rows)}</table></section>
<section class="panel" id="lots" hidden><button type="button" class="close" id="lots-close">닫기 ✕</button>
<h2 id="lots-title">로트별 상세</h2><p class="hint">로트별 달성률 점 · 빈 점은 집계 제외 로트 · ▶ 는 축 밖 값(글자는 원본 그대로) · 점에 마우스를 올리면 상세</p>
<div id="lots-chart"></div><div class="tblwrap" style="max-height:none;margin-top:8px" id="lots-table"></div></section>
{anomaly_html}
<section class="panel"><h2>관리기준 이탈 ({len(breaches)}건)</h2>{breach_html}</section>
<div class="foot">
집계 기준: 생산실적 일자 = 기준일인 로트. 합격률·불량률은 그 로트의 검사·불량 기록(기준일 이후 기록 포함)으로 계산. 월간 추이도 날마다 같은 규칙.<br>
관리기준: 달성률·합격률은 목표 미만, 불량률은 관리한계 초과, 비가동은 {int(lim["비가동사유필수(분)"].iloc[0])}분 이상인데 사유가 없으면 이탈.<br>
모든 수치는 파이썬(make_dashboard.py)이 계산했고, 화면의 스크립트는 그리기만 합니다. 가상 데이터로 만든 예시입니다. 생성 {stamp}
</div>
</div>
<div id="tip" role="tooltip" hidden></div></div>
<script type="application/json" id="dash-data">{data_json}</script>
<script>{JS}</script>
</body></html>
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
    data = build_data(date, prod, insp, spec, defect, limits, total, lines, anomalies)
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(render_html(date, total, lines, excluded, anomalies, breaches, limits, data), encoding="utf-8")
    print(f"\n→ {OUT.relative_to(ROOT)} 생성")


if __name__ == "__main__":
    main()
