"""대시보드 검산기.

사용법: python 도구/check_dashboard.py 2026-11-24
- make_dashboard.py 를 실행해 docs/index.html 을 새로 만들고,
- pandas 없이 openpyxl 행 루프로 지표를 따로 계산해 HTML 의 숫자와 대조한다.
- 데이터/ 파일이 실행 전후로 바뀌지 않았는지(해시)도 확인한다.
"""
import hashlib
import html
import json
import os
import re
import subprocess
import sys
from collections import defaultdict
from datetime import datetime
from functools import lru_cache
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
OUT = ROOT / "docs" / "index.html"

fails = []


def check(name, ok, detail=""):
    print(f"  [{'OK' if ok else 'FAIL'}] {name}" + (f" — {detail}" if detail and not ok else ""))
    if not ok:
        fails.append(name)


def rows(file, sheet=None):
    wb = load_workbook(DATA / file, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = next(it)
    out = [dict(zip(head, r)) for r in it if any(c is not None for c in r)]
    wb.close()
    return out


def day_str(v):
    return v.strftime("%Y-%m-%d") if isinstance(v, datetime) else str(v)[:10]


def f2(v):
    return "-" if v is None else f"{v:,.2f}"


def hashes():
    return {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in sorted(DATA.glob("*.xlsx"))}


# ---------------------------------------------------------------- 독립 재계산
@lru_cache(maxsize=1)
def load_all():
    return (rows("생산실적_2026-11.xlsx"), rows("품질검사_2026-11.xlsx", "검사결과"),
            {r["강종"]: r for r in rows("품질검사_2026-11.xlsx", "강종별규격")},
            rows("불량이력_2026-11.xlsx"), rows("관리기준.xlsx"))


def recompute(date):
    prod, insp, spec, defect, limits = load_all()

    count = defaultdict(int)
    for r in prod:
        count[r["로트번호"]] += 1
    day = [r for r in prod if day_str(r["일자"]) == date]

    excluded, flagged = set(), set()
    for r in day:
        q = r["생산량(톤)"]
        if q is None or q == "":
            excluded.add(r["로트번호"])
        elif q / r["계획량(톤)"] * 100 > 150:
            excluded.add(r["로트번호"])
        if count[r["로트번호"]] > 1:
            excluded.add(r["로트번호"])
    prod_lots = {r["로트번호"] for r in prod}
    insp_by_lot = {r["로트번호"]: r for r in insp}
    for r in defect:
        if day_str(r["발생일시"]) == date and r["로트번호"] not in prod_lots:
            flagged.add(r["로트번호"])
    for r in day:
        lot = r["로트번호"]
        i = insp_by_lot.get(lot)
        if i is None:
            flagged.add(lot)
            continue
        s = spec[i["강종"]]
        ok = (abs(i["실측두께(mm)"] - i["목표두께(mm)"]) <= s["두께공차(±mm)"] + 1e-9
              and s["인장강도_하한(MPa)"] <= i["인장강도(MPa)"] <= s["인장강도_상한(MPa)"])
        if ("합격" if ok else "불합격") != i["판정"]:
            flagged.add(lot)

    bad_by_lot = defaultdict(float)
    for r in defect:
        bad_by_lot[r["로트번호"]] += r["불량중량(톤)"]

    def acc():
        return {"n": 0, "plan": 0.0, "made": 0.0, "chk": 0, "ok": 0, "bad": 0.0, "dt": 0}
    lines = {r["라인"]: acc() for r in limits}
    total = acc()
    for r in day:
        if r["로트번호"] in excluded:
            continue
        for a in (lines[r["라인"]], total):
            a["n"] += 1
            a["plan"] += r["계획량(톤)"]
            a["made"] += r["생산량(톤)"]
            a["dt"] += r["비가동(분)"]
            a["bad"] += bad_by_lot.get(r["로트번호"], 0.0)
            i = insp_by_lot.get(r["로트번호"])
            if i is not None:
                a["chk"] += 1
                a["ok"] += i["판정"] == "합격"
    for a in list(lines.values()) + [total]:
        a["rate"] = a["made"] / a["plan"] * 100 if a["plan"] else None
        a["pass"] = a["ok"] / a["chk"] * 100 if a["chk"] else None
        a["badr"] = a["bad"] / a["made"] * 100 if a["made"] else None

    breaches = set()
    for lim in limits:
        ln, a = lim["라인"], lines[lim["라인"]]
        if a["rate"] is not None and a["rate"] < lim["목표달성률(%)"]:
            breaches.add((ln, "달성률"))
        if a["pass"] is not None and a["pass"] < lim["목표합격률(%)"]:
            breaches.add((ln, "합격률"))
        if a["badr"] is not None and a["badr"] > lim["불량률관리한계(%)"]:
            breaches.add((ln, "불량률"))
        for r in day:
            if (r["라인"] == ln and r["로트번호"] not in excluded
                    and r["비가동(분)"] >= lim["비가동사유필수(분)"] and not r["비가동사유"]):
                breaches.add((ln, "비가동 사유 누락"))
    return total, lines, excluded, flagged, breaches, day


# ---------------------------------------------------------------- HTML 읽기
def text(s):
    return html.unescape(re.sub(r"<[^>]+>", "", s)).replace("⚠", "").strip()


def main():
    if len(sys.argv) != 2:
        sys.exit("사용법: python 도구/check_dashboard.py YYYY-MM-DD")
    date = sys.argv[1]

    print("■ 1. 생성 실행 + 데이터/ 읽기 전용 확인")
    before = hashes()
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    r = subprocess.run([sys.executable, str(ROOT / "도구" / "make_dashboard.py"), date],
                       capture_output=True, env=env)
    check("make_dashboard.py 정상 종료", r.returncode == 0, r.stderr.decode("utf-8", "replace")[-300:])
    check("데이터/ 파일 해시 변화 없음", hashes() == before)
    doc = OUT.read_text(encoding="utf-8")

    total, lines, excluded, flagged, breaches, day = recompute(date)

    print("\n■ 2. KPI 카드 (정적 HTML)")
    cards = dict(re.findall(r'<div class="k">(.*?)</div><div class="v"><span data-v>(.*?)</span>', doc))
    check("기준일 표시", f"기준일 <b" in doc and date in doc)
    for key, val in [("생산량", total["made"]), ("달성률", total["rate"]),
                     ("합격률", total["pass"]), ("불량률", total["badr"])]:
        got = cards.get(key)
        check(f"{key} {f2(val)}", got == f2(val), f"HTML={got}")

    print("\n■ 3. 라인별 표")
    table = {}
    for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", doc, re.S):
        cells = [text(c) for c in re.findall(r"<td[^>]*>(.*?)</td>", tr, re.S)]
        if len(cells) == 10:
            table[cells[0]] = cells[1:]
    for ln, a in list(lines.items()) + [("전체", total)]:
        exp = [str(a["n"]), f2(a["plan"]), f2(a["made"]), f2(a["rate"]), str(a["chk"]),
               f2(a["pass"]), f2(a["bad"]), f2(a["badr"]), f"{a['dt']:,}"]
        got = table.get(ln)
        check(f"{ln} 행 9개 값", got == exp, f"기대={exp} HTML={got}")

    print("\n■ 4. 그래프 데이터 (HTML 안 JSON — JS 는 이 값을 그리기만 함)")
    m = re.search(r'<script type="application/json" id="dash-data">(.*?)</script>', doc, re.S)
    check("JSON 데이터 존재", bool(m))
    D = json.loads(m.group(1)) if m else {}
    KEY = {"달성률": "rate", "합격률": "pass", "불량률": "badr"}
    if D:
        # 4-1 카드: 전체 + 라인별 (라인 선택 시 바뀌는 값)
        for scope, a in [("전체", total)] + list(lines.items()):
            c = D["cards"][scope]
            exp = [f2(a["made"]), f2(a["rate"]), f2(a["pass"]), f2(a["badr"])]
            got = [c["생산량"]["t"], c["달성률"]["t"], c["합격률"]["t"], c["불량률"]["t"]]
            check(f"카드[{scope}] 4개 값", got == exp, f"기대={exp} JSON={got}")
        # 4-2 라인별 막대: 3지표 값 + 이탈 표시
        for ln, a in lines.items():
            for k, key in KEY.items():
                x = D["line"][ln][k]
                check(f"막대[{ln}·{k}] {f2(a[key])}" + (" ⚠" if x["bad"] else ""),
                      x["t"] == f2(a[key]) and x["bad"] == ((ln, k) in breaches), f"JSON={x['t']}, bad={x['bad']}")
        # 4-3 월간 추이: 날마다 독립 재계산
        prod_all = load_all()[0]
        tdates = sorted({day_str(r["일자"]) for r in prod_all if day_str(r["일자"])[:7] == date[:7] and day_str(r["일자"]) <= date})
        check(f"추이 날짜 {len(tdates)}일", D["trend"]["dates"] == tdates, f"JSON={D['trend']['dates'][:3]}…")
        miss = []
        for i, dx in enumerate(tdates):
            _, lx, _, _, bx, _ = recompute(dx)
            for ln, a in lx.items():
                for k, key in KEY.items():
                    if D["trend"]["t"][ln][k][i] != f2(a[key]) or D["trend"]["bad"][ln][k][i] != ((ln, k) in bx):
                        miss.append(f"{dx} {ln} {k}: JSON={D['trend']['t'][ln][k][i]} 기대={f2(a[key])}")
        check(f"추이 값 {len(tdates)}일 × {len(lines)}라인 × 3지표 = {len(tdates) * len(lines) * 3}개", not miss, "; ".join(miss[:3]))
        # 4-4 로트별 상세: 기준일 생산 행 전부 (이상값 포함, 원본 그대로)
        insp_all, defect_all = load_all()[1], load_all()[3]
        judge = {r["로트번호"]: r["판정"] for r in insp_all}
        badw = defaultdict(float)
        for r in defect_all:
            badw[r["로트번호"]] += r["불량중량(톤)"]
        need = {r["라인"]: r["비가동사유필수(분)"] for r in load_all()[4]}
        miss = []
        for ln in lines:
            exp_rows = [r for r in day if r["라인"] == ln]
            got_rows = D["lots"][ln]
            if len(exp_rows) != len(got_rows):
                miss.append(f"{ln} 행 수 {len(got_rows)} ≠ {len(exp_rows)}")
                continue
            for r, l in zip(exp_rows, got_rows):
                q = r["생산량(톤)"]
                e = {"lot": r["로트번호"],
                     "made": "(빈칸)" if q in (None, "") else float(q),
                     "rate_t": "-" if q in (None, "") else f2(q / r["계획량(톤)"] * 100),
                     "judge": judge.get(r["로트번호"], "검사 없음"),
                     "bad": f2(badw[r["로트번호"]]) if r["로트번호"] in badw else "-",
                     "excluded": r["로트번호"] in excluded,
                     "dt_bad": r["비가동(분)"] >= need[ln] and not r["비가동사유"]}
                g = dict(l, made=l["made"] if l["made"] == "(빈칸)" else float(l["made"]))
                for k2, v2 in e.items():
                    if g[k2] != v2:
                        miss.append(f"{r['로트번호']} {k2}: JSON={g[k2]} 기대={v2}")
        check(f"로트 상세 {len(day)}행 (생산·달성률·판정·불량·제외·비가동사유)", not miss, "; ".join(miss[:3]))

    print("\n■ 5. 데이터 확인 필요")
    sec = re.search(r'<section class="alert"[^>]*>(.*?)</section>', doc, re.S)
    sec = sec.group(1) if sec else ""
    if excluded or flagged:
        n_rows = len(re.findall(r'class="badge (?:ex|fl)"', sec))
        bm = re.search(r'class="banner" href="#anomalies">⚠ <b>데이터 확인 필요 (\d+)건</b>', doc)
        check(f"상단 경고 띠 건수 = 목록 {n_rows}행, 목록으로 연결", bool(bm) and int(bm.group(1)) == n_rows,
              f"띠={bm.group(1) if bm else '없음'}")
    else:
        check("이상값 없는 날은 경고 띠 없음", 'class="banner"' not in doc)
    ex_html = set(re.findall(r'badge ex">.*?</span></td><td[^>]*><b>(HR\d+-\d+)</b>', sec))
    fl_html = set(re.findall(r'badge fl">.*?</span></td><td[^>]*><b>(HR\d+-\d+)</b>', sec))
    check(f"집계 제외 로트 {sorted(excluded)}", ex_html == excluded, f"HTML={sorted(ex_html)}")
    check(f"표시만 로트 {sorted(flagged)}", fl_html == flagged, f"HTML={sorted(fl_html)}")
    dup_rows = sum(1 for r in day if r["로트번호"] in excluded and
                   sum(1 for x in day if x["로트번호"] == r["로트번호"]) > 1)
    check(f"중복 로트 행 {dup_rows}개 모두 표시", sec.count("같은 로트 중복") == dup_rows)
    for r in day:  # 원본 값 그대로인지
        if r["로트번호"] in excluded and r["생산량(톤)"] is not None:
            check(f"{r['로트번호']} 생산량 원본 {r['생산량(톤)']} 그대로", str(r["생산량(톤)"]) in sec)
    blanks = [r["로트번호"] for r in day if r["생산량(톤)"] in (None, "")]
    if blanks:
        check(f"생산량 빈칸 {blanks} 은 '(빈칸)'으로 표시", "생산량(톤)</b> (빈칸)" in sec)
    if not excluded and not flagged:
        check("이상값 없는 날은 '데이터 확인 필요' 영역 없음", not sec)

    print("\n■ 6. 관리기준 이탈")
    bsec = doc.split("관리기준 이탈 (")[1].split("</section>")[0]
    got_b = set()
    for tr in re.findall(r"<tr>(.*?)</tr>", bsec, re.S):
        c = [text(x) for x in re.findall(r"<td[^>]*>(.*?)</td>", tr, re.S)]
        if len(c) == 5:
            got_b.add((c[0], c[1]))
    check(f"이탈 {len(breaches)}건 일치", got_b == breaches, f"기대={sorted(breaches)} HTML={sorted(got_b)}")

    print("\n■ 7. 단일 파일·외부 참조 없음")
    ext = re.findall(r"https?://|<script[^>]*\ssrc=|<link|@import|url\(|<img[^>]+src=\"(?!data:)|\bfetch\(|XMLHttpRequest", doc, re.I)
    check("외부 참조 0개 (script src·link·url()·fetch 없음)", not ext, str(ext[:5]))
    scripts = re.findall(r"<script([^>]*)>", doc, re.I)
    check("스크립트는 인라인 2개뿐 (JSON 데이터 1 + 그리기 1)",
          scripts == [' type="application/json" id="dash-data"', ""], str(scripts))
    check("JS 꺼져도 보이는 안내 문구", "<noscript>" in doc)

    print(f"\n결과: {'통과' if not fails else f'FAIL {len(fails)}건'}")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
