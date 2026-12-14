"""대시보드 검산.

사용법:  python 도구/check_dashboard.py 2026-11-24

make_dashboard.py 를 쓰지 않고, openpyxl 로 엑셀을 직접 읽어 같은 정의(prd.md 5·6절)로
다시 계산한 뒤 docs/index.html 에 찍힌 숫자와 비교한다. 데이터/ 는 읽기만 한다.
검사 항목:
  1. 카드 4개 · 라인별 표 수치 (소수 둘째 자리 표시값 일치)
  2. 관리기준 이탈 목록
  3. 데이터 확인 필요 목록에 이상 로트가 모두 있는지
  4. 외부 참조(CDN 등)가 없는지
하나라도 틀리면 종료 코드 1.
"""

import html
import re
import sys
from collections import defaultdict
from functools import lru_cache
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
HTML = ROOT / "docs" / "index.html"


@lru_cache(maxsize=None)
def rows_of(path, sheet=None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = next(it)
    return [dict(zip(head, r)) for r in it]


def as_num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except (TypeError, ValueError):
        return None


def d10(v):
    return str(v)[:10] if v is not None else ""


# ------------------------------------------------------------ 다시 계산
def recompute(day):
    prod = rows_of(DATA / "생산실적_2026-11.xlsx")
    insp = rows_of(DATA / "품질검사_2026-11.xlsx", "검사결과")
    spec = {r["강종"]: r for r in rows_of(DATA / "품질검사_2026-11.xlsx", "강종별규격")}
    defect = rows_of(DATA / "불량이력_2026-11.xlsx")
    std = {r["라인"]: r for r in rows_of(DATA / "관리기준.xlsx")}

    seen, day_rows = set(), []
    for r in prod:                       # 파일 순서대로 중복 판정 (첫 행만 정상)
        dup_later = r["로트번호"] in seen
        seen.add(r["로트번호"])
        if d10(r["일자"]) == day:
            day_rows.append((r, dup_later))

    expect_issue_lots = set()
    lot_count = defaultdict(int)
    for r, _ in day_rows:
        lot_count[r["로트번호"]] += 1
    included = []
    m_excl = defaultdict(int)   # 라인별 합계 제외 행 수 (같은 내용의 중복 행도 따로 셈)
    for r, dup_later in day_rows:
        plan, made = as_num(r["계획량(톤)"]), as_num(r["생산량(톤)"])
        bad = made is None or plan is None or plan <= 0 or made / plan > 1.5 or dup_later
        if bad or lot_count[r["로트번호"]] > 1:
            expect_issue_lots.add(r["로트번호"])
        if not bad:
            included.append(r)
        else:
            m_excl[r["라인"]] += 1
    excluded_rows = len(day_rows) - len(included)

    judge = {}
    for r in insp:
        judge.setdefault(r["로트번호"], r)
    line_of = {r["로트번호"]: r["라인"] for r in included}

    m = defaultdict(lambda: defaultdict(float))
    used_insp, used_def = [], []   # 누계 그래프 검산용
    for r in included:
        a = m[r["라인"]]
        a["로트수"] += 1
        a["계획량"] += as_num(r["계획량(톤)"])
        a["생산량"] += as_num(r["생산량(톤)"])
        a["비가동"] += as_num(r["비가동(분)"]) or 0
        q = judge.get(r["로트번호"])
        if q is None:
            expect_issue_lots.add(r["로트번호"])
            continue
        a["검사로트수"] += 1
        a["합격로트수"] += q["판정"] == "합격"
        used_insp.append(q)
        s = spec.get(q["강종"])
        ok = (abs(as_num(q["실측두께(mm)"]) - as_num(q["목표두께(mm)"])) <= s["두께공차(±mm)"] + 1e-9
              and s["인장강도_하한(MPa)"] <= as_num(q["인장강도(MPa)"]) <= s["인장강도_상한(MPa)"])
        if ok != (q["판정"] == "합격"):
            expect_issue_lots.add(r["로트번호"])
    for r in defect:
        ln = line_of.get(r["로트번호"])
        if ln and as_num(r["불량중량(톤)"]) is not None:
            m[ln]["불량건수"] += 1
            m[ln]["불량중량"] += as_num(r["불량중량(톤)"])
            used_def.append(r)
        if d10(r["발생일시"]) == day and r["로트번호"] not in seen:
            expect_issue_lots.add(r["로트번호"])
    for ln, k in m_excl.items():
        m[ln]["제외행수"] += k

    def finish(a):
        a = dict(a)
        for k in ("로트수", "계획량", "생산량", "비가동", "검사로트수", "합격로트수", "불량건수", "불량중량", "제외행수"):
            a.setdefault(k, 0.0)
        a["달성률"] = a["생산량"] / a["계획량"] * 100 if a["계획량"] else None
        a["합격률"] = a["합격로트수"] / a["검사로트수"] * 100 if a["검사로트수"] else None
        a["불량률"] = a["불량중량"] / a["생산량"] * 100 if a["생산량"] else None
        return a

    lines = {ln: finish(a) for ln, a in sorted(m.items())}
    total = defaultdict(float)
    for a in lines.values():
        for k in ("로트수", "계획량", "생산량", "비가동", "검사로트수", "합격로트수", "불량건수", "불량중량", "제외행수"):
            total[k] += a[k]
    total = finish(total)
    assert total["제외행수"] == excluded_rows

    breaches = set()
    for ln, a in lines.items():
        s = std[ln]
        if a["달성률"] is not None and a["달성률"] < s["목표달성률(%)"]:
            breaches.add((ln, "-", "달성률"))
        if a["합격률"] is not None and a["합격률"] < s["목표합격률(%)"]:
            breaches.add((ln, "-", "합격률"))
        if a["불량률"] is not None and a["불량률"] > s["불량률관리한계(%)"]:
            breaches.add((ln, "-", "불량률"))
    for r, dup_later in day_rows:
        if dup_later:
            continue
        down = as_num(r["비가동(분)"])
        reason = r["비가동사유"]
        if down is not None and down >= std[r["라인"]]["비가동사유필수(분)"] and not (reason and str(reason).strip()):
            breaches.add((r["라인"], r["로트번호"], "비가동 사유 빈칸"))
    detail = {"생산": included, "검사": used_insp, "불량": used_def}
    return lines, total, breaches, expect_issue_lots, detail


def recompute_month(day):
    """11-01 ~ 기준일 날짜마다 recompute 를 돌려 일별 추이·누계 그래프 값을 만든다."""
    days = sorted({d10(r["일자"]) for r in rows_of(DATA / "생산실적_2026-11.xlsx") if d10(r["일자"]) <= day})
    expect = {}
    def_type = defaultdict(float)
    shift_all, shift_day = defaultdict(float), defaultdict(float)
    grade_n, grade_fail = defaultdict(int), defaultdict(int)
    for dd in days:
        lines, _, _, _, det = recompute(dd)
        for ln, a in lines.items():
            for k in ("생산량", "달성률", "불량률"):
                if a[k] is not None:
                    expect[f"추이|{dd}|{ln}|{k}"] = f"{a[k]:.2f}"
        for r in det["불량"]:
            def_type[(r["불량유형"], r["조치"])] += as_num(r["불량중량(톤)"])
        for r in det["생산"]:
            key = f'{r["교대조"]} · {r["근무"]}'
            shift_all[key] += as_num(r["생산량(톤)"])
            if dd == day:
                shift_day[key] += as_num(r["생산량(톤)"])
        for q in det["검사"]:
            grade_n[q["강종"]] += 1
            grade_fail[q["강종"]] += q["판정"] != "합격"
    for (t, c), v in def_type.items():
        if v > 0:
            expect[f"불량유형|{t}|{c}"] = f"{v:.2f}"
    for k, v in shift_all.items():
        prev, today = v - shift_day[k], shift_day[k]
        if prev > 0:
            expect[f"교대|{k}|전날까지"] = f"{prev:.2f}"
        if today > 0:
            expect[f"교대|{k}|기준일"] = f"{today:.2f}"
    for g, n in grade_n.items():
        expect[f"강종|{g}"] = str(n)
        expect[f"불합격|{g}"] = str(grade_fail[g])
    return expect


# ------------------------------------------------------------ HTML 읽기
def strip(s):
    return html.unescape(re.sub(r"<[^>]+>", "", s)).replace("⚠", "").replace(",", "").strip()


def section(doc, title):
    i = doc.find(title)
    if i < 0:
        raise SystemExit(f"HTML에서 '{title}' 구역을 찾지 못함")
    return doc[i:doc.find("</section>", i)]


def parse_html(doc):
    cards = {strip(k): strip(v) for k, v in
             re.findall(r'<div class="label">(.*?)</div><div class="value">(.*?)<small>', doc)}
    cols = ["로트수", "계획량", "생산량", "달성률", "검사로트수", "합격률",
            "불량건수", "불량중량", "불량률", "비가동", "제외행수"]
    table = {}
    for name, rest in re.findall(r'<tr(?: class="total")?><td>(.*?)</td>(.*?)</tr>', section(doc, "<h2>라인별 현황")):
        cells = [strip(c) for c in re.findall(r'<td class="num[^"]*">(.*?)</td>', rest)]
        table[strip(name)] = dict(zip(cols, cells))
    breaches = set()
    for row in re.findall(r"<tr>(.*?)</tr>", section(doc, "<h2>관리기준 이탈")):
        c = [strip(x) for x in re.findall(r"<td[^>]*>(.*?)</td>", row)]
        if len(c) >= 4:
            breaches.add((c[1], c[2], c[3]))
    issues_txt = strip(section(doc, 'id="issues"'))
    m = re.search(r"기준일 (\d{4}-\d{2}-\d{2})", doc)
    return cards, table, breaches, issues_txt, (m.group(1) if m else None)


# ------------------------------------------------------------ 비교
def main():
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2:
        raise SystemExit("사용법: python 도구/check_dashboard.py YYYY-MM-DD")
    day = sys.argv[1]
    doc = HTML.read_text(encoding="utf-8")
    lines, total, breaches, issue_lots, _ = recompute(day)
    cards, table, h_breaches, issues_txt, h_day = parse_html(doc)

    fails, n = [], 0

    def check(what, expect, got):
        nonlocal n
        n += 1
        if expect != got:
            fails.append(f"{what}: 검산 {expect} / HTML {got}")

    def show(v, k):
        if v is None:
            return "-"
        return f"{v:.2f}" if k in ("계획량", "생산량", "달성률", "합격률", "불량중량", "불량률") else f"{v:.0f}"

    check("기준일", day, h_day)
    for label, k in (("전체 생산량", "생산량"), ("달성률", "달성률"), ("합격률", "합격률"), ("불량률", "불량률")):
        check(f"카드 {label}", show(total[k], k), cards.get(label))
    rows = dict(lines)
    rows["전체"] = total
    check("표 라인 목록", sorted(rows), sorted(table))
    for ln, a in rows.items():
        for k, got in table.get(ln, {}).items():
            check(f"표 {ln} {k}", show(a[k], k), got)
    check("관리기준 이탈", sorted(breaches), sorted(h_breaches))
    for lot in sorted(issue_lots):
        check(f"데이터 확인 필요 {lot}", True, lot in issues_txt)
    ext = re.findall(r"(?i)https?://|<script|<link|\bsrc\s*=|@import|url\(", doc)
    check("외부 참조", [], ext)

    # 7단계 그래프: data-k / data-v 로 박힌 값과 비교
    got = {html.unescape(k): v for k, v in re.findall(r'data-k="([^"]*)" data-v="([^"]*)"', doc)}
    expect = recompute_month(day)
    graph_n = 0
    for k in sorted(set(expect) | set(got)):
        graph_n += 1
        check(f"그래프 {k}", expect.get(k, "(없음)"), got.get(k, "(없음)"))
    groups = defaultdict(int)
    for k in expect:
        groups[k.split("|")[0]] += 1

    print(f"검산 {day}: {n}개 항목 비교")
    print(f"  카드/표: 전체 생산량 {show(total['생산량'], '생산량')}톤, 달성률 {show(total['달성률'], '달성률')}%, "
          f"합격률 {show(total['합격률'], '합격률')}%, 불량률 {show(total['불량률'], '불량률')}%")
    print(f"  관리기준 이탈 {len(breaches)}건, 이상 로트 {len(issue_lots)}개: {', '.join(sorted(issue_lots)) or '없음'}")
    print(f"  그래프 값 {graph_n}개: " + ", ".join(f"{g} {n}" for g, n in groups.items()))
    if fails:
        print(f"\n불일치 {len(fails)}건:")
        for f in fails:
            print("  ✗", f)
        sys.exit(1)
    print("결과: 모두 일치 ✓")


if __name__ == "__main__":
    main()
