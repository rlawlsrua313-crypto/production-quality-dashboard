"""생산·품질 하루 현황 대시보드 생성기.

사용법:  python 도구/make_dashboard.py 2026-11-24

엑셀을 읽어 기준일 집계 결과를 콘솔에 출력하고 docs/index.html 한 장을 만든다.
HTML은 외부 링크 없이 파일 하나로 열리며, 차트는 인라인 SVG다.
데이터/ 는 읽기만 한다. 원본 값은 바꾸지 않고, 이상값은 사유를 붙여 따로 모은다.
지표 정의와 이상값 규칙은 prd.md 5·6절을 따른다.
"""

import argparse
import html
import math
import sys
from datetime import date
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"

F_PROD = DATA / "생산실적_2026-11.xlsx"
F_QUAL = DATA / "품질검사_2026-11.xlsx"
F_DEFECT = DATA / "불량이력_2026-11.xlsx"
F_STD = DATA / "관리기준.xlsx"
OUT = ROOT / "docs" / "index.html"

ACHIEVE_LIMIT = 150.0  # 행별 달성률이 이 값(%)을 넘으면 데이터 확인 필요

# 합계 제외 여부를 정하는 이상값 사유
EXCLUDE = "합계 제외"
INCLUDE = "합계 포함(표시만)"
NOT_COUNTED = "집계 대상 아님(표시만)"


# ---------------------------------------------------------------- 읽기
def read_inputs():
    """엑셀 4개를 읽는다. 값은 손대지 않는다(object 그대로)."""
    prod = pd.read_excel(F_PROD, dtype=object)
    qual = pd.read_excel(F_QUAL, sheet_name="검사결과", dtype=object)
    spec = pd.read_excel(F_QUAL, sheet_name="강종별규격")
    defect = pd.read_excel(F_DEFECT, dtype=object)
    std = pd.read_excel(F_STD)
    return prod, qual, spec, defect, std


def num(series):
    """숫자로 읽을 수 있는 값만 숫자로, 나머지는 NaN. (원본 열은 그대로 둔다)"""
    return pd.to_numeric(series, errors="coerce")


def day_str(series):
    """날짜/일시 값을 'YYYY-MM-DD' 문자열로."""
    return pd.to_datetime(series, errors="coerce").dt.strftime("%Y-%m-%d")


def show(v):
    """원본 값을 그대로 보여 주되, 빈칸은 '(빈칸)'으로."""
    return "(빈칸)" if pd.isna(v) or str(v).strip() == "" else str(v)


def pct(numer, denom):
    return None if not denom else numer / denom * 100


# ---------------------------------------------------------------- 집계
def aggregate(day: str, inputs=None):
    """기준일 하루 집계. inputs 를 주면 엑셀을 다시 읽지 않는다(일별 추이용)."""
    prod, qual, spec, defect, std = inputs if inputs is not None else read_inputs()

    prod = prod.copy()
    prod["_행"] = prod.index + 2  # 엑셀 행 번호(머리글 1행)
    prod["_일자"] = day_str(prod["일자"])
    if day not in set(prod["_일자"].dropna()):
        days = sorted(prod["_일자"].dropna().unique())
        raise SystemExit(f"오류: 생산실적에 {day} 데이터가 없습니다. (있는 날짜: {days[0]} ~ {days[-1]})")

    prod["_계획"] = num(prod["계획량(톤)"])
    prod["_생산"] = num(prod["생산량(톤)"])
    prod["_비가동"] = num(prod["비가동(분)"])
    prod["_중복"] = prod["로트번호"].duplicated(keep=False)
    prod["_중복_뒤"] = prod["로트번호"].duplicated(keep="first")

    d = prod[prod["_일자"] == day].copy()
    d["_달성률"] = d["_생산"] / d["_계획"] * 100

    issues = []  # 데이터 확인 필요 목록

    def add_issue(source, lot, line, rule, detail, effect):
        issues.append({"출처": source, "로트번호": lot, "라인": line,
                       "사유": rule, "원본값": detail, "처리": effect})

    # --- 생산실적 행 단위 이상값
    d["_제외"] = False
    for i, r in d.iterrows():
        raw = f"행{r['_행']} 계획 {show(r['계획량(톤)'])} / 생산 {show(r['생산량(톤)'])}"
        if pd.isna(r["_생산"]):
            add_issue("생산실적", r["로트번호"], r["라인"], "생산량 빈칸/숫자 아님", raw, EXCLUDE)
            d.at[i, "_제외"] = True
        elif pd.isna(r["_계획"]) or r["_계획"] <= 0:
            add_issue("생산실적", r["로트번호"], r["라인"], "계획량 빈칸/0 이하", raw, EXCLUDE)
            d.at[i, "_제외"] = True
        elif r["_달성률"] > ACHIEVE_LIMIT:
            add_issue("생산실적", r["로트번호"], r["라인"],
                      f"달성률 {ACHIEVE_LIMIT:.0f}% 초과 ({r['_달성률']:,.1f}%)", raw, EXCLUDE)
            d.at[i, "_제외"] = True
        if r["_중복"]:
            if r["_중복_뒤"]:
                add_issue("생산실적", r["로트번호"], r["라인"], "같은 로트 중복", raw, EXCLUDE)
                d.at[i, "_제외"] = True
            else:
                add_issue("생산실적", r["로트번호"], r["라인"], "같은 로트 중복(첫 행)", raw, INCLUDE)

    ok = d[~d["_제외"]].copy()                 # 합계에 쓰는 정상 행
    excluded_lots = set(d.loc[d["_제외"], "로트번호"]) - set(ok["로트번호"])

    # --- 검사결과 붙이기 (로트 생산일 기준)
    q = qual.copy()
    q = q.merge(spec, on="강종", how="left")
    q["_목표"] = num(q["목표두께(mm)"])
    q["_실측"] = num(q["실측두께(mm)"])
    q["_인장"] = num(q["인장강도(MPa)"])
    q["_규격합격"] = ((q["_실측"] - q["_목표"]).abs() <= q["두께공차(±mm)"] + 1e-9) & \
        q["_인장"].between(q["인장강도_하한(MPa)"], q["인장강도_상한(MPa)"])
    q_dup = q["로트번호"].duplicated(keep="first")

    ok_q = ok[["로트번호", "라인"]].merge(q[~q_dup], on="로트번호", how="left")
    for _, r in ok_q.iterrows():
        if pd.isna(r["판정"]):
            add_issue("검사결과", r["로트번호"], r["라인"], "검사결과 없음", "-", "합격률 분모에서 빠짐")
        elif (r["판정"] == "합격") != bool(r["_규격합격"]):
            add_issue("검사결과", r["로트번호"], r["라인"],
                      f"판정과 규격 불일치 (판정 '{r['판정']}')",
                      f"{r['강종']} 목표 {r['목표두께(mm)']} / 실측 {r['실측두께(mm)']} "
                      f"(공차 ±{r['두께공차(±mm)']}) / 인장 {r['인장강도(MPa)']} "
                      f"({r['인장강도_하한(MPa)']}~{r['인장강도_상한(MPa)']})",
                      INCLUDE)
    for lot in q.loc[q_dup, "로트번호"]:
        if lot in set(d["로트번호"]):
            add_issue("검사결과", lot, "-", "검사결과 로트 중복", "-", "첫 행만 사용")
    inspected = ok_q[ok_q["판정"].notna()]

    # --- 불량이력 붙이기 (로트 생산일 기준)
    f = defect.copy()
    f["_중량"] = num(f["불량중량(톤)"])
    f["_일자"] = day_str(f["발생일시"])
    ok_f = f.merge(ok[["로트번호", "라인"]], on="로트번호", how="inner", suffixes=("", "_생산"))
    for _, r in ok_f.iterrows():
        if r["라인"] != r["라인_생산"]:
            add_issue("불량이력", r["로트번호"], r["라인"], f"라인 불일치 (생산실적 {r['라인_생산']})",
                      f"{r['발생일시']} {r['불량유형']} {r['불량중량(톤)']}톤", "생산실적 라인으로 집계")
        if pd.isna(r["_중량"]):
            add_issue("불량이력", r["로트번호"], r["라인"], "불량중량 빈칸/숫자 아님",
                      f"{r['발생일시']} {r['불량중량(톤)']}", EXCLUDE)
    ok_f = ok_f[ok_f["_중량"].notna()]
    ok_f["라인"] = ok_f["라인_생산"]

    # --- 생산실적에 없는 로트 (발생일시·검사일이 기준일인 것만 표시)
    all_lots = set(prod["로트번호"])
    for _, r in f[(f["_일자"] == day) & ~f["로트번호"].isin(all_lots)].iterrows():
        add_issue("불량이력", r["로트번호"], r["라인"], "생산실적에 없는 로트",
                  f"{r['발생일시']} {r['불량유형']} {r['불량중량(톤)']}톤", NOT_COUNTED)
    q_day = day_str(q["검사일"]) == day
    for _, r in q[q_day & ~q["로트번호"].isin(all_lots)].iterrows():
        add_issue("검사결과", r["로트번호"], "-", "생산실적에 없는 로트",
                  f"검사일 {r['검사일']} 판정 {r['판정']}", NOT_COUNTED)

    # --- 합계 제외 로트에 딸린 검사·불량 (참고로 알림)
    for lot in sorted(excluded_lots):
        nq = int((q["로트번호"] == lot).sum())
        nf = int((f["로트번호"] == lot).sum())
        if nq or nf:
            add_issue("집계", lot, "-", "합계 제외 로트의 검사·불량 기록",
                      f"검사 {nq}건, 불량 {nf}건", EXCLUDE)

    # --- 라인별·전체 지표
    std_by_line = std.set_index("라인")
    lines = sorted(set(d["라인"]) | set(std_by_line.index))

    def metrics(p, qq, ff):
        plan, made = p["_계획"].sum(), p["_생산"].sum()
        n_q = len(qq)
        n_pass = int((qq["판정"] == "합격").sum())
        w_def = ff["_중량"].sum()
        return {
            "로트수": len(p),
            "계획량": plan,
            "생산량": made,
            "달성률": pct(made, plan),
            "검사로트수": n_q,
            "합격로트수": n_pass,
            "합격률": pct(n_pass, n_q),
            "불량건수": len(ff),
            "불량중량": w_def,
            "불량률": pct(w_def, made),
            "비가동": p["_비가동"].sum(),
        }

    by_line = {}
    for ln in lines:
        m = metrics(ok[ok["라인"] == ln], inspected[inspected["라인"] == ln], ok_f[ok_f["라인"] == ln])
        m["제외행수"] = int(d.loc[(d["라인"] == ln) & d["_제외"]].shape[0])
        by_line[ln] = m
    total = metrics(ok, inspected, ok_f)
    total["제외행수"] = int(d["_제외"].sum())

    # --- 관리기준 이탈
    breaches = []
    for ln, m in by_line.items():
        if ln not in std_by_line.index:
            add_issue("관리기준", "-", ln, "관리기준에 없는 라인", "-", "이탈 판단 안 함")
            continue
        s = std_by_line.loc[ln]
        checks = [
            ("달성률", m["달성률"], "<", s["목표달성률(%)"]),
            ("합격률", m["합격률"], "<", s["목표합격률(%)"]),
            ("불량률", m["불량률"], ">", s["불량률관리한계(%)"]),
        ]
        for name, val, op, lim in checks:
            if val is None:
                continue
            if (op == "<" and val < lim) or (op == ">" and val > lim):
                breaches.append({"라인": ln, "로트번호": "-", "항목": name,
                                 "기준": f"{op.replace('<', '≥').replace('>', '≤')} {lim}%",
                                 "실제": f"{val:.2f}%"})
    for _, r in d[~d["_중복_뒤"]].iterrows():
        if r["라인"] not in std_by_line.index:
            continue
        need = std_by_line.loc[r["라인"], "비가동사유필수(분)"]
        reason = r["비가동사유"]
        if pd.notna(r["_비가동"]) and r["_비가동"] >= need and (pd.isna(reason) or str(reason).strip() == ""):
            breaches.append({"라인": r["라인"], "로트번호": r["로트번호"], "항목": "비가동 사유 빈칸",
                             "기준": f"{need}분 이상이면 사유 필수", "실제": f"{r['_비가동']:.0f}분, 사유 없음"})

    return {
        "기준일": day,
        "전체": total,
        "라인별": by_line,
        "관리기준": std_by_line.to_dict("index"),
        "이탈": breaches,
        "데이터확인필요": issues,
        "생성일": date.today().isoformat(),
        # 누계 그래프용 정상 행 (합계에 들어간 것만)
        "_생산행": ok[["로트번호", "라인", "교대조", "근무", "_계획", "_생산"]].assign(일자=day),
        "_검사행": inspected.assign(일자=day),
        "_불량행": ok_f[["로트번호", "라인", "불량유형", "조치", "_중량"]].assign(일자=day),
    }


def aggregate_month(day: str):
    """11-01 ~ 기준일 각 날짜를 aggregate 와 같은 규칙으로 집계해 일별 추이·누계를 만든다."""
    inputs = read_inputs()
    res = aggregate(day, inputs)
    days = sorted(d for d in day_str(inputs[0]["일자"]).dropna().unique() if d <= day)
    trend, excl, prod_rows, insp_rows, def_rows = {}, {}, [], [], []
    for dd in days:
        r = res if dd == day else aggregate(dd, inputs)
        trend[dd] = r["라인별"]
        excl[dd] = r["전체"]["제외행수"]
        prod_rows.append(r["_생산행"])
        insp_rows.append(r["_검사행"])
        def_rows.append(r["_불량행"])
    p = pd.concat(prod_rows, ignore_index=True)
    q = pd.concat(insp_rows, ignore_index=True)
    f = pd.concat(def_rows, ignore_index=True)

    # 불량유형 × 조치 (중량 합)
    defect_type = (f.groupby(["불량유형", "조치"])["_중량"].sum().unstack(fill_value=0.0))
    defect_type = defect_type.loc[defect_type.sum(axis=1).sort_values(ascending=False).index]

    # 교대조 × 근무
    shift = p.groupby(["교대조", "근무"]).agg(로트수=("로트번호", "size"), 계획량=("_계획", "sum"),
                                          생산량=("_생산", "sum")).reset_index()
    shift["달성률"] = shift["생산량"] / shift["계획량"] * 100
    shift["기준일포함"] = shift.apply(
        lambda s: bool(((p["일자"] == day) & (p["교대조"] == s["교대조"]) & (p["근무"] == s["근무"])).any()), axis=1)

    # 강종별 두께 편차
    q = q.copy()
    q["편차"] = q["_실측"] - q["_목표"]
    q["불일치"] = (q["판정"] == "합격") != q["_규격합격"].astype(bool)

    res["월"] = {
        "시작일": days[0], "날짜": days, "추이": trend, "제외행": excl,
        "불량유형": defect_type, "교대조": shift, "검사": q, "불량건수": len(f),
        "불량건수_기준일": int((f["일자"] == day).sum()),
    }
    return res


# ---------------------------------------------------------------- 출력(2단계: 콘솔)
def fmt(v, digits=2):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "-"
    if isinstance(v, float):
        return f"{v:,.{digits}f}"
    return f"{v:,}" if isinstance(v, int) else str(v)


def print_result(res):
    t = res["전체"]
    print(f"\n=== 기준일 {res['기준일']} (생산일 기준) ===")
    print(f"전체 생산량 {fmt(t['생산량'])}톤 | 달성률 {fmt(t['달성률'])}% | "
          f"합격률 {fmt(t['합격률'])}% | 불량률 {fmt(t['불량률'])}% | 합계 제외 {t['제외행수']}행")

    cols = ["로트수", "계획량", "생산량", "달성률", "검사로트수", "합격로트수", "합격률",
            "불량건수", "불량중량", "불량률", "비가동", "제외행수"]
    rows = dict(res["라인별"])
    rows["전체"] = t
    table = pd.DataFrame({ln: {c: fmt(m[c]) for c in cols} for ln, m in rows.items()}).T[cols]
    print("\n[라인별]")
    print(table.to_string())

    print(f"\n[관리기준 이탈] {len(res['이탈'])}건")
    for b in res["이탈"]:
        print(f"  - {b['라인']} {b['로트번호']} {b['항목']}: 기준 {b['기준']}, 실제 {b['실제']}")

    print(f"\n[데이터 확인 필요] {len(res['데이터확인필요'])}건")
    for x in res["데이터확인필요"]:
        print(f"  - [{x['출처']}] {x['로트번호']} {x['라인']} | {x['사유']} | {x['원본값']} | {x['처리']}")


# ---------------------------------------------------------------- 출력(3단계: HTML)
def esc(v):
    return html.escape(str(v))


def nice_max(v, step):
    return max(step, math.ceil(v / step) * step)


def bar_chart(title, rows, ref_name, ref_value, unit, breach_lines, step):
    """라인별 가로 막대 SVG. rows = [(라인, 값 또는 None)]. 기준선은 점선."""
    W, LABEL, RIGHT, ROW, BAR, TOP, AXIS = 520, 84, 92, 46, 22, 28, 26
    vals = [v for _, v in rows if v is not None]
    vmax = nice_max(max(vals + [ref_value]) * 1.08, step)
    plot_w = W - LABEL - RIGHT
    H = TOP + ROW * len(rows) + AXIS
    x = lambda v: LABEL + plot_w * v / vmax  # noqa: E731

    out = [f'<svg class="chart" viewBox="0 0 {W} {H}" role="img" aria-label="{esc(title)}">']
    # 격자·눈금
    t = 0
    while t <= vmax + 1e-9:
        gx = x(t)
        out.append(f'<line class="grid" x1="{gx:.1f}" y1="{TOP - 6}" x2="{gx:.1f}" y2="{H - AXIS}"/>')
        out.append(f'<text class="tick" x="{gx:.1f}" y="{H - 8}" text-anchor="middle">{t:g}{unit}</text>')
        t += step
    out.append(f'<line class="axis" x1="{LABEL}" y1="{TOP - 6}" x2="{LABEL}" y2="{H - AXIS}"/>')

    labels = []  # 값 라벨은 기준선 위에 그린다(겹쳐도 읽히도록)
    for i, (ln, v) in enumerate(rows):
        y = TOP + i * ROW + (ROW - BAR) / 2
        cy = y + BAR / 2
        bad = ln in breach_lines
        tip = f"{ln} {title}: {'-' if v is None else f'{v:.2f}{unit}'} (기준 {ref_name} {ref_value:g}{unit})"
        tip += " — 관리기준 이탈" if bad else ""
        out.append(f'<g class="bar-row"><title>{esc(tip)}</title>')
        out.append(f'<rect class="hit" x="0" y="{TOP + i * ROW}" width="{W}" height="{ROW}"/>')
        out.append(f'<text class="rowlabel" x="{LABEL - 10}" y="{cy + 4:.1f}" text-anchor="end">{esc(ln)}</text>')
        if v is None:
            labels.append(f'<text class="value" x="{LABEL + 8}" y="{cy + 4:.1f}">값 없음</text>')
        else:
            x0, x1, r = LABEL, x(v), 4
            if x1 - x0 > r:
                d = (f"M{x0},{y:.1f} H{x1 - r:.1f} Q{x1:.1f},{y:.1f} {x1:.1f},{y + r:.1f} "
                     f"V{y + BAR - r:.1f} Q{x1:.1f},{y + BAR:.1f} {x1 - r:.1f},{y + BAR:.1f} H{x0} Z")
                out.append(f'<path class="bar{" bad" if bad else ""}" d="{d}"/>')
            label = f"{v:.2f}{unit}" + ("  ⚠ 이탈" if bad else "")
            labels.append(f'<text class="value" x="{max(x1, x0) + 8:.1f}" y="{cy + 4:.1f}">'
                          f'<title>{esc(tip)}</title>{esc(label)}</text>')
        out.append("</g>")
    # 기준선: 막대 위, 끝에 이름과 숫자
    rx = x(ref_value)
    out.append(f'<line class="ref" x1="{rx:.1f}" y1="{TOP - 10}" x2="{rx:.1f}" y2="{H - AXIS}"/>')
    out.append(f'<text class="reflabel" x="{rx:.1f}" y="{TOP - 14}" text-anchor="middle">'
               f'{esc(ref_name)} {ref_value:g}{unit}</text>')
    out.extend(labels)
    out.append("</svg>")
    return "\n".join(out)


def nice_ticks(lo, hi, n=5):
    """lo~hi 를 덮는 깔끔한 눈금 (시작, 끝, 간격)."""
    if hi <= lo:
        hi = lo + 1
    raw = (hi - lo) / n
    mag = 10 ** math.floor(math.log10(raw))
    step = next(s * mag for s in (1, 2, 2.5, 5, 10) if s * mag >= raw)
    return math.floor(lo / step) * step, math.ceil(hi / step) * step, step


def tick_label(v, step):
    return f"{v:,.0f}" if step >= 1 else f"{v:,.{max(1, -math.floor(math.log10(step)))}f}"


def line_chart(metric, unit, days, series, base_day, excl, ref=None, ref_name="", zero=True):
    """일별 꺾은선. series = {라인: [값...]} (날짜 순). 축 하나, 기준선 점선, 기준일 세로선."""
    W, L, R, T, B = 1080, 64, 96, 26, 30
    H = 210
    vals = [v for vs in series.values() for v in vs if v is not None]
    lo = 0 if zero else min(vals + ([ref] if ref is not None else []))
    hi = max(vals + ([ref] if ref is not None else []))
    pad = (hi - lo) * 0.08 or 1
    lo, hi, step = nice_ticks(lo if zero else lo - pad, hi + pad)
    pw, ph = W - L - R, H - T - B
    x = lambda i: L + pw * i / max(1, len(days) - 1)  # noqa: E731
    y = lambda v: T + ph * (1 - (v - lo) / (hi - lo))  # noqa: E731
    out = [f'<svg class="chart" viewBox="0 0 {W} {H}" role="img" aria-label="일별 {esc(metric)}">']
    t = lo
    while t <= hi + step / 1000:
        out.append(f'<line class="grid" x1="{L}" y1="{y(t):.1f}" x2="{W - R}" y2="{y(t):.1f}"/>')
        out.append(f'<text class="tick" x="{L - 8}" y="{y(t) + 4:.1f}" text-anchor="end">{tick_label(t, step)}</text>')
        t += step
    for i, dd in enumerate(days):
        out.append(f'<text class="tick" x="{x(i):.1f}" y="{H - 10}" text-anchor="middle">{int(dd[8:])}</text>')
        if excl.get(dd):
            out.append(f'<text class="excl" x="{x(i):.1f}" y="{T - 10}" text-anchor="middle">⚠'
                       f'<title>{esc(dd)} 합계 제외 {excl[dd]}행 (데이터 확인 필요)</title></text>')
    if base_day in days:
        bx = x(days.index(base_day))
        out.append(f'<line class="base" x1="{bx:.1f}" y1="{T - 4}" x2="{bx:.1f}" y2="{H - B}"/>')
    if ref is not None:
        out.append(f'<line class="ref" x1="{L}" y1="{y(ref):.1f}" x2="{W - R}" y2="{y(ref):.1f}"/>')
        out.append(f'<text class="reflabel" x="{W - R + 8}" y="{y(ref) + 4:.1f}">'
                   f'{esc(ref_name)} {ref:g}{unit}</text>')
    hits = []
    for si, (ln, vs) in enumerate(series.items(), start=1):
        pts = [(x(i), y(v)) for i, v in enumerate(vs) if v is not None]
        if pts:
            d = "M" + " L".join(f"{px:.1f},{py:.1f}" for px, py in pts)
            out.append(f'<path class="ln s{si}" d="{d}"/>')
            out.append(f'<circle class="dot s{si}" cx="{pts[-1][0]:.1f}" cy="{pts[-1][1]:.1f}" r="4"/>')
        for i, v in enumerate(vs):
            if v is None:
                continue
            hits.append(f'<circle class="hit" cx="{x(i):.1f}" cy="{y(v):.1f}" r="7" '
                        f'data-k="추이|{days[i]}|{esc(ln)}|{esc(metric)}" data-v="{v:.2f}">'
                        f'<title>{days[i]} {esc(ln)} {esc(metric)} {v:,.2f}{unit}</title></circle>')
    out.extend(hits)
    out.append("</svg>")
    return "\n".join(out)


def legend(items):
    """items = [(css 클래스, 이름)]"""
    return '<div class="legend">' + "".join(
        f'<span><i class="sw {c}"></i>{esc(n)}</span>' for c, n in items) + "</div>"


def round_end_path(x0, x1, y, h, r=4):
    """왼쪽은 각지고 오른쪽 끝만 둥근 가로 막대."""
    if x1 - x0 <= r:
        return f"M{x0:.1f},{y:.1f} H{x1:.1f} V{y + h:.1f} H{x0:.1f} Z"
    return (f"M{x0:.1f},{y:.1f} H{x1 - r:.1f} Q{x1:.1f},{y:.1f} {x1:.1f},{y + r:.1f} "
            f"V{y + h - r:.1f} Q{x1:.1f},{y + h:.1f} {x1 - r:.1f},{y + h:.1f} H{x0:.1f} Z")


def stacked_hbar(rows, seg_names, seg_cls, unit, key, right_text=None, W=520, L=96, R=120):
    """가로 누적 막대. rows = [(행 이름, [구간 값...], 툴팁 보충)], 구간 사이 2px 간격."""
    ROW, BAR, T, AX = 40, 22, 8, 26
    H = T + ROW * len(rows) + AX
    tot_max = max(sum(v) for _, v, _ in rows) or 1
    _, vmax, step = nice_ticks(0, tot_max * 1.02, 4)
    pw = W - L - R
    x = lambda v: L + pw * v / vmax  # noqa: E731
    out = [f'<svg class="chart" viewBox="0 0 {W} {H}" role="img">']
    t = 0
    while t <= vmax + step / 1000:
        out.append(f'<line class="grid" x1="{x(t):.1f}" y1="{T}" x2="{x(t):.1f}" y2="{H - AX}"/>')
        out.append(f'<text class="tick" x="{x(t):.1f}" y="{H - 8}" text-anchor="middle">{tick_label(t, step)}</text>')
        t += step
    for i, (name, vals, extra) in enumerate(rows):
        y0 = T + i * ROW + (ROW - BAR) / 2
        out.append(f'<text class="rowlabel" x="{L - 10}" y="{y0 + BAR / 2 + 4:.1f}" text-anchor="end">{esc(name)}</text>')
        nz = [j for j, v in enumerate(vals) if v > 0]
        cum = 0.0
        for j, v in enumerate(vals):
            if v <= 0:
                continue
            xa, xb = x(cum), x(cum + v)
            last = j == nz[-1]
            if not last:
                xb -= 2  # 구간 사이 2px 간격
            shape = (f'<path d="{round_end_path(xa, xb, y0, BAR)}"' if last
                     else f'<rect x="{xa:.1f}" y="{y0:.1f}" width="{max(0.5, xb - xa):.1f}" height="{BAR}"')
            out.append(f'{shape} class="seg {seg_cls[j]}" data-k="{esc(key)}|{esc(name)}|{esc(seg_names[j])}" '
                       f'data-v="{v:.2f}"><title>{esc(name)} · {esc(seg_names[j])}: {v:,.2f}{unit}'
                       f'{esc(extra)}</title>{"</path>" if last else "</rect>"}')
            cum += v
        out.append(f'<text class="value" x="{x(cum) + 8:.1f}" y="{y0 + BAR / 2 + 4:.1f}">{cum:,.2f}{unit}</text>')
        if right_text:
            out.append(f'<text class="side" x="{W - 4}" y="{y0 + BAR / 2 + 4:.1f}" text-anchor="end">'
                       f'{esc(right_text[i])}</text>')
    out.append(f'<line class="axis" x1="{L}" y1="{T}" x2="{L}" y2="{H - AX}"/>')
    out.append("</svg>")
    return "\n".join(out)


def strip_plot(q, spec_order, day):
    """강종별 두께 편차(실측−목표) 점 그래프. 공차 ±범위 띠, 기준일·불합격·불일치 강조."""
    W, L, R, ROW, T, AX = 1080, 96, 150, 54, 8, 30
    grades = [g for g in spec_order if g in set(q["강종"])] + sorted(set(q["강종"]) - set(spec_order))
    H = T + ROW * len(grades) + AX
    tol = q.groupby("강종")["두께공차(±mm)"].first()
    lim = max(q["편차"].abs().max(), tol.max()) * 1.1
    _, hi, step = nice_ticks(0, lim, 4)
    pw = W - L - R
    x = lambda v: L + pw * (v + hi) / (2 * hi)  # noqa: E731
    out = [f'<svg class="chart" viewBox="0 0 {W} {H}" role="img" aria-label="강종별 두께 편차">']
    t = -hi
    while t <= hi + step / 1000:
        cls = "axis" if abs(t) < step / 1000 else "grid"
        out.append(f'<line class="{cls}" x1="{x(t):.1f}" y1="{T}" x2="{x(t):.1f}" y2="{H - AX}"/>')
        out.append(f'<text class="tick" x="{x(t):.1f}" y="{H - 10}" text-anchor="middle">{t:+.2f}</text>'
                   if abs(t) > step / 1000 else
                   f'<text class="tick" x="{x(t):.1f}" y="{H - 10}" text-anchor="middle">0</text>')
        t += step
    for gi, g in enumerate(grades):
        rows = q[q["강종"] == g]
        y0 = T + gi * ROW
        tg = float(tol[g])
        out.append(f'<g data-k="강종|{esc(g)}" data-v="{len(rows)}">')
        out.append(f'<rect class="band" x="{x(-tg):.1f}" y="{y0 + 6}" width="{x(tg) - x(-tg):.1f}" height="{ROW - 12}">'
                   f'<title>{esc(g)} 두께 공차 ±{tg:g}mm</title></rect>')
        out.append(f'<text class="rowlabel" x="{L - 10}" y="{y0 + ROW / 2 + 4}" text-anchor="end">{esc(g)}</text>')
        n_fail = int((rows["판정"] != "합격").sum())
        out.append(f'<text class="side" x="{W - 4}" y="{y0 + ROW / 2 + 4}" text-anchor="end" '
                   f'data-k="불합격|{esc(g)}" data-v="{n_fail}">{len(rows)}개 · 불합격 {n_fail} · 공차 ±{tg:g}</text>')
        # 그리는 순서: 일반 → 기준일 → 불일치 → 불합격 (강조가 위로)
        def rank(r):
            return 3 if r["판정"] != "합격" else 2 if r["불일치"] else 1 if r["일자"] == day else 0
        for _, r in sorted(rows.iterrows(), key=lambda kv: rank(kv[1])):
            k = rank(r)
            jitter = (int(str(r["로트번호"])[-4:]) * 37 % 100) / 100  # 로트번호로 정한 고정 흔들림
            cy = y0 + 10 + (ROW - 20) * jitter
            cls = ["pt", "pt today", "pt odd", "pt fail"][k]
            rr = 3 if k == 0 else 4.5
            note = ["", " · 기준일 생산", " · ⚠ 판정과 규격 불일치", " · 불합격"][k]
            out.append(f'<circle class="{cls}" cx="{x(r["편차"]):.1f}" cy="{cy:.1f}" r="{rr}">'
                       f'<title>{esc(r["로트번호"])} {esc(g)} ({esc(r["일자"])}) 편차 {r["편차"]:+.3f}mm '
                       f'(목표 {r["_목표"]:g} / 실측 {r["_실측"]:g}) · 인장 {r["_인장"]:g}MPa · 판정 {esc(r["판정"])}'
                       f'{note}</title></circle>')
        out.append("</g>")
    out.append("</svg>")
    return "\n".join(out)


def month_sections(res):
    """7단계 그래프 4종 HTML."""
    M, day = res["월"], res["기준일"]
    days, lines = M["날짜"], list(res["라인별"])
    std = res["관리기준"]

    def common(col):
        v = {s[col] for s in std.values()}
        return v.pop() if len(v) == 1 else None

    line_items = [(f"s{i}", ln) for i, ln in enumerate(lines, start=1)]
    charts = []
    for metric, unit, ref, ref_name, zero in (("생산량", "톤", None, "", True),
                                              ("달성률", "%", common("목표달성률(%)"), "목표", False),
                                              ("불량률", "%", common("불량률관리한계(%)"), "관리한계", True)):
        series = {ln: [M["추이"][dd].get(ln, {}).get(metric) for dd in days] for ln in lines}
        charts.append(f'<h3>{metric}({unit})</h3>' +
                      line_chart(metric, unit, days, series, day, M["제외행"], ref, ref_name, zero))

    # 표로 보기
    head = "".join(f'<th class="num">{esc(ln)}<br>{m}</th>' for m in ("생산량", "달성률", "불량률") for ln in lines)
    body = []
    for dd in days:
        cells = []
        for m in ("생산량", "달성률", "불량률"):
            for ln in lines:
                v = M["추이"][dd].get(ln, {}).get(m)
                cells.append(f'<td class="num">{"-" if v is None else f"{v:,.2f}"}</td>')
        mark = f' <span class="badge warn">⚠ 제외 {M["제외행"][dd]}행</span>' if M["제외행"][dd] else ""
        body.append(f'<tr><td class="nw">{dd}{mark}</td>{"".join(cells)}</tr>')
    table = (f'<details><summary>표로 보기 (날짜 × 라인)</summary><div class="tablewrap"><table>'
             f'<thead><tr><th>일자</th>{head}</tr></thead><tbody>{"".join(body)}</tbody></table></div></details>')

    trend = (f'<section class="panel"><h2>11월 일별 추이 ({M["시작일"]} ~ {day})</h2>'
             f'<p class="sub">이상 행을 뺀 값. 세로 실선은 기준일, 점선은 관리기준, ⚠ 는 합계 제외 행이 있는 날. '
             f'점에 마우스를 올리면 값이 보입니다.</p>'
             f'{legend(line_items)}{"".join(charts)}{table}</section>')

    # 불량유형 × 조치
    dt = M["불량유형"]
    order = [c for c in ("스크랩 처리", "재작업(정정라인)", "등급 하향(B급)") if c in dt.columns]
    order += [c for c in dt.columns if c not in order]
    seg_cls = [f"s{i}" for i in range(1, len(order) + 1)]
    rows = [(t, [float(dt.loc[t, c]) for c in order], "") for t in dt.index]
    dt_head = "".join(f'<th class="num">{esc(c)}</th>' for c in order)
    dt_body = "".join(
        f'<tr><td class="nw">{esc(t)}</td>' + "".join(f'<td class="num">{v:,.2f}</td>' for v in vals) +
        f'<td class="num">{sum(vals):,.2f}</td></tr>' for t, vals, _ in rows)
    dt_table = (f'<details><summary>표로 보기 (톤)</summary><div class="tablewrap"><table><thead><tr>'
                f'<th>불량유형</th>{dt_head}<th class="num">합계</th></tr></thead><tbody>{dt_body}</tbody>'
                f'</table></div></details>')
    defect = (f'<div class="panel"><h2>불량유형별 중량 (누계)</h2>'
              f'<p class="sub">{M["시작일"]} ~ {day} 생산 로트의 불량 {M["불량건수"]}건, 조치별로 나눔. '
              f'기준일 생산분은 {M["불량건수_기준일"]}건.</p>'
              f'{legend(list(zip(seg_cls, order)))}{stacked_hbar(rows, order, seg_cls, "톤", "불량유형")}'
              f'{dt_table}</div>')

    # 교대조·근무
    sh = M["교대조"].copy()
    sh["_근무순"] = sh["근무"].map({"주간": 0, "야간": 1}).fillna(2)
    sh = sh.sort_values(["교대조", "_근무순"])
    p_today = res["_생산행"]
    rows, side = [], []
    for _, r in sh.iterrows():
        today = float(p_today[(p_today["교대조"] == r["교대조"]) & (p_today["근무"] == r["근무"])]["_생산"].sum())
        rows.append((f'{r["교대조"]} · {r["근무"]}', [r["생산량"] - today, today],
                     f' (로트 {r["로트수"]}개, 계획 {r["계획량"]:,.2f}톤)'))
        side.append(f'달성률 {r["달성률"]:.2f}%')
    prev_name = M["시작일"] + " ~ 전날"
    shift = (f'<div class="panel"><h2>교대조·근무별 생산량 (누계)</h2>'
             f'<p class="sub">{M["시작일"]} ~ {day}. 진한 부분이 기준일 생산량. 오른쪽은 누계 달성률.</p>'
             f'{legend([("prev", prev_name), ("s1", "기준일")])}'
             f'{stacked_hbar(rows, ["전날까지", "기준일"], ["prev", "s1"], "톤", "교대", side, R=200)}</div>')

    # 강종별 두께 편차
    q = M["검사"]
    grade = (f'<section class="panel"><h2>강종별 두께 편차 분포 (누계)</h2>'
             f'<p class="sub">{M["시작일"]} ~ {day} 생산 로트 {len(q)}개의 실측 두께 − 목표 두께(mm). '
             f'회색 띠는 강종별 두께 공차. 불합격은 인장강도 때문일 수도 있어 띠 안에 있을 수 있습니다.</p>'
             f'{legend([("pt0", "11월 로트"), ("today", "기준일 로트"), ("fail", "불합격"), ("odd", "⚠ 판정과 규격 불일치")])}'
             f'{strip_plot(q, ["SPHC", "SS275", "SM355", "DP590", "API-X65"], day)}</section>')

    return trend + f'<section class="charts" style="margin-top:16px">{defect}{shift}</section>' + grade


CSS = """
:root{color-scheme:light;--page:#f9f9f9;--surface:#fff;--ink:#191919;--ink2:#666;--grid:#e7e7e7;
--axis:#c2c2c2;--border:rgba(11,11,11,.10);--series:#257de0;--crit:#dc3c3d;--crit-bg:#fdecec;
--warn:#fbb315;--warn-bg:#fff6dc;--warn-ink:#6b4a00}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--page:#0b0b0b;--surface:#191919;--ink:#efefef;
--ink2:#9c9c9c;--grid:#303030;--axis:#474747;--border:rgba(255,255,255,.10);--series:#338ced;
--crit:#dc3c3d;--crit-bg:#3a1a1a;--warn-bg:#3a2e0e;--warn-ink:#fbd36b}}
*{box-sizing:border-box}
body{margin:0;background:var(--page);color:var(--ink);font:15px/1.5 system-ui,-apple-system,"Segoe UI","Malgun Gothic",sans-serif}
main{max-width:1180px;margin:0 auto;padding:24px 20px 48px}
header{display:flex;flex-wrap:wrap;align-items:baseline;gap:8px 20px;margin-bottom:16px}
h1{font-size:22px;margin:0}
h2{font-size:17px;margin:0 0 12px}
.date{font-size:18px;font-weight:600}
.meta{color:var(--ink2);font-size:13px}
.panel{background:var(--surface);border:1px solid var(--border);border-radius:12px;padding:18px 20px;margin-top:16px}
.alert{display:block;background:var(--warn-bg);color:var(--warn-ink);border:2px solid var(--warn);border-radius:12px;
padding:12px 16px;font-weight:600;text-decoration:none;margin-top:8px}
.cards{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;margin-top:16px}
.card{background:var(--surface);border:1px solid var(--border);border-radius:12px;padding:14px 18px}
.card .label{color:var(--ink2);font-size:13px}
.card .value{font-size:32px;font-weight:600;line-height:1.2;margin-top:4px}
.card .value small{font-size:16px;font-weight:500;color:var(--ink2);margin-left:2px}
.card .note{color:var(--ink2);font-size:12px;margin-top:4px}
.charts{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px}
.charts .panel{margin-top:0}
.chart{width:100%;height:auto;display:block}
.chart .grid{stroke:var(--grid);stroke-width:1}
.chart .axis{stroke:var(--axis);stroke-width:1}
.chart .tick{fill:var(--ink2);font-size:11px;font-variant-numeric:tabular-nums}
.chart .rowlabel{fill:var(--ink);font-size:13px}
.chart .value{fill:var(--ink);font-size:13px;font-weight:600;paint-order:stroke;stroke:var(--surface);stroke-width:5px;stroke-linejoin:round}
.chart .bar{fill:var(--series)}
.chart .bar.bad{fill:var(--crit)}
.chart .hit{fill:transparent}
.chart .bar-row:hover .bar{opacity:.85}
.chart .ref{stroke:var(--ink2);stroke-width:1.5;stroke-dasharray:6 4}
.chart .reflabel{fill:var(--ink2);font-size:11px}
.sub{color:var(--ink2);font-size:13px;margin:-6px 0 10px}
.tablewrap{overflow-x:auto}
table{border-collapse:collapse;width:100%;font-size:14px}
th,td{padding:7px 10px;border-bottom:1px solid var(--grid);text-align:left;vertical-align:top}
th{color:var(--ink2);font-weight:600;font-size:13px;white-space:nowrap}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
tr.total td{font-weight:600;border-top:2px solid var(--axis)}
td.bad{background:var(--crit-bg);font-weight:600}
.badge{display:inline-block;border-radius:6px;padding:1px 8px;font-size:12px;font-weight:600;white-space:nowrap}
.badge.crit{background:var(--crit);color:#fff}
.badge.warn{background:var(--warn);color:#0b0b0b}
.badge.info{border:1px solid var(--axis);color:var(--ink2)}
#issues{border:2px solid var(--warn)}
#issues h2{color:var(--warn-ink)}
.empty{color:var(--ink2)}
td.nw{white-space:nowrap}
:root{--c1:#257de0;--c2:#f47230;--c3:#00b894;--prev:#b6d5f8;--band:#efefef;--pt:#b4b4b4;--odd:#fbb315}
@media (prefers-color-scheme:dark){:root{--c1:#338ced;--c2:#e76624;--c3:#00a888;--prev:#1b3e6b;--band:#2a2a2a;--pt:#5e5e5e}}
h3{font-size:14px;margin:14px 0 2px;color:var(--ink2);font-weight:600}
.legend{display:flex;flex-wrap:wrap;gap:6px 16px;font-size:13px;color:var(--ink2);margin:0 0 6px}
.legend span{display:inline-flex;align-items:center;gap:6px}
.sw{display:inline-block;width:12px;height:12px;border-radius:3px}
.sw.s1{background:var(--c1)}.sw.s2{background:var(--c2)}.sw.s3{background:var(--c3)}.sw.prev{background:var(--prev)}
.sw.pt0{background:var(--pt);border-radius:50%}.sw.today{background:var(--c1);border-radius:50%}
.sw.fail{background:var(--crit);border-radius:50%}.sw.odd{background:var(--odd);border-radius:50%}
.chart .ln{fill:none;stroke-width:2;stroke-linejoin:round;stroke-linecap:round}
.chart .ln.s1{stroke:var(--c1)}.chart .ln.s2{stroke:var(--c2)}.chart .ln.s3{stroke:var(--c3)}
.chart .dot{stroke:var(--surface);stroke-width:2}
.chart .dot.s1,.chart .seg.s1{fill:var(--c1)}.chart .dot.s2,.chart .seg.s2{fill:var(--c2)}
.chart .dot.s3,.chart .seg.s3{fill:var(--c3)}.chart .seg.prev{fill:var(--prev)}
.chart circle.hit{fill:transparent}
.chart circle.hit:hover{fill:var(--ink2);fill-opacity:.25}
.chart .seg:hover{opacity:.85}
.chart .base{stroke:var(--axis);stroke-width:1.5}
.chart .excl{fill:var(--warn-ink);font-size:12px}
.chart .side{fill:var(--ink2);font-size:12px;font-variant-numeric:tabular-nums}
.chart .band{fill:var(--band)}
.chart .pt{fill:var(--pt);fill-opacity:.8}
.chart .pt.today{fill:var(--c1);fill-opacity:1;stroke:var(--surface);stroke-width:2}
.chart .pt.fail{fill:var(--crit);fill-opacity:1;stroke:var(--surface);stroke-width:2}
.chart .pt.odd{fill:var(--odd);fill-opacity:1;stroke:var(--ink);stroke-width:1.5}
details{margin-top:12px}
summary{cursor:pointer;color:var(--ink2);font-size:13px}
footer{color:var(--ink2);font-size:12px;margin-top:24px;line-height:1.7}
@media (max-width:800px){.cards{grid-template-columns:repeat(2,minmax(0,1fr))}.charts{grid-template-columns:1fr}}
"""


def render_html(res):
    t, by_line, std = res["전체"], res["라인별"], res["관리기준"]
    issues, breaches = res["데이터확인필요"], res["이탈"]
    bad = {(b["라인"], b["항목"]) for b in breaches if b["로트번호"] == "-"}

    def p2(v):
        return "-" if v is None else f"{v:,.2f}"

    def card(label, value, unit, note=""):
        return (f'<div class="card"><div class="label">{esc(label)}</div>'
                f'<div class="value">{esc(value)}<small>{esc(unit)}</small></div>'
                f'<div class="note">{esc(note)}</div></div>')

    excl_note = f"합계 제외 {t['제외행수']}행" if t["제외행수"] else "합계 제외 행 없음"
    cards = "".join([
        card("전체 생산량", p2(t["생산량"]), "톤", f"{t['로트수']}개 로트 · {excl_note}"),
        card("달성률", p2(t["달성률"]), "%", f"생산량 ÷ 계획량 {p2(t['계획량'])}톤"),
        card("합격률", p2(t["합격률"]), "%", f"합격 {t['합격로트수']} / 검사 {t['검사로트수']} 로트"),
        card("불량률", p2(t["불량률"]), "%", f"불량중량 {p2(t['불량중량'])}톤 ÷ 생산량"),
    ])

    alert = ""
    if issues:
        alert = (f'<a class="alert" href="#issues">⚠ 데이터 확인 필요 {len(issues)}건 — '
                 f'합계에서 뺀 행 {t["제외행수"]}개 포함. 아래 목록에서 원본 값을 확인하세요.</a>')

    # 라인별 표
    cols = [("로트수", "로트", None), ("계획량", "계획량(톤)", None), ("생산량", "생산량(톤)", None),
            ("달성률", "달성률(%)", "달성률"), ("검사로트수", "검사 로트", None), ("합격률", "합격률(%)", "합격률"),
            ("불량건수", "불량 건수", None), ("불량중량", "불량중량(톤)", None), ("불량률", "불량률(%)", "불량률"),
            ("비가동", "비가동(분)", None), ("제외행수", "합계 제외 행", None)]

    def cell(ln, key, metric, v):
        if isinstance(v, float) and key != "비가동":
            text = p2(v)
        elif v is None:
            text = "-"
        else:
            text = f"{v:,.0f}" if isinstance(v, float) else f"{v:,}"
        if metric and (ln, metric) in bad:
            return f'<td class="num bad">⚠ {esc(text)}</td>'
        return f'<td class="num">{esc(text)}</td>'

    head = "".join(f'<th class="num">{esc(h)}</th>' for _, h, _ in cols)
    body = []
    for ln, m in by_line.items():
        body.append(f"<tr><td>{esc(ln)}</td>" + "".join(cell(ln, k, mt, m[k]) for k, _, mt in cols) + "</tr>")
    body.append('<tr class="total"><td>전체</td>' + "".join(cell("전체", k, None, t[k]) for k, _, _ in cols) + "</tr>")
    line_table = (f'<div class="tablewrap"><table><thead><tr><th>라인</th>{head}</tr></thead>'
                  f'<tbody>{"".join(body)}</tbody></table></div>')

    # 차트 (기준값이 라인마다 같을 때만 기준선 하나로 그림)
    def common_std(col):
        vals = {v[col] for v in std.values()}
        return vals.pop() if len(vals) == 1 else None

    lines = list(by_line)
    a_ref, d_ref = common_std("목표달성률(%)"), common_std("불량률관리한계(%)")
    chart_a = bar_chart("달성률", [(ln, by_line[ln]["달성률"]) for ln in lines], "목표",
                        a_ref if a_ref is not None else 0, "%",
                        {ln for ln, k in bad if k == "달성률"}, 20)
    chart_d = bar_chart("불량률", [(ln, by_line[ln]["불량률"]) for ln in lines], "관리한계",
                        d_ref if d_ref is not None else 0, "%",
                        {ln for ln, k in bad if k == "불량률"}, 1)

    # 관리기준 이탈
    if breaches:
        rows = "".join(
            f'<tr><td><span class="badge crit">⚠ 이탈</span></td><td>{esc(b["라인"])}</td>'
            f'<td>{esc(b["로트번호"])}</td><td>{esc(b["항목"])}</td><td>{esc(b["기준"])}</td>'
            f'<td>{esc(b["실제"])}</td></tr>' for b in breaches)
        breach_html = ('<div class="tablewrap"><table><thead><tr><th></th><th>라인</th><th>로트번호</th>'
                       f'<th>항목</th><th>기준</th><th>실제</th></tr></thead><tbody>{rows}</tbody></table></div>')
    else:
        breach_html = '<p class="empty">관리기준 이탈 없음</p>'

    # 데이터 확인 필요
    badge_cls = {EXCLUDE: "crit", INCLUDE: "warn", NOT_COUNTED: "info"}
    if issues:
        rows = "".join(
            f'<tr><td><span class="badge {badge_cls.get(x["처리"], "info")}">{esc(x["처리"])}</span></td>'
            f'<td class="nw">{esc(x["출처"])}</td><td class="nw">{esc(x["로트번호"])}</td>'
            f'<td class="nw">{esc(x["라인"])}</td>'
            f'<td>{esc(x["사유"])}</td><td>{esc(x["원본값"])}</td></tr>' for x in issues)
        issue_html = ('<div class="tablewrap"><table><thead><tr><th>처리</th><th>출처</th><th>로트번호</th>'
                      f'<th>라인</th><th>사유</th><th>원본 값</th></tr></thead><tbody>{rows}</tbody></table></div>')
    else:
        issue_html = '<p class="empty">데이터 확인 필요 항목 없음</p>'

    def std_desc(s):
        return (f"달성률 ≥{s['목표달성률(%)']:g}%, 합격률 ≥{s['목표합격률(%)']:g}%, "
                f"불량률 ≤{s['불량률관리한계(%)']:g}%, 비가동 {s['비가동사유필수(분)']:g}분 이상 사유 필수")

    descs = {ln: std_desc(s) for ln, s in std.items()}
    if len(set(descs.values())) == 1:
        std_text = f"전 라인 공통 — {next(iter(descs.values()))}"
    else:
        std_text = " · ".join(f"{ln} {d}" for ln, d in descs.items())

    return f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>생산·품질 하루 현황 {esc(res['기준일'])}</title>
<style>{CSS}</style>
</head>
<body>
<main>
<header>
<h1>생산·품질 하루 현황</h1>
<span class="date">기준일 {esc(res['기준일'])}</span>
<span class="meta">로트 생산일 기준 · 가상 데이터 · 생성 {esc(res['생성일'])}</span>
</header>
{alert}
<section class="cards" aria-label="요약">{cards}</section>

<section class="panel">
<h2>라인별 현황</h2>
<p class="sub">⚠ 표시는 관리기준 이탈. 합계는 이상 행을 뺀 값입니다.</p>
{line_table}
</section>

<section class="charts" style="margin-top:16px">
<div class="panel"><h2>라인별 달성률</h2><p class="sub">점선: 목표 달성률. 빨간 막대는 기준 미달.</p>{chart_a}</div>
<div class="panel"><h2>라인별 불량률</h2><p class="sub">불량중량 ÷ 생산량. 점선: 관리한계.</p>{chart_d}</div>
</section>

<section class="panel">
<h2>관리기준 이탈 {len(breaches)}건</h2>
{breach_html}
</section>

{month_sections(res) if "월" in res else ""}

<section class="panel" id="issues">
<h2>⚠ 데이터 확인 필요 {len(issues)}건</h2>
<p class="sub">원본 값을 고치지 않고 그대로 보여 줍니다. ‘합계 제외’ 행은 카드·표·그래프 수치에 들어가지 않습니다.</p>
{issue_html}
</section>

<footer>
지표: 달성률 = 생산량 ÷ 계획량 × 100 · 합격률 = 합격 로트 ÷ 검사 로트 × 100 · 불량률 = 불량중량 ÷ 생산량 × 100<br>
날짜 기준: 생산실적 일자가 기준일인 로트와, 그 로트의 검사결과·불량이력<br>
관리기준: {esc(std_text)}<br>
이 페이지의 데이터는 모두 가상 데이터입니다.
</footer>
</main>
</body>
</html>
"""


def main(argv=None):
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="생산·품질 하루 현황 대시보드")
    ap.add_argument("day", help="기준일 YYYY-MM-DD")
    a = ap.parse_args(argv)
    try:
        day = date.fromisoformat(a.day).isoformat()
    except ValueError:
        raise SystemExit(f"오류: 날짜 형식은 YYYY-MM-DD 입니다. (입력: {a.day})")
    res = aggregate_month(day)
    print_result(res)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(render_html(res), encoding="utf-8")
    print(f"\n작성: {OUT.relative_to(ROOT)}")
    return res


if __name__ == "__main__":
    main()
