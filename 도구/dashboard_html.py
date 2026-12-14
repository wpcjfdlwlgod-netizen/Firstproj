"""3단계: 대시보드 HTML 렌더링.

- 모든 수치는 make_dashboard.py 의 파이썬 집계값이다. 이 모듈은 값을 문자열로 만들기만 한다.
- 날짜별 화면 조각(카드·표·막대그래프 4종·목록·로트 상세)을 파이썬이 미리 만들어 JSON 으로 넣는다.
- 페이지 안의 JavaScript 는 조각을 바꿔 끼우고 툴팁을 띄우기만 한다. 계산하지 않는다.
- JS 가 꺼져 있어도 기준일 화면은 그대로 보인다 (기준일 조각을 HTML 에 직접 넣음).
- 외부 링크 없음: CSS·JS·SVG 모두 이 파일 안에 있다.
"""
import html
import json
import math
from datetime import date

import pandas as pd

# 지표: (단위, 관리기준 열, 기준 이름, 높을수록 나쁨)
METRICS = {
    "달성률": ("%", "목표달성률(%)", "목표", False),
    "합격률": ("%", "목표합격률(%)", "목표", False),
    "불량률": ("%", "불량률관리한계(%)", "관리한계", True),
    "비가동": ("분", None, None, True),
}
WEEKDAY = "월화수목금토일"


class RenderError(Exception):
    pass


# ------------------------------------------------------------ 공통

def esc(v) -> str:
    return html.escape("" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v))


def attr(text: str) -> str:
    """속성값용: 줄바꿈을 보존한다."""
    return html.escape(text, quote=True).replace("\n", "&#10;")


def isnum(v) -> bool:
    return v is not None and not (isinstance(v, float) and pd.isna(v))


def pct(v) -> str:
    return f"{v:.2f}%" if isnum(v) else "-"


def ton(v) -> str:
    return f"{v:,.2f}"


def fmt_metric(metric, v) -> str:
    if not isnum(v):
        return "-"
    return f"{v:.2f}%" if METRICS[metric][0] == "%" else f"{int(v):,}분"


def day_label(d: str) -> str:
    return f"{d} ({WEEKDAY[date.fromisoformat(d).weekday()]})"


def one_limit(std: pd.DataFrame, col: str) -> float:
    vals = std[col].unique()
    if len(vals) != 1:
        raise RenderError(f"관리기준 '{col}' 이 라인마다 달라 기준선 하나로 그릴 수 없습니다: {dict(std[col])}")
    return float(vals[0])


def _nice_step(span: float) -> float:
    raw = span / 5
    mag = 10 ** math.floor(math.log10(raw)) if raw > 0 else 1
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            return m * mag
    return 10 * mag


def _is_bad(metric, v, limit) -> bool:
    if limit is None or not isnum(v):
        return False
    return v > limit if METRICS[metric][3] else v < limit


# ------------------------------------------------------------ 라인별 막대그래프

def bar_chart(metric: str, tb: pd.DataFrame, std: pd.DataFrame) -> str:
    """가로 막대 (인라인 SVG). 0 기준, 점선 기준선, 이탈은 '⚠ 이탈' 글자.
    각 행에 투명한 hit 영역을 두어 툴팁·클릭 대상으로 쓴다."""
    unit, lim_col, lim_name, higher_bad = METRICS[metric]
    limit = one_limit(std, lim_col) if lim_col else None
    W, left, right, top, row_h, bar_h = 500, 84, 112, 34, 46, 22
    plot_w = W - left - right
    rows = [(r["라인"], r[metric] if isnum(r[metric]) else None, r) for _, r in tb.iterrows()]
    vals = [v for _, v, _ in rows if v is not None]
    vmax = max(vals + ([limit] if limit is not None else []) + [0]) * 1.1 or 10
    step = _nice_step(vmax)
    dmax = math.ceil(vmax / step) * step
    H = top + row_h * len(rows) + 28
    x = lambda v: left + plot_w * v / dmax
    tick = (lambda t: f"{t:g}%") if unit == "%" else (lambda t: f"{t:g}")

    grid, bars, labels, hits = [], [], [], []
    t = 0.0
    while t <= dmax + 1e-9:
        grid.append(f'<line x1="{x(t):.1f}" x2="{x(t):.1f}" y1="{top - 6}" y2="{H - 24}" class="grid"/>'
                    f'<text x="{x(t):.1f}" y="{H - 8}" class="tick" text-anchor="middle">{tick(t)}</text>')
        t += step
    grid.append(f'<line x1="{left}" x2="{left}" y1="{top - 6}" y2="{H - 24}" class="axis"/>')

    for i, (name, v, r) in enumerate(rows):
        cy = top + row_h * i + row_h / 2
        y = cy - bar_h / 2
        bad = _is_bad(metric, v, limit)
        dl = f'data-line="{esc(name)}"'
        labels.append(f'<text x="{left - 10}" y="{cy + 5:.1f}" class="rowlabel" text-anchor="end" {dl}>{esc(name)}</text>')
        if v is None:
            labels.append(f'<text x="{left + 8}" y="{cy + 5:.1f}" class="vlabel muted" {dl}>데이터 없음</text>')
        else:
            w = max(x(v) - left, 0)
            rr = min(4, w)
            x0, x1 = left, left + w
            if w > 0:
                bars.append(f'<path class="bar" {dl} d="M{x0},{y:.1f} H{x1 - rr:.1f} Q{x1:.1f},{y:.1f} {x1:.1f},{y + rr:.1f} '
                            f'V{y + bar_h - rr:.1f} Q{x1:.1f},{y + bar_h:.1f} {x1 - rr:.1f},{y + bar_h:.1f} H{x0} Z"/>')
            flag = '<tspan class="flag"> ⚠ 이탈</tspan>' if bad else ""
            labels.append(f'<text x="{x1 + 8:.1f}" y="{cy + 5:.1f}" class="vlabel" {dl}>{fmt_metric(metric, v)}{flag}</text>')

        # 툴팁 문구 (모두 파이썬 값)
        tip = [f"{name} · {metric} {fmt_metric(metric, v)}"]
        if limit is not None and v is not None:
            diff = v - limit
            if higher_bad:
                state = "관리한계 이내" if not bad else f"관리한계 초과 ⚠ (+{diff:.2f}%p)"
                tip.append(f"기준 {lim_name} {limit:g}% 이하 · {state}")
            else:
                state = "목표 달성" if not bad else f"목표 미달 ⚠ ({diff:.2f}%p)"
                tip.append(f"기준 {lim_name} {limit:g}% 이상 · {state}")
        elif v is None:
            tip.append("기준일에 검사한 로트가 없습니다")
        else:
            lim_dt = std.set_index("라인").loc[name, "비가동사유필수(분)"]
            tip.append(f"로트 기준: {lim_dt:g}분 이상이면 비가동 사유 필수")
        tip.append(f"계획 {ton(r['계획량'])}톤 · 생산 {ton(r['생산량'])}톤 · 로트 {r['로트수']}개")
        tip.append(f"검사 {r['검사로트']} · 합격 {r['합격로트']} · 불량 {ton(r['불량중량'])}톤 · 비가동 {r['비가동']:,}분")
        tip.append("클릭하면 로트 상세")
        hits.append(f'<rect class="hit" x="0" y="{top + row_h * i}" width="{W}" height="{row_h}" {dl} '
                    f'data-tip="{attr(chr(10).join(tip))}" tabindex="0" role="button" '
                    f'aria-label="{attr(tip[0] + ", 로트 상세 열기")}"/>')

    ref = []
    if limit is not None:
        lx = x(limit)
        ref.append(f'<line x1="{lx:.1f}" x2="{lx:.1f}" y1="{top - 10}" y2="{H - 24}" class="ref"/>'
                   f'<text x="{lx:.1f}" y="{top - 16}" class="reflabel" text-anchor="middle">{esc(lim_name)} {limit:g}%</text>')
    # 그리는 순서: 격자 → 막대 → 기준선 → 라벨 → hit (기준선이 막대 위, 라벨이 기준선 위)
    return (f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="라인별 {esc(metric)}" class="chart bars">'
            + "".join(grid + bars + ref + labels + hits) + "</svg>")


# ------------------------------------------------------------ 월간 추이 선 그래프

def trend_chart(metric: str, days: list, reps: dict, std: pd.DataFrame) -> str:
    """일별 전체 지표 선 그래프. 날짜마다 투명 열(col)을 두어 십자선·툴팁·클릭 대상으로 쓴다."""
    unit, lim_col, lim_name, higher_bad = METRICS[metric]
    limit = one_limit(std, lim_col)
    W, H, left, right, top, bottom = 500, 220, 48, 78, 26, 40
    n = len(days)
    col_w = (W - left - right) / n
    xs = [left + (i + 0.5) * col_w for i in range(n)]
    vals = [reps[d]["total"][metric] for d in days]
    vv = [v for v in vals if isnum(v)] + [limit]
    if higher_bad:
        lo, hi = 0.0, max(vv) * 1.15
    else:
        lo, hi = min(vv), max(vv)
        pad = (hi - lo) * 0.15 or 1
        lo, hi = lo - pad, hi + pad
    step = _nice_step(hi - lo)
    lo, hi = math.floor(lo / step) * step, math.ceil(hi / step) * step
    y = lambda v: top + (H - top - bottom) * (1 - (v - lo) / (hi - lo))

    out = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="일별 전체 {esc(metric)} 추이" class="chart trend">']
    t = lo
    while t <= hi + 1e-9:
        out.append(f'<line x1="{left}" x2="{W - right}" y1="{y(t):.1f}" y2="{y(t):.1f}" class="grid"/>'
                   f'<text x="{left - 8}" y="{y(t) + 4:.1f}" class="tick" text-anchor="end">{t:g}%</text>')
        t += step
    out.append(f'<line x1="{left}" x2="{W - right}" y1="{H - bottom}" y2="{H - bottom}" class="axis"/>')
    for d, xx in zip(days, xs):
        out.append(f'<rect class="colbg" data-day="{d}" x="{xx - col_w / 2:.1f}" y="{top - 8}" width="{col_w:.1f}" '
                   f'height="{H - bottom - top + 8}"/>')
        out.append(f'<text x="{xx:.1f}" y="{H - bottom + 16}" class="tick xday" data-day="{d}" text-anchor="middle">{int(d[-2:])}</text>')
        if len(reps[d]["issues"]):
            out.append(f'<text x="{xx:.1f}" y="{H - bottom + 31}" class="warnmark" text-anchor="middle">⚠</text>')
    out.append(f'<text x="{W - right + 6}" y="{H - bottom + 16}" class="tick">일</text>')
    # 기준선
    ly = y(limit)
    out.append(f'<line x1="{left}" x2="{W - right}" y1="{ly:.1f}" y2="{ly:.1f}" class="ref"/>'
               f'<text x="{W - right + 6}" y="{ly + 4:.1f}" class="reflabel">{esc(lim_name)} {limit:g}%</text>')
    # 선 (값 없는 날은 끊는다)
    seg, segs = [], []
    for v, xx in zip(vals, xs):
        if isnum(v):
            seg.append(f"{xx:.1f},{y(v):.1f}")
        elif seg:
            segs.append(seg); seg = []
    if seg:
        segs.append(seg)
    for s in segs:
        out.append(f'<polyline class="line" points="{" ".join(s)}"/>')
    for d, v, xx in zip(days, vals, xs):
        if isnum(v):
            out.append(f'<circle class="pt" data-day="{d}" cx="{xx:.1f}" cy="{y(v):.1f}" r="4"/>')
    out.append(f'<line class="xhair" x1="0" x2="0" y1="{top - 8}" y2="{H - bottom}" visibility="hidden"/>')
    for d, xx in zip(days, xs):
        rep = reps[d]
        tt = rep["total"]
        tip = [day_label(d),
               f"생산 {ton(tt['생산량'])}톤 · 달성률 {pct(tt['달성률'])}",
               f"합격률 {pct(tt['합격률'])} · 불량률 {pct(tt['불량률'])}",
               f"관리기준 이탈 {len(rep['breaches'])}건 · 데이터 확인 필요 {len(rep['issues'])}건",
               "클릭하면 이 날짜 보기"]
        out.append(f'<rect class="col" data-day="{d}" data-x="{xx:.1f}" x="{xx - col_w / 2:.1f}" y="{top - 8}" '
                   f'width="{col_w:.1f}" height="{H - top + 8}" data-tip="{attr(chr(10).join(tip))}"/>')
    out.append("</svg>")
    return "".join(out)


# ------------------------------------------------------------ 날짜별 조각

def _cards(t) -> str:
    def card(label, value, sub):
        return (f'<div class="card"><div class="label">{label}</div><div class="value">{value}</div>'
                f'<div class="sub">{sub}</div></div>')
    return "".join([
        card("전체 생산량", f"{ton(t['생산량'])}<small> 톤</small>", f"{t['로트수']}개 로트 · 계획 {ton(t['계획량'])}톤"),
        card("달성률", pct(t["달성률"]), "생산량 ÷ 계획량"),
        card("합격률", pct(t["합격률"]), f"검사 {t['검사로트']}로트 중 합격 {t['합격로트']} (검사일 기준)"),
        card("불량률", pct(t["불량률"]), f"불량 {ton(t['불량중량'])}톤 ÷ 생산량 (생산일 기준)"),
    ])


def _alert(iss, excluded) -> str:
    if not len(iss):
        return ""
    return (f'<div class="alert" role="alert"><strong>⚠ 데이터 확인 필요 {len(iss)}건</strong> — '
            f'합계에서 제외된 로트 {len(excluded)}건: {esc(", ".join(excluded)) or "없음"}. '
            f'<a href="#issues">아래 목록 보기</a></div>')


def _line_table(tb, t, std) -> str:
    s_idx = std.set_index("라인")

    def cell_rate(v, lim, higher_bad):
        bad = isnum(v) and (v > lim if higher_bad else v < lim)
        badge = '<span class="badge crit">⚠ 이탈</span>' if bad else ""
        return f'<td class="num">{pct(v)}{badge}</td>'

    trs = []
    for _, r in tb.iterrows():
        s = s_idx.loc[r["라인"]]
        trs.append(f"<tr><td>{esc(r['라인'])}</td><td class='num'>{r['로트수']}</td><td class='num'>{ton(r['계획량'])}</td>"
                   f"<td class='num'>{ton(r['생산량'])}</td>{cell_rate(r['달성률'], s['목표달성률(%)'], False)}"
                   f"<td class='num'>{r['검사로트']}</td>{cell_rate(r['합격률'], s['목표합격률(%)'], False)}"
                   f"<td class='num'>{ton(r['불량중량'])}</td>{cell_rate(r['불량률'], s['불량률관리한계(%)'], True)}"
                   f"<td class='num'>{r['비가동']:,}</td></tr>")
    trs.append(f"<tr class='total'><td>전체</td><td class='num'>{t['로트수']}</td><td class='num'>{ton(t['계획량'])}</td>"
               f"<td class='num'>{ton(t['생산량'])}</td><td class='num'>{pct(t['달성률'])}</td><td class='num'>{t['검사로트']}</td>"
               f"<td class='num'>{pct(t['합격률'])}</td><td class='num'>{ton(t['불량중량'])}</td>"
               f"<td class='num'>{pct(t['불량률'])}</td><td class='num'>{t['비가동']:,}</td></tr>")
    return ("<table><thead><tr><th>라인</th><th class='num'>로트</th><th class='num'>계획량(톤)</th>"
            "<th class='num'>생산량(톤)</th><th class='num'>달성률</th><th class='num'>검사 로트</th>"
            "<th class='num'>합격률</th><th class='num'>불량(톤)</th><th class='num'>불량률</th>"
            "<th class='num'>비가동(분)</th></tr></thead><tbody>" + "".join(trs) + "</tbody></table>")


def _breaches(br) -> str:
    head = f'<h2>관리기준 이탈 <span class="count">{len(br)}건</span></h2>'
    if not len(br):
        return head + '<p class="empty">관리기준 이탈 없음</p>'
    rows = "".join(
        f"<tr><td>{esc(r['구분'])}</td><td>{esc(r['라인'])}</td><td>{esc(r['로트번호'])}</td>"
        f"<td>{esc(r['항목'])}<span class='badge crit'>⚠ 이탈</span></td><td class='num'>{esc(r['값'])}</td>"
        f"<td>{esc(r['기준'])}</td></tr>" for _, r in br.iterrows())
    return (head + "<table><thead><tr><th>구분</th><th>라인</th><th>로트번호</th><th>항목</th><th class='num'>값</th>"
            "<th>기준</th></tr></thead><tbody>" + rows + "</tbody></table>")


def _issues(iss) -> str:
    head = f'<h2>⚠ 데이터 확인 필요 <span class="count">{len(iss)}건</span></h2>'
    if not len(iss):
        return head + '<p class="empty">데이터 확인 필요 항목 없음</p>'
    rows = "".join(
        f"<tr><td><span class='badge warn'>데이터 확인 필요</span></td><td>{esc(r['파일'])}</td>"
        f"<td class='num'>{esc(r['엑셀행'])}</td><td>{esc(r['로트번호'])}</td><td>{esc(r['라인'])}</td>"
        f"<td>{esc(r['사유'])}</td><td>{esc(r['원래값'])}</td></tr>" for _, r in iss.iterrows())
    return (head + "<table><thead><tr><th></th><th>파일</th><th class='num'>엑셀 행</th><th>로트번호</th><th>라인</th>"
            "<th>사유</th><th>원래 값</th></tr></thead><tbody>" + rows + "</tbody></table>"
            "<p class='note'>원래 값을 고치지 않고 그대로 보여 줍니다. 이 로트들은 위의 카드·표·그래프 합계에서 제외했습니다 "
            "(검사결과·불량이력 포함).</p>")


def _lot_tables(dfs, rep) -> dict:
    """라인별 로트 상세: 기준일에 생산된 모든 로트(확인 필요 로트 포함, 원래 값 그대로)."""
    day = rep["day"]
    prod, insp, dfct = dfs["생산실적"], dfs["품질검사"], dfs["불량이력"]
    flags = {}
    for _, r in rep["issues"][rep["issues"]["파일"] == "생산실적"].iterrows():
        flags.setdefault(int(r["엑셀행"]), []).append(r["사유"])
    lot_breach = set(rep["breaches"].loc[rep["breaches"]["구분"] == "로트", "로트번호"])
    insp_by = {lot: g for lot, g in insp.groupby("로트번호")}
    dfct_by = {lot: g for lot, g in dfct.groupby("로트번호")}
    out = {}
    for line, g in prod[prod["일자"] == day].groupby("라인"):
        trs = []
        for _, r in g.iterrows():
            lot, plan, qty = r["로트번호"], r["계획량(톤)"], r["생산량(톤)"]
            ach = qty / plan * 100 if isnum(qty) and isnum(plan) and plan > 0 else None
            q = insp_by.get(lot)
            if q is None:
                judge, qday = "-", "-"
            else:
                judge = ", ".join(q["판정"]); qday = ", ".join(q["검사일"])
            judge_html = esc(judge) + ('<span class="badge crit">불합격</span>' if "불합격" in judge else "")
            f = dfct_by.get(lot)
            defect = "-" if f is None else ", ".join(f"{a} {b:g}톤" for a, b in zip(f["불량유형"], f["불량중량(톤)"]))
            notes = []
            if int(r["엑셀행"]) in flags:
                notes.append('<span class="badge warn">데이터 확인 필요</span> ' + esc(" · ".join(flags[int(r["엑셀행"])]))
                             + ' <span class="muted">(합계 제외)</span>')
            if lot in lot_breach:
                notes.append('<span class="badge crit">⚠ 이탈</span> 비가동 사유 누락')
            cls = " class='flagged'" if int(r["엑셀행"]) in flags else ""
            trs.append(f"<tr{cls}><td>{esc(lot)}</td><td>{esc(r['교대조'])} {esc(r['근무'])}</td><td>{esc(r['강종'])}</td>"
                       f"<td class='num'>{'(빈칸)' if not isnum(plan) else f'{plan:,.2f}'}</td>"
                       f"<td class='num'>{'(빈칸)' if not isnum(qty) else f'{qty:,.2f}'}</td>"
                       f"<td class='num'>{'-' if ach is None else f'{ach:,.2f}%'}</td><td class='num'>{int(r['비가동(분)']):,}</td>"
                       f"<td>{esc(r['비가동사유']) or '-'}</td><td>{esc(qday)}</td><td>{judge_html}</td>"
                       f"<td>{esc(defect)}</td><td>{' '.join(notes)}</td></tr>")
        out[line] = ("<table class='lots'><thead><tr><th>로트번호</th><th>교대·근무</th><th>강종</th>"
                     "<th class='num'>계획(톤)</th><th class='num'>생산(톤)</th><th class='num'>로트 달성률</th>"
                     "<th class='num'>비가동(분)</th><th>비가동 사유</th><th>검사일</th><th>판정</th><th>불량</th>"
                     "<th>비고</th></tr></thead><tbody>" + "".join(trs) + "</tbody></table>"
                     "<p class='note'>기준일에 생산된 로트를 원래 값 그대로 보여 줍니다. 판정·검사일은 검사일과 관계없이 "
                     "그 로트의 검사 결과입니다.</p>")
    return out


def day_fragments(rep: dict, dfs: dict) -> dict:
    std = dfs["관리기준"]
    t, tb, iss = rep["total"], rep["table"], rep["issues"]
    return {
        "label": day_label(rep["day"]) + (f"  ⚠ 확인 필요 {len(iss)}" if len(iss) else ""),
        "sub": (f"기준일 <strong>{esc(day_label(rep['day']))}</strong> · 열연 {len(tb)}개 라인 · "
                f"모든 수치는 '데이터 확인 필요' 로트를 제외한 값"),
        "alert": _alert(iss, t["제외로트"]),
        "cards": _cards(t),
        "table": _line_table(tb, t, std),
        "charts": {m: bar_chart(m, tb, std) for m in METRICS},
        "breaches": _breaches(rep["breaches"]),
        "issues": _issues(iss),
        "has_issues": bool(len(iss)),
        "lots": _lot_tables(dfs, rep),
    }


# ------------------------------------------------------------ 페이지

CSS = """
:root{color-scheme:light;--page:#f9f9f9;--surface:#fff;--ink:#191919;--ink2:#666;--grid:#e7e7e7;--axis:#c2c2c2;
--border:rgba(11,11,11,.10);--series:#257de0;--series-sel:#0f4a96;--crit:#dc3c3d;--warn:#fbb315;--warn-bg:#fff6e0;
--warn-ink:#6b4500;--wash:rgba(37,125,224,.08);--shadow:0 6px 24px rgba(0,0,0,.14)}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--page:#0b0b0b;--surface:#191919;--ink:#efefef;--ink2:#9c9c9c;
--grid:#303030;--axis:#474747;--border:rgba(255,255,255,.10);--series:#338ced;--series-sel:#9dc8f7;--warn-bg:#2e2510;
--warn-ink:#fbd47a;--wash:rgba(51,140,237,.14);--shadow:0 6px 24px rgba(0,0,0,.5)}}
*{box-sizing:border-box}
body{margin:0;background:var(--page);color:var(--ink);font:15px/1.5 system-ui,-apple-system,"Segoe UI","Malgun Gothic",sans-serif}
main{max-width:1100px;margin:0 auto;padding:28px 20px 48px}
header{display:flex;flex-wrap:wrap;align-items:flex-end;justify-content:space-between;gap:12px}
header h1{font-size:22px;margin:0 0 2px}
header p{margin:0;color:var(--ink2);font-size:14px}
.datepick{display:flex;gap:6px;align-items:center}
.datepick select,.datepick button,.seg button,.close{font:inherit;font-size:14px;color:var(--ink);background:var(--surface);
border:1px solid var(--border);border-radius:8px;padding:6px 10px;cursor:pointer}
.datepick button:disabled{opacity:.35;cursor:default}
.js-only{display:none!important}
.js .js-only{display:flex!important}
section{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:18px 20px;margin-top:18px}
h2{font-size:16px;margin:0 0 12px}
h2 .count{color:var(--ink2);font-weight:normal}
.panelhead{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:8px;margin-bottom:8px}
.panelhead h2{margin:0}
.seg{display:inline-flex;border:1px solid var(--border);border-radius:8px;overflow:hidden}
.seg button{border:0;border-radius:0;padding:4px 10px;font-size:13px;color:var(--ink2)}
.seg button+button{border-left:1px solid var(--border)}
.seg button[aria-pressed=true]{background:var(--wash);color:var(--ink);font-weight:600}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-top:18px}
.card{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:16px 18px}
.card .label{color:var(--ink2);font-size:13px}
.card .value{font-size:32px;font-weight:600;margin-top:2px}
.card .value small{font-size:16px}
.card .sub{color:var(--ink2);font-size:12.5px}
.alert{margin-top:18px;background:var(--warn-bg);border:1px solid var(--warn);border-left:6px solid var(--warn);
border-radius:10px;padding:14px 18px;color:var(--warn-ink)}
.alert strong{font-size:16px}
.alert a{color:inherit}
table{width:100%;border-collapse:collapse;font-size:14px}
th,td{padding:7px 10px;border-bottom:1px solid var(--grid);text-align:left;white-space:nowrap}
th{color:var(--ink2);font-weight:600;font-size:13px}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
tr.total td{font-weight:600;border-top:2px solid var(--axis)}
table.lots{font-size:13px}
table.lots tr.flagged td{background:var(--warn-bg)}
table.lots td:last-child{white-space:normal;min-width:240px}
.badge{display:inline-block;font-size:12px;font-weight:600;border-radius:4px;padding:1px 6px;margin-left:6px;vertical-align:1px}
.badge.crit{background:var(--crit);color:#fff}
.badge.warn{background:var(--warn);color:#0b0b0b;margin-left:0}
.muted{color:var(--ink2)}
.issues{background:var(--warn-bg);border-color:var(--warn);border-width:2px}
.issues td,.issues th{border-color:rgba(160,110,0,.25)}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:18px;margin-top:18px}
.grid2 section{margin-top:0}
.chart{width:100%;height:auto;display:block}
.chart .grid{stroke:var(--grid);stroke-width:1}
.chart .axis{stroke:var(--axis);stroke-width:1}
.chart .bar{fill:var(--series);transition:opacity .12s}
.chart .bar.sel{fill:var(--series-sel)}
.chart .rowlabel.sel{font-weight:700}
.chart .ref{stroke:var(--ink2);stroke-width:1.5;stroke-dasharray:6 4}
.chart text{fill:var(--ink);font-size:13px;transition:opacity .12s}
.chart .tick,.chart .reflabel,.chart .muted{fill:var(--ink2);font-size:12px;font-variant-numeric:tabular-nums}
.chart .flag{fill:var(--crit);font-weight:600}
.chart .vlabel,.chart .reflabel{paint-order:stroke;stroke:var(--surface);stroke-width:5px;stroke-linejoin:round}
.chart .dim{opacity:.3}
.chart .hit{fill:transparent;cursor:pointer;outline:none}
.chart .hit:focus-visible{stroke:var(--series);stroke-width:2;stroke-dasharray:3 3}
.trend .line{fill:none;stroke:var(--series);stroke-width:2;stroke-linejoin:round;stroke-linecap:round}
.trend .pt{fill:var(--series);stroke:var(--surface);stroke-width:2}
.trend .pt.sel{r:6.5;fill:var(--series-sel)}
.trend .colbg{fill:transparent}
.trend .colbg.sel{fill:var(--wash)}
.trend .xday{font-size:11px}
.trend .xday.sel{fill:var(--ink);font-weight:700}
.trend .warnmark{fill:#c98a00;font-size:11px}
.trend .col{fill:transparent;cursor:pointer}
.trend .xhair{stroke:var(--ink2);stroke-width:1;pointer-events:none}
#tip{position:fixed;z-index:10;pointer-events:none;background:var(--surface);color:var(--ink);border:1px solid var(--border);
border-radius:8px;box-shadow:var(--shadow);padding:8px 11px;font-size:13px;line-height:1.55;max-width:340px}
#tip .t{font-weight:600;margin-bottom:2px}
#tip[hidden]{display:none}
.lotshead{display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:10px}
.lotshead h2{margin:0}
.close{padding:3px 10px;font-size:13px}
.note{color:var(--ink2);font-size:13px;margin:10px 0 0}
.hint{color:var(--ink2);font-size:12.5px;margin:6px 0 0}
.empty{color:var(--ink2);margin:0}
.scroll{overflow-x:auto}
@media (max-width:820px){.cards{grid-template-columns:repeat(2,1fr)}.grid2{grid-template-columns:1fr}#breaches,#issues{overflow-x:auto}}
"""

JS = r"""
(function(){
  var root=document.documentElement; root.classList.add('js');
  var D=JSON.parse(document.getElementById('dash-data').textContent);
  var $=function(s){return document.querySelector(s)}, $$=function(s){return document.querySelectorAll(s)};
  var tip=$('#tip'), sel=$('#daysel'), day=D.default, metrics=['달성률','불량률'], selLine=null;

  D.order.forEach(function(d){var o=document.createElement('option');o.value=d;o.textContent=D.days[d].label;sel.appendChild(o);});

  function showTip(text,x,y){
    tip.replaceChildren.apply(tip,text.split('\n').map(function(t,i){var e=document.createElement('div');e.textContent=t;if(!i)e.className='t';return e;}));
    tip.hidden=false;
    var r=tip.getBoundingClientRect(), l=x+14, t=y+14;
    if(l+r.width>innerWidth-8) l=x-r.width-14;
    if(t+r.height>innerHeight-8) t=y-r.height-14;
    tip.style.left=Math.max(8,l)+'px'; tip.style.top=Math.max(8,t)+'px';
  }
  function hideTip(){tip.hidden=true;}

  function setDay(d,updateHash){
    if(!D.days[d]) return;
    day=d; var f=D.days[d];
    $('#sub').innerHTML=f.sub; $('#alert').innerHTML=f.alert; $('#cards').innerHTML=f.cards;
    $('#table').innerHTML=f.table; $('#breaches').innerHTML=f.breaches;
    var iss=$('#issues'); iss.innerHTML=f.issues; iss.classList.toggle('issues',f.has_issues);
    drawCharts(); renderLots();
    $$('.trend [data-day]').forEach(function(e){e.classList.toggle('sel',e.getAttribute('data-day')===d);});
    sel.value=d; var i=D.order.indexOf(d);
    $('#prev').disabled=i<=0; $('#next').disabled=i>=D.order.length-1;
    document.title='열연 생산·품질 현황 '+d;
    if(updateHash!==false) history.replaceState(null,'','#'+d);
  }
  function drawCharts(){
    [0,1].forEach(function(i){
      $('#chart'+i).innerHTML=D.days[day].charts[metrics[i]];
      $$('[data-panel="'+i+'"] button').forEach(function(b){b.setAttribute('aria-pressed',String(b.getAttribute('data-metric')===metrics[i]));});
      $('#ctitle'+i).textContent='라인별 '+metrics[i];
    });
    markSel();
  }
  function markSel(){
    $$('.bars [data-line]').forEach(function(e){e.classList.toggle('sel',e.getAttribute('data-line')===selLine);});
  }
  function renderLots(){
    var box=$('#lots');
    if(!selLine){box.hidden=true;return;}
    box.hidden=false;
    $('#lots-title').textContent=selLine+' 로트 상세 · '+D.days[day].label.split('  ')[0];
    $('#lots-body').innerHTML=D.days[day].lots[selLine]||'<p class="empty">이 날 생산 기록이 없습니다.</p>';
  }
  function toggleLine(line){
    selLine=(selLine===line)?null:line; markSel(); renderLots();
    if(selLine) $('#lots').scrollIntoView({behavior:'smooth',block:'nearest'});
  }
  function dim(svg,line){
    svg.querySelectorAll('[data-line]').forEach(function(e){
      if(!e.classList.contains('hit')) e.classList.toggle('dim',line!==null&&e.getAttribute('data-line')!==line);
    });
  }

  // 막대그래프: 툴팁·강조·클릭
  document.addEventListener('pointermove',function(ev){
    var h=ev.target.closest&&ev.target.closest('.bars .hit');
    if(h){showTip(h.getAttribute('data-tip'),ev.clientX,ev.clientY);dim(h.ownerSVGElement,h.getAttribute('data-line'));return;}
    var c=ev.target.closest&&ev.target.closest('.trend .col');
    if(c){
      showTip(c.getAttribute('data-tip'),ev.clientX,ev.clientY);
      var x=c.getAttribute('data-x'), xh=c.ownerSVGElement.querySelector('.xhair');
      xh.setAttribute('x1',x); xh.setAttribute('x2',x); xh.setAttribute('visibility','visible'); return;
    }
    hideTip();
    $$('.bars').forEach(function(s){dim(s,null);});
    $$('.xhair').forEach(function(x){x.setAttribute('visibility','hidden');});
  });
  document.addEventListener('pointerleave',hideTip);
  document.addEventListener('click',function(ev){
    var h=ev.target.closest('.bars .hit'); if(h){toggleLine(h.getAttribute('data-line'));return;}
    var c=ev.target.closest('.trend .col'); if(c){setDay(c.getAttribute('data-day'));return;}
    var b=ev.target.closest('.seg button');
    if(b){metrics[+b.parentNode.getAttribute('data-panel')]=b.getAttribute('data-metric');drawCharts();}
  });
  document.addEventListener('focusin',function(ev){
    var h=ev.target.closest&&ev.target.closest('.bars .hit'); if(!h) return;
    var r=h.getBoundingClientRect(); showTip(h.getAttribute('data-tip'),r.left+r.width*0.55,r.top+r.height/2);
    dim(h.ownerSVGElement,h.getAttribute('data-line'));
  });
  document.addEventListener('focusout',function(ev){
    if(ev.target.closest&&ev.target.closest('.bars .hit')){hideTip();dim(ev.target.ownerSVGElement,null);}
  });
  document.addEventListener('keydown',function(ev){
    var h=ev.target.closest&&ev.target.closest('.bars .hit');
    if(h&&(ev.key==='Enter'||ev.key===' ')){ev.preventDefault();toggleLine(h.getAttribute('data-line'));}
    if(ev.key==='Escape'){hideTip();if(selLine){selLine=null;markSel();renderLots();}}
  });

  sel.addEventListener('change',function(){setDay(sel.value);});
  $('#prev').addEventListener('click',function(){setDay(D.order[D.order.indexOf(day)-1]);});
  $('#next').addEventListener('click',function(){setDay(D.order[D.order.indexOf(day)+1]);});
  $('#lots-close').addEventListener('click',function(){selLine=null;markSel();renderLots();});
  window.addEventListener('hashchange',function(){setDay(location.hash.slice(1),false);});

  var h=location.hash.slice(1);
  setDay(D.days[h]?h:D.default,false);
})();
"""


def render_page(default_day: str, days: list, reps: dict, dfs: dict) -> str:
    std = dfs["관리기준"]
    frags = {d: day_fragments(reps[d], dfs) for d in days}
    f0 = frags[default_day]
    trend_a = trend_chart("달성률", days, reps, std)
    trend_d = trend_chart("불량률", days, reps, std)
    data = {"default": default_day, "order": days, "days": frags}
    blob = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    period = f"{days[0]} ~ {days[-1]}"

    def seg(panel, active):
        return (f'<div class="seg js-only" data-panel="{panel}" role="group" aria-label="지표 선택">'
                + "".join(f'<button type="button" data-metric="{m}" aria-pressed="{str(m == active).lower()}">{m}</button>'
                          for m in METRICS) + "</div>")

    return f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>열연 생산·품질 현황 {esc(default_day)}</title>
<style>{CSS}</style>
</head>
<body>
<main>
<header>
<div><h1>열연 생산·품질 현황</h1><p id="sub">{f0["sub"]}</p></div>
<div class="datepick js-only" aria-label="날짜 선택">
<button type="button" id="prev" aria-label="이전 날짜">◀</button>
<select id="daysel" aria-label="기준일"></select>
<button type="button" id="next" aria-label="다음 날짜">▶</button>
</div>
</header>
<div id="alert">{f0["alert"]}</div>
<div class="cards" id="cards">{f0["cards"]}</div>
<div class="grid2">
<section><h2>일별 달성률 <span class="count">{period}</span></h2>{trend_a}</section>
<section><h2>일별 불량률 <span class="count">{period}</span></h2>{trend_d}</section>
</div>
<p class="hint js-only">추이 그래프의 날짜에 마우스를 올리면 그날 요약이, 클릭하면 그 날짜 화면이 나옵니다. ⚠ 는 데이터 확인 필요가 있는 날입니다.</p>
<section><h2>라인별 현황</h2><div class="scroll" id="table">{f0["table"]}</div>
<p class="note">합격률은 기준일에 검사한 로트, 불량은 기준일에 생산된 로트 기준입니다.</p></section>
<div class="grid2">
<section><div class="panelhead"><h2 id="ctitle0">라인별 달성률</h2>{seg(0, "달성률")}</div><div id="chart0">{f0["charts"]["달성률"]}</div></section>
<section><div class="panelhead"><h2 id="ctitle1">라인별 불량률</h2>{seg(1, "불량률")}</div><div id="chart1">{f0["charts"]["불량률"]}</div></section>
</div>
<p class="hint js-only">막대에 마우스를 올리면 상세 수치가, 클릭하면(또는 Tab 후 Enter) 그 라인의 로트 상세가 열립니다.</p>
<section id="lots" hidden><div class="lotshead"><h2 id="lots-title">로트 상세</h2>
<button type="button" class="close" id="lots-close">닫기 ✕</button></div><div class="scroll" id="lots-body"></div></section>
<section id="breaches">{f0["breaches"]}</section>
<section id="issues" class="{"issues" if f0["has_issues"] else ""}">{f0["issues"]}</section>
</main>
<div id="tip" hidden></div>
<script type="application/json" id="dash-data">{blob}</script>
<script>{JS}</script>
</body>
</html>
"""
