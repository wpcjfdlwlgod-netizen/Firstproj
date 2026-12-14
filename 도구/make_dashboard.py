"""열연 일일 생산·품질 대시보드 생성기.

사용법:
    python 도구/make_dashboard.py 2026-11-24 [--data 데이터/데이터]

구현 범위: 1단계 (읽기·필수 열 검사), 2단계 (이상값 판정·집계·관리기준 이탈), 3단계 (docs/index.html).
데이터/ 는 읽기 전용이다. 이 스크립트는 입력 파일을 절대 쓰지 않는다.
"""
import argparse
import html
import math
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_DATA = ROOT / "데이터" / "데이터"

# 이름: (파일명, 시트, 필수 열, 문자열로 읽을 열)
SOURCES = {
    "생산실적": (
        "생산실적_2026-11.xlsx", 0,
        ["일자", "라인", "교대조", "근무", "강종", "로트번호", "목표두께(mm)",
         "계획량(톤)", "생산량(톤)", "비가동(분)", "비가동사유"],
        ["일자", "라인", "로트번호", "비가동사유"],
    ),
    "품질검사": (
        "품질검사_2026-11.xlsx", "검사결과",
        ["로트번호", "검사일", "판정"],
        ["로트번호", "검사일", "판정"],
    ),
    "불량이력": (
        "불량이력_2026-11.xlsx", 0,
        ["발생일시", "로트번호", "라인", "불량유형", "불량중량(톤)", "조치"],
        ["발생일시", "로트번호", "라인"],
    ),
    "관리기준": (
        "관리기준.xlsx", 0,
        ["라인", "목표달성률(%)", "목표합격률(%)", "불량률관리한계(%)", "비가동사유필수(분)"],
        ["라인"],
    ),
}


class DataError(Exception):
    """입력 파일·시트·열 문제. 추측하지 않고 멈춘다."""


def load_source(data_dir: Path, name: str) -> pd.DataFrame:
    filename, sheet, required, str_cols = SOURCES[name]
    path = data_dir / filename
    if not path.exists():
        raise DataError(f"[{name}] 파일이 없습니다: {path}")
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype={c: str for c in str_cols})
    except ValueError as e:  # 시트 없음
        raise DataError(f"[{name}] 시트 '{sheet}' 를 읽을 수 없습니다: {path.name} ({e})")
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise DataError(f"[{name}] {path.name} 에 필수 열이 없습니다: {missing} (실제 열: {list(df.columns)})")
    # 원본 엑셀 행 번호(헤더=1행)를 남겨 '데이터 확인 필요' 표시에 쓴다.
    df.insert(0, "엑셀행", df.index + 2)
    return df


def load_all(data_dir: Path) -> dict[str, pd.DataFrame]:
    return {name: load_source(data_dir, name) for name in SOURCES}


# ---------------------------------------------------------------- 2단계: 집계

ACHIEVE_LIMIT = 1.5  # 로트 달성률 150% 초과 → 데이터 확인 필요


def detect_anomalies(dfs: dict[str, pd.DataFrame], day: str):
    """'데이터 확인 필요' 판정. 원본 값은 바꾸지 않는다.

    반환: (issues, bad_lots)
      issues   : 기준일 화면에 보여 줄 확인 필요 행 목록 (파일, 엑셀행, 로트번호, 라인, 사유, 원래값)
      bad_lots : 모든 합계에서 제외할 로트번호 집합 (월 전체 기준)
    """
    prod, insp, dfct = dfs["생산실적"], dfs["품질검사"], dfs["불량이력"]
    prod_lots, insp_lots = set(prod["로트번호"]), set(insp["로트번호"])
    rows = []  # (파일, 엑셀행, 로트번호, 라인, 사유, 원래값, 기준일 행 여부)

    def add(file, r, reason, value, on_day, line=None):
        rows.append({"파일": file, "엑셀행": int(r["엑셀행"]), "로트번호": r["로트번호"],
                     "라인": line if line is not None else r.get("라인"),
                     "사유": reason, "원래값": value, "_day": on_day})

    # 생산실적: 월 전체를 판정해야 다른 날 검사·불량에서도 같은 로트를 뺄 수 있다.
    dup_prod = prod["로트번호"].duplicated(keep=False)
    for i, r in prod.iterrows():
        on_day = r["일자"] == day
        plan, qty = r["계획량(톤)"], r["생산량(톤)"]
        if pd.isna(qty):
            add("생산실적", r, "생산량 빈칸", "(빈칸)", on_day)
        if pd.isna(plan) or plan <= 0:
            add("생산실적", r, "계획량 빈칸 또는 0", plan, on_day)
        elif pd.notna(qty) and qty / plan > ACHIEVE_LIMIT:
            add("생산실적", r, f"로트 달성률 {qty / plan * 100:,.0f}% (150% 초과)",
                f"계획 {plan} / 생산 {qty}", on_day)
        if dup_prod[i]:
            add("생산실적", r, "같은 로트 중복", f"{(prod['로트번호'] == r['로트번호']).sum()}행", on_day)
        if r["로트번호"] not in insp_lots:
            add("생산실적", r, "검사 결과 없음", "-", on_day)

    prod_line = prod.drop_duplicates("로트번호").set_index("로트번호")["라인"]
    prod_date = prod.drop_duplicates("로트번호").set_index("로트번호")["일자"]

    dup_insp = insp["로트번호"].duplicated(keep=False)
    for i, r in insp.iterrows():
        on_day = r["검사일"] == day
        line = prod_line.get(r["로트번호"])
        if dup_insp[i]:
            add("품질검사", r, "같은 로트 중복", f"{(insp['로트번호'] == r['로트번호']).sum()}행", on_day, line)
        if r["로트번호"] not in prod_lots:
            add("품질검사", r, "생산실적에 없는 로트", r["판정"], on_day, "")

    for _, r in dfct.iterrows():
        if r["로트번호"] not in prod_lots:  # 생산일자를 알 수 없으므로 발생일시로 기준일 판단
            add("불량이력", r, "생산실적에 없는 로트", f"{r['불량중량(톤)']}톤 {r['불량유형']}",
                r["발생일시"].startswith(day))

    all_issues = pd.DataFrame(rows, columns=["파일", "엑셀행", "로트번호", "라인", "사유", "원래값", "_day"])
    bad_lots = set(all_issues["로트번호"])

    # 다른 날 생산된 확인 필요 로트가 기준일 검사·불량에 들어온 경우도 화면에 알린다.
    extra = []
    for _, r in insp[(insp["검사일"] == day) & insp["로트번호"].isin(bad_lots)].iterrows():
        d = prod_date.get(r["로트번호"])
        if d is not None and d != day:
            extra.append({"파일": "품질검사", "엑셀행": int(r["엑셀행"]), "로트번호": r["로트번호"],
                          "라인": prod_line.get(r["로트번호"]), "사유": f"생산일({d}) 데이터 확인 필요 로트",
                          "원래값": r["판정"], "_day": True})
    issues = pd.concat([all_issues, pd.DataFrame(extra, columns=all_issues.columns)], ignore_index=True)
    issues = issues[issues["_day"]].drop(columns="_day").sort_values(["파일", "엑셀행"]).reset_index(drop=True)
    return issues, bad_lots


def _rate(num, den):
    return None if den == 0 or pd.isna(den) else num / den * 100


def aggregate(dfs: dict[str, pd.DataFrame], day: str, bad_lots: set) -> tuple[pd.DataFrame, dict]:
    """확인 필요 로트를 뺀 기준일 지표. 라인별 표와 전체 합계를 돌려준다."""
    prod, insp, dfct, std = dfs["생산실적"], dfs["품질검사"], dfs["불량이력"], dfs["관리기준"]
    lines = list(std["라인"])

    p = prod[(prod["일자"] == day) & ~prod["로트번호"].isin(bad_lots)]
    lot_info = prod[~prod["로트번호"].isin(bad_lots)].set_index("로트번호")[["라인", "일자"]]

    q = insp[(insp["검사일"] == day) & ~insp["로트번호"].isin(bad_lots)]
    q = q.join(lot_info, on="로트번호")                                    # Q2: 검사일 기준

    f = dfct[~dfct["로트번호"].isin(bad_lots)].drop(columns="라인").join(lot_info, on="로트번호")
    f = f[f["일자"] == day]                                                # Q3: 로트 생산일자 기준

    def metrics(pp, qq, ff):
        plan, qty = pp["계획량(톤)"].sum(), pp["생산량(톤)"].sum()
        n_insp, n_pass = len(qq), int((qq["판정"] == "합격").sum())
        dw = ff["불량중량(톤)"].sum()
        return {"로트수": len(pp), "계획량": plan, "생산량": qty, "달성률": _rate(qty, plan),
                "검사로트": n_insp, "합격로트": n_pass, "합격률": _rate(n_pass, n_insp),
                "불량건수": len(ff), "불량중량": dw, "불량률": _rate(dw, qty),   # Q1
                "비가동": int(pp["비가동(분)"].sum())}

    table = pd.DataFrame([{"라인": ln, **metrics(p[p["라인"] == ln], q[q["라인"] == ln], f[f["라인"] == ln])}
                          for ln in lines])
    total = metrics(p, q, f)
    total["제외로트"] = sorted(bad_lots & set(prod.loc[prod["일자"] == day, "로트번호"])
                           | bad_lots & set(insp.loc[insp["검사일"] == day, "로트번호"]))
    return table, total


def check_standards(dfs: dict[str, pd.DataFrame], day: str, table: pd.DataFrame, bad_lots: set) -> pd.DataFrame:
    """관리기준 이탈: 라인 단위 3개 지표 + 로트 단위 비가동 사유 누락."""
    std = dfs["관리기준"].set_index("라인")
    out = []
    for _, r in table.iterrows():
        s = std.loc[r["라인"]]
        for col, lim_col, bad in (("달성률", "목표달성률(%)", lambda v, l: v < l),
                                  ("합격률", "목표합격률(%)", lambda v, l: v < l),
                                  ("불량률", "불량률관리한계(%)", lambda v, l: v > l)):
            v, lim = r[col], s[lim_col]
            if v is not None and pd.notna(v) and bad(v, lim):
                out.append({"구분": "라인", "라인": r["라인"], "로트번호": "", "항목": col,
                            "값": f"{v:.2f}%", "기준": f"{'≥' if col != '불량률' else '≤'} {lim}%"})
    prod = dfs["생산실적"]
    p = prod[(prod["일자"] == day) & ~prod["로트번호"].isin(bad_lots)]
    for _, r in p.iterrows():
        lim = std.loc[r["라인"], "비가동사유필수(분)"] if r["라인"] in std.index else None
        if lim is not None and r["비가동(분)"] >= lim and (pd.isna(r["비가동사유"]) or not str(r["비가동사유"]).strip()):
            out.append({"구분": "로트", "라인": r["라인"], "로트번호": r["로트번호"], "항목": "비가동 사유 누락",
                        "값": f"{r['비가동(분)']}분 (엑셀 {r['엑셀행']}행)", "기준": f"{lim}분 이상이면 사유 필수"})
    return pd.DataFrame(out, columns=["구분", "라인", "로트번호", "항목", "값", "기준"])


def build_report(dfs: dict[str, pd.DataFrame], day: str) -> dict:
    issues, bad_lots = detect_anomalies(dfs, day)
    table, total = aggregate(dfs, day, bad_lots)
    breaches = check_standards(dfs, day, table, bad_lots)
    return {"day": day, "issues": issues, "table": table, "total": total, "breaches": breaches}


def _fmt(v, kind):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "-"
    return {"t": f"{v:,.2f}", "%": f"{v:.2f}%", "n": f"{v:,}"}[kind]


def print_report(rep: dict) -> None:
    t, tb = rep["total"], rep["table"]
    print(f"\n== 집계 ({rep['day']}, 확인 필요 로트 제외) ==")
    print(f"  전체 생산량 {_fmt(t['생산량'], 't')}톤 | 달성률 {_fmt(t['달성률'], '%')} | "
          f"합격률 {_fmt(t['합격률'], '%')} | 불량률 {_fmt(t['불량률'], '%')}")
    print(f"  합계에서 제외된 로트 {len(t['제외로트'])}건: {', '.join(t['제외로트']) or '없음'}")
    view = tb.copy()
    for c in ("계획량", "생산량", "불량중량"):
        view[c] = view[c].map(lambda v: _fmt(v, "t"))
    for c in ("달성률", "합격률", "불량률"):
        view[c] = view[c].map(lambda v: _fmt(v, "%"))
    total_row = {"라인": "전체", **{k: t[k] for k in tb.columns if k != "라인"}}
    for c in ("계획량", "생산량", "불량중량"):
        total_row[c] = _fmt(total_row[c], "t")
    for c in ("달성률", "합격률", "불량률"):
        total_row[c] = _fmt(total_row[c], "%")
    view = pd.concat([view, pd.DataFrame([total_row])], ignore_index=True)
    print(view.to_string(index=False))
    print(f"\n== 관리기준 이탈 ({len(rep['breaches'])}건) ==")
    print(rep["breaches"].to_string(index=False) if len(rep["breaches"]) else "  없음")
    print(f"\n== 데이터 확인 필요 ({len(rep['issues'])}건) ==")
    print(rep["issues"].to_string(index=False) if len(rep["issues"]) else "  없음")


# ---------------------------------------------------------------- 3단계: HTML

OUT = ROOT / "docs" / "index.html"


def esc(v) -> str:
    return html.escape("" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v))


def _nice_step(span: float) -> float:
    raw = span / 5
    mag = 10 ** math.floor(math.log10(raw)) if raw > 0 else 1
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            return m * mag
    return 10 * mag


def bar_chart(title: str, rows: list, limit: float, limit_name: str, higher_is_bad: bool) -> str:
    """가로 막대그래프 (인라인 SVG). rows = [(라인, 값 또는 None), ...]
    막대는 0에서 시작, 기준선은 점선. 이탈은 색이 아니라 '⚠ 이탈' 글자로 표시한다."""
    W, left, right, top, row_h, bar_h = 500, 84, 104, 34, 46, 22
    plot_w = W - left - right
    vals = [v for _, v in rows if v is not None]
    vmax = max(vals + [limit]) * 1.1
    step = _nice_step(vmax)
    dmax = math.ceil(vmax / step) * step
    H = top + row_h * len(rows) + 28
    x = lambda v: left + plot_w * v / dmax
    out = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{esc(title)}" class="chart">']
    # 격자와 눈금
    t = 0.0
    while t <= dmax + 1e-9:
        out.append(f'<line x1="{x(t):.1f}" x2="{x(t):.1f}" y1="{top - 6}" y2="{H - 24}" class="grid"/>'
                   f'<text x="{x(t):.1f}" y="{H - 8}" class="tick" text-anchor="middle">{t:g}%</text>')
        t += step
    out.append(f'<line x1="{left}" x2="{left}" y1="{top - 6}" y2="{H - 24}" class="axis"/>')
    labels = []
    for i, (name, v) in enumerate(rows):
        cy = top + row_h * i + row_h / 2
        y = cy - bar_h / 2
        bad = v is not None and (v > limit if higher_is_bad else v < limit)
        out.append(f'<text x="{left - 10}" y="{cy + 5:.1f}" class="rowlabel" text-anchor="end">{esc(name)}</text>')
        if v is None:
            labels.append(f'<text x="{left + 8}" y="{cy + 5:.1f}" class="vlabel muted">데이터 없음</text>')
            continue
        w = max(x(v) - left, 0)
        r = min(4, w)
        x0, x1 = left, left + w
        if w > 0:
            out.append(f'<path class="bar" d="M{x0},{y:.1f} H{x1 - r:.1f} Q{x1:.1f},{y:.1f} {x1:.1f},{y + r:.1f} '
                       f'V{y + bar_h - r:.1f} Q{x1:.1f},{y + bar_h:.1f} {x1 - r:.1f},{y + bar_h:.1f} H{x0} Z">'
                       f'<title>{esc(name)} {v:.2f}% (기준 {limit_name} {limit:g}%){" — 이탈" if bad else ""}</title></path>')
        flag = '<tspan class="flag"> ⚠ 이탈</tspan>' if bad else ""
        labels.append(f'<text x="{x1 + 8:.1f}" y="{cy + 5:.1f}" class="vlabel">{v:.2f}%{flag}</text>')
    # 기준선: 막대 위, 이름과 숫자를 끝에
    lx = x(limit)
    out.append(f'<line x1="{lx:.1f}" x2="{lx:.1f}" y1="{top - 10}" y2="{H - 24}" class="ref"/>'
               f'<text x="{lx:.1f}" y="{top - 16}" class="reflabel" text-anchor="middle">{esc(limit_name)} {limit:g}%</text>')
    out += labels  # 값 라벨은 기준선 위에 그려 가려지지 않게 한다
    out.append("</svg>")
    return "".join(out)


CSS = """
:root{color-scheme:light;--page:#f9f9f9;--surface:#fff;--ink:#191919;--ink2:#666;--grid:#e7e7e7;--axis:#c2c2c2;
--border:rgba(11,11,11,.10);--series:#257de0;--crit:#dc3c3d;--warn-bg:#fff6e0;--warn-line:#fbb315;--warn-ink:#6b4500}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--page:#0b0b0b;--surface:#191919;--ink:#efefef;--ink2:#9c9c9c;
--grid:#303030;--axis:#474747;--border:rgba(255,255,255,.10);--series:#338ced;--warn-bg:#2e2510;--warn-ink:#fbd47a}}
*{box-sizing:border-box}
body{margin:0;background:var(--page);color:var(--ink);font:15px/1.5 system-ui,-apple-system,"Segoe UI","Malgun Gothic",sans-serif}
main{max-width:1100px;margin:0 auto;padding:28px 20px 48px}
header h1{font-size:22px;margin:0 0 2px}
header p{margin:0;color:var(--ink2);font-size:14px}
section{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:18px 20px;margin-top:18px}
h2{font-size:16px;margin:0 0 12px}
h2 .count{color:var(--ink2);font-weight:normal}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-top:18px}
.card{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:16px 18px}
.card .label{color:var(--ink2);font-size:13px}
.card .value{font-size:32px;font-weight:600;margin-top:2px}
.card .sub{color:var(--ink2);font-size:12.5px}
.alert{margin-top:18px;background:var(--warn-bg);border:1px solid var(--warn-line);border-left:6px solid var(--warn-line);
border-radius:10px;padding:14px 18px;color:var(--warn-ink)}
.alert strong{font-size:16px}
.alert a{color:inherit}
table{width:100%;border-collapse:collapse;font-size:14px}
th,td{padding:7px 10px;border-bottom:1px solid var(--grid);text-align:left;white-space:nowrap}
th{color:var(--ink2);font-weight:600;font-size:13px}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
tr.total td{font-weight:600;border-top:2px solid var(--axis)}
.badge{display:inline-block;font-size:12px;font-weight:600;border-radius:4px;padding:1px 6px;margin-left:6px;vertical-align:1px}
.badge.crit{background:var(--crit);color:#fff}
.badge.warn{background:var(--warn-line);color:#0b0b0b}
.issues{background:var(--warn-bg);border-color:var(--warn-line);border-width:2px}
.issues td,.issues th{border-color:rgba(160,110,0,.25)}
.charts{display:grid;grid-template-columns:1fr 1fr;gap:18px}
.charts section{margin-top:0}
.chart{width:100%;height:auto;display:block}
.chart .grid{stroke:var(--grid);stroke-width:1}
.chart .axis{stroke:var(--axis);stroke-width:1}
.chart .bar{fill:var(--series)}
.chart .ref{stroke:var(--ink2);stroke-width:1.5;stroke-dasharray:6 4}
.chart text{fill:var(--ink);font-size:13px}
.chart .tick,.chart .reflabel,.chart .muted{fill:var(--ink2);font-size:12px;font-variant-numeric:tabular-nums}
.chart .flag{fill:var(--crit);font-weight:600}
.chart .vlabel,.chart .reflabel{paint-order:stroke;stroke:var(--surface);stroke-width:5px;stroke-linejoin:round}
.note{color:var(--ink2);font-size:13px;margin:10px 0 0}
.empty{color:var(--ink2);margin:0}
@media (max-width:820px){.cards{grid-template-columns:repeat(2,1fr)}.charts{grid-template-columns:1fr}
section{overflow-x:auto}}
"""


def render_html(rep: dict, std: pd.DataFrame) -> str:
    day, t, tb, br, iss = rep["day"], rep["total"], rep["table"], rep["breaches"], rep["issues"]
    std = std.set_index("라인")
    p = lambda v: "-" if v is None or pd.isna(v) else f"{v:.2f}%"
    tn = lambda v: f"{v:,.2f}"
    excluded = t["제외로트"]

    def card(label, value, sub):
        return f'<div class="card"><div class="label">{label}</div><div class="value">{value}</div><div class="sub">{sub}</div></div>'

    cards = "".join([
        card("전체 생산량", f"{tn(t['생산량'])}<small style='font-size:16px'> 톤</small>", f"{t['로트수']}개 로트 · 계획 {tn(t['계획량'])}톤"),
        card("달성률", p(t["달성률"]), "생산량 ÷ 계획량"),
        card("합격률", p(t["합격률"]), f"검사 {t['검사로트']}로트 중 합격 {t['합격로트']} (검사일 기준)"),
        card("불량률", p(t["불량률"]), f"불량 {tn(t['불량중량'])}톤 ÷ 생산량 (생산일 기준)"),
    ])

    alert = ""
    if len(iss):
        alert = (f'<div class="alert" role="alert"><strong>⚠ 데이터 확인 필요 {len(iss)}건</strong> — '
                 f'합계에서 제외된 로트 {len(excluded)}건: {esc(", ".join(excluded)) or "없음"}. '
                 f'<a href="#issues">아래 목록 보기</a></div>')

    def cell_rate(v, lim, higher_is_bad):
        bad = v is not None and not pd.isna(v) and (v > lim if higher_is_bad else v < lim)
        badge = '<span class="badge crit">⚠ 이탈</span>' if bad else ""
        return f'<td class="num">{p(v)}{badge}</td>'

    trs = []
    for _, r in tb.iterrows():
        s = std.loc[r["라인"]]
        trs.append(f"<tr><td>{esc(r['라인'])}</td><td class='num'>{r['로트수']}</td><td class='num'>{tn(r['계획량'])}</td>"
                   f"<td class='num'>{tn(r['생산량'])}</td>{cell_rate(r['달성률'], s['목표달성률(%)'], False)}"
                   f"<td class='num'>{r['검사로트']}</td>{cell_rate(r['합격률'], s['목표합격률(%)'], False)}"
                   f"<td class='num'>{tn(r['불량중량'])}</td>{cell_rate(r['불량률'], s['불량률관리한계(%)'], True)}"
                   f"<td class='num'>{r['비가동']:,}</td></tr>")
    trs.append(f"<tr class='total'><td>전체</td><td class='num'>{t['로트수']}</td><td class='num'>{tn(t['계획량'])}</td>"
               f"<td class='num'>{tn(t['생산량'])}</td><td class='num'>{p(t['달성률'])}</td><td class='num'>{t['검사로트']}</td>"
               f"<td class='num'>{p(t['합격률'])}</td><td class='num'>{tn(t['불량중량'])}</td>"
               f"<td class='num'>{p(t['불량률'])}</td><td class='num'>{t['비가동']:,}</td></tr>")
    line_table = ("<table><thead><tr><th>라인</th><th class='num'>로트</th><th class='num'>계획량(톤)</th>"
                  "<th class='num'>생산량(톤)</th><th class='num'>달성률</th><th class='num'>검사 로트</th>"
                  "<th class='num'>합격률</th><th class='num'>불량(톤)</th><th class='num'>불량률</th>"
                  "<th class='num'>비가동(분)</th></tr></thead><tbody>" + "".join(trs) + "</tbody></table>")

    # 기준선은 라인별 기준이 같을 때 한 줄로 그린다. 다르면 추측하지 않고 멈춘다.
    def one_limit(col):
        vals = std[col].unique()
        if len(vals) != 1:
            raise DataError(f"관리기준 '{col}' 이 라인마다 달라 기준선 하나로 그릴 수 없습니다: {dict(std[col])}")
        return float(vals[0])

    rows_a = [(r["라인"], r["달성률"]) for _, r in tb.iterrows()]
    rows_d = [(r["라인"], r["불량률"]) for _, r in tb.iterrows()]
    chart_a = bar_chart("라인별 달성률", rows_a, one_limit("목표달성률(%)"), "목표", False)
    chart_d = bar_chart("라인별 불량률", rows_d, one_limit("불량률관리한계(%)"), "관리한계", True)

    if len(br):
        br_rows = "".join(
            f"<tr><td>{esc(r['구분'])}</td><td>{esc(r['라인'])}</td><td>{esc(r['로트번호'])}</td>"
            f"<td>{esc(r['항목'])}<span class='badge crit'>⚠ 이탈</span></td><td class='num'>{esc(r['값'])}</td><td>{esc(r['기준'])}</td></tr>"
            for _, r in br.iterrows())
        br_html = ("<table><thead><tr><th>구분</th><th>라인</th><th>로트번호</th><th>항목</th><th class='num'>값</th>"
                   "<th>기준</th></tr></thead><tbody>" + br_rows + "</tbody></table>")
    else:
        br_html = '<p class="empty">관리기준 이탈 없음</p>'

    if len(iss):
        iss_rows = "".join(
            f"<tr><td><span class='badge warn'>데이터 확인 필요</span></td><td>{esc(r['파일'])}</td>"
            f"<td class='num'>{esc(r['엑셀행'])}</td><td>{esc(r['로트번호'])}</td><td>{esc(r['라인'])}</td>"
            f"<td>{esc(r['사유'])}</td><td>{esc(r['원래값'])}</td></tr>" for _, r in iss.iterrows())
        iss_html = ("<table><thead><tr><th></th><th>파일</th><th class='num'>엑셀 행</th><th>로트번호</th><th>라인</th>"
                    "<th>사유</th><th>원래 값</th></tr></thead><tbody>" + iss_rows + "</tbody></table>"
                    "<p class='note'>원래 값을 고치지 않고 그대로 보여 줍니다. 이 로트들은 위의 카드·표·그래프 합계에서 제외했습니다 "
                    "(검사결과·불량이력 포함).</p>")
        iss_cls = "issues"
    else:
        iss_html, iss_cls = '<p class="empty">데이터 확인 필요 항목 없음</p>', ""

    return f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>열연 생산·품질 현황 {esc(day)}</title>
<style>{CSS}</style>
</head>
<body>
<main>
<header>
<h1>열연 생산·품질 현황</h1>
<p>기준일 <strong>{esc(day)}</strong> · 열연 {len(tb)}개 라인 · 모든 수치는 '데이터 확인 필요' 로트를 제외한 값</p>
</header>
{alert}
<div class="cards">{cards}</div>
<section><h2>라인별 현황</h2>{line_table}
<p class="note">합격률은 기준일에 검사한 로트, 불량은 기준일에 생산된 로트 기준입니다.</p></section>
<div class="charts" style="margin-top:18px">
<section><h2>라인별 달성률</h2>{chart_a}</section>
<section><h2>라인별 불량률</h2>{chart_d}</section>
</div>
<section><h2>관리기준 이탈 <span class="count">{len(br)}건</span></h2>{br_html}</section>
<section id="issues" class="{iss_cls}"><h2>⚠ 데이터 확인 필요 <span class="count">{len(iss)}건</span></h2>{iss_html}</section>
</main>
</body>
</html>
"""


def write_html(rep: dict, dfs: dict[str, pd.DataFrame], out: Path = OUT) -> Path:
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(render_html(rep, dfs["관리기준"]), encoding="utf-8")
    return out


# ---------------------------------------------------------------- 실행

def parse_date(text: str) -> str:
    try:
        return datetime.strptime(text, "%Y-%m-%d").strftime("%Y-%m-%d")
    except ValueError:
        raise argparse.ArgumentTypeError(f"기준일은 YYYY-MM-DD 형식이어야 합니다: {text}")


def summarize_load(dfs: dict[str, pd.DataFrame], day: str) -> None:
    prod, insp, dfct = dfs["생산실적"], dfs["품질검사"], dfs["불량이력"]
    print("== 읽기 결과 ==")
    for name, df in dfs.items():
        print(f"  {name:6s} {len(df):4d}행  열 {len(df.columns) - 1}개")
    print(f"== 기준일 {day} 행수 ==")
    prod_day = prod[prod["일자"] == day]
    by_line = ", ".join(f"{k} {v}" for k, v in prod_day.groupby("라인").size().items())
    print(f"  생산실적(일자)      {len(prod_day)}행 ({by_line})")
    print(f"  품질검사(검사일)    {(insp['검사일'] == day).sum()}행")
    print(f"  불량이력(발생일시)  {dfct['발생일시'].str.startswith(day).sum()}행 (참고용, 집계는 로트 생산일자 기준)")
    print(f"  관리기준 라인       {list(dfs['관리기준']['라인'])}")


def main(argv=None) -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="열연 일일 생산·품질 대시보드 생성")
    ap.add_argument("day", type=parse_date, help="기준일 YYYY-MM-DD")
    ap.add_argument("--data", type=Path, default=DEFAULT_DATA, help=f"입력 폴더 (기본: {DEFAULT_DATA})")
    args = ap.parse_args(argv)

    try:
        dfs = load_all(args.data)
    except DataError as e:
        print(f"데이터 오류: {e}", file=sys.stderr)
        return 1

    summarize_load(dfs, args.day)
    if not (dfs["생산실적"]["일자"] == args.day).any():
        print(f"기준일 {args.day} 의 생산 기록이 없습니다.", file=sys.stderr)
        return 1
    rep = build_report(dfs, args.day)
    print_report(rep)
    try:
        out = write_html(rep, dfs)
    except DataError as e:
        print(f"데이터 오류: {e}", file=sys.stderr)
        return 1
    print(f"\n생성: {out.relative_to(ROOT)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
