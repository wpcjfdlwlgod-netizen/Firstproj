"""열연 일일 생산·품질 대시보드 생성기.

사용법:
    python 도구/make_dashboard.py 2026-11-24 [--data 데이터/데이터]

구현 범위: 1단계 (읽기·필수 열 검사), 2단계 (이상값 판정·집계·관리기준 이탈), 3단계 (docs/index.html, 렌더링은 dashboard_html.py).
데이터/ 는 읽기 전용이다. 이 스크립트는 입력 파일을 절대 쓰지 않는다.
"""
import argparse
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
import dashboard_html  # noqa: E402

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


def build_all(dfs: dict[str, pd.DataFrame], day: str) -> tuple[list, dict]:
    """기준일까지의 모든 생산일 보고서. 페이지 안 날짜 선택·월간 추이에 쓴다."""
    days = sorted(d for d in dfs["생산실적"]["일자"].unique() if d <= day)
    return days, {d: build_report(dfs, d) for d in days}


def write_html(day: str, days: list, reps: dict, dfs: dict[str, pd.DataFrame], out: Path = OUT) -> Path:
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(dashboard_html.render_page(day, days, reps, dfs), encoding="utf-8")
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
    days, reps = build_all(dfs, args.day)
    print_report(reps[args.day])
    try:
        out = write_html(args.day, days, reps, dfs)
    except dashboard_html.RenderError as e:
        print(f"데이터 오류: {e}", file=sys.stderr)
        return 1
    print(f"\n생성: {out.relative_to(ROOT)} ({days[0]} ~ {days[-1]}, {len(days)}일치, {out.stat().st_size / 1024:,.0f}KB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
