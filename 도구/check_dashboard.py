"""대시보드 검산.

HTML 에 찍힌 숫자를 파싱해서, 엑셀 원본을 openpyxl 로 따로 계산한 값과 비교한다.
make_dashboard.py 의 집계 코드(pandas)는 쓰지 않는다. HTML 을 만드는 데만 쓴다.

사용법:
    python 도구/check_dashboard.py docs/index.html              # 페이지에 든 모든 날짜 + 처음 화면 검산
    python 도구/check_dashboard.py docs/index.html 2026-11-24   # 그 날짜만
"""
import html
import json
import re
import argparse
import sys
from collections import Counter, defaultdict
from html.parser import HTMLParser
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터" / "데이터"


# ------------------------------------------------------------ 기대값 (엑셀 원본에서 독립 계산)

def read_sheet(path, sheet=None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = next(it)
    out = [dict(zip(head, r), _row=i) for i, r in enumerate(it, start=2)]
    wb.close()
    return out


def load(data_dir):
    return (read_sheet(data_dir / "생산실적_2026-11.xlsx"),
            read_sheet(data_dir / "품질검사_2026-11.xlsx", "검사결과"),
            read_sheet(data_dir / "불량이력_2026-11.xlsx"),
            read_sheet(data_dir / "관리기준.xlsx"))


def expected(P, Q, F, S, day):
    n_prod = Counter(r["로트번호"] for r in P)
    n_insp = Counter(r["로트번호"] for r in Q)
    issues = []  # (파일, 엑셀행)
    bad = set()
    for r in P:
        lot, plan, qty = r["로트번호"], r["계획량(톤)"], r["생산량(톤)"]
        flags = []
        if qty is None or qty == "":
            flags.append("빈칸")
        if plan in (None, "") or plan <= 0:
            flags.append("계획")
        elif qty not in (None, "") and qty > plan * 1.5:
            flags.append("150")
        if n_prod[lot] > 1:
            flags.append("중복")
        if lot not in n_insp:
            flags.append("검사없음")
        if flags:
            bad.add(lot)
            if r["일자"] == day:
                issues += [("생산실적", r["_row"])] * len(flags)
    for r in Q:
        if n_insp[r["로트번호"]] > 1 or r["로트번호"] not in n_prod:
            bad.add(r["로트번호"])
            if r["검사일"] == day:
                issues.append(("품질검사", r["_row"]))
    for r in F:
        if r["로트번호"] not in n_prod:
            bad.add(r["로트번호"])
            if str(r["발생일시"])[:10] == day:
                issues.append(("불량이력", r["_row"]))
    prod_day = {r["로트번호"]: r["일자"] for r in P}
    for r in Q:  # 다른 날 생산된 확인 필요 로트가 기준일에 검사된 경우
        if r["검사일"] == day and r["로트번호"] in bad and prod_day.get(r["로트번호"], day) != day:
            issues.append(("품질검사", r["_row"]))

    line_of = {r["로트번호"]: r["라인"] for r in P if r["로트번호"] not in bad}
    date_of = {r["로트번호"]: r["일자"] for r in P if r["로트번호"] not in bad}
    a = defaultdict(lambda: defaultdict(float))
    for r in P:
        if r["일자"] == day and r["로트번호"] not in bad:
            for k in (r["라인"], "전체"):
                a[k]["로트"] += 1; a[k]["계획"] += r["계획량(톤)"]; a[k]["생산"] += r["생산량(톤)"]
                a[k]["비가동"] += r["비가동(분)"]
    for r in Q:
        if r["검사일"] == day and r["로트번호"] in line_of:
            for k in (line_of[r["로트번호"]], "전체"):
                a[k]["검사"] += 1; a[k]["합격"] += (r["판정"] == "합격")
    for r in F:
        if date_of.get(r["로트번호"]) == day:
            for k in (line_of[r["로트번호"]], "전체"):
                a[k]["불량"] += r["불량중량(톤)"]

    pct = lambda n, d: "-" if d == 0 else f"{n / d * 100:.2f}%"
    rows = {}
    for k in [s["라인"] for s in S] + ["전체"]:
        v = a[k]
        rows[k] = [str(int(v["로트"])), f"{v['계획']:,.2f}", f"{v['생산']:,.2f}", pct(v["생산"], v["계획"]),
                   str(int(v["검사"])), pct(v["합격"], v["검사"]), f"{v['불량']:,.2f}",
                   pct(v["불량"], v["생산"]), f"{int(v['비가동']):,}"]

    breaches = set()
    for s in S:
        v = a[s["라인"]]
        if v["계획"] and v["생산"] / v["계획"] * 100 < s["목표달성률(%)"]:
            breaches.add((s["라인"], "달성률"))
        if v["검사"] and v["합격"] / v["검사"] * 100 < s["목표합격률(%)"]:
            breaches.add((s["라인"], "합격률"))
        if v["생산"] and v["불량"] / v["생산"] * 100 > s["불량률관리한계(%)"]:
            breaches.add((s["라인"], "불량률"))
    lim = {s["라인"]: s["비가동사유필수(분)"] for s in S}
    for r in P:
        if (r["일자"] == day and r["로트번호"] not in bad and r["비가동(분)"] >= lim[r["라인"]]
                and not (r["비가동사유"] or "").strip()):
            breaches.add((r["로트번호"], "비가동 사유 누락"))

    excluded = sorted(l for l in bad if l in {r["로트번호"] for r in P if r["일자"] == day}
                      | {r["로트번호"] for r in Q if r["검사일"] == day})
    return {"rows": rows, "issues": sorted(issues), "breaches": breaches, "excluded": excluded}


# ------------------------------------------------------------ 실제값 (HTML 파싱)

class Page(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tables, self.cards, self.alert = [], [], ""
        self._cell = self._row = None
        self._card_part = None
        self._in_alert = False
        self._skip = 0  # 배지(⚠ 이탈 등)는 숫자에서 뺀다

    def handle_starttag(self, tag, attrs):
        cls = dict(attrs).get("class") or ""
        if tag == "table":
            self.tables.append([])
        elif tag == "tr":
            self._row = []
        elif tag in ("td", "th"):
            self._cell = ""
        elif tag == "span" and "badge" in cls:
            self._skip += 1
        elif tag == "div" and cls == "card":
            self.cards.append({})
        elif tag == "div" and cls in ("label", "value"):
            self._card_part = cls
        elif tag == "div" and cls == "alert":
            self._in_alert = True

    def handle_endtag(self, tag):
        if tag == "span" and self._skip:
            self._skip -= 1
        elif tag in ("td", "th") and self._row is not None:
            self._row.append(self._cell.strip()); self._cell = None
        elif tag == "tr" and self._row is not None:
            self.tables[-1].append(self._row); self._row = None
        elif tag == "div":
            self._card_part = None
            self._in_alert = False

    def handle_data(self, data):
        if self._cell is not None and not self._skip:
            self._cell += data
        if self._card_part and self.cards:
            self.cards[-1][self._card_part] = self.cards[-1].get(self._card_part, "") + data
        if self._in_alert:
            self.alert += data


def actual(html_text):
    pg = Page(); pg.feed(html_text)
    line_t = pg.tables[0]
    rows = {r[0]: r[1:] for r in line_t[1:]}
    # 이탈/확인필요 표는 비어 있으면 <table> 대신 문장이 나온다
    rest = pg.tables[1:]
    br_t = next((t for t in rest if t and t[0][:2] == ["구분", "라인"]), [])
    is_t = next((t for t in rest if t and "엑셀 행" in t[0]), [])
    breaches = {((r[2] or r[1]), r[3]) for r in br_t[1:]}
    issues = sorted((r[1], int(r[2])) for r in is_t[1:])
    cards = {c.get("label", "").strip(): c.get("value", "").replace("톤", "").strip() for c in pg.cards}
    excluded = []
    if "제외된 로트" in pg.alert:
        tail = pg.alert.split("건:", 1)[1].split(".", 1)[0]
        excluded = sorted(x.strip() for x in tail.split(",") if x.strip())
    return {"rows": rows, "issues": issues, "breaches": breaches, "cards": cards, "excluded": excluded}


# ------------------------------------------------------------ 비교

COLS = ["로트", "계획량", "생산량", "달성률", "검사", "합격률", "불량(톤)", "불량률", "비가동"]


def compare(exp, act, day):
    errs = []
    for line, ev in exp["rows"].items():
        av = act["rows"].get(line)
        if av is None:
            errs.append(f"{line} 행이 HTML 에 없음"); continue
        for c, e, a in zip(COLS, ev, av):
            if e != a:
                errs.append(f"{line} {c}: 기대 {e} / HTML {a}")
    t = exp["rows"]["전체"]
    for label, e in (("전체 생산량", t[2]), ("달성률", t[3]), ("합격률", t[5]), ("불량률", t[7])):
        if act["cards"].get(label) != e:
            errs.append(f"카드 {label}: 기대 {e} / HTML {act['cards'].get(label)}")
    if exp["issues"] != act["issues"]:
        errs.append(f"데이터 확인 필요: 기대 {exp['issues']} / HTML {act['issues']}")
    if exp["breaches"] != act["breaches"]:
        errs.append(f"관리기준 이탈: 기대 {sorted(exp['breaches'])} / HTML {sorted(act['breaches'])}")
    if exp["excluded"] != act["excluded"]:
        errs.append(f"제외 로트: 기대 {exp['excluded']} / HTML {act['excluded']}")
    return errs


def chart_errors(exp, charts, trend_tips):
    """막대그래프 4종의 값 라벨과 월간 추이 툴팁 숫자를 기대값과 비교한다."""
    errs = []
    col = {"달성률": 3, "합격률": 5, "불량률": 7, "비가동": 8}
    for m, i in col.items():
        got = {ln: v.strip() for ln, v in re.findall(r'class="vlabel[^"]*" data-line="([^"]+)">([^<]+)', charts[m])}
        for ln, ev in exp["rows"].items():
            if ln == "전체":
                continue
            want = "데이터 없음" if ev[i] == "-" else (ev[i] + "분" if m == "비가동" else ev[i])
            if got.get(ln) != want:
                errs.append(f"막대그래프 {m} {ln}: 기대 {want} / HTML {got.get(ln)}")
    t = exp["rows"]["전체"]
    want = [f"생산 {t[2]}톤 · 달성률 {t[3]}", f"합격률 {t[5]} · 불량률 {t[7]}",
            f"관리기준 이탈 {len(exp['breaches'])}건 · 데이터 확인 필요 {len(exp['issues'])}건"]
    if len(trend_tips or []) != 2:
        errs.append(f"추이 툴팁 개수: 기대 2 / HTML {len(trend_tips or [])}")
    for i, tip in enumerate(trend_tips or []):
        got = tip.split("\n")[1:4]
        if got != want:
            errs.append(f"추이 툴팁 {i + 1}: 기대 {want} / HTML {got}")
    return errs


def page_jobs(text, only_day=None):
    """처음 화면(JS 없이 보이는 HTML)과, 날짜 선택용 JSON 조각을 날짜마다 검산 대상으로 만든다."""
    m = re.search(r'<script type="application/json" id="dash-data">(.*?)</script>', text, re.S)
    if not m:
        raise SystemExit("페이지에 날짜별 데이터(dash-data)가 없습니다")
    data = json.loads(m.group(1).replace("<\\/", "</"))
    trend = {}  # 추이 그래프가 여러 개이므로 날짜마다 툴팁 목록
    for d, t in re.findall(r'class="col" data-day="([^"]+)"[^>]*data-tip="([^"]*)"', text):
        trend.setdefault(d, []).append(html.unescape(t))
    jobs = [(f"{data['default']} (처음 화면)", data["default"], text, None, None)]
    for d in data["order"]:
        f = data["days"][d]
        jobs.append((d, d, f["alert"] + f["cards"] + f["table"] + f["breaches"] + f["issues"], f["charts"], trend.get(d)))
    if only_day:
        jobs = [j for j in jobs if j[1] == only_day]
    return jobs


def main(argv=None):
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("html", type=Path)
    ap.add_argument("day", nargs="?")
    ap.add_argument("--data", type=Path, default=DATA)
    a = ap.parse_args(argv)
    P, Q, F, S = load(a.data)
    jobs = page_jobs(a.html.read_text(encoding="utf-8"), a.day)
    if not jobs:
        raise SystemExit(f"페이지에 {a.day} 데이터가 없습니다")

    fail = 0
    for name, day, text, charts, trend_tips in jobs:
        exp, act = expected(P, Q, F, S, day), actual(text)
        errs = compare(exp, act, day)
        if charts is not None:
            errs += chart_errors(exp, charts, trend_tips)
        t = exp["rows"]["전체"]
        status = "OK " if not errs else "FAIL"
        print(f"{status} {name:22s} 생산 {t[2]:>8}  달성 {t[3]:>7}  합격 {t[5]:>7}  불량률 {t[7]:>6}  "
              f"이탈 {len(exp['breaches'])}  확인필요 {len(exp['issues'])}")
        for e in errs:
            print("     -", e)
        fail += bool(errs)
    print(f"\n{len(jobs) - fail}/{len(jobs)} 일치")
    return 1 if fail else 0


if __name__ == "__main__":
    sys.exit(main())
