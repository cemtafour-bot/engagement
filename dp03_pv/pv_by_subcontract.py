#!/usr/bin/env python3
"""Planned value (PV / BCWS) by subcontract package from a Primavera P6 XER.

Rebuilds the DP03 W-BL-2 analysis: every cost-loaded resource assignment
(TASKRSRC.target_cost) is spread linearly over the assignment's working hours
on its activity calendar (weekly pattern + holiday exceptions), giving a
month-by-month planned value per assignment. BOQ resources are then mapped to
the 14 subcontract packages and written to an Excel workbook.

Usage:
    python3 pv_by_subcontract.py SCHEDULE.xer [-o OUT.xlsx] [--from 2026-09 --to 2026-12]

Sheets produced:
    Summary          PV per package per reporting month (formulas over the detail)
    Activity Detail  one row per activity x BOQ assignment with PV in the window
    BOQ Breakdown    PV per BOQ item inside each package (formulas)
    Monthly Profile  PV per package for every month of the baseline
"""
import argparse
import collections
import datetime as dt
import re
import sys

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

PACKAGES = [
    "STEEL CUTTING & BENDIND S/C",
    "CONCRETE WORK S/C INCL. FORMWORK AND REBAR",
    "BLOCKWORK S/C",
    "INSULATION S/C",
    "JOINTS S/C",
    "SITE CLEARANCE S/C",
    "EARTHWORK S/C",
    "ANTI-TERMITE TREATMENT S/C",
    "ROAD ASPHALT S/C",
    "CURBSTONE S/C",
    "ROAD MARKING S/C",
    "GRP PIPING & UNDERGROUND PIPE TESTING S/C",
    "MANHOLES/COVERS & IRON STEPS S/C",
    "DUCTBANK PIPING WORK S/C",
]
JOINTS = 4

# Resource-tree short names
GENERAL_REQUIREMENTS = {"R-1163", "R-1545"}
MOCKUP_VILLA = "V3BR-PV-1"


# --------------------------------------------------------------------- XER
def read_xer(path):
    tables, cur, fields = {}, None, None
    with open(path, encoding="latin-1") as f:
        for line in f:
            p = line.rstrip("\r\n").split("\t")
            if p[0] == "%T":
                cur = p[1]
                tables[cur] = []
            elif p[0] == "%F":
                fields = p[1:]
            elif p[0] == "%R":
                tables[cur].append(dict(zip(fields, p[1:])))
    for need in ("TASK", "TASKRSRC", "RSRC", "CALENDAR", "PROJWBS"):
        if need not in tables:
            sys.exit(f"XER is missing table {need}")
    return tables


# ---------------------------------------------------------------- calendars
_IV = re.compile(r"s\|(\d\d:\d\d)\|f\|(\d\d:\d\d)")


def parse_calendar(s):
    """Return ({p6_weekday: [(start,finish)]}, {date: [(start,finish)]}). P6 weekday 1=Sunday."""
    dow, exc = {}, {}
    body = s[s.index("DaysOfWeek"): s.index("VIEW")] if "VIEW" in s else s[s.index("DaysOfWeek"):]
    parts = re.split(r"\(0\|\|([1-7])\(\)\(", body)[1:]
    for i in range(0, len(parts), 2):
        dow[int(parts[i])] = _IV.findall(parts[i + 1])
    if "Exceptions" in s:
        ps = re.split(r"\(0\|\|\d+\(d\|(\d+)\)\(", s[s.index("Exceptions"):])[1:]
        for i in range(0, len(ps), 2):
            day = dt.date(1899, 12, 30) + dt.timedelta(int(ps[i]))
            exc[day] = _IV.findall(ps[i + 1])
    return dow, exc


def _h(x):
    a, b = x.split(":")
    return int(a) + int(b) / 60


class Calendars:
    def __init__(self, rows):
        self.cal = {c["clndr_id"]: parse_calendar(c["clndr_data"]) for c in rows}

    def intervals(self, cid, day):
        dow, exc = self.cal[cid]
        iv = exc[day] if day in exc else dow.get(day.isoweekday() % 7 + 1, [])
        return [(_h(a), 24.0 if b == "00:00" else _h(b)) for a, b in iv]

    def month_hours(self, cid, s, e):
        out = collections.defaultdict(float)
        d = s.date()
        while d <= e.date():
            base = dt.datetime.combine(d, dt.time())
            for a, b in self.intervals(cid, d):
                st = max(base + dt.timedelta(hours=a), s)
                en = min(base + dt.timedelta(hours=b), e)
                if en > st:
                    out[(d.year, d.month)] += (en - st).total_seconds() / 3600
            d += dt.timedelta(1)
        return out


def P(s):
    return dt.datetime.strptime(s, "%Y-%m-%d %H:%M")


def spread(t):
    """[(assignment, {(y,m): pv})] for every TASKRSRC row, plus hour-check stats."""
    cals = Calendars(t["CALENDAR"])
    T = {x["task_id"]: x for x in t["TASK"]}
    rows, checked, mismatched = [], 0, 0
    for a in t["TASKRSRC"]:
        c = float(a["target_cost"] or 0)
        cid = T[a["task_id"]]["clndr_id"]
        s, e = P(a["target_start_date"]), P(a["target_end_date"])
        mh = cals.month_hours(cid, s, e)
        tot = sum(mh.values())
        if tot == 0:  # zero-duration: book it in the start month
            mh, tot = {(s.year, s.month): 1.0}, 1.0
        rows.append((a, {k: c * v / tot for k, v in mh.items()}))
        q, r = float(a.get("target_qty") or 0), float(a.get("target_qty_per_hr") or 0)
        if q > 0 and r > 0:
            checked += 1
            if abs(q / r - sum(mh.values())) > 0.5:
                mismatched += 1
    return rows, checked, mismatched


# ------------------------------------------------------------------ mapping
def build_mapper(t):
    R = {r["rsrc_id"]: r for r in t["RSRC"]}

    def anc(i):
        p = []
        while i:
            p.append(R[i])
            i = R[i]["parent_rsrc_id"]
        return p  # leaf first

    def classify(rid):
        a = anc(rid)
        names = [x["rsrc_name"].upper() for x in a]
        leaf, up = names[0], " > ".join(names[1:])
        shorts = {x["rsrc_short_name"] for x in a}
        if shorts & GENERAL_REQUIREMENTS:
            return None, ""
        if MOCKUP_VILLA in shorts:
            if "THERMAL AND MOISTURE" in up:
                return 3, "Mock-up villa roofing / waterproofing"
            if "MANHOLES AND CHAMBERS" in up:
                return 12, "Mock-up villa plot manholes/chambers"
            return None, ""
        if "JOINT" in leaf:
            return 4, ""
        if "REINFORCEMENT" in up:
            return 0, "Rebar (cut, bend & fix) BOQ items"
        if "SECTION C - CONCRETE" in up:
            if "SHUTTERING" in up:
                return 1, "Formwork / shuttering"
            return 1, "Stairs (all-in)" if "STAIRS" in up else "Poured concrete"
        if "MASONRY" in up:
            return 2, "Block walls"
        if "THERMAL AND MOISTURE" in up:
            return 3, "Waterproofing / insulation to substructure"
        if "TERMITE" in up or "TERMITE" in leaf:
            return 7, ""
        if "SITE PREPARATION" in up:
            return 5, "Removal of debris / vegetation"
        if any(k in up for k in ("EXCAVATION", "DISPOSAL", "FILLING", "EARTHWORKS")):
            return 6, ""
        if "FENCING" in up and "CONCRETE FOUNDATION" in leaf:
            return 1, "Boundary-wall foundation (verify scope)"
        if "FENCING" in up:
            return 2, "Boundary wall (verify scope)"
        if ("ROLLED ASPHALT" in up or "ASPHALTIC" in up or "WET MIX" in up
                or "PRIME COAT" in leaf or "TACK COAT" in leaf):
            return 8, ""
        if "KERBS" in up:
            return 9, ""
        if "MARKING" in up:
            return 10, ""
        if "STORM DRAINAGE SYSTEM" in up:
            return 11, "Stormwater pipework (GRP, large bore)"
        if "PIPEWORK" in leaf or "PERFORATED CORRUGATED" in leaf:
            return 11, "Other underground pipework (uPVC/HDPE) - testing scope, verify"
        if "MANHOLE" in leaf or "MANHOLES" in up or "CLEANOUT" in leaf or "VALVE CHAMBER" in leaf:
            if "TELECOM" in leaf or "SECURITY" in leaf or "PULL BOX" in leaf:
                return 13, "Telecom/security manholes"
            return 12, ""
        if "DUCT" in leaf or "DUCTS" in up:
            return 13, ""
        return None, ""

    return R, {r["rsrc_id"]: classify(r["rsrc_id"]) for r in t["RSRC"]}


# ----------------------------------------------------------------- workbook
F = "Arial"
HDR = PatternFill("solid", fgColor="1F3864")
HF = Font(name=F, bold=True, color="FFFFFF")
BF = Font(name=F, size=10)
BOLD = Font(name=F, bold=True, size=10)
BLUE = Font(name=F, size=10, color="0000FF")
_thin = Side(style="thin", color="BFBFBF")
BD = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
NUM = '#,##0;(#,##0);"-"'


def header(ws, row, titles, height=None):
    for j, h in enumerate(titles, 1):
        c = ws.cell(row, j, h)
        c.font, c.fill, c.border = HF, HDR, BD
        c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    if height:
        ws.row_dimensions[row].height = height


def build_workbook(t, rows, R, MAP, months, out, source_name):
    W = {w["wbs_id"]: w for w in t["PROJWBS"]}
    T = {x["task_id"]: x for x in t["TASK"]}
    proj = t.get("PROJECT", [{}])[0]
    mlabel = [dt.date(y, m, 1).strftime("%b-%Y") for y, m in months]
    period = f"{mlabel[0]} to {mlabel[-1]}"
    nm = len(months)

    def wpath(w):
        p = []
        while w in W and W[w]["proj_node_flag"] != "Y":
            p.append(W[w]["wbs_name"])
            w = W[w]["parent_wbs_id"]
        p = p[::-1]
        if p and p[0] == "Construction":
            p = p[1:]
        return " > ".join(p)

    det, budget, first, last = [], collections.defaultdict(float), {}, {}
    for a, d in rows:
        k, sub = MAP[a["rsrc_id"]]
        if k is None:
            continue
        budget[k] += float(a["target_cost"] or 0)
        s, e = P(a["target_start_date"]), P(a["target_end_date"])
        first[k] = min(first.get(k, s), s)
        last[k] = max(last.get(k, e), e)
        v = [d.get(m, 0) for m in months]
        if sum(v) <= 0.005:
            continue
        tk, r = T[a["task_id"]], R[a["rsrc_id"]]
        det.append([PACKAGES[k], sub, tk["task_code"], tk["task_name"], wpath(tk["wbs_id"]),
                    r["rsrc_short_name"], r["rsrc_name"], s, e, float(a["target_cost"] or 0)]
                   + [round(x, 2) for x in v])
    det.sort(key=lambda x: (PACKAGES.index(x[0]), x[7], x[2]))

    # detail columns: A..J fixed, then one per month, then total
    mcols = [L(11 + j) for j in range(nm)]
    tcol = L(11 + nm)
    n = len(det) + 1

    wb = Workbook()
    # ---------------- Summary
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = (f"{proj.get('proj_short_name', 'Project')} - Planned Value (PV / BCWS) "
                f"by Subcontract Package, {period}")
    ws["A1"].font = Font(name=F, bold=True, size=13)
    ws["A2"] = f"القيمة المخططة (Planned Value) المحملة على أنشطة مقاولي الباطن - من البرنامج الزمني (Baseline) - {period}"
    ws["A2"].font = Font(name=F, size=11, color="404040")
    ws["A3"] = (f"Source: {source_name}. Values = budgeted cost of resource assignments spread linearly over "
                "each assignment's working hours on the activity calendar. Currency: project currency as loaded in P6.")
    ws["A3"].font = Font(name=F, size=9, italic=True)
    H = (["#", "Subcontract Package"] + mlabel
         + [f"Total {period}", "Total Package Budget (whole project)", "% of Budget in period",
            "Package Planned Start", "Package Planned Finish", "No. of activity-assignments in period"])
    r0 = 5
    header(ws, r0, H, 45)
    cT, cB, cP, cS, cF, cN = (2 + nm + i for i in range(1, 7))
    for i, p in enumerate(PACKAGES):
        r = r0 + 1 + i
        ws.cell(r, 1, i + 1)
        ws.cell(r, 2, p)
        for j, col in enumerate(mcols):
            ws.cell(r, 3 + j, f"=SUMIFS('Activity Detail'!{col}$2:{col}${n},'Activity Detail'!$A$2:$A${n},$B{r})")
        ws.cell(r, cT, f"=SUM(C{r}:{L(2 + nm)}{r})")
        ws.cell(r, cB, round(budget.get(i, 0), 2)).font = BLUE
        ws.cell(r, cP, f"=IF({L(cB)}{r}=0,0,{L(cT)}{r}/{L(cB)}{r})")
        ws.cell(r, cS, first[i].date() if i in first else "n/a")
        ws.cell(r, cF, last[i].date() if i in last else "n/a")
        ws.cell(r, cN, f"=COUNTIFS('Activity Detail'!$A$2:$A${n},$B{r})")
    rt = r0 + 1 + len(PACKAGES)
    ws.cell(rt, 2, "TOTAL - listed packages")
    for j in range(3, cB + 1):
        ws.cell(rt, j, f"=SUM({L(j)}{r0 + 1}:{L(j)}{rt - 1})")
    ws.cell(rt, cP, f"=IF({L(cB)}{rt}=0,0,{L(cT)}{rt}/{L(cB)}{rt})")
    ws.cell(rt, cN, f"=SUM({L(cN)}{r0 + 1}:{L(cN)}{rt - 1})")
    for r in range(r0 + 1, rt + 1):
        for j in range(1, cN + 1):
            c = ws.cell(r, j)
            c.border = BD
            if not (j == cB and r < rt):
                c.font = BOLD if r == rt else BF
            if 3 <= j <= cB:
                c.number_format = NUM
            if j == cP:
                c.number_format = '0.0%;-0.0%;"-"'
            if j in (cS, cF):
                c.number_format = "dd-mmm-yyyy"
                c.alignment = Alignment(horizontal="center")
            if r == rt:
                c.fill = PatternFill("solid", fgColor="D9E1F2")
    if JOINTS not in budget:
        ws.cell(r0 + 1 + JOINTS, cB).comment = Comment(
            "No cost-loaded BOQ item for joints exists in the XER - package has no planned value.", "pv_by_subcontract.py")

    tot = collections.defaultdict(float)
    for a, d in rows:
        for k, v in d.items():
            tot[k] += v
    rc = rt + 2
    ws.cell(rc, 2, "Whole project planned value (all BOQ items incl. General Requirements & MEP)").font = BOLD
    for j, m in enumerate(months):
        c = ws.cell(rc, 3 + j, round(tot[m], 2))
        c.number_format, c.font = NUM, BLUE
    ws.cell(rc, cT, f"=SUM(C{rc}:{L(2 + nm)}{rc})").number_format = NUM
    ws.cell(rc + 1, 2, "Listed packages as % of whole-project PV").font = BF
    for j in range(3, cT + 1):
        c = ws.cell(rc + 1, j, f"=IF({L(j)}{rc}=0,0,{L(j)}{rt}/{L(j)}{rc})")
        c.number_format = "0.0%"
    notes = [
        "Notes / ملاحظات:",
        '1) STEEL CUTTING & BENDING = all "Reinforcement" BOQ items. CONCRETE S/C = poured concrete + formwork (shuttering) + stairs. '
        "Rebar value is shown ONCE (under Steel C&B) to avoid double counting; if the concrete S/C contract includes rebar fixing, add both rows.",
        "2) GRP PIPING row = stormwater pipework (GRP, large bore) + other underground pipework (uPVC sewer, HDPE water & subsurface drainage) "
        'because the package covers underground pipe testing. See "BOQ Breakdown" to separate them.',
        "3) MANHOLES row = stormwater, sewer and subsurface-drainage manholes, cleanouts, valve chambers, and the mock-up villa plot chambers.",
        "4) Boundary wall (Fencing): foundation mapped to Concrete S/C, wall to Blockwork S/C - verify against your subcontract scope.",
        "5) A package with zero in the period either has no cost-loaded BOQ item (Joints) or is planned to start later (see Planned Start).",
        "6) General Requirements (preliminaries), finishes and MEP of the mock-up villa are excluded because they are not in the package list.",
        "7) Blue numbers are values extracted from the XER; black numbers are formulas.",
    ]
    for i, s in enumerate(notes):
        ws.cell(rc + 3 + i, 1, s).font = Font(name=F, size=9, bold=(i == 0))
    for j, w in enumerate([5, 48] + [15] * nm + [17, 20, 11, 13, 13, 14], 1):
        ws.column_dimensions[L(j)].width = w
    ws.freeze_panes = "C6"

    # ---------------- Activity Detail
    wd = wb.create_sheet("Activity Detail")
    header(wd, 1, ["Subcontract Package", "Scope element", "Activity ID", "Activity Name", "WBS Path (location)",
                   "BOQ Resource ID", "BOQ Item", "Activity-Resource Start", "Activity-Resource Finish",
                   "Assignment Budget (total)"] + mlabel + [f"Total {period}"], 32)
    for i, rw in enumerate(det, 2):
        for j, v in enumerate(rw, 1):
            wd.cell(i, j, v).font = BF
        for j in range(10, 11 + nm):
            wd.cell(i, j).number_format = NUM
        c = wd.cell(i, 11 + nm, f"=SUM({mcols[0]}{i}:{mcols[-1]}{i})")
        c.number_format, c.font = NUM, BF
        wd.cell(i, 8).number_format = wd.cell(i, 9).number_format = "dd-mmm-yyyy"
    for j, w in enumerate([38, 30, 26, 34, 60, 14, 45, 13, 13, 15] + [14] * nm + [15], 1):
        wd.column_dimensions[L(j)].width = w
    wd.freeze_panes = "E2"
    wd.auto_filter.ref = f"A1:{tcol}{n}"

    # ---------------- BOQ Breakdown
    wq = wb.create_sheet("BOQ Breakdown")
    keys = sorted({(rw[0], rw[1], rw[5], rw[6]) for rw in det}, key=lambda k: (PACKAGES.index(k[0]), k[1], k[2]))
    header(wq, 1, ["Subcontract Package", "Scope element", "BOQ Resource ID", "BOQ Item"] + mlabel + [f"Total {period}"])
    for i, k in enumerate(keys, 2):
        for j, v in enumerate(k, 1):
            wq.cell(i, j, v).font = BF
        for j, col in enumerate(mcols):
            c = wq.cell(i, 5 + j, f"=SUMIFS('Activity Detail'!{col}$2:{col}${n},'Activity Detail'!$A$2:$A${n},$A{i},"
                                  f"'Activity Detail'!$F$2:$F${n},$C{i},'Activity Detail'!$B$2:$B${n},$B{i})")
            c.number_format, c.font = NUM, BF
        c = wq.cell(i, 5 + nm, f"=SUM(E{i}:{L(4 + nm)}{i})")
        c.number_format, c.font = NUM, BF
    for j, w in enumerate([40, 34, 15, 60] + [15] * nm + [16], 1):
        wq.column_dimensions[L(j)].width = w
    wq.freeze_panes = "E2"
    wq.auto_filter.ref = f"A1:{L(5 + nm)}{len(keys) + 1}"

    # ---------------- Monthly Profile
    wm = wb.create_sheet("Monthly Profile")
    allm = sorted(tot)
    prof = collections.defaultdict(lambda: collections.defaultdict(float))
    for a, d in rows:
        k = MAP[a["rsrc_id"]][0]
        if k is not None:
            for m, v in d.items():
                prof[k][m] += v
    wm.cell(1, 1, "Planned value per month - whole baseline (values extracted from XER)").font = Font(name=F, bold=True, size=11)
    header(wm, 2, ["Subcontract Package"] + [dt.date(*m, 1).strftime("%b-%Y") for m in allm] + ["Total"])
    for j, m in enumerate(allm, 2):
        if m in months:
            wm.cell(2, j).fill = PatternFill("solid", fgColor="C00000")
    for i, p in enumerate(PACKAGES):
        r = 3 + i
        wm.cell(r, 1, p).font = BF
        for j, m in enumerate(allm, 2):
            c = wm.cell(r, j, round(prof[i].get(m, 0), 2))
            c.number_format, c.font = NUM, BLUE
        c = wm.cell(r, len(allm) + 2, f"=SUM(B{r}:{L(len(allm) + 1)}{r})")
        c.number_format, c.font = NUM, BOLD
    wm.column_dimensions["A"].width = 46
    for j in range(2, len(allm) + 3):
        wm.column_dimensions[L(j)].width = 13
    wm.freeze_panes = "B3"

    wb.calculation.fullCalcOnLoad = True  # Excel recalculates formulas on open
    wb.save(out)
    return det, budget, tot


# --------------------------------------------------------------------- main
def month_range(a, b):
    y, m = map(int, a.split("-"))
    y2, m2 = map(int, b.split("-"))
    out = []
    while (y, m) <= (y2, m2):
        out.append((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("xer")
    ap.add_argument("-o", "--out", default="DP03_PV_Subcontract_Packages.xlsx")
    ap.add_argument("--from", dest="start", default="2026-09", help="first reporting month YYYY-MM")
    ap.add_argument("--to", dest="end", default="2026-12", help="last reporting month YYYY-MM")
    args = ap.parse_args(argv)

    months = month_range(args.start, args.end)
    t = read_xer(args.xer)
    rows, checked, mismatched = spread(t)
    R, MAP = build_mapper(t)
    det, budget, tot = build_workbook(t, rows, R, MAP, months, args.out, args.xer.split("/")[-1])

    # ---- checks (printed; non-zero exit if the spread does not reconcile)
    budget_all = sum(float(a["target_cost"] or 0) for a in t["TASKRSRC"])
    spread_all = sum(tot.values())
    print(f"activities={len(t['TASK'])} assignments={len(t['TASKRSRC'])} detail rows={len(det)}")
    print(f"budget={budget_all:,.2f} spread={spread_all:,.2f}")
    print(f"hours check: {checked - mismatched}/{checked} assignments match P6 qty/rate hours")
    print("PV by package:", "  ".join(dt.date(*m, 1).strftime("%b-%Y") for m in months))
    for k, p in enumerate(PACKAGES):
        v = [sum(r[10 + j] for r in det if r[0] == p) for j in range(len(months))]
        print(f"  {p[:44]:44} " + " ".join(f"{x:>15,.0f}" for x in v))
    print(f"wrote {args.out}")
    if abs(budget_all - spread_all) > max(1.0, 1e-6 * budget_all):
        sys.exit("ERROR: monthly spread does not reconcile to total budget")


if __name__ == "__main__":
    main()
