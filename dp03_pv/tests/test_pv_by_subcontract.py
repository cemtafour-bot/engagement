"""Smoke test on a tiny synthetic XER.  Run:  python3 -m pytest dp03_pv/tests  (or python3 this_file)."""
import os
import sys
import tempfile

from openpyxl import load_workbook

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import pv_by_subcontract as pv  # noqa: E402

# 6-day week (Sat-Thu, Friday off), 08:00-18:00; holiday on 2026-10-06 (serial 46301)
CAL = ("(0||CalendarData()(  (0||DaysOfWeek()(    (0||1()(      (0||0(s|08:00|f|18:00)())))"
       "    (0||2()(      (0||0(s|08:00|f|18:00)())))    (0||3()(      (0||0(s|08:00|f|18:00)())))"
       "    (0||4()(      (0||0(s|08:00|f|18:00)())))    (0||5()(      (0||0(s|08:00|f|18:00)())))"
       "    (0||6()())    (0||7()(      (0||0(s|08:00|f|18:00)())))))  (0||VIEW(ShowTotal|N)())"
       "  (0||Exceptions()(    (0||0(d|46301)())))")

TABLES = {
    "PROJECT": (["proj_id", "proj_short_name"], [["1", "TEST-PRJ"]]),
    "CALENDAR": (["clndr_id", "clndr_name", "clndr_data"], [["10", "6WD", CAL]]),
    "PROJWBS": (["wbs_id", "parent_wbs_id", "wbs_name", "proj_node_flag"],
                [["1", "", "Root", "Y"], ["2", "1", "Construction", "N"], ["3", "2", "Plex 01", "N"]]),
    "RSRC": (["rsrc_id", "parent_rsrc_id", "rsrc_short_name", "rsrc_name"],
             [["100", "", "BOQ", "BOQ"],
              ["101", "100", "SC", "SECTION C - CONCRETE"],
              ["102", "101", "RF", "Reinforcement"],
              ["103", "102", "RF-1", "High yield bars"],
              ["104", "101", "PC", "In-situ concrete"],
              ["105", "104", "PC-1", "Grade 40 slab"],
              ["106", "100", "GR", "R-1163"],
              ["107", "100", "R-1163", "General Requirements"],
              ["108", "107", "GR-1", "Site admin"]]),
    "TASK": (["task_id", "task_code", "task_name", "wbs_id", "clndr_id"],
             [["1", "A100", "Slab pour", "3", "10"], ["2", "A200", "Admin", "3", "10"]]),
    "TASKRSRC": (["task_id", "rsrc_id", "target_cost", "target_start_date", "target_end_date",
                  "target_qty", "target_qty_per_hr"],
                 [  # 2026-09-29 08:00 .. 2026-10-08 18:00
                     ["1", "103", "1000", "2026-09-29 08:00", "2026-10-08 18:00", "", ""],
                     ["1", "105", "500", "2026-09-29 08:00", "2026-10-08 18:00", "", ""],
                     ["2", "108", "300", "2026-09-01 08:00", "2026-12-31 18:00", "", ""]]),
}


def write_xer(path):
    with open(path, "w", encoding="latin-1", newline="") as f:
        f.write("ERMHDR\t24.12\r\n")
        for name, (fields, rows) in TABLES.items():
            f.write(f"%T\t{name}\r\n%F\t" + "\t".join(fields) + "\r\n")
            for r in rows:
                f.write("%R\t" + "\t".join(r) + "\r\n")
        f.write("%E\r\n")


def test_end_to_end():
    d = tempfile.mkdtemp()
    xer, out = os.path.join(d, "s.xer"), os.path.join(d, "o.xlsx")
    write_xer(xer)
    pv.main([xer, "-o", out])

    # Working days 29-Sep..08-Oct: Sep 29,30 (Tue,Wed) = 2 days; Oct 1,3,4,5,7,8 = 6 days
    # (Oct 2 Fri off, Oct 6 holiday). So 2/8 of cost in Sep, 6/8 in Oct.
    wb = load_workbook(out)
    det = list(wb["Activity Detail"].iter_rows(min_row=2, values_only=True))
    rebar = [r for r in det if r[5] == "RF-1"][0]
    conc = [r for r in det if r[5] == "PC-1"][0]
    assert rebar[0] == pv.PACKAGES[0] and conc[0] == pv.PACKAGES[1]
    assert abs(rebar[10] - 250) < 0.01 and abs(rebar[11] - 750) < 0.01
    assert abs(conc[10] - 125) < 0.01 and abs(conc[11] - 375) < 0.01
    assert not [r for r in det if r[5] == "GR-1"], "general requirements must be excluded"
    assert set(wb.sheetnames) == {"Summary", "Activity Detail", "BOQ Breakdown", "Monthly Profile"}


if __name__ == "__main__":
    test_end_to_end()
    print("OK")
