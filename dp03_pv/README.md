# DP03 W-BL-2: planned value by subcontract package

`pv_by_subcontract.py` reads a Primavera P6 XER and writes an Excel workbook with the
planned value (PV / BCWS) carried by each of the 14 subcontract packages, month by month.

## Input
- The P6 baseline export `DP03_W-BL-2_final.xer` (exported 2026-09-27; 6,702 activities,
  20,458 cost-loaded resource assignments, about 7.158B total). It is not committed here
  (`*.xer` is ignored); pass its path on the command line.

## Run
```
pip install openpyxl
python3 dp03_pv/pv_by_subcontract.py path/to/DP03_W-BL-2_final.xer \
    -o reports/DP03_PV_Subcontract_Packages_Sep-Dec-2026.xlsx --from 2026-09 --to 2026-12
python3 dp03_pv/tests/test_pv_by_subcontract.py   # smoke test on a synthetic XER
```
The script prints a reconciliation (spread total vs. budget, and how many assignments'
calendar hours match P6's qty / qty-per-hour) and exits non-zero if the spread does not
add back to the budget.

## Method
1. **Spread.** Each `TASKRSRC.target_cost` is spread linearly over the assignment's working
   hours between `target_start_date` and `target_end_date`, using the activity calendar's
   weekly pattern and holiday exceptions. Zero-duration assignments are booked in their start month.
2. **Map.** Each BOQ resource is mapped to a package by its position in the resource tree
   (see `build_mapper`): Reinforcement goes to Steel C&B; poured concrete, formwork and stairs
   go to Concrete; Masonry goes to Blockwork; and so on. General Requirements (R-1163) and the
   mock-up villa finishes and MEP are excluded.
3. **Report.** Monthly PV is summed per package for the reporting window.

## Output workbook
| Sheet | Content |
|---|---|
| Summary | PV per package per month (SUMIFS formulas over the detail), package budget, % in window, planned start/finish |
| Activity Detail | one row per activity × BOQ assignment with PV in the window, with Activity ID and WBS location |
| BOQ Breakdown | PV per BOQ item inside each package |
| Monthly Profile | PV per package for every month of the baseline |

Formulas are set to recalculate when the file is opened in Excel.

## Mapping assumptions to review
- Rebar is counted once, under Steel Cutting & Bending. If the concrete subcontract includes rebar fixing, add both rows.
- The GRP Piping row also holds uPVC and HDPE underground pipework (pipe testing scope).
- Boundary wall: foundation goes to Concrete, wall to Blockwork.
- Joints has no cost-loaded BOQ item, so it is zero. Asphalt, curbstone and road marking start after Dec-2026.

## Reference result (Sep–Dec 2026, from the run on 2026-09-28)
| Package | Sep | Oct | Nov | Dec |
|---|---:|---:|---:|---:|
| Steel Cutting & Bending | 47,214,761 | 48,319,171 | 41,427,704 | 34,483,292 |
| Concrete | 90,901,675 | 100,851,251 | 81,774,153 | 64,352,250 |
| Blockwork | 2,415,765 | 1,756,920 | 1,327,672 | 17,831,812 |
| Insulation | 765,424 | 2,242,324 | 7,525,822 | 7,564,129 |
| Site Clearance | 1,078,789 | 598,975 | 383,898 | 349,500 |
| Earthwork | 20,688,392 | 13,910,014 | 12,969,667 | 13,326,193 |
| Anti-Termite | 1,669,073 | 970,222 | 623,138 | 430,505 |
| GRP & Underground Piping | 0 | 0 | 31,103,151 | 31,350,227 |
| Manholes / Covers | 621,139 | 6,054,411 | 9,822,796 | 17,989,154 |
| Ductbank | 0 | 0 | 0 | 16,644 |
| **Total (14 packages)** | | | | **714,710,012** (4 months) |
