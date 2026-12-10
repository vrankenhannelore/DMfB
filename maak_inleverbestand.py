"""Builds the final submission workbook in the layout of the course template.

Result: Case_E_inleverbestand.xlsx =
  1. the 16 sheets of the course template (Case A-D output, Case E preferences, constraints and monthly rosters),
     filled by case_e.py (schrijf_inleverbestand), unchanged;
  2. only the sheets of Case_E.xlsx with extra analyses that the template has no place for
     (assumptions, inputs A-D, parameters, literature buffers, E0-E9).
Left out because the template already holds the same information or because it is a summary only:
  Overview, Nurses (case table 9.17) and Preferences (= 'Case E Preferences DepX Output').

Also writes Case_E_input_template.xlsx: ONLY the 16 template sheets, in the course's own file
(same format, nothing added), for the "Case E Output" folder that the course simulator reads.

Runs on the saved results, so the model is NOT solved again:
    python maak_inleverbestand.py
case_e.py also calls this step at the end of every run.
"""
import os
import sys
from copy import copy

import openpyxl
from openpyxl.chart import Reference

HIER = os.path.dirname(os.path.abspath(__file__))
CASE_E = os.path.join(HIER, "Case_E.xlsx")
INLEVER = os.path.join(HIER, "Case_E_inleverbestand.xlsx")
# Course template as filled by the group (cases A-C), so the format is exactly the course's own.
SJABLOON_BRON = os.path.join(HIER, "bronbestanden", "Case_E_input_ingevuld.xlsx")
SJABLOON = os.path.join(HIER, "Case_E_input_template.xlsx")

WEGLATEN = ("Overview", "Nurses", "Preferences")
EXTRA_VOLGORDE = ("Assumptions", "Inputs A-D", "Parameters", "Literature buffers", "E0 Current roster",
                  "E1-E2 Lines and budget", "E3 Assignment", "E4 Rosters", "E5-E6 Methods", "E7 Trade-offs",
                  "E8 Demand", "E9 Sensitivity")


def kopieer_blad(bron, doel_wb, naam):
    """Copies values, styles, column widths, row heights and merged cells of one sheet to another workbook."""
    ws = doel_wb.create_sheet(naam)
    for row in bron.iter_rows():
        for c in row:
            if c.value is None and not c.has_style:
                continue
            n = ws.cell(c.row, c.column, c.value)
            if c.has_style:
                n.font, n.border, n.fill = copy(c.font), copy(c.border), copy(c.fill)
                n.number_format, n.protection, n.alignment = c.number_format, copy(c.protection), copy(c.alignment)
    for k, dim in bron.column_dimensions.items():
        ws.column_dimensions[k].width = dim.width
        ws.column_dimensions[k].hidden = dim.hidden
    for k, dim in bron.row_dimensions.items():
        if dim.height:
            ws.row_dimensions[k].height = dim.height
    for m in bron.merged_cells.ranges:
        ws.merge_cells(str(m))
    ws.freeze_panes = bron.freeze_panes
    ws.sheet_properties.tabColor = bron.sheet_properties.tabColor
    return ws


def _tabel_rijen(ws, kopkolA, kopkolB):
    """First and last data row of the table whose header row has these texts in columns A and B."""
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 1).value == kopkolA and ws.cell(r, 2).value == kopkolB:
            eind = r
            while ws.cell(eind + 1, 1).value not in (None, ""):
                eind += 1
            return r + 1, eind
    return None


def e7_grafieken(ws):
    """openpyxl does not keep charts when it opens a file: draw the three E7 charts again from the sheet itself."""
    from excel_export import BLAUW, BLAUW_LICHT, NUM, ORANJE_HEX, PCT0, as_grenzen, scatter
    alt = _tabel_rijen(ws, "Direction", "Roster")
    par = _tabel_rijen(ws, "Roster", "Cost (4 weeks)")
    alle = _tabel_rijen(ws, "Roster", "Pareto-efficient")
    if not (alt and par and alle):
        print("  (E7 charts not drawn: tables not found)")
        return
    aa, ab = alt
    r_grafiek = ab + 2
    while str(ws.cell(ab, 1).value).startswith("Base roster"):
        ab -= 1
    (pa, pb), (a, b) = par, alle
    ALLE = {"kost": 7, "boven_min": 10, "vt": 12, "afstand_pct": 14}
    PAR = {"kost": 2, "boven_min": 4, "vt": 5, "afstand_pct": 6}
    ALT = {"kost": 3, "boven_min": 7, "vt": 8, "afstand_pct": 10}

    def reeksen(x, y):
        return [("All rosters", Reference(ws, min_col=ALLE[x], min_row=a, max_row=b),
                 Reference(ws, min_col=ALLE[y], min_row=a, max_row=b), BLAUW_LICHT, 3),
                ("Pareto-efficient", Reference(ws, min_col=PAR[x], min_row=pa, max_row=pb),
                 Reference(ws, min_col=PAR[y], min_row=pa, max_row=pb), BLAUW, 5),
                ("Directions", Reference(ws, min_col=ALT[x], min_row=aa, max_row=ab),
                 Reference(ws, min_col=ALT[y], min_row=aa, max_row=ab), ORANJE_HEX, 7)]

    def G(k):
        return as_grenzen([ws.cell(r, ALLE[k]).value for r in range(a, b + 1)])
    kost = "Personnel cost per 4 weeks"
    scatter(ws, "Cost vs nurse satisfaction", "Nurse satisfaction (points)", kost, reeksen("vt", "kost"),
            f"A{r_grafiek}", xgr=G("vt"), ygr=G("kost"), xfmt=NUM)
    scatter(ws, "Cost vs patient satisfaction", "Nurse shifts above the minimum", kost,
            reeksen("boven_min", "kost"), f"H{r_grafiek}", xgr=G("boven_min"), ygr=G("kost"), xfmt="0")
    scatter(ws, "Cost vs distance to cyclic roster", "Distance to cyclic roster", kost,
            reeksen("afstand_pct", "kost"), f"A{r_grafiek + 19}", xgr=G("afstand_pct"), ygr=G("kost"), xfmt=PCT0)


def maak(case_e=CASE_E, inlever=INLEVER, doel=INLEVER):
    sjabloon = openpyxl.load_workbook(inlever)
    bladen = [n for n in sjabloon.sheetnames if n.startswith("Case ") and n.endswith(" Output")]  # also on a rerun
    wb = openpyxl.load_workbook(case_e)
    for naam in WEGLATEN:
        if naam in wb.sheetnames:
            del wb[naam]
    for naam in bladen:
        kopieer_blad(sjabloon[naam], wb, naam)
    volgorde = list(bladen) + [n for n in EXTRA_VOLGORDE if n in wb.sheetnames]
    volgorde += [n for n in wb.sheetnames if n not in volgorde]
    wb._sheets = [wb[n] for n in volgorde]
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == volgorde[0]
    if "E7 Trade-offs" in wb.sheetnames:
        e7_grafieken(wb["E7 Trade-offs"])
    wb.calculation.fullCalcOnLoad = True
    wb.save(doel)
    print(f"  Submission file: {doel} ({len(bladen)} template sheets + "
          f"{len(volgorde) - len(bladen)} sheets with extra analyses)")
    return doel


def maak_sjabloon(inlever=INLEVER, bron=SJABLOON_BRON, doel=SJABLOON):
    """Template-only file: the course template with the values of the 16 template sheets of the submission file."""
    vol = openpyxl.load_workbook(inlever)
    wb = openpyxl.load_workbook(bron)
    for ws in wb.worksheets:
        if ws.title not in vol.sheetnames:
            raise ValueError(f"sheet '{ws.title}' of the template is missing in {inlever}")
        v = vol[ws.title]
        for r in range(1, max(ws.max_row, v.max_row) + 1):
            for k in range(1, max(ws.max_column, v.max_column) + 1):
                waarde = v.cell(r, k).value
                if ws.cell(r, k).value != waarde:
                    ws.cell(r, k).value = waarde
    wb.save(doel)
    print(f"  Template-only file: {doel} ({len(wb.sheetnames)} sheets)")
    return doel


if __name__ == "__main__":
    try:
        maak()
        maak_sjabloon()
    except (ValueError, FileNotFoundError, PermissionError) as fout:
        print("ERROR:", fout)
        sys.exit(1)
