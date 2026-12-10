"""Step 0 of case E: collects all inputs (cases A-D, the case tables and the literature-based buffers) in the input sheets of Case_E.xlsx.

Run:  python bouw_inputs.py
"""
import os
import re
import subprocess
import tempfile

import openpyxl
from openpyxl.styles import PatternFill

from case_e import (BLAD, DAGNAAM, DEPTS, INPUT_BLADEN, LIT_BRON, LIT_KOP_BRON, LIT_KOP_EIS, LIT_KOP_PAR, LIT_KOP_SAM,
                    PARAM_LABELS, SHIFT_NAAM)
from excel_export import DEC, DEC2, EUR, PCT, PCT0, VET, blad_kop, breedtes, kopje, tabel

HIER = os.path.dirname(os.path.abspath(__file__))
BRON = os.path.join(HIER, "bronbestanden")
DOEL = os.path.join(HIER, "Case_E.xlsx")
GEEL = PatternFill("solid", fgColor="FFF2CC")


def zoek_rij(ws, tekst, kolom=1):
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, kolom).value
        if isinstance(v, str) and v.strip().startswith(tekst):
            return r
    raise ValueError(f"'{tekst}' not found on sheet {ws.title}")


def vertaal_stipulatie(tekst):
    """Contract stipulation (table 9.17) -> model flags. 'No ...' and 'Only ...' are hard rules, 'Preference ...' is a wish."""
    t = (tekst or "").strip().lower()
    out = dict(kan_E=1, kan_L=1, kan_N=1, geen_weekend=0, voorkeur_dienst="", dagen_vrij="", dagen_werk="")
    vrij, werk = [], []
    if t in ("", "/"):
        return out
    if "no early" in t:
        out["kan_E"] = 0
    if "only late" in t:
        out["kan_E"] = 0
        out["kan_N"] = 0
        out["voorkeur_dienst"] = "Late"
    if "no weekend" in t:
        out["geen_weekend"] = 1
    if "preference for night" in t:
        out["voorkeur_dienst"] = "Night"
    if "preference for early" in t:
        out["voorkeur_dienst"] = "Early"
    if "preference for late" in t:
        out["voorkeur_dienst"] = "Late"
    if "weekend day off" in t:
        vrij += ["Sat", "Sun"]
    if "weekend day on" in t:
        werk += ["Sat", "Sun"]
    namen = dict(monday="Mon", tuesday="Tue", wednesday="Wed", thursday="Thu", friday="Fri")
    for deel in re.split(r",", t):
        gevonden = [afk for eng, afk in namen.items() if eng in deel]
        if "day off" in deel:
            vrij += gevonden
        elif "day on" in deel:
            werk += gevonden
    out["dagen_vrij"] = ", ".join(dict.fromkeys(vrij))
    out["dagen_werk"] = ", ".join(dict.fromkeys(werk))
    return out


def bron_abcd():
    """Newest version of the case A-D workbook (Case_ABCD.xlsx, CURRENTCase_ABCD.xlsx or Case_ABCD_v2_fixesC.xlsx, also as a '(1)' copy)."""
    kandidaten = [f for f in os.listdir(BRON)
                  if re.fullmatch(r"(Case_ABCD|CURRENTCase_ABCD|Case_ABCD_v2_fixesC)( \(\d+\))?\.xlsx", f)]
    if not kandidaten:
        raise FileNotFoundError(f"Case_ABCD.xlsx not found in {BRON}.")
    return os.path.join(BRON, max(kandidaten, key=lambda f: os.path.getmtime(os.path.join(BRON, f))))


def zonder_cache(wv, wf):
    """Number of formulas in the workbook that were saved without a calculated value."""
    return sum(1 for ws in wf for rij in ws.iter_rows() for c in rij
               if isinstance(c.value, str) and c.value.startswith("=") and wv[ws.title][c.coordinate].value is None)


def herbereken(pad):
    """Lets Excel recalculate a copy of the file (the source itself is opened read-only and not changed)."""
    kopie = os.path.join(tempfile.mkdtemp(), "herberekend.xlsx")
    script = ("$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false; "
              f"try {{ $w = $x.Workbooks.Open('{pad}', 0, $true); $x.CalculateFull(); "
              f"$w.SaveCopyAs('{kopie}'); $w.Close($false) }} finally {{ $x.Quit() }}")
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script], check=True,
                   capture_output=True, timeout=300)
    if not os.path.exists(kopie):
        raise RuntimeError(f"Excel could not recalculate {pad}; open it in Excel, save it and run again.")
    return kopie


def lees_literatuur():
    """Reads the literature-based buffers (README, Parameters, Requirements, Sources) from the source file."""
    if not os.path.exists(LIT_BRON):
        raise FileNotFoundError(f"{LIT_BRON} not found.")
    wv = openpyxl.load_workbook(LIT_BRON, data_only=True)
    wf = openpyxl.load_workbook(LIT_BRON)
    if zonder_cache(wv, wf):
        print(f"{os.path.basename(LIT_BRON)} was saved without calculated values: recalculating a copy with Excel")
        wv = openpyxl.load_workbook(herbereken(LIT_BRON), data_only=True)
        if zonder_cache(wv, wf):
            raise RuntimeError(f"{LIT_BRON} still has formulas without values after recalculation.")
    pv, pf = wv["Parameters"], wf["Parameters"]
    par = []
    for r in range(1, pv.max_row + 1):
        pid = pv.cell(r, 1).value
        if isinstance(pid, str) and re.fullmatch(r"P\d+", pid.strip()):
            vulling = pf.cell(r, 3).fill
            geel = bool(vulling.fill_type) and str(vulling.fgColor.rgb).upper().endswith("FFF2CC")
            formule = pf.cell(r, 3).value
            par.append(dict(id=pid.strip(), label=pv.cell(r, 2).value, waarde=pv.cell(r, 3).value,
                            eenheid=pv.cell(r, 4).value, bron=pv.cell(r, 5).value, noot=pv.cell(r, 6).value,
                            geel=geel, formule=formule if isinstance(formule, str) and formule.startswith("=") else None))
    rq = wv["Requirements"]
    kol = {}
    for r in range(1, 10):
        for c in range(1, rq.max_column + 1):
            v = rq.cell(r, c).value
            if isinstance(v, str):
                kol.setdefault(v.strip(), (r, c))
    def k(start):
        for naam, (_, c) in kol.items():
            if naam.startswith(start):
                return c
        raise ValueError(f"Column '{start}' not found on sheet Requirements of {LIT_BRON}")
    c_dept, c_shift, c_uren, c_piek = k("Dept"), k("Shift"), k("Hours"), k("Raw demand, peak day")
    c_n, c_p, c_q, c_x = k("MINIMUM COVERAGE"), k("SCHEDULED per shift"), k("LINES"), k("Min. type-1 lines")
    c_d = k("Case D scheduled")
    eis = []
    for r in range(1, rq.max_row + 1):
        d, s = rq.cell(r, c_dept).value, rq.cell(r, c_shift).value
        if d in DEPTS and s in SHIFT_NAAM and isinstance(rq.cell(r, c_uren).value, (int, float)):
            eis.append(dict(dept=d, shift=s, uren=rq.cell(r, c_uren).value, piek=rq.cell(r, c_piek).value,
                            case_d=rq.cell(r, c_d).value, N=rq.cell(r, c_n).value, P=rq.cell(r, c_p).value,
                            Q=rq.cell(r, c_q).value, X=rq.cell(r, c_x).value))
    assert len(eis) == 12, f"expected 12 rows (4 departments x 3 shifts) on sheet Requirements, found {len(eis)}"
    rs = next(r for r in range(1, rq.max_row + 1)
              if any(rq.cell(r, c).value == "Lines, Case D" for c in range(1, rq.max_column + 1)))
    cs = next(c for c in range(1, rq.max_column + 1) if rq.cell(rs, c).value == "Lines, Case D")
    lijnen_d = {rq.cell(r, 1).value: rq.cell(r, cs).value for r in range(rs + 1, rs + 5)}
    bronnen = []
    sv = wv["Sources"]
    for r in range(1, sv.max_row + 1):
        code = sv.cell(r, 1).value
        if isinstance(code, str) and re.fullmatch(r"S\d+", code.strip()):
            bronnen.append([code.strip()] + [sv.cell(r, c).value for c in (2, 3, 4)])
    versie = wv["README"]["A2"].value
    return dict(par=par, eis=eis, lijnen_d=lijnen_d, bronnen=bronnen, versie=versie)


def schrijf_literatuur(wb, lit, loon_916, t1_ref):
    """Sheet 'Literature buffers': parameters P1-P32 (yellow = may be changed), the requirements N, P, Q and X as
    working Excel formulas, a summary per department against the budget, and the sources S1-S14."""
    ws = wb.create_sheet(BLAD["lit"])
    breedtes(ws, [8, 46, 13, 11, 11, 11, 10, 10, 11, 11, 10, 11, 10, 11, 11, 11, 10, 10, 10, 10])
    r = blad_kop(ws, "Literature-based buffers (case E only)",
                 f"Source: bronbestanden/{os.path.basename(LIT_BRON)} ({lit['versie']}). Yellow cells may be changed for "
                 "sensitivity; run case_e.py again afterwards. The codes [S#] refer to the sources at the bottom.")
    ws.cell(3, 1, "Replaces the 25% buffer of case D and the rounding of case C. Cases A-D are not changed.")
    r = kopje(ws, r, LIT_KOP_PAR)
    r0 = r
    rows = []
    for p in lit["par"]:
        waarde = p["waarde"]
        noot = p["noot"]
        if p["id"] == "P10" and p["formule"]:
            noot = f"{noot} ({p['formule'][1:]})"
        rows.append([p["id"], p["label"], waarde, p["eenheid"], p["bron"], noot])
    r = tabel(ws, r, ["ID", "Parameter", "Value", "Unit", "Source", "Note"], rows)
    ref = {}
    for i, p in enumerate(lit["par"]):
        rr = r0 + 1 + i
        ref[p["id"]] = f"$C${rr}"
        c = ws.cell(rr, 3)
        if p["geel"]:
            c.fill = GEEL
        eenheid = str(p["eenheid"] or "")
        if eenheid.startswith("%"):
            c.number_format = "0.0%"
        elif "€" in eenheid:
            c.number_format = EUR
        elif p["id"] in ("P10", "P13"):
            c.number_format = "0.000"
    R = lambda pid: ref[pid]
    ws[R("P12").replace("$", "")] = (f"={R('P3')}/{R('P1')}+{R('P4')}/{R('P1')}+{R('P5')}+{R('P6')}*{R('P7')}"
                                     f"+{R('P8')}/{R('P2')}+{R('P10')}*{R('P11')}/{R('P1')}")
    ws[R("P13").replace("$", "")] = f"=1/(1-{R('P12')})"
    if "P31" in ref and "P32" in ref:
        ws[R("P31").replace("$", "")] = f"={R('P5')}+{R('P6')}*{R('P7')}"
        ws[R("P32").replace("$", "")] = (f"={R('P3')}/{R('P1')}+{R('P4')}/{R('P1')}+{R('P8')}/{R('P2')}"
                                         f"+{R('P10')}*{R('P11')}/{R('P1')}")
        for pid in ("P31", "P32"):
            ws[R(pid).replace("$", "")].number_format = "0.0%"

    r = kopje(ws, r, LIT_KOP_EIS)
    ws.cell(r - 1, 3, "Three roundings, each needed for whole people: N = ROUNDUP(M); P = ROUNDUP(N x absence factor); "
                      "Q = ROUNDUP(7 x P / 5); X = ROUNDUP(7 x ROUNDUP(1 x absence factor) / 5).")
    kop = ["Dept", "Shift", "Hours", "Raw demand, peak day (nurses)", "Risk: shift length", "Risk: time of day",
           "Fatigue factor", "Handover factor", "Required on duty M (fractional)", "Minimum present N",
           "Absence factor", "Scheduled per day P (coverage in the roster)", "Lines Q (5-day lines)",
           "Min. type-1 lines X", "Type-1 lines used = MAX(X, ROUND(P19 x Q))", "Case D scheduled per day",
           "Source file N", "Source file P", "Source file Q", "Source file X"]
    r0 = r
    rows = [[e["dept"], e["shift"], e["uren"], e["piek"]] + [None] * 11 + [e["case_d"], e["N"], e["P"], e["Q"], e["X"]]
            for e in lit["eis"]]
    r = tabel(ws, r, kop, rows + [[None, "Total"]],
              fmt=[None, None, "0", "0.000", "0.000", "0.000", "0.000", "0.000", "0.000", "0", "0.000", "0", "0", "0",
                   "0", "0", "0", "0", "0", "0"])
    for i in range(len(rows)):
        rr = r0 + 1 + i
        f = {
            5: f"=IF(C{rr}<=8,1,1+({R('P14')}-1)/2*(C{rr}-8))",
            6: f'=IF(B{rr}="Late",{R("P15")},IF(B{rr}="Night",{R("P16")},1))',
            7: f"=1+{R('P17')}*((E{rr}-1)+(F{rr}-1))",
            8: f"=C{rr}/(C{rr}-{R('P18')}/60)",
            9: f"=D{rr}*G{rr}*H{rr}",
            10: f"=ROUNDUP(I{rr},0)",
            11: f"={R('P13')}",
            12: f"=ROUNDUP(J{rr}*K{rr},0)",
            13: f"=ROUNDUP(7*L{rr}/5,0)",
            14: f"=ROUNDUP(7*ROUNDUP({t1_ref}*K{rr},0)/5,0)",
            15: f"=MAX(N{rr},ROUND({R('P19')}*M{rr},0))",
        }
        for c, v in f.items():
            ws.cell(rr, c, v)
    rt = r0 + 1 + len(rows)
    for c in (10, 12, 13, 14, 15, 16, 17, 18, 19, 20):
        kl = openpyxl.utils.get_column_letter(c)
        cel = ws.cell(rt, c, f"=SUM({kl}{r0 + 1}:{kl}{rt - 1})")
        cel.font = VET
        cel.number_format = "0"
    ws.cell(rt, 2).font = VET

    r = kopje(ws, r, LIT_KOP_SAM)
    r0s = r
    srows = []
    for i, d in enumerate(DEPTS):
        a, b = r0 + 1 + 3 * i, r0 + 3 + 3 * i
        e, l_, n = a, a + 1, a + 2
        kost = (f"=(M{e}*{R('P22')}+M{l_}*{R('P23')}+M{n}*{R('P24')})*({R('P19')}+(1-{R('P19')})*{R('P20')})"
                f"*5*(5+2*{R('P21')})/7*{R('P25')}")
        srows.append([d, f"=SUM(M{a}:M{b})", lit["lijnen_d"][d], None, f"=SUM(O{a}:O{b})", f"=SUM(J{a}:J{b})",
                      f"=SUM(L{a}:L{b})", kost, f"={R('P' + str(26 + i))}", None, None])
    r = tabel(ws, r, ["Dept", "Lines, literature", "Lines, Case D", "Difference", "Type-1 lines", "Minimum present per day (N)",
                      "Scheduled per day (P)", "Wage cost of the lines per year (€)", "Budget 2026, case B (€)",
                      "% of budget", "Budget left (€)"], srows + [["Total"]],
              fmt=[None, "0", "0", "0", "0", "0", "0", EUR, EUR, PCT, EUR])
    for i in range(len(DEPTS) + 1):
        rr = r0s + 1 + i
        if i == len(DEPTS):
            for c in (2, 3, 4, 5, 6, 7, 8, 9, 11):
                kl = openpyxl.utils.get_column_letter(c)
                reserve = f"+{R('P34')}" if (c == 9 and "P34" in ref) else ""  # total incl. central reserve
                cel = ws.cell(rr, c, f"=SUM({kl}{r0s + 1}:{kl}{rr - 1}){reserve}")
                cel.font = VET
                cel.number_format = ws.cell(rr - 1, c).number_format
            ws.cell(rr, 1).font = VET
        else:
            ws.cell(rr, 4, f"=B{rr}-C{rr}")
        ws.cell(rr, 10, f"=H{rr}/I{rr}").number_format = PCT
        ws.cell(rr, 11, f"=I{rr}-H{rr}").number_format = EUR
    ws.cell(r - 1, 1, "Wage cost of the lines = wage table 9.16 only (share of type 1 = P19, weekend premium P21), as in the "
                      "source file; the realistic roster cost of case E is on sheets E1-E2 and E5.")
    r += 1
    loon_lit = {s: next(p["waarde"] for p in lit["par"] if p["id"] == pid) for s, pid in (("Early", "P22"), ("Late", "P23"),
                                                                                       ("Night", "P24"))}
    ws.cell(r - 1, 1, "Check: type-1 wages P22-P24 = table 9.16 (Early, Late x 6/8 of a 9-hour Late, Night): "
                      + ", ".join(f"{s} {loon_lit[s]:.0f} / {loon_916[s]:.0f}" for s in loon_lit))
    r += 1
    r = kopje(ws, r, LIT_KOP_BRON)
    tabel(ws, r, ["Code", "Reference", "Used for", "Link"], lit["bronnen"])
    for rr in range(r + 1, r + 1 + len(lit["bronnen"])):
        ws.row_dimensions[rr].height = 30
        ws.cell(rr, 2).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
    return ws


def main():
    ex = openpyxl.load_workbook(os.path.join(BRON, "Tables_exhibits.xlsx"), data_only=True)
    abc = openpyxl.load_workbook(bron_abcd(), data_only=True)
    cd = abc
    lit = lees_literatuur()

    if os.path.exists(DOEL):
        wb = openpyxl.load_workbook(DOEL)
        for naam in list(wb.sheetnames):
            if naam.startswith("In_") or naam == "gegeven" or naam in INPUT_BLADEN:
                del wb[naam]
    else:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

    ws = wb.create_sheet(BLAD["herkomst"])
    breedtes(ws, [14, 12, 12, 12, 12, 12, 12, 12, 12, 14])
    r = blad_kop(ws, "Inputs from cases A-D",
                 "Results of our earlier cases. Case E uses the literature-based buffers of sheet "
                 f"'{BLAD['lit']}'; the case C and D tables below are only shown for comparison.")

    c_ov = abc["C_Overview"]
    r0 = zoek_rij(c_ov, "Staffing requirement (nurses per 3")
    blokken = [c_ov.cell(r0 + 1, k).value for k in range(2, 10)]
    vraag = [[c_ov.cell(r0 + 2 + i, 1).value] + [c_ov.cell(r0 + 2 + i, k).value for k in range(2, 11)] for i in range(4)]
    r = kopje(ws, r, "Case A: nurses needed per 3-hour block (peak day, service level 66%)")
    r = tabel(ws, r, ["Department"] + blokken + ["Nurse hours per day"], vraag, fmt=[None] + [DEC2] * 8 + ["#,##0"])

    b_ov = abc["B_Overview"]
    rb = zoek_rij(b_ov, "Proposed budget 2026")
    budget = {d: round(b_ov.cell(rb, 2 + i).value, 2) for i, d in enumerate(DEPTS)}
    r = kopje(ws, r, "Case B: proposed budget 2026 per department (66% need), used in case E as P26-P29; with the central reserve P34 the total is 60% with 90% certainty")
    r = tabel(ws, r, ["Department", "Budget 2026"], [[d, budget[d]] for d in DEPTS], fmt=[None, EUR])

    rc = zoek_rij(c_ov, "Recommended: mix")
    minbez = {c_ov.cell(rc + 2 + i, 1).value: [c_ov.cell(rc + 2 + i, k).value for k in (2, 3, 4)] for i in range(4)}
    r = kopje(ws, r, "Case C: minimum nurses per shift (Early 06-15, Late 15-21, Night 21-06), for comparison")
    r = tabel(ws, r, ["Department", "Early", "Late", "Night"], [[d] + minbez[d] for d in DEPTS])

    vraag_c = {}
    for d in DEPTS:
        cw = abc[f"C_Dept_{d}_9h"]
        rn = zoek_rij(cw, "Nurses")
        blok = [cw.cell(rn, k).value for k in range(2, 10)]
        vraag_c[d] = [max(blok[2:5]), max(blok[5:7]), max(blok[7], blok[0], blok[1])]
        piek = [e["piek"] for e in lit["eis"] if e["dept"] == d]
        assert all(abs(a - b) < 1e-3 for a, b in zip(vraag_c[d], piek)), \
            f"peak demand of case C {d} ({vraag_c[d]}) does not match the literature file ({piek})"
    r = kopje(ws, r, "Case C: demand per shift before rounding (peak day) = raw demand of the literature-based buffers")
    r = tabel(ws, r, ["Department", "Early", "Late", "Night"], [[d] + vraag_c[d] for d in DEPTS], fmt=[None] + [DEC2] * 3)

    di = cd["D_Inputs"]
    rr = zoek_rij(di, "Required nurses after buffer")
    cycbez = {di.cell(rr + 2 + i, 1).value: [di.cell(rr + 2 + i, k).value for k in (2, 3, 4)] for i in range(4)}
    r = kopje(ws, r, "Case D: nurses per shift in the cyclic roster (minimum x 1.25, rounded twice), for comparison")
    r = tabel(ws, r, ["Department", "Early", "Late", "Night"], [[d] + cycbez[d] for d in DEPTS])
    bd = cd["D_Budget_2step"]
    s1 = [[bd.cell(rr, k).value for k in range(4, 10)] for rr in range(1, bd.max_row + 1) if bd.cell(rr, 1).value == "S1"]
    r = kopje(ws, r, "Case D: roster lines with policy S1 (5 days on, 2 days off), for comparison")
    tabel(ws, r, ["Department", "Lines", "Type 1", "Type 2", "Cost per week", "Cost per year"], s1,
          fmt=[None, "0", "0", "0", EUR, EUR])
    for rij in s1:
        assert rij[1] == lit["lijnen_d"][rij[0]], f"case D lines {rij[0]}: {rij[1]} in case D, {lit['lijnen_d'][rij[0]]} in the literature file"

    ws = wb.create_sheet(BLAD["param"])
    breedtes(ws, [40, 12, 12, 12, 12, 12, 12, 12, 12, 12])
    r = blad_kop(ws, "Parameters", "Values in column B can be changed; run case_e.py again afterwards. "
                                   f"Staffing, wages and budget are on sheet '{BLAD['lit']}'.")
    r = kopje(ws, r, "Shifts (case C, scenario 6)")
    r_shift = r
    r = tabel(ws, r, ["Shift", "Start", "End", "Length (h)", "Paid hours", "FTE per 5-day line"],
              [["Early", "06:00", "15:00", 9, 8, None], ["Late", "15:00", "21:00", 6, 6, None],
               ["Night", "21:00", "06:00", 9, 8, None]], fmt=[None, None, None, "0", "0", DEC2])

    par = [
        ("t1_min_rooster", 1, "Case p. 19: at least one type 1 nurse on every shift, every day", "0"),
        ("dagen_op", 5, "Case D, policy S1", "0"),
        ("identiek_weekend", 0, "Case D, policy S1", "0"),
        ("horizon_dagen", 28, "Table 9.20", "0"),
        ("max_werkdagen_week", 6, "Case, section 6.2", "0"),
        ("max_opeenvolgend", 6, "Course template", "0"),
        ("rooster_marge", 1, "Group decision 9 Dec: lines and hires on P; the monthly roster plans N + the absence "
                             "that is not yet blocked in it (sheet 'Literature buffers', P31-P32)", "0"),
        ("uren_per_fte_week", 40, "Full-time contract", "0"),
        ("weken_per_jaar", 52, "Case D", "0"),
    ]
    r = kopje(ws, r, "General parameters")
    r0 = r
    r = tabel(ws, r, ["Parameter", "Value", "Source"], [[PARAM_LABELS[k], v, bron] for k, v, bron, _ in par])
    ref = {}
    for i, (k, _, _, f) in enumerate(par):
        ref[k] = f"$B${r0 + 1 + i}"
        ws.cell(r0 + 1 + i, 2).number_format = f
    for i in range(3):
        ws.cell(r_shift + 1 + i, 6, f"=E{r_shift + 1 + i}*{ref['dagen_op']}/{ref['uren_per_fte_week']}")

    w = ex["Exhibit 4"]
    rt = zoek_rij(w, "Table 9.16")
    loon = {}
    for rr in range(rt + 1, rt + 20):
        t = w.cell(rr, 1).value or ""
        s = w.cell(rr, 2).value
        if t.startswith("Type 1"):
            typ = 1
        elif t.startswith("Type 2"):
            typ = 2
        if s and "9-hr" in s:
            loon[(typ, s.split()[0])] = (w.cell(rr, 3).value, w.cell(rr, 4).value)
    loon_916 = {"Early": loon[(1, "Early")][0], "Late": loon[(1, "Late")][0] * 6 / 8, "Night": loon[(1, "Night")][0]}
    for s, pid in (("Early", "P22"), ("Late", "P23"), ("Night", "P24")):
        v = next(p["waarde"] for p in lit["par"] if p["id"] == pid)
        assert abs(v - loon_916[s]) < 1e-6, f"wage {s} type 1: {v} in the literature file, {loon_916[s]} in table 9.16"

    r = kopje(ws, r, "Penalty weights (table 9.18)")
    gew = [("W_tekort", 100, "Table 9.18"), ("W_onder_N", 1000, "Own choice: real shortage, avoided first"), ("W_voorkeur", 1, "Table 9.18 (score 1-9)"),
           ("W_overbezetting", 20, "Table 9.18"), ("W_cyclisch", 1, "Own choice ('to be decided')"),
           ("W_eerlijkheid", 5, "Table 9.18")]
    r = tabel(ws, r, ["Weight", "Value", "Source"], [[PARAM_LABELS[k], v, b] for k, v, b in gew], fmt=[None, "0"])

    r = kopje(ws, r, "Assignment of nurses to lines (Giano, section 6.4)")
    gia = [("P_kan_niet", 10, "Case example"), ("P_geen_voorkeur", 5, "Case example"), ("P_dag", 1, "Case: small penalty"),
           ("drempel", 10, "Own choice"), ("P_substitutie", 3, "Own choice"), ("voorkeur_nieuw", 5, "Case: indifferent")]
    r = tabel(ws, r, ["Parameter", "Value", "Source"], [[PARAM_LABELS[k], v, b] for k, v, b in gia], fmt=[None, "0"])

    r = kopje(ws, r, "Model settings")
    fb = [("herorient_diensten", 3, "Own choice: 3 shifts of 8 hours", "0"),
          ("herorient_productiviteit", 0.5, "Gnanlet & Gilland (2014)", PCT0),
          ("herorient_begeleiding", 0.25, "Own choice: guided by a type 1 colleague", PCT0),
          ("float_productiviteit", 0.75, "Used in case F (float unit, case_f.py), not in case E", PCT0),
          ("max_floating", 0.02, "Own choice: small floating pool (at most 2% of the nurses)", PCT0),
          ("overuren_factor", 1, "Own choice", DEC2),
          ("mip_gap", 0.005, "Own choice: gap of 0.5%", "0.0%"),
          ("ilp_tijdslimiet", 300, "Own choice: with the final staffing every department reaches the 0.5% gap within 300 s (0.14-0.41%, E9)", "0"),
          ("sa_iteraties", 2000000, "Own choice", "#,##0"),
          ("sa_T0", 20, "Own choice", "0.0"),
          ("sa_Teind", 0.05, "Own choice", DEC2),
          ("sweep_runs", 500, "Own choice: many rosters for a stable trade-off curve", "0"),
          ("sweep_dept", "A", "Pilot department", None)]
    r0 = r
    tabel(ws, r, ["Parameter", "Value", "Source"], [[PARAM_LABELS[k], v, b] for k, v, b, _ in fb])
    for i, (_, _, _, f) in enumerate(fb):
        if f:
            ws.cell(r0 + 1 + i, 2).number_format = f

    schrijf_literatuur(wb, lit, loon_916, f"'{BLAD['param']}'!{ref['t1_min_rooster']}")

    wsv = wb.create_sheet(BLAD["verpl"])
    breedtes(wsv, [12, 8, 11, 44, 20, 10, 10, 10, 10, 11, 14, 14] + [7] * 2)
    rv = blad_kop(wsv, "Nurses per department (table 9.17)",
                  "Contract stipulations translated for the model: 1 = yes, 0 = no.")
    wsp = wb.create_sheet(BLAD["pref"])
    breedtes(wsp, [12] + [3.5] * 140 + [11, 6])
    rp = blad_kop(wsp, "Preferences per department (table 9.20)",
                  "1 = strong preference, 5 = indifferent, 9 = strong aversion, 100 = leave. "
                  "E = Early, D = Day, L = Late, N = Night, F = free.")
    dag_kop = [f"{DAGNAAM[k // 2]} {'S1' if k % 2 == 0 else 'S2'}" for k in range(14)]
    for d in DEPTS:
        ch = ex[f"Department {d} - Nurse Char."]
        pr = ex[f"Department {d} - Preferences"]
        rows, oud_req = [], None
        for rij in ch.iter_rows(min_row=1, values_only=True):
            if rij[0] and str(rij[0]).startswith("30"):
                st = vertaal_stipulatie(rij[17])
                oud = "".join("1" if v == 1 else "." for v in rij[1:15])
                rows.append([rij[0], rij[16], rij[15], (rij[17] or "").strip(), oud,
                             st["kan_E"], st["kan_L"], st["kan_N"], st["geen_weekend"], st["voorkeur_dienst"],
                             st["dagen_vrij"], st["dagen_werk"]])
            if rij[0] == "Overall cyclical coverage requirements":
                oud_req = list(rij[1:15])
        rv = kopje(wsv, rv, f"Department {d}")
        rv = tabel(wsv, rv, ["Nurse ID", "Type", "Employment rate", "Contract stipulation",
                             "Current roster (Mon S1 to Sun S2)", "Can work Early", "Can work Late", "Can work Night",
                             "No weekend shifts", "Preferred shift", "Preferred days off", "Preferred days on"], rows,
                   fmt=[None, "0", "0%"])
        rv = kopje(wsv, rv, "Current cyclic coverage requirement (S1 = night 18-06, S2 = day 06-18)")
        rv = tabel(wsv, rv, dag_kop, [oud_req]) + 1

        rp = kopje(wsp, rp, f"Department {d}")
        kop1 = ["Nurse ID"] + [f"Day {dd}" if s == "E" else None for dd in range(1, 29) for s in "EDLNF"] + \
               ["Employment rate", "Type"]
        kop2 = [None] + [s for dd in range(1, 29) for s in "EDLNF"] + [None, None]
        prows = [list(rij[:143]) for rij in pr.iter_rows(min_row=1, values_only=True) if rij[0] and str(rij[0]).startswith("30")]
        for j, k in enumerate(kop1):
            wsp.cell(rp, 1 + j, k)
        rp = tabel(wsp, rp + 1, kop2, prows, fmt=[None] + [None] * 140 + ["0%", "0"])
        for j in range(len(kop1)):
            wsp.cell(rp - len(prows) - 3, 1 + j).font = VET

    for blad in wb.worksheets:
        blad.freeze_panes = None
    wb.calculation.fullCalcOnLoad = True
    wb.save(DOEL)
    print("Input sheets written to", DOEL)


if __name__ == "__main__":
    main()
