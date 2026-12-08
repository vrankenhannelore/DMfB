"""Step 0 of case E: collects all inputs (cases A-D and the case tables) in the input sheets of Case_E.xlsx.

Run:  python bouw_inputs.py
"""
import os
import re

import openpyxl

from case_e import BLAD, DAGNAAM, DEPTS, INPUT_BLADEN, PARAM_LABELS
from excel_export import DEC2, EUR, PCT0, VET, blad_kop, breedtes, kopje, tabel

HIER = os.path.dirname(os.path.abspath(__file__))
BRON = os.path.join(HIER, "bronbestanden")
DOEL = os.path.join(HIER, "Case_E.xlsx")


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


def main():
    ex = openpyxl.load_workbook(os.path.join(BRON, "Tables_exhibits.xlsx"), data_only=True)
    abc = openpyxl.load_workbook(os.path.join(BRON, "Case_ABC_met_Scenario6_EWMA.xlsx"), data_only=True)
    cd = openpyxl.load_workbook(os.path.join(BRON, "case_D.xlsx"), data_only=True)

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
    r = blad_kop(ws, "Inputs from cases A-D", "Results of our earlier cases that case E builds on.")

    c_ov = abc["C_Overzicht"]
    r0 = zoek_rij(c_ov, "Staffing requirement (nurses per 3-hour block")
    blokken = [c_ov.cell(r0 + 1, k).value for k in range(2, 10)]
    vraag = [[c_ov.cell(r0 + 2 + i, 1).value] + [c_ov.cell(r0 + 2 + i, k).value for k in range(2, 11)] for i in range(4)]
    r = kopje(ws, r, "Case A: nurses needed per 3-hour block (peak day, service level 66%)")
    r = tabel(ws, r, ["Department"] + blokken + ["Nurse hours per day"], vraag, fmt=[None] + [DEC2] * 8 + ["#,##0"])

    b_ov = abc["B_Overzicht"]
    rb = zoek_rij(b_ov, "Voorgesteld budget 2026")
    budget = {d: round(b_ov.cell(rb, 2 + i).value, 2) for i, d in enumerate(DEPTS)}
    r = kopje(ws, r, "Case B: budget 2026 (service level 60%)")
    r = tabel(ws, r, ["Department", "Budget 2026"], [[d, budget[d]] for d in DEPTS], fmt=[None, EUR])

    rc = zoek_rij(c_ov, "Recommended: mix")
    minbez = {c_ov.cell(rc + 2 + i, 1).value: [c_ov.cell(rc + 2 + i, k).value for k in (2, 3, 4)] for i in range(4)}
    r = kopje(ws, r, "Case C: minimum nurses per shift (Early 06-15, Late 15-21, Night 21-06)")
    r = tabel(ws, r, ["Department", "Early", "Late", "Night"], [[d] + minbez[d] for d in DEPTS])

    vraag_c = {}
    for d in DEPTS:
        cw = abc[f"C_Dept_{d}_9h"]
        rn = zoek_rij(cw, "Nurses")
        blok = [cw.cell(rn, k).value for k in range(2, 10)]
        vraag_c[d] = [max(blok[2:5]), max(blok[5:7]), max(blok[7], blok[0], blok[1])]
        for v, m in zip(vraag_c[d], minbez[d]):
            assert -(-v // 1) == m or abs(v - m) < 1e-9, f"unrounded demand case C {d} ({v}) does not match minimum {m}"
    r = kopje(ws, r, "Case C: demand per shift before rounding (peak day)")
    r = tabel(ws, r, ["Department", "Early", "Late", "Night"], [[d] + vraag_c[d] for d in DEPTS], fmt=[None] + [DEC2] * 3)

    ba = openpyxl.load_workbook(os.path.join(BRON, "Buffer_analyse.xlsx"), data_only=True)["Buf_Vraag"]
    rk = zoek_rij(ba, "Dept")
    gem, sl = {}, {}
    DI = {"Early": 0, "Late": 1, "Night": 2}
    rr = rk + 1
    while ba.cell(rr, 1).value in DEPTS:
        d, s_ = ba.cell(rr, 1).value, DI[ba.cell(rr, 4).value]
        gem.setdefault(d, [0.0] * 3)
        sl.setdefault(d, [0.0] * 3)
        gem[d][s_] = max(gem[d][s_], ba.cell(rr, 8).value / 100)
        sl[d][s_] = max(sl[d][s_], ba.cell(rr, 13).value / 100)
        rr += 1
    for d in DEPTS:
        assert all(abs(a - b) < 1e-6 for a, b in zip(sl[d], vraag_c[d])), f"Buf_Vraag does not match case C ({d})"
    vraag_gem = gem
    r = kopje(ws, r, "Average demand per shift (service level 50%, peak day)")
    r = tabel(ws, r, ["Department", "Early", "Late", "Night"], [[d] + vraag_gem[d] for d in DEPTS], fmt=[None] + [DEC2] * 3)

    di = cd["D_Inputs"]
    buffer = di.cell(zoek_rij(di, "Availability buffer"), 2).value
    rr = zoek_rij(di, "Required nurses after buffer")
    cycbez = {di.cell(rr + 2 + i, 1).value: [di.cell(rr + 2 + i, k).value for k in (2, 3, 4)] for i in range(4)}
    r = kopje(ws, r, "Case D: nurses per shift in the cyclic roster (minimum x 1.25, rounded twice)")
    r = tabel(ws, r, ["Department", "Early", "Late", "Night"], [[d] + cycbez[d] for d in DEPTS])
    bd = cd["D_Budget_2step"]
    s1 = [[bd.cell(rr, k).value for k in range(4, 10)] for rr in range(1, bd.max_row + 1) if bd.cell(rr, 1).value == "S1"]
    r = kopje(ws, r, "Case D: roster lines with policy S1 (5 days on, 2 days off)")
    tabel(ws, r, ["Department", "Lines", "Type 1", "Type 2", "Cost per week", "Cost per year"], s1,
          fmt=[None, "0", "0", "0", EUR, EUR])

    ws = wb.create_sheet(BLAD["param"])
    breedtes(ws, [40, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12])
    r = blad_kop(ws, "Parameters", "Values in column B can be changed; run case_e.py again afterwards.")
    r = kopje(ws, r, "Shifts (case C, scenario 6)")
    r_shift = r
    r = tabel(ws, r, ["Shift", "Start", "End", "Length (h)", "Paid hours", "FTE per 5-day line"],
              [["Early", "06:00", "15:00", 9, 8, None], ["Late", "15:00", "21:00", 6, 6, None],
               ["Night", "21:00", "06:00", 9, 8, None]], fmt=[None, None, None, "0", "0", DEC2])

    r = kopje(ws, r, "Nurses per shift")
    r_bez = r
    rows = [[d] + minbez[d] + [None] * 3 + vraag_c[d] + vraag_gem[d] for d in DEPTS]
    r = tabel(ws, r, ["Department", "Minimum Early", "Minimum Late", "Minimum Night", "Cyclic roster Early",
                      "Cyclic roster Late", "Cyclic roster Night", "Demand Early", "Demand Late", "Demand Night",
                      "Average demand Early", "Average demand Late", "Average demand Night"], rows,
              fmt=[None, "0", "0", "0", "0", "0", "0"] + [DEC2] * 6)

    par = [
        ("buffer", buffer, "Case D", PCT0),
        ("eenmaal_afronden", 1, "Own choice: round up only at the end", "0"),
        ("t1_min_rooster", 1, "Case, chapter 5", "0"),
        ("t1_min_cyclisch", None, "Case D: 1 x (1 + buffer), rounded up", "0"),
        ("dagen_op", 5, "Case D, policy S1", "0"),
        ("identiek_weekend", 0, "Case D, policy S1", "0"),
        ("horizon_dagen", 28, "Table 9.20", "0"),
        ("max_werkdagen_week", 6, "Case, section 6.2", "0"),
        ("max_opeenvolgend", 6, "Course template", "0"),
        ("uren_per_fte_week", 40, "Full-time contract", "0"),
        ("weken_per_jaar", 52, "Case D", "0"),
        ("weekendfactor", 1.35, "Table 9.16", DEC2),
        ("factor_6u", None, "Paid hours Late / Early", DEC2),
        ("loon_late9u_T1", None, "Table 9.16", EUR),
        ("loon_late9u_T2", None, "Table 9.16", EUR),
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
    for i in range(4):
        rr = r_bez + 1 + i
        for k in range(3):
            minimum, vraag_kol = "BCD"[k], "HIJ"[k]
            ws.cell(rr, 5 + k, f"=ROUNDUP(IF({ref['eenmaal_afronden']}=1,{vraag_kol}{rr},{minimum}{rr})*(1+{ref['buffer']}),0)")
    ws[ref["t1_min_cyclisch"].replace("$", "")] = f"=ROUNDUP({ref['t1_min_rooster']}*(1+{ref['buffer']}),0)"
    ws[ref["factor_6u"].replace("$", "")] = f"=E{r_shift + 2}/E{r_shift + 1}"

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
    ws[ref["loon_late9u_T1"].replace("$", "")] = loon[(1, "Late")][0]
    ws[ref["loon_late9u_T2"].replace("$", "")] = loon[(2, "Late")][0]
    for (typ, naam), (wk, we) in loon.items():
        assert abs(we - 1.35 * wk) < 1e-6, f"weekend factor does not hold for {typ} {naam}"
    r = kopje(ws, r, "Wages per shift (table 9.16)")
    r0 = r
    lrows = [[typ, s, loon[(typ, s)][0] if s != "Late" else None, None] for typ in (1, 2) for s in ("Early", "Late", "Night")]
    r = tabel(ws, r, ["Nurse type", "Shift", "Weekday", "Weekend"], lrows, fmt=["0", None, EUR, EUR])
    for i, (typ, s, _, _) in enumerate(lrows):
        rr = r0 + 1 + i
        if s == "Late":
            ws.cell(rr, 3).value = f"={ref['loon_late9u_T' + str(typ)]}*{ref['factor_6u']}"
        ws.cell(rr, 4, f"=C{rr}*{ref['weekendfactor']}")

    r = kopje(ws, r, "Budget (case B)")
    r = tabel(ws, r, ["Department", "Budget 2026 (EUR)"], [[d, budget[d]] for d in DEPTS], fmt=[None, EUR])

    r = kopje(ws, r, "Penalty weights (table 9.18)")
    gew = [("W_tekort", 100, "Table 9.18"), ("W_voorkeur", 1, "Table 9.18 (score 1-9)"),
           ("W_overbezetting", 20, "Table 9.18"), ("W_cyclisch", 1, "Own choice ('to be decided')"),
           ("W_eerlijkheid", 5, "Table 9.18")]
    r = tabel(ws, r, ["Weight", "Value", "Source"], [[PARAM_LABELS[k], v, b] for k, v, b in gew], fmt=[None, "0"])

    r = kopje(ws, r, "Assignment of nurses to lines (Giano, section 6.4)")
    gia = [("P_kan_niet", 10, "Case example"), ("P_geen_voorkeur", 5, "Case example"), ("P_dag", 1, "Case: small penalty"),
           ("drempel", 10, "Own choice"), ("P_substitutie", 3, "Own choice"), ("voorkeur_nieuw", 5, "Case: indifferent")]
    r = tabel(ws, r, ["Parameter", "Value", "Source"], [[PARAM_LABELS[k], v, b] for k, v, b in gia], fmt=[None, "0"])

    r = kopje(ws, r, "Model settings")
    fb = [("buffer_rooster", 0, "Feedback: no buffer in the monthly roster", PCT0),
          ("herorient_diensten", 3, "Own choice: 3 shifts of 8 hours", "0"),
          ("herorient_productiviteit", 0.5, "Gnanlet & Gilland (2014)", PCT0),
          ("herorient_begeleiding", 0.25, "Own choice: guided by a type 1 colleague", PCT0),
          ("float_productiviteit", 0.75, "Prepared for case F (not used yet)", PCT0),
          ("max_floating", 0.02, "Feedback: about 2%", PCT0),
          ("overuren_factor", 1, "Own choice", DEC2),
          ("mip_gap", 0.005, "Feedback: 0.5%", "0.0%"),
          ("ilp_tijdslimiet", 0, "Own choice", "0"),
          ("sa_iteraties", 2000000, "Own choice", "#,##0"),
          ("sa_T0", 20, "Own choice", "0.0"),
          ("sa_Teind", 0.05, "Own choice", DEC2),
          ("sweep_runs", 500, "Feedback: many rosters", "0"),
          ("sweep_dept", "A", "Pilot department", None)]
    r0 = r
    tabel(ws, r, ["Parameter", "Value", "Source"], [[PARAM_LABELS[k], v, b] for k, v, b, _ in fb])
    for i, (_, _, _, f) in enumerate(fb):
        if f:
            ws.cell(r0 + 1 + i, 2).number_format = f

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

    wb.calculation.fullCalcOnLoad = True
    wb.save(DOEL)
    print("Input sheets written to", DOEL)


if __name__ == "__main__":
    main()
