"""Writes the results of case_e.py to Case_E.xlsx (input sheets stay) and makes the PNG charts."""
import math
import os

import numpy as np
import openpyxl
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from case_e import (BLAD, DAGNAAM, DEPTS, F, INPUT_BLADEN, LIT_KOP_PAR, METHODEN, OPT, PARAM_LABELS, SHIFT_NAAM,
                    lijnkost_jaar, patroon_dagen, pool_kost)

TITEL = Font(name="Calibri", size=14, bold=True)
VET = Font(name="Calibri", size=11, bold=True)
LIJN = Border(bottom=Side(style="thin"))
KOP_UITLIJNING = Alignment(wrap_text=True, vertical="bottom")
MIDDEN = Alignment(horizontal="center")
LINKS_BOVEN = Alignment(wrap_text=True, vertical="top")
EUR = '€ #,##0'
EUR1 = '€ #,##0.0'
PCT = "0.0%"
PCT0 = "0%"
DEC = "0.0"
DEC2 = "0.00"
NUM = "#,##0"

M_CYC, M_VERT, M_AUTO, M_SA, M_ILP, M_ZA = METHODEN
NOOT_BUFFER = ("Below R = margin used, not a real shortage. The roster target R = N + a margin for sickness and for the leave that is not yet blocked in this month's roster (at most P); the lines and hires stay on P. A real shortage is a shift below the minimum present N.")
BLAUW_LICHT, BLAUW, ORANJE_HEX = "9DC8F7", "257DE0", "F47230"


def q(blad):
    return f"'{blad}'"


def breedtes(ws, w):
    for i, b in enumerate(w, start=1):
        ws.column_dimensions[get_column_letter(i)].width = b


def blad_kop(ws, titel, zin=None):
    ws.cell(1, 1, titel).font = TITEL
    if zin:
        ws.cell(2, 1, zin)
    return 4


def kopje(ws, rij, tekst):
    ws.cell(rij, 1, tekst).font = VET
    return rij + 1


def _kop_hoogte(ws, kolom, kop):
    regels = 1
    for j, k in enumerate(kop):
        if not k:
            continue
        b = ws.column_dimensions[get_column_letter(kolom + j)].width or 8.43
        regels = max(regels, sum(math.ceil(len(deel) / max(1.0, b - 1)) for deel in str(k).split("\n")))
    return 15 * regels


def tabel(ws, rij, kop, rijen, kolom=1, fmt=None):
    for j, k in enumerate(kop):
        c = ws.cell(rij, kolom + j, k)
        c.font = VET
        c.border = LIJN
        c.alignment = KOP_UITLIJNING
    h = _kop_hoogte(ws, kolom, kop)
    if h > 15:
        ws.row_dimensions[rij].height = h
    for i, r in enumerate(rijen, start=1):
        for j, v in enumerate(r):
            if isinstance(v, (np.integer, np.bool_)):
                v = int(v)
            elif isinstance(v, np.floating):
                v = float(v)
            c = ws.cell(rij + i, kolom + j, v)
            if fmt and j < len(fmt) and fmt[j]:
                c.number_format = fmt[j]
    return rij + len(rijen) + 2


def lijn_tekst(p, dagen_op=5):
    dg = sorted(patroon_dagen(p, dagen_op), key=lambda w: (w - p) % 7)
    return f"{DAGNAAM[dg[0]]}-{DAGNAAM[dg[-1]]}"


def kies_aanbevolen(V, d):
    return M_ILP if (d, M_ILP) in V else M_AUTO


def schrijf_excel(res, pad):
    I = res["I"]
    wb = openpyxl.load_workbook(pad)
    for naam in list(wb.sheetnames):
        if naam not in INPUT_BLADEN:
            del wb[naam]
    V = res["verg"]

    par = wb[BLAD["param"]]
    P = q(BLAD["param"])

    def par_rij(label, kolom=1):
        for rr in range(1, par.max_row + 1):
            if par.cell(rr, kolom).value == label:
                return rr
        raise KeyError(label)
    r_shift = par_rij("Shift")
    UREN = {s: f"{P}!$E${r_shift + 1 + s}" for s in (0, 1, 2)}
    FTE = {s: f"{P}!$F${r_shift + 1 + s}" for s in (0, 1, 2)}
    WEKEN = f"{P}!$B${par_rij(PARAM_LABELS['weken_per_jaar'])}"
    lit = wb[BLAD["lit"]]
    r_lit = next(rr for rr in range(1, lit.max_row + 1) if lit.cell(rr, 1).value == LIT_KOP_PAR)
    LITREF = {lit.cell(rr, 1).value: f"{q(BLAD['lit'])}!$C${rr}" for rr in range(r_lit + 2, r_lit + 40)
              if isinstance(lit.cell(rr, 1).value, str) and lit.cell(rr, 1).value.startswith("P")}
    BUDGET = {d: LITREF[f"P{26 + i}"] for i, d in enumerate(DEPTS)}
    RESERVE = f"+{LITREF['P34']}" if "P34" in LITREF else ""  # case B central reserve: only in the hospital total
    GEW = {k: f"{P}!$B${par_rij(PARAM_LABELS[k])}" for k in ("W_tekort", "W_onder_N", "W_voorkeur", "W_overbezetting", "W_cyclisch",
                                                             "W_eerlijkheid")}

    E5_METH = (M_CYC, M_VERT, M_AUTO, M_SA, M_ILP, M_ZA)
    E5_START = 4
    E5RIJ, rr = {}, E5_START + 1
    for d in DEPTS:
        for m in E5_METH:
            if (d, m) in V:
                E5RIJ[(d, m)] = rr
                rr += 1
    E5KOL = ["Department", "Method", "Penalty cost", "Penalty vs exact ILP", "Margin used (nurses below roster target R)",
             "Shortage of type 1", "Shifts below R", "Shifts below N (real shortage)", "Nurses missing below N",
             "Overstaffing (nurses above roster target R)", "Coverage ratio",
             "Total aversion", "Average aversion per day", "Nurse satisfaction (points)", "Fairness (shifts off target)",
             "Max. deviation from target hours", "Unused hours", "Distance to cyclic roster", "Changed days",
             "Extra working days", "Removed working days", "Other shift", "Nurses without change",
             "Distance in staffing", "Shifts worked", "Contract wages (4 weeks)", "Allowances (4 weeks)",
             "Overtime (4 weeks)", "Personnel cost (4 weeks)", "Personnel cost per year", "Budget (case B)",
             "Share of budget", "Cost of unused hours (4 weeks)", "Wages of shifts worked (4 weeks)"]
    KL = {k: get_column_letter(j + 1) for j, k in enumerate(E5KOL)}
    E5 = q(BLAD["e5"])

    ws = wb.create_sheet(BLAD["overzicht"], 0)
    breedtes(ws, [24, 11, 11, 11, 12, 12, 11, 11, 11, 12, 12, 12, 12, 11, 12, 12, 14, 11])
    r = blad_kop(ws, "Case E - Shift scheduling",
                 "Monthly rosters for the four departments of the M.-Mathilde hospital, with literature-based staffing "
                 f"(sheet '{BLAD['lit']}') instead of the 25% buffer of case D.")
    r = kopje(ws, r, "Key results per department (recommended roster = exact ILP)")
    rijen = []
    for d in DEPTS:
        t = res["toew"][d]
        nieuw = [n for n in t["actief"] if n["nieuw"]]
        ei = V[(d, kies_aanbevolen(V, d))]
        rijen.append([d, res["D"][d]["n"], sum(c["fte"] for c in t["comps"]), sum(n["rate"] for n in I["verpl"][d]),
                      len(t["in_"]), len(t["uit"]), len(nieuw), sum(n["rate"] for n in nieuw), len(t["pool"]),
                      None, None, None, None, ei["tekort"] + ei["tekort_t1"], ei["onder_N_diensten"], ei["onder_N_personen"],
                      ei["afstand_pct"], ei["uren_onbenut"], None, res["rooster"][d]["pool_jaar"], None, None])
    r0 = r
    r = tabel(ws, r, ["Department", "Roster lines", "FTE budget", "FTE current staff", "Transferred in",
                      "Transferred out", "New hires", "New hires (FTE)", "Floating pool", "Penalty vertical method",
                      "Penalty automatic", "Penalty simulated annealing", "Penalty exact ILP", "Margin used (below roster target R)",
                      "Shifts below N (real shortage)", "Nurses missing below N", "Distance to cyclic roster",
                      "Unused hours (4 weeks)", "Roster cost per year", "Floating pool cost per year",
                      "Personnel cost incl. pool per year", "Share of budget (incl. pool)"],
              rijen + [["Total"] + [None] * 21],
              fmt=[None, "0", DEC2, DEC2, "0", "0", "0", DEC2, "0", NUM, NUM, NUM, NUM, "0", "0", "0", PCT, NUM, EUR, EUR,
                   EUR, PCT])
    for i, d in enumerate(DEPTS):
        rr = r0 + 1 + i
        e5 = lambda m, k: f"{E5}!{KL[k]}{E5RIJ[(d, m)]}"
        ma = kies_aanbevolen(V, d)
        for kol, m in ((10, M_VERT), (11, M_AUTO), (12, M_SA), (13, ma)):
            ws.cell(rr, kol, f"={e5(m, 'Penalty cost')}")
        ws.cell(rr, 19, f"={e5(ma, 'Personnel cost per year')}")
        ws.cell(rr, 21, f"=S{rr}+T{rr}")
        ws.cell(rr, 22, f"=U{rr}/{BUDGET[d]}")
    rt = r0 + 1 + len(DEPTS)
    ws.cell(rt, 1).font = VET
    for kol in list(range(2, 17)) + [18, 19, 20, 21]:
        kl = get_column_letter(kol)
        c = ws.cell(rt, kol, f"=SUM({kl}{r0 + 1}:{kl}{rt - 1})")
        c.font = VET
        c.number_format = ws.cell(rt - 1, kol).number_format
    ws.cell(rt, 22, f"=U{rt}/(SUM({','.join(BUDGET[d] for d in DEPTS)}){RESERVE})").number_format = PCT
    ws.cell(rt, 22).font = VET
    ws.cell(r - 1, 1, NOOT_BUFFER)
    r += 1
    pi = res["pool_info"]
    r = kopje(ws, r, "Floating pool")
    r = tabel(ws, r, ["Nurses in pool", "Current nurses", "Share", "Limit"],
              [[pi["pool"], pi["eigen_totaal"], pi["pct"], I["max_floating"]]], fmt=["0", "0", PCT, PCT0])
    if I.get("waarschuwingen"):
        r = kopje(ws, r, "Input warnings")
        r = tabel(ws, r, ["Warning"], [[w] for w in I["waarschuwingen"]])
    r = kopje(ws, r, "Sheets")
    stappen = [
        [BLAD["keuzes"], "Main assumptions and why we made them"],
        [BLAD["herkomst"], "Results of cases A-D used in case E"],
        [BLAD["param"], "Shifts, penalty weights and model settings"],
        [BLAD["lit"], "Literature-based buffers: parameters P1-P33, requirements N, P, Q, X, wages, budget and sources S1-S16"],
        [BLAD["verpl"], "Nurses per department with their contract rules (table 9.17)"],
        [BLAD["pref"], "Preference scores per nurse, day and shift (table 9.20)"],
        [BLAD["e0"], "Current 12-hour cyclic roster against its requirement"],
        [BLAD["e12"], "Roster lines (literature against case D), cost against budget and the FTE budget per line"],
        [BLAD["e3"], "Assignment of nurses to lines (Giano) and floating pool"],
        [BLAD["e4"], "Monthly rosters of 28 days per department and method"],
        [BLAD["e5"], "Comparison of the scheduling methods and other weight sets"],
        [BLAD["e7"], "Trade-off between cost, patient and nurse satisfaction"],
        [BLAD["e8"], "Shortages when demand or absence changes"],
        [BLAD["e9"], "Literature buffer scenarios and sensitivity of our own choices"],
    ]
    if not res.get("sweep"):
        stappen = [s for s in stappen if s[0] != BLAD["e7"]]
    r0 = r
    tabel(ws, r, ["Sheet", "Contents"], stappen)
    for i, (naam, _) in enumerate(stappen):
        c = ws.cell(r0 + 1 + i, 1)
        c.hyperlink = f"#{q(naam)}!A1"
        c.font = Font(name="Calibri", size=11, color="0563C1", underline="single")

    ws = wb.create_sheet(BLAD["keuzes"], 1)
    breedtes(ws, [5, 20, 70, 70])
    r = blad_kop(ws, "Assumptions", "Main modelling choices; all values can be changed on the Parameters sheet.")
    rows = keuzes(res)
    r0 = r
    tabel(ws, r, ["#", "Topic", "Assumption", "Reason"], rows)
    for rr in range(r0 + 1, r0 + 1 + len(rows)):
        for k in range(1, 5):
            ws.cell(rr, k).alignment = LINKS_BOVEN
        lengte = max(len(str(ws.cell(rr, k).value or "")) for k in (3, 4))
        ws.row_dimensions[rr].height = 15 * max(1, math.ceil(lengte / 75))

    ws = wb.create_sheet(BLAD["e0"])
    breedtes(ws, [18] + [8] * 14 + [8, 8, 8])
    r = blad_kop(ws, "E0 - Current cyclic roster",
                 "Current 12-hour roster against its coverage requirement (S1 = night 18-06, S2 = day 06-18).")
    kop = ["Nurses"] + [f"{DAGNAAM[k // 2]} {'S1' if k % 2 == 0 else 'S2'}" for k in range(14)] + ["Above", "Equal", "Below"]
    for d in DEPTS:
        o = res["oud"][d]
        r = kopje(ws, r, f"Department {d}")
        r0 = r
        r = tabel(ws, r, kop, [["Scheduled"] + o["gepland"], ["Required"] + o["eis"], ["Difference"] + [None] * 14,
                               ["Of which type 1"] + o["t1"]])
        for k in range(14):
            kl = get_column_letter(2 + k)
            ws.cell(r0 + 3, 2 + k, f"={kl}{r0 + 1}-{kl}{r0 + 2}")
        bereik = f"B{r0 + 3}:O{r0 + 3}"
        ws.cell(r0 + 1, 16, f'=COUNTIF({bereik},">0")')
        ws.cell(r0 + 1, 17, f'=COUNTIF({bereik},0)')
        ws.cell(r0 + 1, 18, f'=COUNTIF({bereik},"<0")')

    ws = wb.create_sheet(BLAD["e12"])
    breedtes(ws, [8, 8, 11, 8, 10, 10, 10, 12, 12, 10, 80])
    r = blad_kop(ws, "E1-E2 - Roster lines and FTE budget",
                 "Lines with literature-based buffers (policy S1: 5 days on, 2 days off) against case D, the cost against "
                 "the budget, and how Giano filled the FTE budget per type, shift and working days.")
    r = kopje(ws, r, "Literature-based staffing against case D, and wage cost against the budget of case B")
    r0 = r
    rows = []
    for d in DEPTS:
        e = I["eis"][d]
        ma = kies_aanbevolen(V, d)
        rows.append([d, I["lijnen_case_d"][d], res["D"][d]["n"], None, res["D"][d]["t1"], "/".join(map(str, e["N"])),
                     "/".join(map(str, e["P"])), len([n for n in res["toew"][d]["actief"] if n["nieuw"]]),
                     len(res["toew"][d]["pool"]), lijnkost_jaar(I, I["eis"], d),
                     f"={E5}!{KL['Personnel cost per year']}{E5RIJ[(d, ma)]}", res["rooster"][d]["pool_jaar"], None,
                     f"={BUDGET[d]}", None, None, None])
    r = tabel(ws, r, ["Dept", "Lines case D", "Lines literature", "Difference", "Type-1 lines",
                      "Present N (E/L/N)", "Scheduled P (E/L/N)", "New hires", "Floating pool",
                      "Wage cost of the lines per year", "Roster cost per year (E5, exact ILP)", "Floating pool cost per year",
                      "Roster + pool cost per year", "Budget 2026 (case B)", "Lines: % of budget",
                      "Roster + pool: % of budget", "Roster + pool: budget left"], rows + [["Total"]],
              fmt=[None, "0", "0", "0", "0", None, None, "0", "0", EUR, EUR, EUR, EUR, EUR, PCT, PCT, EUR])
    for i in range(len(DEPTS) + 1):
        rr = r0 + 1 + i
        if i == len(DEPTS):
            ws.cell(rr, 1).font = VET
            for k in (2, 3, 4, 5, 8, 9, 10, 11, 12, 14):
                kl = get_column_letter(k)
                c = ws.cell(rr, k, f"=SUM({kl}{r0 + 1}:{kl}{rr - 1})" + (RESERVE if k == 14 else ""))
                c.font = VET
                c.number_format = ws.cell(rr - 1, k).number_format
        else:
            ws.cell(rr, 4, f"=C{rr}-B{rr}")
        ws.cell(rr, 13, f"=K{rr}+L{rr}").number_format = EUR
        ws.cell(rr, 15, f"=J{rr}/N{rr}").number_format = PCT
        ws.cell(rr, 16, f"=M{rr}/N{rr}").number_format = PCT
        ws.cell(rr, 17, f"=N{rr}-M{rr}").number_format = EUR
    ws.cell(r - 1, 1, "Wage cost of the lines = wage table 9.16 with 25% type 1, as in the source file. Roster cost = "
                      "contract wages of everyone on the payroll + allowances, with the real employment rates (E5). The "
                      "floating pool is on the payroll too, so its contract wages are added.")
    r += 1
    rd = res.get("roosterdoel") or {}
    if rd:
        r = kopje(ws, r, "Roster target R of the monthly roster: N + margin for absence that is not yet in the roster")
        rows = [[d, "/".join(map(str, rd[d]["N"])), "/".join(map(str, rd[d]["P"])), "/".join(map(str, rd[d]["R"])),
                 rd[d]["onvoorzien"], rd[d]["planbaar"], rd[d]["zichtbaar"], None, None, int(I["lit"].get("P30") or 0)]
                for d in DEPTS]
        r0 = r
        r = tabel(ws, r, ["Dept", "Present N (E/L/N)", "Lines and hires on P (E/L/N)", "Roster target R (E/L/N)",
                          "Unplanned absence (P31)", "Plannable absence (P32)", "Leave already in the roster",
                          "Margin", "Roster factor 1/(1 - margin)", "Max. nights in a row (P30)"], rows,
                  fmt=[None, None, None, None, PCT, PCT, PCT, PCT, "0.000", "0"])
        for i in range(len(DEPTS)):
            rr = r0 + 1 + i
            ws.cell(rr, 8, f"=E{rr}+MAX(0,F{rr}-G{rr})").number_format = PCT
            ws.cell(rr, 9, f"=1/(1-H{rr})").number_format = "0.000"
        ws.cell(r - 1, 1, "R = MIN(P, MAX(N, ROUNDUP(N x roster factor))). P = N x 1/(1 - all absence) would count the leave "
                          "that is already blocked in this month's roster (100-scores) twice. Leave in the roster = leave hours "
                          "that the roster already takes out / contract hours (new hires: none yet). Group decision 9 Dec.")
        r += 1
    for d in DEPTS:
        t = res["toew"][d]
        r = kopje(ws, r, f"Department {d}")
        rows = []
        for c in t["comps"]:
            leden = [n for n in t["actief"] if n["comp"] is c]
            rows.append([c["t"], SHIFT_NAAM[c["s"]], lijn_tekst(c["p"]), c["lijnen"], c["fte"],
                         sum(n["rate"] for n in leden if n["stap"] == 1),
                         sum(n["rate"] for n in leden if n["stap"] == 2),
                         sum(n["rate"] for n in leden if n["stap"] == "2b"),
                         sum(n["rate"] for n in leden if n["stap"] == 3),
                         -c["rest"], ", ".join(n["id"] for n in leden)])
        r0 = r
        r = tabel(ws, r, ["Type", "Shift", "Working days", "Lines", "FTE budget", "Step 1 (FTE)", "Step 2 (FTE)",
                          "Step 2b transfers (FTE)", "Step 3 new hires (FTE)", "Surplus (FTE)", "Nurses"],
                  rows + [[None, "Total"]], fmt=["0", None, None, "0"] + [DEC2] * 6)
        for i, row in enumerate(rows):
            rr = r0 + 1 + i
            ws.cell(rr, 5, f"=D{rr}*{FTE[SHIFT_NAAM.index(row[1])]}")
            ws.cell(rr, 10, f"=F{rr}+G{rr}+H{rr}+I{rr}-E{rr}")
        rt = r0 + 1 + len(rows)
        ws.cell(rt, 2).font = VET
        for k in range(4, 11):
            kl = get_column_letter(k)
            c = ws.cell(rt, k, f"=SUM({kl}{r0 + 1}:{kl}{rt - 1})")
            c.font = VET
            c.number_format = "0" if k == 4 else DEC2

    ws = wb.create_sheet(BLAD["e3"])
    breedtes(ws, [12, 24, 12, 44, 10, 12, 11, 12, 26, 11, 14])
    r = blad_kop(ws, "E3 - Assignment of nurses to lines",
                 "Giano steps 1-3, with transfers between departments (step 2b) before new nurses are hired. "
                 f"Each transfer has a one-off reorientation cost: {int(I['herorient_diensten'])} shifts of 8 hours at "
                 f"{100 * I['herorient_productiviteit']:.0f}% productivity, {100 * I['herorient_begeleiding']:.0f}% "
                 "of each shift guided by a type 1 colleague.")
    sam = []
    for d in DEPTS:
        t = res["toew"][d]
        il = res["ilp_toew"][d]
        eigen = [n for n in t["actief"] if not n["nieuw"] and n["herkomst"] == d]
        sam.append([d, "Giano with transfers", len(eigen), sum(n["score"] for n in eigen),
                    sum(1 for n in eigen if n["stap"] == 2), len(t["in_"]), len(t["uit"]),
                    sum(n["rate"] for n in t["actief"] if n["nieuw"]), t["overschot"], len(t["pool"]),
                    t["herorient_kost"]])
        sam.append([d, "Exact model (benchmark)", il["n_toegewezen"], il["score"], il["subst"], None, None,
                    il["aanwerving_fte"], il["overschot_fte"], il["pool"], None])
    toew = res["toew"]
    sam.append(["Total", "Giano with transfers", None, None, None, sum(len(toew[d]["in_"]) for d in DEPTS),
                sum(len(toew[d]["uit"]) for d in DEPTS),
                sum(n["rate"] for d in DEPTS for n in toew[d]["actief"] if n["nieuw"]),
                sum(toew[d]["overschot"] for d in DEPTS), sum(len(toew[d]["pool"]) for d in DEPTS),
                res["pool_info"]["herorient_kost"]])
    r = kopje(ws, r, "Summary")
    r = tabel(ws, r, ["Department", "Method", "Own nurses placed", "Sum of preference scores", "Type 1 on type 2 line",
                      "Transferred in", "Transferred out", "New hires (FTE)", "Surplus (FTE)", "Floating pool",
                      "Reorientation cost (one-off)"], sam,
              fmt=[None, None, "0", "0", "0", "0", "0", DEC2, DEC2, "0", EUR])
    for c in ws[r - 2]:
        c.font = VET
    stap_naam = {1: "Step 1 (preference)", 2: "Step 2 (remaining lines)", 3: "Step 3 (new hire)"}
    for d in DEPTS:
        t = res["toew"][d]
        r = kopje(ws, r, f"Department {d}")
        rows = []
        for n in sorted(t["actief"], key=lambda n: n["id"]):
            p, s = n["lijn"]
            stap = stap_naam.get(n["stap"], f"Step 2b (transfer from {n['herkomst']})")
            rows.append([n["id"], n["type"], n["rate"], n["stip"] or "", SHIFT_NAAM[s], lijn_tekst(p), n["comp"]["t"],
                         n["score"], stap])
        r = tabel(ws, r, ["Nurse ID", "Type", "Employment rate", "Contract stipulation", "Shift", "Working days",
                          "Line type", "Preference score", "Step"], rows, fmt=[None, "0", PCT0, None, None, None, "0", "0"])
        if t["pool"]:
            r = kopje(ws, r, f"Department {d} - floating pool")
            r = tabel(ws, r, ["Nurse ID", "Type", "Employment rate", "Contract stipulation", "Average aversion"],
                      [[n["id"], n["type"], n["rate"], n["stip"] or "", n["gem_aversie"]] for n in t["pool"]],
                      fmt=[None, "0", PCT0, None, DEC])

    ws = wb.create_sheet(BLAD["e4"])
    breedtes(ws, [11, 6, 11, 10] + [4.5] * 28 + [7, 8, 8, 8, 9])
    r = blad_kop(ws, "E4 - Monthly rosters",
                 "28 days, day 1 = Monday. E = Early 06-15, L = Late 15-21, N = Night 21-06, lv = leave, "
                 "blank = day off; bold = changed from the cyclic roster.")
    titels = {M_ILP: "Exact ILP (recommended)", M_SA: "Simulated annealing", M_AUTO: "Automatic heuristic",
              M_VERT: "Vertical (current manual method)"}
    blokken = [(d, m) for d in DEPTS for m in (M_ILP, M_SA, M_AUTO, M_VERT) if m in res["rooster"][d]["uit"]]
    r = kopje(ws, r, "Contents")
    r_inhoud = r
    r = tabel(ws, r, ["Department", "Method"], [[d, titels[m]] for d, m in blokken]) + 1
    for k, (d, m) in enumerate(blokken):
        ro = res["rooster"][d]["ro"]
        R = res["rooster"][d]["uit"][m][0]
        c = ws.cell(r_inhoud + 1 + k, 2)
        c.hyperlink = f"#{q(BLAD['e4'])}!A{r}"
        c.font = Font(name="Calibri", size=11, color="0563C1", underline="single")
        r = kopje(ws, r, f"Department {d} - {titels[m]}")
        kop = ["Nurse ID", "Type", "Employment rate", "Line"] + [f"{dg + 1}\n{DAGNAAM[dg % 7]}" for dg in range(ro.H)] + \
              ["Hours", "Target hours", "Shifts", "Aversion", "Changed days"]
        rows = []
        for i, n in enumerate(ro.v):
            p, s = n["lijn"]
            rij = [n["id"], n["type"], n["rate"], f"{SHIFT_NAAM[s]} {lijn_tekst(p)}"]
            for dg in range(ro.H):
                o = int(R[i, dg])
                rij.append(OPT[o] if o != F else ("lv" if n["verlof"][dg] else None))
            rij += [None, float(ro.doel_uren[i]), None, float(np.take_along_axis(ro.pref[i], R[i][:, None], 1).sum()),
                    int(((R[i] != ro.cyc[i]) & ~ro.verlof[i]).sum())]
            rows.append(rij)
        r0 = r
        r = tabel(ws, r, kop, rows, fmt=[None, "0", PCT0, None] + [None] * ro.H + ["0", "0", "0", "0", "0"])
        for i in range(ro.N):
            rr = r0 + 1 + i
            for dg in range(ro.H):
                c = ws.cell(rr, 5 + dg)
                c.alignment = MIDDEN
                if int(R[i, dg]) != ro.cyc[i, dg]:
                    c.font = VET
            bereik = f"E{rr}:{get_column_letter(4 + ro.H)}{rr}"
            ws.cell(rr, 5 + ro.H, f'=COUNTIF({bereik},"E")*{UREN[0]}+COUNTIF({bereik},"L")*{UREN[1]}'
                                  f'+COUNTIF({bereik},"N")*{UREN[2]}')
            ws.cell(rr, 7 + ro.H, f'=COUNTIF({bereik},"E")+COUNTIF({bereik},"L")+COUNTIF({bereik},"N")')
        r_eerste, r_laatste = r0 + 1, r0 + ro.N
        r -= 1
        cnt, c1 = ro.tellingen(R)
        for s in (0, 1, 2):
            ws.cell(r, 1, f"{SHIFT_NAAM[s]} (schedule {ro.minr[s]}, present >= {ro.aanwezig_min[s]})").font = VET
            for dg in range(ro.H):
                kl = get_column_letter(5 + dg)
                c = ws.cell(r, 5 + dg, f'=COUNTIF({kl}{r_eerste}:{kl}{r_laatste},"{OPT[s]}")')
                c.alignment = MIDDEN
            r += 1
        ws.cell(r, 1, "Type 1 (E/L/N)").font = VET
        for dg in range(ro.H):
            ws.cell(r, 5 + dg, "/".join(str(int(c1[dg, s])) for s in (0, 1, 2))).alignment = MIDDEN
        r += 3

    ws = wb.create_sheet(BLAD["e5"])
    breedtes(ws, [11, 30] + [12] * 30)
    blad_kop(ws, "E5-E6 - Comparison of scheduling methods",
             "Same staffing for every method; the penalty cost uses the weights on the Parameters sheet (lower is better).")
    kopje(ws, E5_START - 1, "E5 - All measures per department and method")
    rows = []
    for d in DEPTS:
        for m in E5_METH:
            if (d, m) not in V:
                continue
            e = V[(d, m)]
            rr = E5RIJ[(d, m)]
            L = lambda k: f"{KL[k]}{rr}"
            tot = (f"={GEW['W_tekort']}*({L('Margin used (nurses below roster target R)')}+{L('Shortage of type 1')})"
                   f"+{GEW['W_onder_N']}*{L('Nurses missing below N')}"
                   f"+{GEW['W_voorkeur']}*{L('Total aversion')}+{GEW['W_overbezetting']}*{L('Overstaffing (nurses above roster target R)')}"
                   f"+{GEW['W_cyclisch']}*{L('Changed days')}+{GEW['W_eerlijkheid']}*{L('Fairness (shifts off target)')}")
            pct = f"={L('Penalty cost')}/{KL['Penalty cost']}{E5RIJ[(d, M_ILP)]}-1" if (d, M_ILP) in E5RIJ else None
            rows.append([d, m, tot, pct, e["tekort"], e["tekort_t1"], e["diensten_met_tekort"],
                         e["onder_N_diensten"], e["onder_N_personen"], e["overbezetting"], e["bezettingsgraad"], e["voorkeur"], e["gem_voorkeur_per_dag"], e["vt"],
                         e["eerlijkheid"], e["max_afw_uren"], e["uren_onbenut"],
                         e["afstand_pct"], e["afw_cyclisch"], e["afw_extra"], e["afw_geschrapt"], e["afw_ander"],
                         e["verpl_zonder_afw"], e["afstand_bezetting"], e["diensten"],
                         e["kost_contract"], e["kost_premies"], e["kost_overuren"],
                         f"={L('Contract wages (4 weeks)')}+{L('Allowances (4 weeks)')}+{L('Overtime (4 weeks)')}",
                         f"={L('Personnel cost (4 weeks)')}*{WEKEN}/4", f"={BUDGET[d]}",
                         f"={L('Personnel cost per year')}/{L('Budget (case B)')}", e["kost_onbenut"], e["loonkost_diensten"]])
    r = tabel(ws, E5_START, E5KOL, rows,
              fmt=[None, None, NUM, PCT, "0", "0", "0", "0", "0", "0", PCT, NUM, DEC2, NUM, DEC, DEC, NUM, PCT, "0", "0", "0", "0",
                   "0", PCT, "0", EUR, EUR, EUR, EUR, EUR, EUR, PCT, EUR, EUR])
    ws.cell(r - 1, 1, NOOT_BUFFER)
    r += 1
    ws.cell(r, 2, "E6 - Other weight sets (department A, automatic method)").font = VET
    r += 1
    rows = []
    for naam, g, e, eb in res["gevoelig"]:
        rows.append([naam, g["W_tekort"], g["W_voorkeur"], g["W_overbezetting"], g["W_cyclisch"], g["W_eerlijkheid"],
                     e["tekort"] + e["tekort_t1"], e["boven_min"], e["voorkeur"], e["afstand_pct"], e["eerlijkheid"],
                     e["uren_onbenut"], e["diensten"], e["kost"] * 13, eb["totaal"]])
    tabel(ws, r, ["Weight set", "Shortage weight", "Preference weight", "Overstaffing weight", "Cyclic roster weight",
                  "Fairness weight", "Shortage", "Nurses above requirement", "Total aversion", "Distance to cyclic roster",
                  "Fairness (shifts off target)", "Unused hours", "Shifts worked", "Personnel cost per year",
                  "Penalty with base weights"], rows, kolom=2,
          fmt=[None, "0", "0", "0", "0", "0", "0", "0", NUM, PCT, DEC, NUM, "0", EUR, NUM])

    if res.get("sweep"):
        schrijf_sweep(wb, res)
    schrijf_vraag(wb, res)
    if res.get("gevoelig_giano"):
        schrijf_gevoelig(wb, res)

    volgorde = [BLAD[k] for k in ("overzicht", "keuzes", "herkomst", "param", "lit", "verpl", "pref", "e0", "e12", "e3", "e4",
                                  "e5", "e7", "e8", "e9")]
    wb._sheets = [wb[n] for n in volgorde if n in wb.sheetnames] + [wb[n] for n in wb.sheetnames if n not in volgorde]
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws is wb.worksheets[0]
        ws.freeze_panes = None
    wb.calculation.fullCalcOnLoad = True
    wb.save(pad)


def as_grenzen(waarden):
    lo, hi = min(waarden), max(waarden)
    breedte = (hi - lo) or abs(hi) or 1.0
    stap = 10 ** math.floor(math.log10(breedte))
    if breedte / stap < 3:
        stap /= 2
    return math.floor(lo / stap) * stap, math.ceil(hi / stap) * stap


def scatter(ws, titel, xtitel, ytitel, reeksen, anker, xgr=None, ygr=None, xfmt=None):
    ch = ScatterChart()
    if xgr:
        ch.x_axis.scaling.min, ch.x_axis.scaling.max = xgr
    if ygr:
        ch.y_axis.scaling.min, ch.y_axis.scaling.max = ygr
    ch.title = titel
    ch.style = 13
    ch.x_axis.title = xtitel
    ch.y_axis.title = ytitel
    if xfmt:
        ch.x_axis.number_format = xfmt
        ch.x_axis.numFmt.sourceLinked = False
    ch.y_axis.number_format = EUR
    ch.y_axis.numFmt.sourceLinked = False
    ch.height, ch.width = 9, 15
    ch.legend.position = "b"
    for naam, xr, yr, kleur, grootte in reeksen:
        s = Series(yr, xr, title=naam)
        s.marker.symbol = "circle"
        s.marker.size = grootte
        s.marker.graphicalProperties.solidFill = kleur
        s.marker.graphicalProperties.line.solidFill = kleur
        s.graphicalProperties.line.noFill = True
        ch.series.append(s)
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ws.add_chart(ch, anker)


def schrijf_sweep(wb, res):
    V = res["verg"]
    ws = wb.create_sheet(BLAD["e7"])
    breedtes(ws, [30, 9, 12, 12, 11, 10, 11, 11, 10, 11, 11, 10, 11, 11, 11, 11, 11, 11, 11, 12, 12, 12])
    for d, sw in res["sweep"].items():
        runs = sw["runs"]
        par = sorted([x for x in runs if x["pareto"]], key=lambda x: x["kost"])
        r = blad_kop(ws, "E7 - Trade-off between cost and satisfaction",
                     f"{len(runs)} exact rosters for department {d}, each with other weights for cost, patient care, "
                     "nurse preferences and the cyclic roster; new hires are only paid when the roster uses them.")
        p = sw["prijzen"]
        r = kopje(ws, r, "Price of satisfaction (per 4 weeks)")
        r = tabel(ws, r, ["Measure", "Value"],
                  [["Rosters in the sweep", len(runs)], ["Pareto-efficient rosters", len(par)]]
                  + ([["Cost of one extra nurse shift above the minimum", p["eur_per_pat"]],
                      ["Cost of one nurse satisfaction point", p["eur_per_vt"]]] if p else []),
                  fmt=[None, "0"])
        if p:
            for rr in (r - 3, r - 2):
                ws.cell(rr, 2).number_format = EUR1
        r = kopje(ws, r, "Directions for management (Pareto-efficient rosters without shortage)")
        alt_rows = [[naam, a["nr"], a["kost"], a["kost"] * 13, a["aanwervingen_fte"], a["tekort"] + a["tekort_t1"],
                     a["boven_min"], a["vt"], a["gem_voorkeur_per_dag"], a["afstand_pct"], a["uren_onbenut"], a["eerlijkheid"]]
                    for naam, a in sw["alternatieven"]]
        ref = V.get((d, M_ILP))
        basis = []
        if ref:
            basis = [["Base roster E4 (all new hires, recommended)", None, ref["kost"], ref["kost"] * 13,
                      sum(n["rate"] for n in res["toew"][d]["actief"] if n["nieuw"]), ref["tekort"] + ref["tekort_t1"],
                      ref["boven_min"], ref["vt"], ref["gem_voorkeur_per_dag"], ref["afstand_pct"], ref["uren_onbenut"],
                      ref["eerlijkheid"]]]
        r_alt = r
        r = tabel(ws, r, ["Direction", "Roster", "Cost (4 weeks)", "Cost per year", "New hires used (FTE)", "Shortage",
                          "Shifts above minimum", "Nurse satisfaction", "Average aversion", "Distance to cyclic roster",
                          "Unused hours", "Fairness"], alt_rows + basis,
                  fmt=[None, "0", EUR, EUR, DEC2, "0", "0", NUM, DEC2, PCT, NUM, DEC])
        r_grafiek = r
        r += 38
        r = kopje(ws, r, "Pareto-efficient rosters (sorted by cost)")
        r_par = r
        r = tabel(ws, r, ["Roster", "Cost (4 weeks)", "New hires used (FTE)", "Shifts above minimum", "Nurse satisfaction",
                          "Distance to cyclic roster"],
                  [[x["nr"], x["kost"], x["aanwervingen_fte"], x["boven_min"], x["vt"], x["afstand_pct"]] for x in par],
                  fmt=["0", EUR, DEC2, "0", NUM, PCT])
        r = kopje(ws, r, "All rosters of the sweep (sorted by cost)")
        r_alle = r
        kop = ["Roster", "Pareto-efficient", "Weight cost", "Weight patient care", "Weight preferences",
               "Weight cyclic roster", "Cost (4 weeks)", "New hires used (FTE)", "Shortage", "Shifts above minimum",
               "Coverage ratio", "Nurse satisfaction", "Average aversion", "Distance to cyclic roster",
               "Extra working days", "Removed working days", "Other shift", "Unused hours", "Fairness",
               "Contract wages", "Allowances", "Overtime"]
        srt = sorted(runs, key=lambda x: x["kost"])
        tabel(ws, r, kop, [[x["nr"], "yes" if x["pareto"] else "", x["g_W_kost"], x["g_W_pat"], x["g_W_voorkeur"],
                            x["g_W_cyclisch"], x["kost"], x["aanwervingen_fte"], x["tekort"] + x["tekort_t1"], x["boven_min"],
                            x["bezettingsgraad"], x["vt"], x["gem_voorkeur_per_dag"], x["afstand_pct"], x["afw_extra"],
                            x["afw_geschrapt"], x["afw_ander"], x["uren_onbenut"], x["eerlijkheid"], x["kost_contract"],
                            x["kost_premies"], x["kost_overuren"]] for x in srt],
              fmt=["0", None, "0.000", DEC, DEC2, DEC2, EUR, DEC2, "0", "0", PCT, NUM, DEC2, PCT, "0", "0", "0", NUM, DEC,
                   EUR, EUR, EUR])
        a, b = r_alle + 1, r_alle + len(srt)
        pa, pb = r_par + 1, r_par + len(par)
        aa, ab = r_alt + 1, r_alt + len(alt_rows)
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
        G = lambda k: as_grenzen([x[k] for x in runs])
        kost = "Personnel cost per 4 weeks"
        scatter(ws, "Cost vs nurse satisfaction", "Nurse satisfaction (points)", kost, reeksen("vt", "kost"),
                f"A{r_grafiek}", xgr=G("vt"), ygr=G("kost"), xfmt=NUM)
        scatter(ws, "Cost vs patient satisfaction", "Nurse shifts above the minimum", kost,
                reeksen("boven_min", "kost"), f"H{r_grafiek}", xgr=G("boven_min"), ygr=G("kost"), xfmt="0")
        scatter(ws, "Cost vs distance to cyclic roster", "Distance to cyclic roster", kost,
                reeksen("afstand_pct", "kost"), f"A{r_grafiek + 19}", xgr=G("afstand_pct"), ygr=G("kost"), xfmt=PCT0)
        break


def schrijf_vraag(wb, res):
    ws = wb.create_sheet(BLAD["e8"])
    breedtes(ws, [22, 12, 12, 13, 13, 10, 11, 11, 10, 10, 13, 14, 10, 10])
    r = blad_kop(ws, "E8 - Sensitivity to demand",
                 "Staffing stays fixed; only the raw demand or the absence changes. The requirement per shift is recalculated "
                 "with the literature buffers (M x factor, then N, P). Every scenario is a new exact roster.")
    per = {}
    for v in res["vraag"]:
        per.setdefault(v["scenario"], {})[v["dept"]] = v
    for titel, f in (("Margin used per scenario (nurses below roster target R, 28 days)", lambda v: v["tekort"] + v["tekort_t1"]),
                      ("Real shortage per scenario: shifts below N (28 days)", lambda v: v["onder_N_diensten"]),
                      ("Real shortage per scenario: nurses missing below N (28 days)", lambda v: v["onder_N_personen"])):
        r = kopje(ws, r, titel)
        r0 = r
        r = tabel(ws, r, ["Scenario", "Department A", "Department B", "Department C", "Department D", "Total"],
                  [[sc] + [f(x[d]) for d in DEPTS] + [None] for sc, x in per.items()],
                  fmt=[None, "0", "0", "0", "0", "0"])
        for i in range(len(per)):
            rr = r0 + 1 + i
            ws.cell(rr, 6, f"=SUM(B{rr}:E{rr})").font = VET
    ws.cell(r - 1, 1, NOOT_BUFFER)
    r += 1
    r = kopje(ws, r, "Details per scenario and department")
    rows = [[v["scenario"], v["dept"], v["factor"],
             "/".join(map(str, v["minr"])), v["tekort"] + v["tekort_t1"], v["diensten_met_tekort"], v["onder_N_diensten"],
             v["onder_N_personen"], v["boven_min"],
             v["bezettingsgraad"], v["uren_onbenut"], v["kost_onbenut"], v["kost"] * 13, v["gem_voorkeur_per_dag"],
             v["eerlijkheid"], v["afstand_pct"]] for v in res["vraag"]]
    tabel(ws, r, ["Scenario", "Department", "Demand factor", "Roster target R (E/L/N)", "Margin used (below roster target R)",
                  "Shifts below R", "Shifts below N", "Nurses missing below N", "Nurses above requirement", "Coverage ratio", "Unused hours",
                  "Cost of unused hours (4 weeks)", "Personnel cost per year", "Average aversion", "Fairness",
                  "Distance to cyclic roster"], rows,
          fmt=[None, None, PCT0, None, "0", "0", "0", "0", "0", PCT, NUM, EUR, EUR, DEC2, DEC, PCT])


def maak_grafieken(res, map_):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    os.makedirs(map_, exist_ok=True)
    plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False,
                         "axes.edgecolor": "#666666", "axes.labelcolor": "#191919", "xtick.color": "#666666",
                         "ytick.color": "#666666", "axes.grid": True, "grid.color": "#e6e6e6"})
    gemaakt = []
    for d, sw in res.get("sweep", {}).items():
        runs = sw["runs"]
        alt = sw["alternatieven"]
        par = [r for r in runs if r["pareto"]]
        for x, xl, naam in (("vt", "Nurse satisfaction (points)", "cost_vs_nurse_satisfaction"),
                            ("boven_min", "Patient satisfaction (nurse shifts above minimum)", "cost_vs_patient_satisfaction"),
                            ("afstand_pct", "Distance to cyclic roster D (% of cells)", "cost_vs_distance_cyclic")):
            fig, ax = plt.subplots(figsize=(7, 4.5), dpi=150)
            f = 100 if x == "afstand_pct" else 1
            ax.scatter([r[x] * f for r in runs], [r["kost"] * 13 / 1e6 for r in runs], s=14, c="#9dc8f7", label="All rosters")
            ax.scatter([r[x] * f for r in par], [r["kost"] * 13 / 1e6 for r in par], s=22, c="#257de0", label="Pareto-efficient")
            for nm, a in alt:
                ax.scatter([a[x] * f], [a["kost"] * 13 / 1e6], s=60, c="#f47230", edgecolors="white", linewidths=1.5, zorder=3)
            ax.scatter([], [], s=60, c="#f47230", label="Suggested alternatives")
            ax.set_xlabel(xl)
            ax.set_ylabel("Personnel cost (M EUR / year)")
            ax.set_title(f"Department {d}: {len(runs)} rosters with different weights", loc="left", fontsize=11)
            ax.legend(frameon=False, loc="best")
            fig.tight_layout()
            p = os.path.join(map_, f"E7_dept{d}_{naam}.png")
            fig.savefig(p)
            plt.close(fig)
            gemaakt.append(p)
    V = res["verg"]
    fig, ax = plt.subplots(figsize=(7, 4.5), dpi=150)
    kleuren = {M_VERT: "#ec4647", M_AUTO: "#f2a600", M_SA: "#00b894", M_ILP: "#257de0"}
    namen = {M_VERT: "Vertical (manual)", M_AUTO: "Automatic heuristic", M_SA: "Simulated annealing", M_ILP: "Exact ILP"}
    for m, kl in kleuren.items():
        pts = [(V[(d, m)]["afstand_pct"] * 100, V[(d, m)]["totaal"]) for d in DEPTS if (d, m) in V]
        ax.scatter([p[0] for p in pts], [p[1] for p in pts], s=40, c=kl, label=namen[m])
        for d in DEPTS:
            if (d, m) in V:
                ax.annotate(d, (V[(d, m)]["afstand_pct"] * 100, V[(d, m)]["totaal"]), textcoords="offset points",
                            xytext=(4, 3), fontsize=8, color="#666666")
    ax.set_xlabel("Distance to cyclic roster D (% of cells)")
    ax.set_ylabel("Penalty cost (table 9.18 weights)")
    ax.set_title("Scheduling methods per department", loc="left", fontsize=11)
    ax.legend(frameon=False)
    fig.tight_layout()
    p = os.path.join(map_, "E5_methods_penalty_vs_distance.png")
    fig.savefig(p)
    plt.close(fig)
    gemaakt.append(p)
    sc = [v for v in res["vraag"] if v["ziek"] == 0]
    if sc:
        fig, ax = plt.subplots(figsize=(7, 4.5), dpi=150)
        for d, kl in zip(DEPTS, ("#257de0", "#f47230", "#00b894", "#6a4ce2")):
            pts = sorted((v["factor"], v["onder_N_personen"]) for v in sc if v["dept"] == d)
            ax.plot([100 * (p[0] - 1) for p in pts], [p[1] for p in pts], marker="o", lw=2, c=kl, label=f"Dept {d}")
        ax.set_xlabel("Change in raw demand at service level 66%/55%, %")
        ax.set_ylabel("Nurses missing below N (4 weeks)")
        ax.set_title("Demand sensitivity with fixed staffing", loc="left", fontsize=11)
        ax.legend(frameon=False)
        fig.tight_layout()
        p = os.path.join(map_, "E8_demand_sensitivity.png")
        fig.savefig(p)
        plt.close(fig)
        gemaakt.append(p)
    print(f"  {len(gemaakt)} PNG charts in {map_}")
    return gemaakt


def schrijf_gevoelig(wb, res):
    g = res["gevoelig_giano"]
    ws = wb.create_sheet(BLAD["e9"])
    breedtes(ws, [22, 12, 12, 10, 10, 11, 13, 12, 12, 14, 10])
    r = blad_kop(ws, "E9 - Sensitivity of our own choices",
                 "One choice changed at a time; everything else as in the base case.")
    lit = res.get("gevoelig_lit") or []
    if lit:
        r = kopje(ws, r, "Literature buffer scenarios: new requirements, new lines, Giano (transfers, hires) and an exact roster "
                         "per department")
        sc = list(dict.fromkeys(x["scenario"] for x in lit))
        rows = []
        for s in sc:
            xs = [x for x in lit if x["scenario"] == s]
            x0 = xs[0]
            kost, bud = sum(x["kost_pool_jaar"] for x in xs), sum(x["budget"] for x in xs) + res["I"].get("budget_reserve", 0)
            rows.append([s, x0["factor"], x0["overdracht"], "yes" if x0["langdurig"] else "no",
                         sum(x["N"] for x in xs), sum(x["P"] for x in xs)]
                        + [x["lijnen"] for x in xs] + [sum(x["lijnen"] for x in xs), sum(x["T1"] for x in xs),
                                                       sum(x["aanw_n"] for x in xs), sum(x["aanw_fte"] for x in xs),
                                                       sum(x["pool_n"] for x in xs)]
                        + [sum(x["tekort"] + x["tekort_t1"] for x in xs), sum(x["onder_N_diensten"] for x in xs),
                           sum(x["onder_N_personen"] for x in xs), sum(x["lijnkost"] for x in xs), kost, bud, kost / bud]
                        + [x["kost_pool_jaar"] / x["budget"] for x in xs])
        r = tabel(ws, r, ["Scenario", "Absence factor", "Handover (min)", "Long-term sickness", "Present N per day",
                          "Scheduled P per day", "Lines A", "Lines B", "Lines C", "Lines D", "Lines total", "Type-1 lines",
                          "New hires", "New hires (FTE)", "Floating pool", "Margin used (below roster target R)", "Shifts below N",
                          "Nurses missing below N", "Wage cost of the lines per year", "Roster + pool cost per year",
                          "Budget (case B)", "% of budget", "% of budget A", "% of budget B", "% of budget C",
                          "% of budget D"], rows,
                  fmt=[None, "0.000", "0", None, "0", "0", "0", "0", "0", "0", "0", "0", "0", DEC2, "0", "0", "0", "0",
                       EUR, EUR, EUR, PCT, PCT, PCT, PCT, PCT])
        ws.cell(r - 1, 1, NOOT_BUFFER)
        r += 1
        r = kopje(ws, r, "Literature buffer scenarios per department")
        r = tabel(ws, r, ["Scenario", "Department", "Scheduled P (E/L/N)", "Lines", "Type-1 lines", "New hires",
                          "Transferred in", "Floating pool", "Margin used (below roster target R)", "Shifts below N", "Nurses missing below N",
                          "Wage cost of the lines per year", "Roster cost per year", "Floating pool cost per year",
                          "Roster + pool cost per year", "Budget (case B)", "% of budget", "ILP status"],
                  [[x["scenario"], x["dept"], x["eis_P"], x["lijnen"], x["T1"], x["aanw_n"], x["verhuisd"], x["pool_n"],
                    x["tekort"] + x["tekort_t1"], x["onder_N_diensten"], x["onder_N_personen"], x["lijnkost"], x["kost_jaar"],
                    x["pool_jaar"], x["kost_pool_jaar"], x["budget"], x["kost_pool_jaar"] / x["budget"], x["status"]]
                   for x in lit],
                  fmt=[None, None, None, "0", "0", "0", "0", "0", "0", "0", "0", EUR, EUR, EUR, EUR, EUR, PCT, None])
    kop = ["Nurses placed", "Transferred", "Floating pool", "New hires", "New hires (FTE)", "Sum of preference scores",
           "Broken shift wishes", "Broken day wishes", "Wage cost per year", "Base case"]
    fmt = [None, "0", "0", "0", "0", DEC2, "0", "0", "0", EUR, None]

    def rij(m, label):
        return [label, m["geplaatst"], m["verhuisd"], m["pool"], m["aanw_n"], m["aanw_fte"], m["score"],
                m["dienstwens_gebroken"], m["dagwens_gebroken"], m["loonkost_jaar"], "yes" if m["basis"] else ""]
    r = kopje(ws, r, "Giano threshold: a nurse only gets a line if her score is below the threshold")
    r = tabel(ws, r, ["Threshold"] + kop, [rij(m, m["waarde"]) for m in g["drempel"]], fmt=["0"] + fmt[1:])
    r = kopje(ws, r, "Penalties for wishes in Giano")
    r = tabel(ws, r, ["Other shift / per unwanted day"] + kop,
              [rij(m, f"{m['waarde'][0]} / {m['waarde'][1]}") for m in g["wensen"]], fmt=fmt)
    r = kopje(ws, r, "Minimum type 1 nurses per shift in the monthly roster (same staffing, exact ILP)")
    rows = [[x["t1"], x["dept"], x["tekort"], x["tekort_t1"], x["pct_gedekt"], x["boven_min"], x["sterke_aversie"],
             x["voorkeur"], x["kost"] * 13] for x in res["gevoelig_type1"]]
    r = tabel(ws, r, ["Type 1 per shift", "Department", "Margin used (below roster target R)", "Missing type 1", "Shifts fully covered",
                      "Nurses above requirement", "Shifts with strong aversion", "Total aversion", "Personnel cost per year"],
              rows, fmt=["0", None, "0", "0", PCT, "0", "0", NUM, EUR])
    gn = res.get("gevoelig_nachten") or []
    if gn:
        r = kopje(ws, r, "Maximum Night shifts in a row (P30) in the monthly roster (same staffing, exact ILP)")
        rows = [[x["maxn"] or "no limit", x["dept"], x["tekort"] + x["tekort_t1"], x["onder_N_personen"], x["pct_gedekt"],
                 x["langste"], x["reeksen_4plus"], x["sterke_aversie"], x["voorkeur"], x["afstand_pct"], x["eerlijkheid"],
                 x["status"]] for x in gn]
        r = tabel(ws, r, ["Max. nights in a row", "Department", "Margin used (below roster target R)", "Nurses missing below N",
                          "Shifts fully covered", "Longest night run", "Night runs of 4 or more", "Shifts with strong aversion",
                          "Total aversion", "Distance to cyclic roster", "Fairness (shifts off target)", "ILP status"],
                  rows, fmt=[None, None, "0", "0", PCT, "0", "0", "0", NUM, PCT, DEC, None])
        ws.cell(r - 1, 1, "Incident risk on the 2nd, 3rd and 4th night in a row: +6%, +17%, +36% [S9]; HSE: 2-3 nights [S15]. "
                          "The cyclic lines have 5 nights in a row, so a lower limit means more changes to the cyclic roster.")
        r += 1
    on = res.get("gevoelig_onder_N") or []
    if on:
        r = kopje(ws, r, "Extra penalty per nurse below the minimum present N (same staffing, exact ILP with the same "
                         "time limit as E4)")
        rows = [[x["dept"], x["variant"], x["buffer"], x["onder_N_diensten"], x["onder_N_personen"], x["detail"],
                 x["voorkeur"], x["afstand_pct"], x["eerlijkheid"], x["kost_jaar"], x["status"]] for x in on]
        tabel(ws, r, ["Department", "Variant", "Margin used (below roster target R)", "Shifts below N", "Nurses missing below N",
                      "Shifts below N (day, shift, missing)", "Total aversion", "Distance to cyclic roster",
                      "Fairness (shifts off target)", "Personnel cost per year", "ILP status"],
              rows, fmt=[None, None, "0", "0", "0", None, NUM, PCT, DEC, EUR, None])


def keuzes(res):
    I = res["I"]
    g = I["gewichten"]
    vak = ", ".join(f"{d} {100 * res['vakantie'][d]:.1f}%" for d in DEPTS)
    from case_e import afwezigheid
    L, E = I["lit"], I["eis"]
    sched = ", ".join(f"{d} {'/'.join(str(x) for x in E[d]['P'])}" for d in DEPTS)
    aanw = ", ".join(f"{d} {'/'.join(str(x) for x in E[d]['N'])}" for d in DEPTS)
    lijnen = ", ".join(f"{d} {sum(E[d]['Q'])}" for d in DEPTS)
    n_lijnen = sum(sum(E[d]["Q"]) for d in DEPTS)
    n_d = sum(I["lijnen_case_d"][d] for d in DEPTS)
    n_t1 = sum(sum(E[d]["T1"]) for d in DEPTS)
    factor = E[DEPTS[0]]["factor"]
    K = [
        ("Data", "Day 1 of the roster is a Monday.", "Case D uses Monday to Sunday, so the roster lines match."),
        ("Data", "Shifts of case C (scenario 6): Early 06-15, Late 15-21, Night 21-06. The 'Day' column of table 9.20 is not used.",
         "This is the shift system we recommended in memo 2."),
        ("Data", "A score of 100 in table 9.20 is a leave day or requested day off and is always granted.",
         "Section 6.2: leave days are always granted."),
        ("Data", "'No early shifts', 'Only late shifts' and 'No weekend shifts' are hard contract rules; 'Preference for ...' is a wish.",
         "A ban is part of the contract; wishes are already in the preference scores."),
        ("Demand", f"Case E uses literature-based buffers instead of the 25% buffer of case D and the rounding of case C (sheet '{BLAD['lit']}'): "
                   f"peak-day demand at 66%/55% [S1] x handover of {L['P18']:.0f} minutes [S10] "
                   f"= nurses on duty M; N = ROUNDUP(M) must be present ({aanw}).",
         "Every buffer has a source (S1-S16); cases A-D stay as written."),
        ("Demand", f"Fatigue is NOT turned into extra nurses (P17 = {L['P17']:g}): the extra incident risk of long shifts [S8] and "
                   "nights [S9] is a risk, not extra work. It is handled by a roster rule instead (max. nights in a row, P30). "
                   "Counting it fully in N (P17 = 1) is an E9 scenario.",
         "Group decision 9 Dec: no source turns a risk percentage into staff one-to-one."),
        ("Demand", f"Scheduled per shift every day P = ROUNDUP(N x absence factor {factor:.3f}) ({sched}). P sets the lines (Q) "
                   "and the hires, so the staffing covers all yearly absence.",
         f"Absence = {afwezigheid(L):.1%} of contract time: annual leave, public holidays, sickness < 1 year, training and "
         "end-of-career leave [S2]-[S7], [S14]; long-term sickness is not included (group decision). Benchmarks: NHS 22% [S12], RCN 27% [S13]."),
        ("Demand", f"Lines per shift Q = ROUNDUP(7 x P / 5): {n_lijnen} lines ({lijnen}) against {n_d:.0f} in case D.",
         "Three roundings, each needed for whole people: present (N), scheduled (P) and lines (Q)."),
        ("Demand", f"At least {I['t1_min_rooster']:.0f} type 1 nurse on every shift, every day. Type-1 lines per shift = "
                   f"MAX(X, ROUND({L['P19']:.0%} x Q)): {n_t1} type-1 lines in total.",
         "Case p. 19. X = lines needed to keep one type 1 present despite absence; 25% type 1 as in case D (P19)."),
        ("Hours", "A 9-hour shift pays 8 hours, a 6-hour Late shift 6 hours; a 5-day Late line is 0.75 FTE.",
         "Taken over from memo 2 and case D."),
        ("Hours", "Target hours per 4 weeks = employment rate x 160 hours, lower only when a nurse asks more days off than her contract gives. "
                  "They are not lowered for absence: absence is already in the lines (Q) and in the roster target R.",
         f"Holiday in this month: {vak} of contract days, close to 1/12 (8.3%), so the month is representative."),
        ("Hours", "No overtime: nobody works more than the target hours (all methods and scenarios).",
         "Group decision; working fewer hours is allowed (unused hours) and costs fairness points."),
        ("Cost", "Personnel cost = contract wage of everyone on the payroll (also during leave) + allowances for nights, Late and weekends (table 9.16).",
         "People on leave also cost money. Year = 13 x 4 weeks."),
        ("Cost", "Budget check against the budget of case B: each department against its 66% need (P26-P29), the hospital "
                 f"total against the full budget incl. the central reserve (P34): {sum(I['budget'].values()) + I.get('budget_reserve', 0):,.0f} EUR.",
         "Same budget as cases B and D and the report."),
        ("Cost", "Wages per shift from P20-P24 (table 9.16): type 1 Early 160, Late 132, Night 216 EUR; type 2 = 75%; weekend x 1.35.",
         "Same wages as cases C and D."),
        ("Cost", "Nurses in the floating pool stay on the payroll: their contract wages are added to the personnel cost of their own department.",
         "Nobody is dismissed; the pool is part of the real cost against the budget."),
        ("Roster lines", "Policy S1 of case D: 5 days on, 2 days off, no identical weekend. Step 1: exactly Q lines per shift, spread as evenly as "
                         "possible over the start days with at least P every day. Step 2: split over type 1 and 2 at the lowest wage cost, with the "
                         "same number of lines per start day; Mon-Fri lines go to type 2 for every type 2 nurse with 'no weekend shifts'.",
         "Preference of Annabelle and recommendation of memo 2; Pedro's two-step method with the literature requirements."),
        ("Roster lines", "Part-timers get a full 5-day line; their extra days off are planned in the monthly roster.", "Section 6.4."),
        ("Giano", f"Steps 0-3 of section 6.4: penalty {I['P_kan_niet']:.0f} if a nurse may not work a line, {I['P_geen_voorkeur']:.0f} for another shift than preferred, {I['P_dag']:.0f} per unwanted day; no assignment from {I['drempel']:.0f}.",
         "The case gives these as examples; E9 shows that the result is stable."),
        ("Giano", "Order: type 1 first, then Night, Early, Late; a type 1 nurse may take a type 2 line. With equal scores, the nurse who may work "
                  "the fewest lines goes first (e.g. 'no weekend shifts': only Mon-Fri).",
         "Type 1 nurses are scarce and nights are the hardest to fill."),
        ("Giano", f"A nurse without a line in her own department is first transferred to an open line elsewhere; the floating pool stays below {100 * I['max_floating']:.0f}%.",
         "Floating nurses are kept to a minimum; a transfer saves a new hire."),
        ("Giano", f"A transfer has a one-off reorientation cost = {int(I['herorient_diensten'])} shifts x 8 hours x [(1 - {I['herorient_productiviteit']:.2f}) x base hourly wage + {I['herorient_begeleiding']:.2f} x base hourly wage of type 1]: about 300 EUR for type 2 and 360 EUR for type 1.",
         "Gnanlet & Gilland (2014), European Journal of Operational Research 238(1): lower productivity when nurses work in another unit. Shown separately in E3, not in the yearly cost."),
        ("Giano", "New hires: employment rate = remaining budget, rounded to 0.25 (at least 0.5); preference 5 for every shift.",
         "Section 6.4: new nurses are 'all equal and indifferent'."),
        ("Monthly roster", "28 days; hard rules: one shift per day, leave, contract rules, at most 6 working days per week and in a row, no Early or Late after a Night, "
                           f"at most {int(L.get('P30') or 0)} Night shifts in a row (P30)"
                           + (f"; at least {int(L.get('P33') or 0)} days off after a series of Night shifts (P33, exact ILP only)." if L.get('P33') else "."),
         "Section 6.2 and the course template. Night limit: incident risk rises 6%, 17% and 36% on the 2nd, 3rd and 4th night "
         "in a row [S9]; HSE advises 2-3 nights in a row [S15]. E9 tests 2, 3, 4 and no limit. Rest after nights: HSE advises "
         "at least 2 full days off after a night series [S15]; the Dutch Working Hours Act requires 46 hours [S16]. "
         "Added after the group noticed 'nights - 1 day off - nights' patterns; the heuristics do not follow this rule."),
        ("Monthly roster", "Coverage target per shift = roster target R = MIN(P, MAX(N, ROUNDUP(N / (1 - margin)))). Margin = sickness (P31) + "
                           "the plannable absence (P32) that is not yet blocked as leave in this month's roster (new hires: none yet). "
                           "Every nurse above R counts as overstaffing.",
         "Group decision 9 Dec: planning P would count this month's leave (100-scores) twice. Lines and hires stay on P."),
        ("Monthly roster", "A shift below R is reported as 'margin used', not as a shortage. A real shortage is a shift below the minimum "
                           "present N (number of shifts and missing nurses).",
         "The margin covers sickness on the day itself; below N patient care is at risk."),
        ("Monthly roster", f"Extra penalty of {g['W_onder_N']:.0f} per nurse below the minimum present N, on top of the "
                           f"penalty of {g['W_tekort']:.0f} below R.",
         "Own choice: a shift below N is a real shortage, below R only uses margin. The higher penalty makes the model avoid "
         "real shortages first (effect for B and D in E9)."),
        ("Monthly roster", f"Weights of table 9.18: shortage {g['W_tekort']:.0f}, preferences {g['W_voorkeur']:.0f} per point, overstaffing {g['W_overbezetting']:.0f}, fairness {g['W_eerlijkheid']:.0f}; cyclic roster {g['W_cyclisch']:.0f} per changed day.",
         "The weight of the cyclic roster is 'to be decided' in the case; the scheduler is only slightly interested in it."),
        ("Methods", "Vertical (current method), automatic heuristic, simulated annealing and exact ILP use the same staffing and objective.",
         "Sections 6.2-6.4 and the lecture on meta-heuristics."),
        ("Methods", f"Simulated annealing starts from the cyclic roster: {int(I['sa_iteraties']):,} steps, temperature from {I['sa_T0']:g} to {I['sa_Teind']:g}.",
         "Small moves that keep all hard rules; the best roster found is kept."),
        ("Methods", f"Exact ILP stops within {100 * I['mip_gap']:.1f}% of the optimum or after {int(I['ilp_tijdslimiet'])} s per roster "
                    "(extra rosters in E8 and E9: 30 s).",
         "Optimality gap of 0.5%. With the final staffing every department reaches 0.5% within 300 s (gaps 0.14-0.41%, E9 Sensitivity)."),
        ("Trade-offs", f"E7: {int(I['sweep_runs'])} rosters with random weights for cost, patient care, preferences and the cyclic roster; the model decides which new hires it uses.",
         "The weights are varied many times to show what a point of satisfaction costs."),
        ("Trade-offs", "Price of a point = slope of the efficient frontier (regression over the Pareto-efficient rosters without shortage).",
         "Only Pareto-efficient rosters are real choices."),
        ("Scenarios", "E8: raw demand from -10% to +25% (requirements recalculated with the literature buffers), and 5% extra absence.",
         "Demand is treated as fixed first; E8 shows what happens when it changes."),
        ("Scenarios", "E9: literature buffer scenarios: absence factor 1.22 (NHS standard [S12]), 1.27 (RCN [S13]), " f"{factor:.3f} (base) and "
                      "1.34 (NHS practice [S12]); handover 30 instead of 20 minutes [S10]; long-term sickness included (P6 = 1); "
                      "fatigue fully counted in N (P17 = 1).",
         "Each scenario gets new requirements, new lines, a new Giano assignment and an exact roster per department."),
        ("Scenarios", "E9: Giano threshold 1-50, other penalties for wishes, 0-2 type 1 nurses per shift and 2, 3, 4 or no limit on nights in a row.",
         "These are our own choices, so we test whether the conclusions depend on them."),
    ]
    return [[i + 1] + list(k) for i, k in enumerate(K)]
