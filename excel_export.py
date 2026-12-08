"""Writes the results of case_e.py to Case_E.xlsx (input sheets stay) and makes the PNG charts."""
import math
import os

import numpy as np
import openpyxl
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from case_e import BLAD, DAGNAAM, DEPTS, F, INPUT_BLADEN, METHODEN, OPT, PARAM_LABELS, SHIFT_NAAM, patroon_dagen, pool_kost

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
    r_bud = par_rij("Budget 2026 (EUR)", kolom=2)
    BUDGET = {par.cell(r_bud + 1 + i, 1).value: f"{P}!$B${r_bud + 1 + i}" for i in range(4)}
    GEW = {k: f"{P}!$B${par_rij(PARAM_LABELS[k])}" for k in ("W_tekort", "W_voorkeur", "W_overbezetting", "W_cyclisch",
                                                             "W_eerlijkheid")}

    E5_METH = (M_CYC, M_VERT, M_AUTO, M_SA, M_ILP, M_ZA)
    E5_START = 4
    E5RIJ, rr = {}, E5_START + 1
    for d in DEPTS:
        for m in E5_METH:
            if (d, m) in V:
                E5RIJ[(d, m)] = rr
                rr += 1
    E5KOL = ["Department", "Method", "Penalty cost", "Penalty vs exact ILP", "Shortage (nurses below minimum)",
             "Shortage of type 1", "Shifts with shortage", "Overstaffing (nurses above minimum)", "Coverage ratio",
             "Total aversion", "Average aversion per day", "Nurse satisfaction (points)", "Fairness (shifts off target)",
             "Max. deviation from target hours", "Unused hours", "Distance to cyclic roster", "Changed days",
             "Extra working days", "Removed working days", "Other shift", "Nurses without change",
             "Distance in staffing", "Shifts worked", "Contract wages (4 weeks)", "Allowances (4 weeks)",
             "Overtime (4 weeks)", "Personnel cost (4 weeks)", "Personnel cost per year", "Budget case B",
             "Share of budget", "Cost of unused hours (4 weeks)", "Wages of shifts worked (4 weeks)"]
    KL = {k: get_column_letter(j + 1) for j, k in enumerate(E5KOL)}
    E5 = q(BLAD["e5"])

    ws = wb.create_sheet(BLAD["overzicht"], 0)
    breedtes(ws, [24, 11, 11, 11, 12, 12, 11, 11, 11, 12, 12, 12, 12, 11, 12, 12, 14, 11])
    r = blad_kop(ws, "Case E - Shift scheduling",
                 "Monthly rosters for the four departments of the M.-Mathilde hospital, built on the staffing of case D.")
    r = kopje(ws, r, "Key results per department (recommended roster = exact ILP)")
    rijen = []
    for d in DEPTS:
        t = res["toew"][d]
        nieuw = [n for n in t["actief"] if n["nieuw"]]
        ei = V[(d, kies_aanbevolen(V, d))]
        rijen.append([d, res["D"][d]["n"], sum(c["fte"] for c in t["comps"]), sum(n["rate"] for n in I["verpl"][d]),
                      len(t["in_"]), len(t["uit"]), len(nieuw), sum(n["rate"] for n in nieuw), len(t["pool"]),
                      None, None, None, None, ei["tekort"] + ei["tekort_t1"], ei["afstand_pct"], ei["uren_onbenut"],
                      None, None])
    r0 = r
    r = tabel(ws, r, ["Department", "Roster lines", "FTE budget", "FTE current staff", "Transferred in",
                      "Transferred out", "New hires", "New hires (FTE)", "Floating pool", "Penalty vertical method",
                      "Penalty automatic", "Penalty simulated annealing", "Penalty exact ILP", "Shortages",
                      "Distance to cyclic roster", "Unused hours (4 weeks)", "Personnel cost per year", "Share of budget"],
              rijen + [["Total"] + [None] * 17],
              fmt=[None, "0", DEC2, DEC2, "0", "0", "0", DEC2, "0", NUM, NUM, NUM, NUM, "0", PCT, NUM, EUR, PCT])
    for i, d in enumerate(DEPTS):
        rr = r0 + 1 + i
        e5 = lambda m, k: f"{E5}!{KL[k]}{E5RIJ[(d, m)]}"
        ma = kies_aanbevolen(V, d)
        for kol, m in ((10, M_VERT), (11, M_AUTO), (12, M_SA), (13, ma)):
            ws.cell(rr, kol, f"={e5(m, 'Penalty cost')}")
        ws.cell(rr, 17, f"={e5(ma, 'Personnel cost per year')}")
        ws.cell(rr, 18, f"={e5(ma, 'Share of budget')}")
    rt = r0 + 1 + len(DEPTS)
    ws.cell(rt, 1).font = VET
    for kol in list(range(2, 15)) + [16, 17]:
        kl = get_column_letter(kol)
        c = ws.cell(rt, kol, f"=SUM({kl}{r0 + 1}:{kl}{rt - 1})")
        c.font = VET
        c.number_format = ws.cell(rt - 1, kol).number_format
    ws.cell(rt, 18, f"=Q{rt}/SUM({','.join(BUDGET[d] for d in DEPTS)})").number_format = PCT
    ws.cell(rt, 18).font = VET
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
        [BLAD["param"], "Shifts, staffing, wages, budget, penalty weights and model settings"],
        [BLAD["verpl"], "Nurses per department with their contract rules (table 9.17)"],
        [BLAD["pref"], "Preference scores per nurse, day and shift (table 9.20)"],
        [BLAD["e0"], "Current 12-hour cyclic roster against its requirement"],
        [BLAD["e12"], "Roster lines of case D and the FTE budget per line"],
        [BLAD["e3"], "Assignment of nurses to lines (Giano) and floating pool"],
        [BLAD["e4"], "Monthly rosters of 28 days per department and method"],
        [BLAD["e5"], "Comparison of the scheduling methods and other weight sets"],
        [BLAD["e7"], "Trade-off between cost, patient and nurse satisfaction"],
        [BLAD["e8"], "Shortages when demand or absence changes"],
        [BLAD["e9"], "Buffer of 0-50% and leave always granted or refusable"],
        [BLAD["e10"], "Sensitivity of our own choices"],
    ]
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
                 "Lines of case D (policy S1) and how Giano filled the FTE budget per type, shift and working days.")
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
            ws.cell(r, 1, f"{SHIFT_NAAM[s]} (minimum {ro.minr[s]})").font = VET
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
            tot = (f"={GEW['W_tekort']}*({L('Shortage (nurses below minimum)')}+{L('Shortage of type 1')})"
                   f"+{GEW['W_voorkeur']}*{L('Total aversion')}+{GEW['W_overbezetting']}*{L('Overstaffing (nurses above minimum)')}"
                   f"+{GEW['W_cyclisch']}*{L('Changed days')}+{GEW['W_eerlijkheid']}*{L('Fairness (shifts off target)')}")
            pct = f"={L('Penalty cost')}/{KL['Penalty cost']}{E5RIJ[(d, M_ILP)]}-1" if (d, M_ILP) in E5RIJ else None
            rows.append([d, m, tot, pct, e["tekort"], e["tekort_t1"], e["diensten_met_tekort"],
                         e["overbezetting"], e["bezettingsgraad"], e["voorkeur"], e["gem_voorkeur_per_dag"], e["vt"],
                         e["eerlijkheid"], e["max_afw_uren"], e["uren_onbenut"],
                         e["afstand_pct"], e["afw_cyclisch"], e["afw_extra"], e["afw_geschrapt"], e["afw_ander"],
                         e["verpl_zonder_afw"], e["afstand_bezetting"], e["diensten"],
                         e["kost_contract"], e["kost_premies"], e["kost_overuren"],
                         f"={L('Contract wages (4 weeks)')}+{L('Allowances (4 weeks)')}+{L('Overtime (4 weeks)')}",
                         f"={L('Personnel cost (4 weeks)')}*{WEKEN}/4", f"={BUDGET[d]}",
                         f"={L('Personnel cost per year')}/{L('Budget case B')}", e["kost_onbenut"], e["loonkost_diensten"]])
    r = tabel(ws, E5_START, E5KOL, rows,
              fmt=[None, None, NUM, PCT, "0", "0", "0", "0", PCT, NUM, DEC2, NUM, DEC, DEC, NUM, PCT, "0", "0", "0", "0",
                   "0", PCT, "0", EUR, EUR, EUR, EUR, EUR, EUR, PCT, EUR, EUR])
    ws.cell(r, 2, "E6 - Other weight sets (department A, automatic method)").font = VET
    r += 1
    rows = []
    for naam, g, e, eb, buf in res["gevoelig"]:
        rows.append([naam, g["W_tekort"], g["W_voorkeur"], g["W_overbezetting"], g["W_cyclisch"], g["W_eerlijkheid"],
                     e["tekort"] + e["tekort_t1"], e["boven_min"], e["voorkeur"], e["afstand_pct"], e["eerlijkheid"],
                     e["uren_onbenut"], e["diensten"], e["kost"] * 13, eb["totaal"]])
    tabel(ws, r, ["Weight set", "Shortage weight", "Preference weight", "Overstaffing weight", "Cyclic roster weight",
                  "Fairness weight", "Shortage", "Nurses above minimum", "Total aversion", "Distance to cyclic roster",
                  "Fairness (shifts off target)", "Unused hours", "Shifts worked", "Personnel cost per year",
                  "Penalty with base weights"], rows, kolom=2,
          fmt=[None, "0", "0", "0", "0", "0", "0", "0", NUM, PCT, DEC, NUM, "0", EUR, NUM])

    if res.get("sweep"):
        schrijf_sweep(wb, res)
    schrijf_vraag(wb, res)
    if res.get("buffersweep"):
        schrijf_buffer(wb, res)
    if res.get("gevoelig_giano"):
        schrijf_gevoelig(wb, res)

    volgorde = [BLAD[k] for k in ("overzicht", "keuzes", "herkomst", "param", "verpl", "pref", "e0", "e12", "e3", "e4",
                                  "e5", "e7", "e8", "e9", "e10")]
    wb._sheets = [wb[n] for n in volgorde if n in wb.sheetnames] + [wb[n] for n in wb.sheetnames if n not in volgorde]
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws is wb.worksheets[0]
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
            basis = [["Base roster E4 (all new hires)", None, ref["kost"], ref["kost"] * 13,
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
    breedtes(ws, [32, 14, 11, 10, 13, 10, 11, 11, 10, 10, 13, 14, 10, 10, 11])
    r = blad_kop(ws, "E8 - Sensitivity to demand",
                 "Staffing stays fixed; only demand or absence changes. Every scenario is a new exact roster.")
    per = {}
    for v in res["vraag"]:
        per.setdefault(v["scenario"], {})[v["dept"]] = v
    r = kopje(ws, r, "Shortages per scenario (nurse shifts, 28 days)")
    r0 = r
    r = tabel(ws, r, ["Scenario", "Department A", "Department B", "Department C", "Department D", "Total"],
              [[sc] + [x[d]["tekort"] + x[d]["tekort_t1"] for d in DEPTS] + [None] for sc, x in per.items()],
              fmt=[None, "0", "0", "0", "0", "0"])
    for i in range(len(per)):
        rr = r0 + 1 + i
        ws.cell(rr, 6, f"=SUM(B{rr}:E{rr})").font = VET
    r = kopje(ws, r, "Details per scenario and department")
    rows = [[v["scenario"], "Average" if v.get("bron") == "gem" else "Service level", v["dept"], v["factor"],
             "/".join(map(str, v["minr"])), v["tekort"] + v["tekort_t1"], v["diensten_met_tekort"], v["boven_min"],
             v["bezettingsgraad"], v["uren_onbenut"], v["kost_onbenut"], v["kost"] * 13, v["gem_voorkeur_per_dag"],
             v["eerlijkheid"], v["afstand_pct"]] for v in res["vraag"]]
    tabel(ws, r, ["Scenario", "Demand basis", "Department", "Demand factor", "Minimum (E/L/N)", "Shortage",
                  "Shifts with shortage", "Nurses above minimum", "Coverage ratio", "Unused hours",
                  "Cost of unused hours (4 weeks)", "Personnel cost per year", "Average aversion", "Fairness",
                  "Distance to cyclic roster"], rows,
          fmt=[None, None, None, PCT0, None, "0", "0", "0", PCT, NUM, EUR, EUR, DEC2, DEC, PCT])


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
    sc = [v for v in res["vraag"] if v["ziek"] == 0 and v.get("bron", "sl") == "sl"]
    if sc:
        fig, ax = plt.subplots(figsize=(7, 4.5), dpi=150)
        for d, kl in zip(DEPTS, ("#257de0", "#f47230", "#00b894", "#6a4ce2")):
            pts = sorted((v["factor"], v["tekort"] + v["tekort_t1"]) for v in sc if v["dept"] == d)
            ax.plot([100 * (p[0] - 1) for p in pts], [p[1] for p in pts], marker="o", lw=2, c=kl, label=f"Dept {d}")
        ax.set_xlabel("Change in demand at service level 66%/55% (= case C), %")
        ax.set_ylabel("Shortages (nurse shifts, 4 weeks)")
        ax.set_title("Demand sensitivity with fixed staffing", loc="left", fontsize=11)
        ax.legend(frameon=False)
        fig.tight_layout()
        p = os.path.join(map_, "E8_demand_sensitivity.png")
        fig.savefig(p)
        plt.close(fig)
        gemaakt.append(p)
    bs = res.get("buffersweep")
    if bs:
        fig, ax = plt.subplots(figsize=(7, 4.5), dpi=150)
        for hard, kl, lab in ((True, "#257de0", "Leave always granted"), (False, "#f47230", "Leave may be refused (penalty 100)")):
            pts = [(100 * x["pct_gedekt"], x["kost"] * 13 / 1e6, x["buffer"]) for x in bs["rijen"] if x["verlof_hard"] == hard]
            ax.plot([p[0] for p in pts], [p[1] for p in pts], marker="o", ms=8, lw=2, c=kl, label=lab,
                    markeredgecolor="white", markeredgewidth=1.5)
            if hard:
                for xx, yy, b in pts:
                    ax.annotate(f"{100 * b:.0f}%", (xx, yy), textcoords="offset points", xytext=(-6, 8), ha="right",
                                fontsize=8, color="#666666")
        ax.set_xlabel("Shifts fully covered (%)")
        ax.set_ylabel("Personnel cost incl. float pool (M EUR / year)")
        ax.set_title("Buffer of case D (0-50%): cost against coverage, whole hospital", loc="left", fontsize=11)
        ax.legend(frameon=False, loc="upper left")
        fig.tight_layout()
        p = os.path.join(map_, "E9_buffer_cost_vs_coverage.png")
        fig.savefig(p)
        plt.close(fig)
        gemaakt.append(p)
    print(f"  {len(gemaakt)} PNG charts in {map_}")
    return gemaakt


def _buf_label(b):
    return f"{100 * b:.0f}%"


def buffer_marginaal(rijen):
    h = [r for r in rijen if r["verlof_hard"]]
    out = []
    for a, b in zip(h, h[1:]):
        dk = (b["kost"] - a["kost"]) * 13
        dpp = 100 * (b["pct_gedekt"] - a["pct_gedekt"])
        dt = a["tekort"] - b["tekort"]
        out.append(dict(van=a["buffer"], naar=b["buffer"], extra_kost=dk, extra_pp=dpp, minder_tekort=dt,
                        kost_per_pp=dk / dpp if dpp > 1e-9 else None,
                        kost_per_tekort=dk / (dt * 13) if dt > 0 else None,
                        extra_onbenut=b["uren_onbenut"] - a["uren_onbenut"]))
    return out


def schrijf_buffer(wb, res):
    I = res["I"]
    rij = res["buffersweep"]["rijen"]
    budget = sum(I["budget"].get(d) or 0 for d in DEPTS)
    ws = wb.create_sheet(BLAD["e9"])
    breedtes(ws, [10, 15, 24, 8, 10, 10, 10, 8, 14, 14, 14, 10, 11, 10, 11, 14, 12, 10, 11])
    r = blad_kop(ws, "E9 - Buffer and leave",
                 "For each buffer of case D: new lines, assignment and exact roster; leave is always granted or may be "
                 "refused at a penalty of 100.")
    leave = lambda x: "Always granted" if x["verlof_hard"] else "May be refused"
    r = kopje(ws, r, "Whole hospital (cost includes the floating pool; reorientation cost is one-off)")
    rows = [[_buf_label(x["buffer"]), leave(x), "  ".join(f"{d} {'/'.join(map(str, x['eis'][d]))}" for d in DEPTS),
             x["lijnen"], x["mensen"], x["aanw_n"], x["aanw_fte"], x["pool"], x["kost"] * 13,
             x["herorient_kost"], x["kost"] * 13 + x["herorient_kost"], x["kost"] * 13 / budget if budget else None, x["pct_gedekt"], x["tekort"], x["uren_onbenut"],
             x["kost_onbenut"] * 13, x["sterke_aversie"], x["verlof_toegekend"], x["verlof_geweigerd"]] for x in rij]
    r = tabel(ws, r, ["Buffer", "Leave", "Cyclic requirement (E/L/N)", "Lines", "Nurses (incl. pool)", "New hires",
                      "New hires (FTE)", "Floating pool", "Personnel cost per year", "Reorientation cost (one-off)",
                      "Cost in year 1 incl. reorientation", "Share of budget",
                      "Shifts fully covered", "Shortage (4 weeks)", "Unused hours (4 weeks)",
                      "Cost of unused hours and pool per year", "Shifts with strong aversion", "Leave granted",
                      "Leave days refused"], rows,
              fmt=[None, None, None, "0", "0", "0", DEC2, "0", EUR, EUR, EUR, PCT, PCT, "0", NUM, EUR, "0", PCT, "0"])
    r = kopje(ws, r, "Extra cost per buffer step (leave always granted)")
    rows = [[f"{_buf_label(x['van'])} to {_buf_label(x['naar'])}", x["extra_kost"], x["extra_pp"] / 100, x["minder_tekort"],
             x["kost_per_pp"], x["kost_per_tekort"], x["extra_onbenut"]] for x in buffer_marginaal(rij)]
    r = tabel(ws, r, ["Step", "Extra cost per year", "Extra shifts fully covered", "Fewer shortages (4 weeks)",
                      "Cost per percentage point", "Cost per avoided shortage", "Extra unused hours (4 weeks)"], rows,
              fmt=[None, EUR, PCT, "0", EUR, EUR, NUM])
    r = kopje(ws, r, "Per department")
    rows = []
    for x in rij:
        for d in DEPTS:
            v = x["dept"][d]
            rows.append([_buf_label(x["buffer"]), leave(x), d, "/".join(map(str, x["eis"][d])), v["lijnen"], v["mensen"],
                         v["aanw_fte"], v["in_"], v["uit"], v["kost"] * 13,
                         v["kost"] * 13 / I["budget"][d] if I["budget"].get(d) else None, v["pct_gedekt"],
                         v["tekort"] + v["tekort_t1"], v["uren_onbenut"], v["sterke_aversie"], v["verlof_toegekend"],
                         v["verlof_geweigerd"]])
    tabel(ws, r, ["Buffer", "Leave", "Department", "Cyclic requirement (E/L/N)", "Lines", "Nurses", "New hires (FTE)",
                  "Transferred in", "Transferred out", "Personnel cost per year", "Share of budget", "Shifts fully covered",
                  "Shortage (4 weeks)", "Unused hours (4 weeks)", "Shifts with strong aversion", "Leave granted",
                  "Leave days refused"], rows,
          fmt=[None, None, None, None, "0", "0", DEC2, "0", "0", EUR, PCT, PCT, "0", NUM, "0", PCT, "0"])


def schrijf_gevoelig(wb, res):
    g = res["gevoelig_giano"]
    ws = wb.create_sheet(BLAD["e10"])
    breedtes(ws, [22, 12, 12, 10, 10, 11, 13, 12, 12, 14, 10])
    r = blad_kop(ws, "E10 - Sensitivity of our own choices",
                 "One choice changed at a time; everything else as in the base case.")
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
    r = tabel(ws, r, ["Type 1 per shift", "Department", "Missing nurses", "Missing type 1", "Shifts fully covered",
                      "Nurses above minimum", "Shifts with strong aversion", "Total aversion", "Personnel cost per year"],
              rows, fmt=["0", None, "0", "0", PCT, "0", "0", NUM, EUR])
    r = kopje(ws, r, "Reorientation cost of transfers (productivity and number of reorientation shifts)")
    rows = [[x["productiviteit"], x["diensten"], x["verhuisd"], x["kost"], x["pool_maand_kost"],
             "yes" if x["goedkoper_dan_pool"] else "no", x["breakeven_diensten"]] for x in res["gevoelig_herorient"]]
    tabel(ws, r, ["Productivity", "Reorientation shifts", "Nurses transferred", "Total one-off cost",
                  "Pool wages of these nurses (4 weeks)", "Cheaper than the pool?", "Break-even shifts"],
          rows, fmt=[PCT0, "0", "0", EUR, EUR, None, DEC])


def keuzes(res):
    I = res["I"]
    g = I["gewichten"]
    vak = ", ".join(f"{d} {100 * res['vakantie'][d]:.1f}%" for d in DEPTS)
    cyc = ", ".join(f"{d} {'/'.join(str(x) for x in I['cyc'][d])}" for d in DEPTS)
    mini = ", ".join(f"{d} {'/'.join(str(x) for x in I['min'][d])}" for d in DEPTS)
    K = [
        ("Data", "Day 1 of the roster is a Monday.", "Case D uses Monday to Sunday, so the roster lines match."),
        ("Data", "Shifts of case C (scenario 6): Early 06-15, Late 15-21, Night 21-06. The 'Day' column of table 9.20 is not used.",
         "This is the shift system we recommended in memo 2."),
        ("Data", "A score of 100 in table 9.20 is a leave day or requested day off and is always granted.",
         "Section 6.2: leave days are always granted."),
        ("Data", "'No early shifts', 'Only late shifts' and 'No weekend shifts' are hard contract rules; 'Preference for ...' is a wish.",
         "A ban is part of the contract; wishes are already in the preference scores."),
        ("Demand", f"The monthly roster covers the minimum of case C ({mini}); every nurse above it counts as overstaffing.",
         "Feedback: no buffer in case E, only cover demand; a changing demand is tested separately (E8)."),
        ("Demand", f"Required nurses per shift for the roster lines = demand of case C x 1.25, rounded up once at the end ({cyc}).",
         "Rounding is a decision, not a new input, so it happens only once (134 lines instead of 144)."),
        ("Demand", f"At least {I['t1_min_rooster']:.0f} type 1 nurse per shift in the monthly roster and {I['t1_min_cyclisch']} in the cyclic roster.",
         "Chapter 5; case D raises the requirement by 25% for the staffing."),
        ("Hours", "A 9-hour shift pays 8 hours, a 6-hour Late shift 6 hours; a 5-day Late line is 0.75 FTE.",
         "Taken over from memo 2 and case D."),
        ("Hours", "Target hours per 4 weeks = employment rate x 160 hours, lower only when a nurse asks more days off than her contract gives.",
         f"Holiday in this month: {vak} of contract days, close to 1/12 (8.3%), so the month is representative."),
        ("Hours", "No overtime: nobody works more than the target hours (all methods and scenarios).",
         "Group decision; working fewer hours is allowed (unused hours) and costs fairness points."),
        ("Cost", "Personnel cost = contract wage of everyone on the payroll (also during leave) + allowances for nights, Late and weekends (table 9.16).",
         "Feedback: people on leave also cost money. Year = 13 x 4 weeks."),
        ("Cost", "Budget check against the budget of case B (service level 60%).", "Links to the budget question of cases B and D."),
        ("Roster lines", "Policy S1 of case D: 5 days on, 2 days off, no identical weekend; lines recalculated with Pedro's two-step method.",
         "Preference of Annabelle and recommendation of memo 2."),
        ("Roster lines", "Part-timers get a full 5-day line; their extra days off are planned in the monthly roster.", "Section 6.4."),
        ("Giano", f"Steps 0-3 of section 6.4: penalty {I['P_kan_niet']:.0f} if a nurse may not work a line, {I['P_geen_voorkeur']:.0f} for another shift than preferred, {I['P_dag']:.0f} per unwanted day; no assignment from {I['drempel']:.0f}.",
         "The case gives these as examples; E10 shows that the result is stable."),
        ("Giano", "Order: type 1 first, then Night, Early, Late; a type 1 nurse may take a type 2 line.",
         "Type 1 nurses are scarce and nights are the hardest to fill."),
        ("Giano", f"A nurse without a line in her own department is first transferred to an open line elsewhere; the floating pool stays below {100 * I['max_floating']:.0f}%.",
         "Feedback: keep floating nurses to a minimum; a transfer saves a new hire."),
        ("Giano", f"A transfer has a one-off reorientation cost = {int(I['herorient_diensten'])} shifts x 8 hours x [(1 - {I['herorient_productiviteit']:.2f}) x base hourly wage + {I['herorient_begeleiding']:.2f} x base hourly wage of type 1]: about 300 EUR for type 2 and 360 EUR for type 1.",
         "Gnanlet & Gilland (2014), European Journal of Operational Research 238(1): lower productivity when nurses work in another unit. Shown separately in E3 and E9, not in the yearly cost."),
        ("Giano", "New hires: employment rate = remaining budget, rounded to 0.25 (at least 0.5); preference 5 for every shift.",
         "Section 6.4: new nurses are 'all equal and indifferent'."),
        ("Monthly roster", "28 days; hard rules: one shift per day, leave, contract rules, at most 6 working days per week and in a row, no Early or Late after a Night.",
         "Section 6.2 and the course template."),
        ("Monthly roster", f"Weights of table 9.18: shortage {g['W_tekort']:.0f}, preferences {g['W_voorkeur']:.0f} per point, overstaffing {g['W_overbezetting']:.0f}, fairness {g['W_eerlijkheid']:.0f}; cyclic roster {g['W_cyclisch']:.0f} per changed day.",
         "The weight of the cyclic roster is 'to be decided' in the case; the scheduler is only slightly interested in it."),
        ("Methods", "Vertical (current method), automatic heuristic, simulated annealing and exact ILP use the same staffing and objective.",
         "Sections 6.2-6.4 and the lecture on meta-heuristics."),
        ("Methods", f"Simulated annealing starts from the cyclic roster: {int(I['sa_iteraties']):,} steps, temperature from {I['sa_T0']:g} to {I['sa_Teind']:g}.",
         "Small moves that keep all hard rules; the best roster found is kept."),
        ("Methods", f"Exact ILP stops within {100 * I['mip_gap']:.1f}% of the optimum.", "Feedback: optimality gap of 0.2 to 0.5%."),
        ("Trade-offs", f"E7: {int(I['sweep_runs'])} rosters with random weights for cost, patient care, preferences and the cyclic roster; the model decides which new hires it uses.",
         "Feedback: vary the weights many times and show what a point of satisfaction costs."),
        ("Trade-offs", "Price of a point = slope of the efficient frontier (regression over the Pareto-efficient rosters without shortage).",
         "Only Pareto-efficient rosters are real choices."),
        ("Scenarios", "E8: demand -10% to +25% at the service level of case C, average demand +0% to +20%, and 5% extra absence.",
         "Feedback: treat demand as fixed first, then show what happens when it changes."),
        ("Scenarios", "E9: buffer of case D from 0% to 50%, with leave always granted or refusable at a penalty of 100.",
         "Is 25% buffer enough? That can only be judged after case E."),
        ("Scenarios", "E10: Giano threshold 1-50, other penalties for wishes and 0-2 type 1 nurses per shift.",
         "These are our own choices, so we test whether the conclusions depend on them."),
    ]
    return [[i + 1] + list(k) for i, k in enumerate(K)]
