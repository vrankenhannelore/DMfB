"""Case E (shift scheduling): solves E0-E9 and writes Case_E.xlsx and Case_E_inleverbestand.xlsx.

Run:  python case_e.py [--quick] [--no-sweep] [--sweep N]
Shift codes in the code: 0 = Early, 1 = Late, 2 = Night, 3 = free.
"""
import math
import os
import random
import re
import sys
import time

import numpy as np
import openpyxl
import pulp

HIER = os.path.dirname(os.path.abspath(__file__))
BESTAND = os.path.join(HIER, "Case_E.xlsx")
GRAFIEKEN = os.path.join(HIER, "grafieken")
INLEVER_BRON = os.path.join(HIER, "bronbestanden", "Case_E_input_ingevuld.xlsx")
INLEVER_DOEL = os.path.join(HIER, "Case_E_inleverbestand.xlsx")

DEPTS = ["A", "B", "C", "D"]
OPT = ["E", "L", "N", "F"]
SHIFTS = [0, 1, 2]
F = 3
DAGNAAM = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
WEEKEND = {5, 6}
SEED = 2026


def arg_waarde(naam, standaard=None):
    """Leest '--naam waarde' of '--naam=waarde' van de opdrachtregel."""
    for k, a in enumerate(sys.argv):
        if a == naam and k + 1 < len(sys.argv):
            return sys.argv[k + 1]
        if a.startswith(naam + "="):
            return a.split("=", 1)[1]
    return standaard


SNEL = "--quick" in sys.argv or "--snel" in sys.argv
GEEN_SWEEP = "--no-sweep" in sys.argv or "--geen-sweep" in sys.argv
SWEEP_BESTAND = os.path.join(HIER, "e7_sweep_results.json")

BLAD = dict(overzicht="Overview", keuzes="Assumptions", herkomst="Inputs A-D", param="Parameters", verpl="Nurses",
            pref="Preferences", e0="E0 Current roster", e12="E1-E2 Lines and budget", e3="E3 Assignment",
            e4="E4 Rosters", e5="E5-E6 Methods", e7="E7 Trade-offs", e8="E8 Demand",
            e9="E9 Sensitivity", lit="Literature buffers")
INPUT_BLADEN = (BLAD["herkomst"], BLAD["param"], BLAD["lit"], BLAD["verpl"], BLAD["pref"])
LIT_BRON = os.path.join(HIER, "bronbestanden", "CaseE_Input_Staffing_Buffers_v2.xlsx")
LIT_KOP_PAR = "Parameters of the literature-based buffers (P1-P32)"
LIT_KOP_EIS = "Requirements per department and shift"
LIT_KOP_SAM = "Summary per department"
LIT_KOP_BRON = "Sources"

PARAM_LABELS = dict(
    t1_min_rooster="Type 1 nurses per shift, every day",
    dagen_op="Working days per line",
    identiek_weekend="Identical weekend rule (1 = yes)",
    horizon_dagen="Days in the monthly roster",
    max_werkdagen_week="Max. working days per week",
    max_opeenvolgend="Max. consecutive working days",
    rooster_marge="Roster target: N + margin for absence not yet in the roster (1 = yes, 0 = plan P)",
    uren_per_fte_week="Paid hours per FTE per week",
    weken_per_jaar="Weeks per year",
    W_tekort="Shortage below roster target R (per missing nurse)",
    W_onder_N="Shortage below minimum present N (per missing nurse, on top of shortage below R)",
    W_voorkeur="Nurse preferences (per aversion point)",
    W_overbezetting="Overstaffing (per nurse above requirement)",
    W_cyclisch="Deviation from cyclic roster (per day)",
    W_eerlijkheid="Fairness (per 8 hours off target)",
    P_kan_niet="Penalty: nurse may not work the line",
    P_geen_voorkeur="Penalty: other shift than preferred",
    P_dag="Penalty: per unwanted day",
    drempel="Threshold: no assignment from score",
    P_substitutie="Penalty: type 1 on a type 2 line",
    voorkeur_nieuw="Preference score of new hires",
    max_floating="Max. share of nurses in floating pool",
    overuren_factor="Overtime wage factor",
    mip_gap="Optimality gap",
    ilp_tijdslimiet="Time limit per roster (s, 0 = none)",
    sa_iteraties="Simulated annealing: steps",
    sa_T0="Simulated annealing: start temperature",
    sa_Teind="Simulated annealing: end temperature",
    sweep_runs="Weight sweep: number of rosters",
    sweep_dept="Weight sweep: department(s)",
    herorient_diensten="Reorientation shifts after a transfer",
    herorient_productiviteit="Productivity during reorientation",
    herorient_begeleiding="Share of a shift spent on guidance (type 1)",
    float_productiviteit="Productivity in another department (case F)",
)
LABEL_PARAM = {v: k for k, v in PARAM_LABELS.items()}
SHIFT_NAAM = ["Early", "Late", "Night"]


class InputFout(Exception):
    """Fout in de inputs die het model niet zelf kan oplossen (duidelijke melding)."""


def solver(tijdslimiet=None, gap=None, threads=None):
    """Kies een MILP-solver."""
    kandidaten = []
    tijdslimiet = tijdslimiet or None
    try:
        kandidaten.append(pulp.HiGHS(msg=False, timeLimit=tijdslimiet, gapRel=gap, threads=threads))
    except Exception:
        pass
    try:
        kandidaten.append(pulp.PULP_CBC_CMD(msg=False, timeLimit=tijdslimiet, gapRel=gap, threads=threads))
    except Exception:
        pass
    for s in kandidaten:
        try:
            if s.available():
                return s
        except Exception:
            pass
    raise RuntimeError("No MILP solver found: pip install highspy")


def tijd_kort(t):
    """Tijdslimiet voor de extra ILP's (E8-E9): None blijft None (geen limiet), anders hoogstens 30 s."""
    return None if not t else min(t, 30)


def zoek_rij(ws, tekst, kolom=1, vanaf=1, exact=False):
    for r in range(vanaf, ws.max_row + 1):
        v = ws.cell(r, kolom).value
        if isinstance(v, str) and (v.strip() == tekst if exact else v.strip().startswith(tekst)):
            return r
    raise InputFout(f"'{tekst}' not found on sheet '{ws.title}' (column {kolom}). Run bouw_inputs.py first.")


def patroon_dagen(p, dagen_op=5):
    """Roosterlijn p (startdag 0=ma .. 6=zo) werkt `dagen_op` opeenvolgende
    dagen en is dan vrij. Identiek aan de patronen van case D (D_Patronen)."""
    return {(p + k) % 7 for k in range(dagen_op)}


def getal(v, standaard=None):
    """Zet een Excel-waarde om naar een getal (ook '0,5' met komma). None als het niet lukt."""
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v) if not (isinstance(v, float) and math.isnan(v)) else standaard
    if isinstance(v, str):
        try:
            return float(v.strip().replace(",", "."))
        except ValueError:
            return standaard
    return standaard


STANDAARD = dict(t1_min_rooster=1, dagen_op=5, horizon_dagen=28, max_werkdagen_week=6,
                 max_opeenvolgend=6, rooster_marge=1, uren_per_fte_week=40, weken_per_jaar=52,
                 W_tekort=100, W_onder_N=1000, W_voorkeur=1, W_overbezetting=20, W_cyclisch=1, W_eerlijkheid=5,
                 P_kan_niet=10, P_geen_voorkeur=5, P_dag=1, drempel=10, P_substitutie=3, voorkeur_nieuw=5,
                 max_floating=0.02, overuren_factor=1.0, mip_gap=0.005, ilp_tijdslimiet=0,
                 sa_iteraties=2000000, sa_T0=20.0, sa_Teind=0.05, sweep_runs=500,
                 herorient_diensten=3, herorient_productiviteit=0.5, herorient_begeleiding=0.25,
                 float_productiviteit=0.75)


def lees_inputs():
    if not os.path.exists(BESTAND):
        raise InputFout(f"{BESTAND} not found. Put case_e.py in the same folder as Case_E.xlsx.")
    try:
        wb = openpyxl.load_workbook(BESTAND, data_only=True)
    except PermissionError:
        raise InputFout("Case_E.xlsx is open in Excel. Close it and run again.")
    for blad in (BLAD["param"], BLAD["verpl"], BLAD["pref"]):
        if blad not in wb.sheetnames:
            raise InputFout(f"Sheet '{blad}' is missing in Case_E.xlsx. Run bouw_inputs.py first.")
    I = {"waarschuwingen": []}
    waarsch = I["waarschuwingen"]

    ws = wb[BLAD["param"]]
    for rr in range(1, ws.max_row + 1):
        label, v = ws.cell(rr, 1).value, ws.cell(rr, 2).value
        k = LABEL_PARAM.get(label.strip()) if isinstance(label, str) else None
        if k in STANDAARD:
            g = getal(v)
            if g is not None:
                I[k] = g
        if k == "sweep_dept" and v:
            I["sweep_dept"] = [d for d in str(v).upper() if d in DEPTS]
    for k, v in STANDAARD.items():
        if k not in I:
            I[k] = v
            waarsch.append(f"Parameter '{PARAM_LABELS.get(k, k)}' is missing or not a number: default value {v} used.")
    I.setdefault("sweep_dept", ["A"])
    r = zoek_rij(ws, "Shift", exact=True)
    I["betaalde_uren"] = [getal(ws.cell(r + 1 + i, 5).value, d) for i, d in enumerate((8, 6, 8))]
    I["fte_lijn"] = [u * I["dagen_op"] / I["uren_per_fte_week"] for u in I["betaalde_uren"]]
    lees_literatuur(I, wb)
    I["gewichten"] = dict(W_tekort=I["W_tekort"], W_onder_N=I["W_onder_N"], W_voorkeur=I["W_voorkeur"],
                          W_overbezetting=I["W_overbezetting"], W_cyclisch=I["W_cyclisch"],
                          W_eerlijkheid=I["W_eerlijkheid"])

    H = int(I["horizon_dagen"])
    I["verpl"], I["oud_rooster"], I["oud_eis"] = {}, {}, {}
    ws, wp = wb[BLAD["verpl"]], wb[BLAD["pref"]]
    for d in DEPTS:
        rd = zoek_rij(ws, f"Department {d}", exact=True)
        lijst = []
        rr = rd + 2
        while ws.cell(rr, 1).value:
            c = [ws.cell(rr, k).value for k in range(1, 13)]
            try:
                dv = [DAGNAAM.index(x.strip()) for x in str(c[10] or "").split(",") if x.strip()]
                dw = [DAGNAAM.index(x.strip()) for x in str(c[11] or "").split(",") if x.strip()]
            except ValueError:
                raise InputFout(f"Nurse {c[0]} (department {d}): preferred days must be written like 'Mon, Tue' "
                                f"(found: '{c[10]}' / '{c[11]}').")
            vd = str(c[9]).strip().capitalize() if c[9] else None
            if vd and vd not in SHIFT_NAAM:
                waarsch.append(f"{c[0]}: preferred shift '{c[9]}' unknown (Early/Late/Night): ignored.")
                vd = None
            lijst.append(dict(id=str(c[0]).strip(), type=getal(c[1]), rate=getal(c[2]), stip=c[3], oud=str(c[4] or ""),
                              kan=[bool(c[5]), bool(c[6]), bool(c[7])], geen_weekend=bool(c[8]),
                              voorkeur_dienst=(SHIFT_NAAM.index(vd) if vd else None),
                              dagen_vrij=set(dv), dagen_werk=set(dw), nieuw=False, herkomst=d, dept=d))
            rr += 1
        r1 = zoek_rij(ws, "Current cyclic coverage requirement", vanaf=rd)
        I["oud_eis"][d] = [ws.cell(r1 + 2, k).value for k in range(1, 15)]
        pref, pref5 = {}, {}
        rr = zoek_rij(wp, f"Department {d}", exact=True) + 3
        while wp.cell(rr, 1).value:
            nid = str(wp.cell(rr, 1).value).strip()
            m = np.zeros((H, 4))
            for dag in range(H):
                blok = [getal(wp.cell(rr, 2 + dag * 5 + j).value) for j in range(5)]
                m[dag] = [blok[0], blok[2], blok[3], blok[4]] if None not in (blok[0], blok[2], blok[3], blok[4])                     else [np.nan] * 4
            pref[nid] = m
            pref5[nid] = [[getal(wp.cell(rr, 2 + dag * 5 + j).value) for j in range(5)] for dag in range(H)]
            rr += 1
        for n in lijst:
            if n["id"] not in pref:
                raise InputFout(f"Nurse {n['id']} (department {d}) has no row on sheet '{BLAD['pref']}'.")
            n["pref"] = pref[n["id"]]
            n["pref5"] = pref5[n["id"]]
        I["verpl"][d] = lijst
    controleer_inputs(I)
    return I


LIT_NODIG = ["P1", "P2", "P3", "P4", "P5", "P6", "P7", "P8", "P10", "P11", "P14", "P15", "P16", "P17", "P18", "P19",
             "P20", "P21", "P22", "P23", "P24", "P25", "P26", "P27", "P28", "P29", "P30"]


def lees_literatuur(I, wb):
    """Leest blad 'Literature buffers': parameters P1-P32, ruwe piekvraag en uren per dienst, case D ter vergelijking."""
    if BLAD["lit"] not in wb.sheetnames:
        raise InputFout(f"Sheet '{BLAD['lit']}' is missing in Case_E.xlsx. Run bouw_inputs.py first.")
    ws = wb[BLAD["lit"]]
    r = zoek_rij(ws, LIT_KOP_PAR) + 1
    I["lit"], I["lit_label"] = {}, {}
    rr = r + 1
    while ws.cell(rr, 1).value and re.fullmatch(r"P\d+", str(ws.cell(rr, 1).value).strip()):
        pid = str(ws.cell(rr, 1).value).strip()
        I["lit"][pid] = getal(ws.cell(rr, 3).value)
        I["lit_label"][pid] = ws.cell(rr, 2).value
        rr += 1
    ontbreekt = [p for p in LIT_NODIG if I["lit"].get(p) is None]
    if ontbreekt:
        raise InputFout(f"Sheet '{BLAD['lit']}': parameter(s) {', '.join(ontbreekt)} missing or not a number.")
    r = zoek_rij(ws, LIT_KOP_EIS) + 1
    I["lit_rijen"] = {d: [None] * 3 for d in DEPTS}
    rr = r + 1
    while ws.cell(rr, 1).value in DEPTS:
        d, s = ws.cell(rr, 1).value, SHIFT_NAAM.index(ws.cell(rr, 2).value)
        I["lit_rijen"][d][s] = dict(uren=getal(ws.cell(rr, 3).value), piek=getal(ws.cell(rr, 4).value),
                                    case_d=getal(ws.cell(rr, 16).value),
                                    bron={k: getal(ws.cell(rr, c).value) for k, c in (("N", 17), ("P", 18), ("Q", 19), ("X", 20))})
        rr += 1
    for d in DEPTS:
        if any(x is None or x["uren"] is None or x["piek"] is None for x in I["lit_rijen"][d]):
            raise InputFout(f"Sheet '{BLAD['lit']}': hours or peak demand missing for department {d}.")
    r = zoek_rij(ws, LIT_KOP_SAM) + 1
    I["lijnen_case_d"] = {ws.cell(r + 1 + i, 1).value: getal(ws.cell(r + 1 + i, 3).value) for i in range(4)}
    L = I["lit"]
    I["budget"] = {d: L[f"P{26 + i}"] for i, d in enumerate(DEPTS)}  # case B: 66% need per department
    I["budget_reserve"] = L.get("P34") or 0.0  # case B: central reserve, not assigned to a department
    w1 = [L["P22"], L["P23"], L["P24"]]
    I["loon"] = {}
    for s in SHIFTS:
        for t, f in ((1, 1.0), (2, L["P20"])):
            I["loon"][(t, s)] = (w1[s] * f, w1[s] * f * L["P21"])
    I["eis"] = literatuur_eis(I)


def afwezigheid(L):
    """P12: totale afwezigheid als deel van de contracttijd (verlof, feestdagen, ziekte, opleiding, eindeloopbaan)."""
    return (L["P3"] / L["P1"] + L["P4"] / L["P1"] + L["P5"] + L["P6"] * L["P7"] + L["P8"] / L["P2"]
            + L["P10"] * L["P11"] / L["P1"])


def roostermarge(I, verpl, L=None):
    """Roosterdoel R (beslissing 9 dec): het maandrooster plant N + een marge voor de afwezigheid die nog NIET in
    het rooster zichtbaar is, in plaats van P = N x 1/(1 - 23,9%). Anders telt het verlof dat al als dag met score
    100 (tabel 9.20) uit het rooster is gehaald dubbel. Lijnen en aanwervingen blijven op P (x 1.314).
    marge = onvoorziene afwezigheid (P31 = ziekte P5 + P6 x P7)
          + max(0, planbare afwezigheid (P32 = verlof, feestdagen, opleiding, eindeloopbaan) - zichtbaar verlof)
    zichtbaar verlof = verlofuren die het rooster al wegneemt / contracturen (zelfde maat als 'vakantie_uren';
    nieuwe aanwervingen hebben nog geen verlof in het rooster en tellen mee met 0)."""
    L = L or I["lit"]
    onvoorzien = L["P5"] + L["P6"] * L["P7"]
    planbaar = L["P3"] / L["P1"] + L["P4"] / L["P1"] + L["P8"] / L["P2"] + L["P10"] * L["P11"] / L["P1"]
    H, u = int(I["horizon_dagen"]), float(I["betaalde_uren"][0])
    contract = vakantie = 0.0
    for n in verpl:
        cu = n["rate"] * I["uren_per_fte_week"] * H / 7
        vrij = int(np.asarray(n.get("verlof_plan", n["verlof"])).sum())
        contract += cu
        vakantie += max(0.0, cu - u * (H - vrij))
    zichtbaar = vakantie / contract if contract else 0.0
    marge = onvoorzien + max(0.0, planbaar - zichtbaar)
    return dict(onvoorzien=onvoorzien, planbaar=planbaar, zichtbaar=zichtbaar, marge=marge, factor=1 / (1 - marge))


def roosterdoel(I, P, N, verpl, L=None):
    """Roosterdoel R per dienst = MIN(P, MAX(N, ROUNDUP(N x 1/(1 - marge)))); P als rooster_marge = 0."""
    if not int(I.get("rooster_marge", 0) or 0):
        return list(P)
    f = roostermarge(I, verpl, L)["factor"]
    return [min(int(p), max(int(n), naar_boven(n * f))) for p, n in zip(P, N)]


def naar_boven(x):
    """ROUNDUP van Excel, zonder dat afrondingsruis (bv. 14.0000000001) een extra verpleegkundige geeft."""
    return int(math.ceil(round(x, 9)))


def excel_round(x):
    """ROUND(x, 0) van Excel: halven naar boven."""
    return int(math.floor(x + 0.5 + 1e-9))


def literatuur_eis(I, wijziging=None, vraagfactor=1.0):
    """Eisen per dienst met de literatuurbuffers, exact zoals blad Requirements van het bronbestand:
    M = piekvraag x vermoeidheid x overdracht; N = ROUNDUP(M); P = ROUNDUP(N x afwezigheidsfactor);
    Q = ROUNDUP(7 P / 5); X = ROUNDUP(7 x ROUNDUP(1 x factor) / 5); type-1-lijnen = MAX(X, ROUND(P19 x Q))."""
    w = dict(wijziging or {})
    L = dict(I["lit"], **{k: v for k, v in w.items() if k.startswith("P")})
    factor = w.get("afwezigheidsfactor") or 1 / (1 - afwezigheid(L))
    uit = {}
    for d in DEPTS:
        e = dict(M=[], N=[], P=[], Q=[], X=[], T1=[], factor=factor)
        for s in SHIFTS:
            rij = I["lit_rijen"][d][s]
            u = rij["uren"]
            lengte = 1 if u <= 8 else 1 + (L["P14"] - 1) / 2 * (u - 8)
            tijd = (1, L["P15"], L["P16"])[s]
            vermoeid = 1 + L["P17"] * ((lengte - 1) + (tijd - 1))
            overdracht = u / (u - L["P18"] / 60)
            m = rij["piek"] * vraagfactor * vermoeid * overdracht
            n = naar_boven(m)
            p = naar_boven(n * factor)
            q = naar_boven(7 * p / I["dagen_op"])
            x = naar_boven(7 * naar_boven(I["t1_min_rooster"] * factor) / I["dagen_op"])
            for k, v in (("M", m), ("N", n), ("P", p), ("Q", q), ("X", x), ("T1", max(x, excel_round(L["P19"] * q)))):
                e[k].append(v)
        uit[d] = e
    return uit


def lijnkost_jaar(I, eis, d):
    """Loonkost van de lijnen per jaar zoals in het bronbestand (tabel 9.16, aandeel type 1 = P19, weekendpremie P21)."""
    L = I["lit"]
    w1 = [L["P22"], L["P23"], L["P24"]]
    mix = L["P19"] + (1 - L["P19"]) * L["P20"]
    return sum(q * w1[s] for s, q in enumerate(eis[d]["Q"])) * mix * 5 * (5 + 2 * L["P21"]) / 7 * L["P25"]


def vraag_scenario(I, d, f):
    """In te plannen (P) en minimaal aanwezige (N) verpleegkundigen per dienst als de ruwe vraag met factor f verandert (E8)."""
    e = literatuur_eis(I, vraagfactor=f)[d]
    return e["P"], e["N"]


def controleer_inputs(I):
    """Robuustheid (case F): vang datafouten op met een duidelijke boodschap."""
    fouten, w = [], I["waarschuwingen"]
    H = int(I["horizon_dagen"])
    if H % 7 != 0 or H <= 0:
        fouten.append(f"Days in the monthly roster = {H}: must be a multiple of 7.")
    for k in ("W_tekort", "W_onder_N", "W_voorkeur", "W_overbezetting", "W_cyclisch", "W_eerlijkheid"):
        if I[k] < 0:
            fouten.append(f"Weight '{PARAM_LABELS[k]}' = {I[k]} is negative.")
    L = I["lit"]
    afw = afwezigheid(L)
    if not (0 <= afw < 0.6):
        fouten.append(f"Total absence (P12) = {afw:.1%}: expected between 0% and 60%.")
    for pid in ("P5", "P11", "P17", "P19", "P20"):
        if not (0 <= L[pid] <= 1):
            fouten.append(f"{pid} ({I['lit_label'].get(pid)}) = {L[pid]}: expected a share between 0 and 1.")
    if L["P6"] not in (0, 1):
        fouten.append(f"P6 (long-term sickness switch) = {L['P6']}: must be 0 or 1.")
    for pid in ("P22", "P23", "P24"):
        if L[pid] <= 0:
            fouten.append(f"{pid} ({I['lit_label'].get(pid)}) = {L[pid]}: wage must be > 0.")
    for d in DEPTS:
        for s in SHIFTS:
            rij = I["lit_rijen"][d][s]
            if rij["piek"] < 0:
                fouten.append(f"Department {d}, {SHIFT_NAAM[s]}: raw peak demand is negative.")
            if L["P18"] / 60 >= rij["uren"]:
                fouten.append(f"Handover (P18 = {L['P18']} min) is longer than the {SHIFT_NAAM[s]} shift.")
        e = I["eis"][d]
        for s in SHIFTS:
            if e["Q"][s] * I["dagen_op"] < 7 * e["P"][s]:
                fouten.append(f"Department {d}, {SHIFT_NAAM[s]}: {e['Q'][s]} lines cannot cover {e['P'][s]} nurses every day.")
            if not (e["N"][s] <= e["P"][s] and e["T1"][s] <= e["Q"][s]):
                fouten.append(f"Department {d}, {SHIFT_NAAM[s]}: requirements N <= P and type-1 lines <= Q do not hold.")
        bron = {k: [I["lit_rijen"][d][s]["bron"][k] for s in SHIFTS] for k in ("N", "P", "Q", "X")}
        eigen = {k: e[k] for k in ("N", "P", "Q", "X")}
        if any(None not in bron[k] and bron[k] != eigen[k] for k in bron):
            w.append(f"Department {d}: requirements {eigen} differ from the source file {bron} "
                     f"(parameters on sheet '{BLAD['lit']}' were changed).")
    if not (0 <= I["max_floating"] <= 0.2):
        fouten.append(f"Max. share in floating pool = {I['max_floating']}: expected a share between 0 and 0.2.")
    if not (0 <= I["herorient_productiviteit"] <= 1):
        fouten.append(f"Productivity during reorientation = {I['herorient_productiviteit']}: expected a fraction between 0 and 1.")
    if I["herorient_diensten"] < 0:
        fouten.append(f"Reorientation shifts = {I['herorient_diensten']}: expected 0 or more.")
    if not (0 <= I["herorient_begeleiding"] <= 1):
        fouten.append(f"Share of a shift spent on guidance = {I['herorient_begeleiding']}: expected a fraction between 0 and 1.")
    if not (0 <= I["float_productiviteit"] <= 1):
        fouten.append(f"Productivity in another department = {I['float_productiviteit']}: expected a fraction between 0 and 1.")
    if not (0 <= I["mip_gap"] < 1):
        fouten.append(f"Optimality gap = {I['mip_gap']}: expected a fraction (e.g. 0.005 = 0.5%).")
    for (t, s), (wk, we) in I["loon"].items():
        if wk is None or wk <= 0:
            fouten.append(f"Wage type {t}, {SHIFT_NAAM[s]} shift is missing or <= 0.")
    for d in DEPTS:
        if not I["budget"].get(d):
            w.append(f"Budget of department {d} is missing: the budget check is skipped.")
        ids = [n["id"] for n in I["verpl"][d]]
        for x in set(i for i in ids if ids.count(i) > 1):
            fouten.append(f"Nurse ID {x} appears more than once in department {d}.")
        for n in I["verpl"][d]:
            if n["type"] not in (1, 2):
                fouten.append(f"{n['id']}: type = {n['type']} (must be 1 or 2).")
            else:
                n["type"] = int(n["type"])
            if n["rate"] is None or not (0 < n["rate"] <= 1):
                fouten.append(f"{n['id']}: employment rate = {n['rate']} (must be between 0 and 1, e.g. 0.75).")
            if not any(n["kan"]):
                fouten.append(f"{n['id']}: may not work any shift (Early, Late and Night are all 0).")
            p = n["pref"]
            if np.isnan(p).any():
                dagen = sorted(set(int(x) + 1 for x in np.where(np.isnan(p))[0]))
                w.append(f"{n['id']}: empty preference scores on day {dagen[:5]}...: replaced by 5 (indifferent).")
                p[np.isnan(p)] = 5
            raar = (p < 0) | ((p > 9) & (p < 100)) | (p > 100)
            if raar.any():
                w.append(f"{n['id']}: {int(raar.sum())} preference score(s) outside 0-9 or 100: limited to 0-9.")
                p[raar] = np.clip(p[raar], 0, 9)
            v100 = (p[:, :3] >= 100)
            half = v100.any(1) & ~v100.all(1)
            if half.any():
                w.append(f"{n['id']}: on {int(half.sum())} day(s) only some shifts have 100: treated as "
                         "'not that shift' (not as leave).")
            n["verlof"] = v100.all(1)
            if n["verlof"].all():
                w.append(f"{n['id']}: on leave the whole month.")
    for x in w:
        print("  ! " + x)
    if fouten:
        raise InputFout("The model stops because the inputs contain errors:\n  - " + "\n  - ".join(fouten))


def analyse_oud_rooster(I):
    res = {}
    for d in DEPTS:
        gepland = [0] * 14
        t1 = [0] * 14
        for n in I["verpl"][d]:
            for j, ch in enumerate(n["oud"][:14]):
                if ch == "1":
                    gepland[j] += 1
                    t1[j] += n["type"] == 1
        eis = [getal(e, 0) for e in I["oud_eis"][d]]
        boven = sum(g > e for g, e in zip(gepland, eis))
        gelijk = sum(g == e for g, e in zip(gepland, eis))
        onder = sum(g < e for g, e in zip(gepland, eis))
        fte = sum(n["rate"] for n in I["verpl"][d])
        res[d] = dict(gepland=gepland, eis=eis, t1=t1, boven=boven, gelijk=gelijk, onder=onder,
                      n=len(I["verpl"][d]), fte=fte,
                      surplus=sum(g - e for g, e in zip(gepland, eis)))
    return res


def roosterlijnen(I, d, eis=None):
    """Roosterlijnen (policy S1 van case D: 5 dagen op, 2 af) met de literatuurbuffers.
    Stap 1: precies Q lijnen per dienst, zo gelijk mogelijk over de startdagen, elke dag minstens P.
    Stap 2: verdeling over type 1/2 tegen de laagste loonkost, met minstens MAX(X, ROUND(25% x Q)) type-1-lijnen
    en elke dag minstens 1 type 1 in de lijnen; het aantal lijnen per startdag blijft dat van stap 1. Bij een even goede
    spreiding gaan zoveel ma-vr-lijnen naar type 2 als er verpleegkundigen van type 2 met 'no weekend shifts' zijn,
    in een dienst die ze mogen werken en die bij hun tewerkstelling past."""
    e = (eis or I["eis"])[d]
    P, Q, T1 = e["P"], e["Q"], e["T1"]
    dop = int(I["dagen_op"])
    pat = {p: patroon_dagen(p, dop) for p in range(7)}

    m1 = pulp.LpProblem("lijnen_stap1", pulp.LpMinimize)
    x = {(p, s): pulp.LpVariable(f"x_{p}_{s}", 0, cat="Integer") for p in range(7) for s in SHIFTS}
    hoog = {s: pulp.LpVariable(f"hoog_{s}", 0) for s in SHIFTS}
    m1 += pulp.lpSum(hoog.values())
    for s in SHIFTS:
        m1 += pulp.lpSum(x[p, s] for p in range(7)) == Q[s]
        for w in range(7):
            dek = pulp.lpSum(x[p, s] for p in range(7) if w in pat[p])
            m1 += dek >= P[s]
            m1 += dek <= hoog[s]
    m1.solve(solver(None))
    if pulp.LpStatus[m1.status] != "Optimal":
        raise InputFout(f"Department {d}: no roster lines found for Q = {Q} and P = {P}.")
    X = {s: round(sum(x[p, s].value() for p in range(7))) for s in SHIFTS}
    H = {s: round(hoog[s].value()) for s in SHIFTS}
    XP = {(p, s): round(x[p, s].value()) for p in range(7) for s in SHIFTS}
    ma_vr = next(p for p in range(7) if not (patroon_dagen(p, dop) & WEEKEND))
    geen_we = [n for n in I["verpl"][d] if n["geen_weekend"] and n["type"] == 2]

    def kost(t, p, s):
        return sum(I["loon"][(t, s)][1 if w in WEEKEND else 0] for w in pat[p])

    m2 = pulp.LpProblem("D_stap2", pulp.LpMinimize)
    y = {(t, p, s): pulp.LpVariable(f"y_{t}_{p}_{s}", 0, cat="Integer")
         for t in (1, 2) for p in range(7) for s in SHIFTS}
    z = {(i, s): pulp.LpVariable(f"z_{i}_{s}", cat="Binary") for i, n in enumerate(geen_we) for s in SHIFTS if n["kan"][s]}
    m2 += (pulp.lpSum(kost(t, p, s) * y[t, p, s] for (t, p, s) in y)
           + 1e6 * pulp.lpSum(1 - pulp.lpSum(v for (i, s), v in z.items() if i == j) for j in range(len(geen_we)))
           + 1e3 * pulp.lpSum(abs(geen_we[i]["rate"] - I["fte_lijn"][s]) * v for (i, s), v in z.items()))
    for i in range(len(geen_we)):
        m2 += pulp.lpSum(v for (j, s), v in z.items() if j == i) <= 1
    for s in SHIFTS:
        m2 += pulp.lpSum(v for (i, s2), v in z.items() if s2 == s) <= y[2, ma_vr, s]
        for p in range(7):
            m2 += y[1, p, s] + y[2, p, s] == XP[p, s]
        for w in range(7):
            m2 += pulp.lpSum(y[1, p, s] for p in range(7) if w in pat[p]) >= I["t1_min_rooster"]
        m2 += pulp.lpSum(y[1, p, s] for p in range(7)) >= T1[s]
    m2.solve(solver(None))
    if pulp.LpStatus[m2.status] != "Optimal":
        raise InputFout(f"Department {d}: no split of the lines over type 1 and type 2 found.")
    Y = {k: int(round(v.value())) for k, v in y.items() if v.value() and v.value() > 0.5}
    weekkost = sum(kost(t, p, s) * n for (t, p, s), n in Y.items())
    return dict(lijnen=Y, stap1=X, weekkost=weekkost,
                n=sum(Y.values()), t1=sum(n for (t, _, _), n in Y.items() if t == 1),
                t2=sum(n for (t, _, _), n in Y.items() if t == 2))


def fte_budget(I, lijnen, d=None):
    """Stap 0: één budgetcomponent per (type, patroon, dienst).
    FTE = aantal lijnen x FTE van een lijn (Early/Night 1,0; Late 0,75)."""
    comps = []
    for (t, p, s), n in sorted(lijnen.items()):
        comps.append(dict(t=t, p=p, s=s, lijnen=n, fte=n * I["fte_lijn"][s], rest=n * I["fte_lijn"][s], dept=d))
    volg_dienst = {2: 0, 0: 1, 1: 2}
    comps.sort(key=lambda c: (c["t"], volg_dienst[c["s"]], c["p"]))
    return comps


def kan_lijn(n, p, s, dop=5):
    """Mag (contract) verpleegkundige n de lijn (p, s) werken?"""
    if not n["kan"][s]:
        return False
    if n["geen_weekend"] and (patroon_dagen(p, dop) & WEEKEND):
        return False
    return True


def voorkeurscore(I, n, p, s):
    """Preference score van Giano (sectie 6.4, stap 1)."""
    dop = int(I["dagen_op"])
    dagen = patroon_dagen(p, dop)
    sc = 0
    if not kan_lijn(n, p, s, dop):
        sc += I["P_kan_niet"]
    if n["voorkeur_dienst"] is not None and n["voorkeur_dienst"] != s:
        sc += I["P_geen_voorkeur"]
    sc += I["P_dag"] * len(n["dagen_vrij"] & dagen)
    sc += I["P_dag"] * len(n["dagen_werk"] - dagen)
    return sc


def nieuwe_verpleegkundige(I, d, nr, t, rate, H):
    """Aanwerving: voorkeuren 'all equal and indifferent' (score 5), geen verlof,
    geen contractbeperkingen (case 6.4)."""
    v = I["voorkeur_nieuw"]
    return dict(id=f"NIEUW_{d}{nr:02d}", type=t, rate=rate, stip="nieuw aangeworven", oud="",
                kan=[True, True, True], geen_weekend=False, voorkeur_dienst=None,
                dagen_vrij=set(), dagen_werk=set(), nieuw=True, herkomst="nieuw", dept=d,
                pref=np.full((H, 4), float(v)), verlof=np.zeros(H, dtype=bool))


EPS = 1e-9


def opties(I, n):
    """Aantal lijnen (startdag x dienst) dat verpleegkundige n volgens haar contract mag werken."""
    dop = int(I["dagen_op"])
    return sum(kan_lijn(n, p, s, dop) for p in range(7) for s in SHIFTS)


def kies(I, kandidaten, c, voorkeur_type=None):
    """Keuzeregel: (1) liefst iemand wiens tewerkstelling in het resterende budget past (geen overschot), (2) juiste type,
    (3) laagste voorkeurscore, (4) bij gelijke score wie de minste lijnen mag werken (bv. 'no weekend shifts': alleen ma-vr)."""
    past = [n for n in kandidaten if n["rate"] <= c["rest"] + EPS]
    pool = past or kandidaten
    return min(pool, key=lambda n: ((n["type"] != voorkeur_type) if voorkeur_type else 0,
                                    voorkeurscore(I, n, c["p"], c["s"]), opties(I, n), -n["rate"], n["id"]))


def wijs_toe(I, n, c, stap):
    n["lijn"] = (c["p"], c["s"])
    n["comp"] = c
    n["stap"] = stap
    n["score"] = voorkeurscore(I, n, c["p"], c["s"])
    n["dept"] = c["dept"]
    c["rest"] -= n["rate"]


def giano_stap12(I, d, lijnen):
    """Stap 0-2 van Giano voor één departement (enkel de eigen verpleegkundigen)."""
    comps = fte_budget(I, lijnen, d)
    verpl = [dict(n) for n in I["verpl"][d]]
    for n in verpl:
        n.update(lijn=None, stap=None, score=None, comp=None, dept=d)
    for c in comps:
        while c["rest"] > EPS:
            kand = [n for n in verpl if n["lijn"] is None and n["type"] == c["t"]
                    and voorkeurscore(I, n, c["p"], c["s"]) < I["drempel"]]
            if not kand:
                break
            wijs_toe(I, kies(I, kand, c), c, 1)
    for c in comps:
        while c["rest"] > EPS:
            kand = [n for n in verpl if n["lijn"] is None
                    and (n["type"] == c["t"] or (c["t"] == 2 and n["type"] == 1))
                    and voorkeurscore(I, n, c["p"], c["s"]) < I["drempel"]]
            if not kand:
                break
            wijs_toe(I, kies(I, kand, c, voorkeur_type=c["t"]), c, 2)
    return verpl, comps


def giano_alle(I, lijnen_per_dept):
    """Stap 0-3 van Giano voor alle departementen samen."""
    H = int(I["horizon_dagen"])
    alle, comps = [], {}
    for d in DEPTS:
        v, c = giano_stap12(I, d, lijnen_per_dept[d])
        alle += v
        comps[d] = c
    for d in DEPTS:
        for c in comps[d]:
            while c["rest"] > EPS:
                kand = [n for n in alle if n["lijn"] is None and n["herkomst"] != d
                        and (n["type"] == c["t"] or (c["t"] == 2 and n["type"] == 1))
                        and voorkeurscore(I, n, c["p"], c["s"]) < I["drempel"]]
                if not kand:
                    break
                wijs_toe(I, kies(I, kand, c, voorkeur_type=c["t"]), c, "2b")
    for d in DEPTS:
        nr = 1
        for c in comps[d]:
            while c["rest"] > EPS:
                lijn_fte = I["fte_lijn"][c["s"]]
                rate = min(lijn_fte, max(0.5, math.ceil(c["rest"] * 4 - EPS) / 4))
                n = nieuwe_verpleegkundige(I, d, nr, c["t"], rate, H)
                n.update(lijn=None, stap=None, score=None, comp=None)
                nr += 1
                alle.append(n)
                wijs_toe(I, n, c, 3)
    eigen_totaal = sum(len(I["verpl"][d]) for d in DEPTS)
    plafond = int(math.floor(I["max_floating"] * eigen_totaal + EPS))
    pool = [n for n in alle if n["lijn"] is None]
    for n in pool:
        beschikbaar = n["pref"][~n["verlof"]][:, :3]
        n["gem_aversie"] = float(beschikbaar.mean()) if beschikbaar.size else 0.0
    pool.sort(key=lambda n: -n["gem_aversie"])
    res = {}
    for d in DEPTS:
        actief = [n for n in alle if n["lijn"] is not None and n["dept"] == d]
        in_n = [n for n in actief if n["stap"] == "2b"]
        res[d] = dict(actief=actief, comps=comps[d], pool=[n for n in pool if n["herkomst"] == d],
                      overschot=sum(max(0.0, -c["rest"]) for c in comps[d]),
                      in_=in_n,
                      uit=[n for n in alle if n["herkomst"] == d and n["stap"] == "2b"],
                      herorient_kost=sum(herorientatiekost(I, n) for n in in_n))
    info = dict(plafond=plafond, pool=len(pool), eigen_totaal=eigen_totaal,
                pct=len(pool) / eigen_totaal, boven_plafond=max(0, len(pool) - plafond),
                herorient_kost=sum(res[d]["herorient_kost"] for d in DEPTS))
    if info["boven_plafond"]:
        I["waarschuwingen"].append(f"Floating pool: {len(pool)} nurses, more than the limit of {plafond} "
                                   f"({100 * I['max_floating']:.0f}%). See E3.")
    return res, info


def ilp_toewijzing(I, d, lijnen):
    """Benchmark: dezelfde toewijzing (eigen departement) maar exact (ILP)."""
    comps = fte_budget(I, lijnen, d)
    verpl = I["verpl"][d]
    m = pulp.LpProblem("toewijzing", pulp.LpMinimize)
    a = {}
    for i, n in enumerate(verpl):
        for j, c in enumerate(comps):
            if (n["type"] == c["t"] or (c["t"] == 2 and n["type"] == 1)):
                sc = voorkeurscore(I, n, c["p"], c["s"])
                if sc < I["drempel"]:
                    a[i, j] = (pulp.LpVariable(f"a_{i}_{j}", cat="Binary"),
                               sc + (I["P_substitutie"] if n["type"] != c["t"] else 0), sc)
    h = {j: pulp.LpVariable(f"h_{j}", 0) for j in range(len(comps))}
    o = {j: pulp.LpVariable(f"o_{j}", 0) for j in range(len(comps))}
    m += (pulp.lpSum(v * w for (v, w, _) in a.values()) + 100 * pulp.lpSum(h.values())
          + 2 * pulp.lpSum(o.values()))
    for i in range(len(verpl)):
        m += pulp.lpSum(a[i, j][0] for j in range(len(comps)) if (i, j) in a) <= 1
    for j, c in enumerate(comps):
        m += (pulp.lpSum(verpl[i]["rate"] * a[i, j][0] for i in range(len(verpl)) if (i, j) in a)
              + h[j] - o[j] == c["fte"])
    m.solve(solver(None))
    gekozen = [(i, j) for (i, j), (v, _, _) in a.items() if v.value() > 0.5]
    return dict(score=sum(a[k][2] for k in gekozen), n_toegewezen=len(gekozen),
                subst=sum(verpl[i]["type"] != comps[j]["t"] for i, j in gekozen),
                aanwerving_fte=sum(v.value() for v in h.values()),
                overschot_fte=sum(v.value() for v in o.values()),
                pool=len(verpl) - len(gekozen))


class Rooster:
    """Alle gegevens + de doelfunctie van het maandrooster van één departement."""

    def __init__(self, I, d, verpl, gewichten=None, min_bezetting=None, min_aanwezig=None):
        self.I, self.d, self.v = I, d, verpl
        self.N, self.H = len(verpl), int(I["horizon_dagen"])
        self.W = dict(I["gewichten"])
        self.W.update(gewichten or {})
        self.W.setdefault("W_kost", 0.0)
        self.W.setdefault("W_pat", 0.0)
        self.aanwezig_min = list(min_aanwezig if min_aanwezig is not None else I["eis"][d]["N"])
        self.P_plan = list(min_bezetting if min_bezetting is not None else I["eis"][d]["P"])
        self.marge = roostermarge(I, verpl)
        self.minr = roosterdoel(I, self.P_plan, self.aanwezig_min, verpl)
        self.boven = list(self.minr)
        self.t1min = int(I["t1_min_rooster"])
        self.maxw = int(I["max_werkdagen_week"])
        self.maxc = int(I.get("max_opeenvolgend") or 6)
        self.maxn = int(I["lit"].get("P30") or 0)
        self.rust_na_nacht = int(I["lit"].get("P33") or 0)  # P33: vrije dagen na een nachtreeks (0 = geen regel)
        self.uren = np.array(list(I["betaalde_uren"]) + [0]).astype(int)
        self.eenh = (self.uren // 2).astype(int)
        self.type1 = np.array([n["type"] == 1 for n in verpl], dtype=bool)
        self.nieuw = np.array([bool(n["nieuw"]) for n in verpl], dtype=bool)
        self.pref = np.array([n["pref"] for n in verpl]).reshape(self.N, self.H, 4)
        self.verlof = np.array([n["verlof"] for n in verpl], dtype=bool).reshape(self.N, self.H)
        self.contract_uren = np.array([n["rate"] * I["uren_per_fte_week"] * self.H / 7 for n in verpl])
        self.beschikbaar = self.H - self.verlof.sum(1)
        self.doel_uren = np.minimum(self.contract_uren, I["betaalde_uren"][0] * self.beschikbaar)
        self.vakantie_uren = self.contract_uren - self.doel_uren
        self.basis_uur = np.array([I["loon"][(n["type"], 0)][0] / I["betaalde_uren"][0] for n in verpl])
        self.contractloon = self.contract_uren * self.basis_uur
        self.premie = np.zeros((self.N, self.H, 4))
        for i, n in enumerate(verpl):
            for dag in range(self.H):
                we = 1 if dag % 7 in WEEKEND else 0
                for s in SHIFTS:
                    self.premie[i, dag, s] = I["loon"][(n["type"], s)][we] - self.uren[s] * self.basis_uur[i]
        dop = int(I["dagen_op"])
        self.mag = np.ones((self.N, self.H, 4), dtype=bool)
        for i, n in enumerate(verpl):
            for dag in range(self.H):
                for s in SHIFTS:
                    if n["verlof"][dag] or not n["kan"][s] or (n["geen_weekend"] and dag % 7 in WEEKEND) \
                            or n["pref"][dag, s] >= 100:
                        self.mag[i, dag, s] = False
        self.cyc0 = np.full((self.N, self.H), F, dtype=int)
        for i, n in enumerate(verpl):
            p, s = n["lijn"]
            for dag in range(self.H):
                if dag % 7 in patroon_dagen(p, dop):
                    self.cyc0[i, dag] = s
        self.cyc = self.cyc0.copy()
        self.cyc[self.verlof] = F
        self.hist = np.zeros(self.N, dtype=int)
        for i, n in enumerate(verpl):
            pd_ = patroon_dagen(n["lijn"][0], dop)
            k = 0
            while k < 7 and (6 - k) in pd_:
                k += 1
            self.hist[i] = min(k, self.maxc)
        self.hist_n = np.array([min(int(self.hist[i]), self.maxn) if (self.maxn and n["lijn"][1] == 2) else 0
                                for i, n in enumerate(verpl)], dtype=int)

    def startrooster(self, nachtgrens=True):
        """Cyclisch rooster van case D met enkel het verlof, de contractregels en de contracturen toegepast.
        nachtgrens: knip nachten boven P30 op een rij weg (False = het zuivere cyclische rooster als vergelijking)."""
        R = self.cyc.copy()
        R[~np.take_along_axis(self.mag, R[:, :, None], 2)[:, :, 0]] = F
        if self.maxn and nachtgrens:
            for i in range(self.N):
                reeks = int(self.hist_n[i])
                for dag in range(self.H):
                    reeks = reeks + 1 if R[i, dag] == 2 else 0
                    if reeks > self.maxn:
                        R[i, dag] = F
                        reeks = 0
        return self.schrap_overuren(R)

    def schrap_overuren(self, R):
        """Harde regel 'geen overuren': schrap bij wie te veel uren heeft telkens de dienst met de grootste..."""
        R = R.copy()
        cnt, _ = self.tellingen(R)
        for i in range(self.N):
            while self.uren[R[i]].sum() > self.doel_uren[i] + 1e-9:
                dagen = [dg for dg in range(self.H) if R[i, dg] != F]
                dg = max(dagen, key=lambda x: (cnt[x, R[i, x]] - self.minr[R[i, x]], self.pref[i, x, R[i, x]], -x))
                cnt[dg, R[i, dg]] -= 1
                R[i, dg] = F
        return R

    def uren_ok(self, R, i, extra):
        """Blijft verpleegkundige i binnen haar doeluren als ze `extra` uren bijkrijgt? (geen overuren)"""
        return self.uren[R[i]].sum() + extra <= self.doel_uren[i] + 1e-9

    def reeks_ok(self, R, i, dag):
        """Blijft de reeks werkdagen rond `dag` <= maxc als i op `dag` werkt?"""
        links = 0
        d = dag - 1
        while d >= 0 and R[i, d] != F:
            links += 1
            d -= 1
        if d < 0:
            links += self.hist[i]
        rechts = 0
        d = dag + 1
        while d < self.H and R[i, d] != F:
            rechts += 1
            d += 1
        return links + 1 + rechts <= self.maxc

    def nacht_ok(self, R, i, dag):
        """Blijft de reeks nachtdiensten rond `dag` <= maxn (P30) als i op `dag` een nacht krijgt? (0 = geen grens)"""
        if not self.maxn:
            return True
        links, d = 0, dag - 1
        while d >= 0 and R[i, d] == 2:
            links += 1
            d -= 1
        if d < 0:
            links += self.hist_n[i]
        rechts, d = 0, dag + 1
        while d < self.H and R[i, d] == 2:
            rechts += 1
            d += 1
        return links + 1 + rechts <= self.maxn

    def dekkingskost(self, c, c1, s):
        W = self.W
        return (W["W_tekort"] * max(0, self.minr[s] - c) + W["W_tekort"] * max(0, self.t1min - c1)
                + W["W_onder_N"] * max(0, self.aanwezig_min[s] - c)
                + W["W_overbezetting"] * max(0, c - self.boven[s]))

    def tellingen(self, R):
        cnt = np.zeros((self.H, 3), dtype=int)
        c1 = np.zeros((self.H, 3), dtype=int)
        for s in SHIFTS:
            m = R == s
            cnt[:, s] = m.sum(0)
            c1[:, s] = m[self.type1].sum(0)
        return cnt, c1

    def kosten(self, R, gebruikt=None):
        """REALISTISCHE personeelskost over de horizon (4 weken), feedback prof: iedereen op de loonlijst kost geld,..."""
        g = np.ones(self.N, dtype=bool) if gebruikt is None else np.asarray(gebruikt, dtype=bool)
        uren = self.uren[R].sum(1)
        premie = np.take_along_axis(np.concatenate([self.premie[:, :, :3], np.zeros((self.N, self.H, 1))], 2),
                                    R[:, :, None], 2)[:, :, 0].sum(1)
        over = np.maximum(0, uren - self.doel_uren)
        onder = np.maximum(0, self.doel_uren - uren)
        contract = float((self.contractloon * g).sum())
        k_premie = float((premie * g).sum())
        k_over = float((over * self.basis_uur * self.I["overuren_factor"] * g).sum())
        return dict(kost=contract + k_premie + k_over, kost_contract=contract, kost_premies=k_premie,
                    kost_overuren=k_over,
                    kost_verlof=float((self.vakantie_uren * self.basis_uur * g).sum()),
                    kost_onbenut=float((onder * self.basis_uur * g).sum()),
                    uren_onbenut=float((onder * g).sum()), uren_over=float((over * g).sum()),
                    fte_betaald=float(sum(n["rate"] for n, x in zip(self.v, g) if x)),
                    aanwervingen_fte=float(sum(n["rate"] for n, x in zip(self.v, g) if x and n["nieuw"])),
                    aanwervingen_n=int(sum(1 for n, x in zip(self.v, g) if x and n["nieuw"])))

    def afstand_cyclisch(self, R, gebruikt=None):
        """AFSTANDSMAAT t.o.v."""
        g = np.ones(self.N, dtype=bool) if gebruikt is None else np.asarray(gebruikt, dtype=bool)
        geen_verlof = ~self.verlof
        cw, rw = self.cyc != F, R != F
        extra = int(((~cw) & rw & geen_verlof).sum())
        geschrapt = int((cw & ~rw & geen_verlof).sum())
        ander = int((cw & rw & (R != self.cyc)).sum())
        afw = extra + geschrapt + ander
        per_verpl = ((R != self.cyc) & geen_verlof).sum(1)
        cnt_c, _ = self.tellingen(self.cyc0)
        cnt_r, _ = self.tellingen(R)
        return dict(afw_cyclisch=afw, afw_extra=extra, afw_geschrapt=geschrapt, afw_ander=ander,
                    afstand_pct=afw / max(1, int(geen_verlof.sum())),
                    afw_verlof=int((self.cyc0 != F)[self.verlof].sum()),
                    verpl_zonder_afw=int(((per_verpl == 0) & g).sum()),
                    max_afw_verpl=int(per_verpl.max()) if self.N else 0,
                    afstand_bezetting=float(np.abs(cnt_r - cnt_c).sum() / max(1, cnt_c.sum())))

    def evalueer(self, R, gebruikt=None):
        """Geeft alle kwaliteitsmaatstaven + totale strafkost van rooster R."""
        W = self.W
        g = np.ones(self.N, dtype=bool) if gebruikt is None else np.asarray(gebruikt, dtype=bool)
        cnt, c1 = self.tellingen(R)
        mn = np.array(self.minr)
        tekort = int(np.maximum(0, mn - cnt).sum())
        tekort_t1 = int(np.maximum(0, self.t1min - c1).sum())
        over = int(np.maximum(0, cnt - np.array(self.boven)).sum())
        boven_min = int(np.maximum(0, cnt - mn).sum())
        av = np.take_along_axis(self.pref, R[:, :, None], 2)[:, :, 0]
        pref = float(av[g].sum())
        vt = float((5 - av)[g].sum())
        uren = self.uren[R].sum(1)
        eerl = float((np.abs(uren - self.doel_uren) * g).sum() / 8)
        afst = self.afstand_cyclisch(R, g)
        k = self.kosten(R, g)
        u = self.uren[:3]
        bez_graad = float((cnt * u).sum() / max(1, (mn * u).sum() * self.H))
        mN = np.array(self.aanwezig_min)
        onder_N = int(np.maximum(0, mN - cnt).sum())
        totaal = (W["W_tekort"] * (tekort + tekort_t1) + W["W_onder_N"] * onder_N + W["W_voorkeur"] * pref
                  + W["W_overbezetting"] * over + W["W_cyclisch"] * afst["afw_cyclisch"] + W["W_eerlijkheid"] * eerl)
        diensten_tekort = int(((cnt < mn) | (c1 < self.t1min)).sum())
        n_g = max(1, int(g.sum()))
        e = dict(totaal=float(totaal), tekort=tekort, tekort_t1=tekort_t1, diensten_met_tekort=diensten_tekort,
                 onder_N_diensten=int((cnt < mN).sum()), onder_N_personen=onder_N,
                 onder_N_detail=[(dg + 1, SHIFT_NAAM[s], int(mN[s] - cnt[dg, s])) for dg in range(self.H) for s in SHIFTS
                                 if cnt[dg, s] < mN[s]],
                 overbezetting=over, boven_min=boven_min, bezettingsgraad=bez_graad, voorkeur=pref,
                 gem_voorkeur_per_dag=pref / (n_g * self.H), vt=vt, vt_per_dag=vt / (n_g * self.H),
                 eerlijkheid=eerl, max_afw_uren=float((np.abs(uren - self.doel_uren) * g).max()) if self.N else 0.0,
                 diensten=int((R[g] != F).sum()), gebruikt=g,
                 pct_gedekt=1 - diensten_tekort / (3 * self.H),
                 sterke_aversie=int(((av >= 7) & (av < 100) & (R != F))[g].sum()))
        e.update(afst)
        e.update(k)
        e["loonkost_diensten"] = float(sum(self.I["loon"][(n["type"], int(R[i, dg]))][1 if dg % 7 in WEEKEND else 0]
                                           for i, n in enumerate(self.v) for dg in range(self.H) if R[i, dg] != F))
        return e

    def week_telling(self, R, i, dag):
        w0 = (dag // 7) * 7
        return int((R[i, w0:w0 + 7] != F).sum())

    def mag_toevoegen(self, R, i, dag, s):
        """Mag verpleegkundige i (nu vrij op `dag`) dienst s krijgen?"""
        if not self.mag[i, dag, s]:
            return False
        if not self.uren_ok(R, i, self.uren[s]):
            return False
        if self.week_telling(R, i, dag) >= self.maxw:
            return False
        if not self.reeks_ok(R, i, dag):
            return False
        if s in (0, 1) and dag > 0 and R[i, dag - 1] == 2:
            return False
        if s == 2 and dag < self.H - 1 and R[i, dag + 1] in (0, 1):
            return False
        if s == 2 and not self.nacht_ok(R, i, dag):
            return False
        return True

    def is_haalbaar(self, R):
        for i in range(self.N):
            if not self.uren_ok(R, i, 0):
                return False
            for dag in range(self.H):
                o = R[i, dag]
                if not self.mag[i, dag, o]:
                    return False
                if dag > 0 and R[i, dag - 1] == 2 and o in (0, 1):
                    return False
            for w in range(0, self.H, 7):
                if (R[i, w:w + 7] != F).sum() > self.maxw:
                    return False
            reeks = self.hist[i]
            nachten = self.hist_n[i]
            for dag in range(self.H):
                reeks = reeks + 1 if R[i, dag] != F else 0
                nachten = nachten + 1 if R[i, dag] == 2 else 0
                if reeks > self.maxc or (self.maxn and nachten > self.maxn):
                    return False
        return True

    def verticaal(self, seed=SEED):
        """Sectie 6.2, stappen 1-6."""
        rnd = random.Random(seed)
        R = self.startrooster()
        dagen = range(self.H)
        we = [dg for dg in dagen if dg % 7 in WEEKEND]
        wk = [dg for dg in dagen if dg % 7 not in WEEKEND]
        volgorde = [(we, [2]), (wk, [2]), (we, [0, 1]), (wk, [0, 1])]
        for dagenlijst, diensten in volgorde:
            for dg in dagenlijst:
                for s in diensten:
                    while True:
                        werk = [i for i in range(self.N) if R[i, dg] == s]
                        if len(werk) <= self.boven[s]:
                            break
                        n1 = sum(self.type1[i] for i in werk)
                        kand = [i for i in werk if not (self.type1[i] and n1 <= self.t1min)]
                        if not kand:
                            break
                        mx = max(self.pref[i, dg, s] for i in kand)
                        R[rnd.choice([i for i in kand if self.pref[i, dg, s] == mx]), dg] = F
                    while True:
                        werk = [i for i in range(self.N) if R[i, dg] == s]
                        n1 = sum(self.type1[i] for i in werk)
                        if len(werk) >= self.minr[s] and n1 >= self.t1min:
                            break
                        kand = [i for i in range(self.N) if R[i, dg] == F and self.mag_toevoegen(R, i, dg, s)
                                and (self.type1[i] or n1 >= self.t1min)]
                        if not kand:
                            break
                        mx = max(self.pref[i, dg, F] for i in kand)
                        R[rnd.choice([i for i in kand if self.pref[i, dg, F] == mx]), dg] = s
        return R

    def beste_rij(self, R, i):
        """Dynamische programmering over de 28 dagen voor verpleegkundige i, met de roosters van alle anderen vast."""
        H, W = self.H, self.W
        cnt, c1 = self.tellingen(R)
        is1 = int(self.type1[i])
        dagkost = np.full((H, 4), np.inf)
        for dg in range(H):
            for o in range(4):
                if not self.mag[i, dg, o]:
                    continue
                k = W["W_voorkeur"] * self.pref[i, dg, o] + W["W_cyclisch"] * (o != self.cyc[i, dg])
                if o != F:
                    c_ander = cnt[dg, o] - (R[i, dg] == o)
                    c1_ander = c1[dg, o] - (R[i, dg] == o) * is1
                    k += self.dekkingskost(c_ander + 1, c1_ander + is1, o) - self.dekkingskost(c_ander, c1_ander, o)
                dagkost[dg, o] = k
        HU = int(self.eenh.max()) * H + 1
        C = self.maxc + 1
        PN = self.maxn if self.maxn else 1
        V = np.full((PN + 1, self.maxw + 1, C, HU), np.inf)
        V[int(self.hist_n[i]), 0, int(self.hist[i]), 0] = 0.0
        ouders = []
        for dg in range(H):
            Vn = np.full_like(V, np.inf)
            par = np.full(V.shape, -1, dtype=np.int32)
            for p in range(PN + 1):
                for k in range(self.maxw + 1):
                    for r in range(C):
                        rij = V[p, k, r]
                        if not np.isfinite(rij).any():
                            continue
                        kb = 0 if dg % 7 == 0 else k
                        for o in range(4):
                            c = dagkost[dg, o]
                            if not np.isfinite(c) or (p >= 1 and dg > 0 and o in (0, 1)):
                                continue
                            nk = kb + (o != F)
                            nr = r + 1 if o != F else 0
                            if nk > self.maxw or nr > self.maxc:
                                continue
                            np_ = (p + 1 if self.maxn else 1) if o == 2 else 0
                            if np_ > PN:
                                continue
                            u = self.eenh[o]
                            kand = np.full(HU, np.inf)
                            kand[u:] = rij[:HU - u] + c
                            beter = kand < Vn[np_, nk, nr]
                            Vn[np_, nk, nr][beter] = kand[beter]
                            par[np_, nk, nr][beter] = ((p * (self.maxw + 1) + k) * C + r) * 4 + o
            V = Vn
            ouders.append(par)
        uren_as = np.arange(HU) * 2
        eind = V + W["W_eerlijkheid"] * np.abs(uren_as - self.doel_uren[i]) / 8
        eind[..., uren_as > self.doel_uren[i] + 1e-9] = np.inf
        p, k, r, h = np.unravel_index(np.argmin(eind), eind.shape)
        beste = float(eind[p, k, r, h])
        rij = np.zeros(H, dtype=int)
        for dg in range(H - 1, -1, -1):
            code = ouders[dg][p, k, r, h]
            o = code % 4
            rij[dg] = o
            h -= self.eenh[o]
            pkr = code // 4
            r = pkr % C
            pk = pkr // C
            p, k = pk // (self.maxw + 1), pk % (self.maxw + 1)
        return rij, beste

    def eigen_kost(self, R, i):
        W = self.W
        cnt, c1 = self.tellingen(R)
        is1 = int(self.type1[i])
        k = 0.0
        for dg in range(self.H):
            o = R[i, dg]
            k += W["W_voorkeur"] * self.pref[i, dg, o] + W["W_cyclisch"] * (o != self.cyc[i, dg])
            if o != F:
                k += self.dekkingskost(cnt[dg, o], c1[dg, o], o) - self.dekkingskost(cnt[dg, o] - 1, c1[dg, o] - is1, o)
        k += W["W_eerlijkheid"] * abs(self.uren[R[i]].sum() - self.doel_uren[i]) / 8
        return k

    def horizontaal(self, R):
        verbeterd = False
        for i in range(self.N):
            rij, nieuw = self.beste_rij(R, i)
            if nieuw < self.eigen_kost(R, i) - 1e-6:
                R[i] = rij
                verbeterd = True
        return verbeterd

    def ruil_ok(self, R, i, dg, o):
        if not self.mag[i, dg, o]:
            return False
        oud = R[i, dg]
        if o != F and oud == F and self.week_telling(R, i, dg) >= self.maxw:
            return False
        if o != F and oud == F and not self.reeks_ok(R, i, dg):
            return False
        if o in (0, 1) and dg > 0 and R[i, dg - 1] == 2:
            return False
        if o == 2 and dg < self.H - 1 and R[i, dg + 1] in (0, 1):
            return False
        if o == 2 and oud != 2 and not self.nacht_ok(R, i, dg):
            return False
        return True

    def verticale_ruil(self, R):
        W = self.W
        verbeterd = False
        uren = self.uren[R].sum(1).astype(float)
        cnt, c1 = self.tellingen(R)
        for dg in range(self.H):
            for i in range(self.N):
                for j in range(i + 1, self.N):
                    oi, oj = R[i, dg], R[j, dg]
                    if oi == oj or not self.ruil_ok(R, i, dg, oj) or not self.ruil_ok(R, j, dg, oi):
                        continue
                    delta = W["W_voorkeur"] * (self.pref[i, dg, oj] + self.pref[j, dg, oi]
                                               - self.pref[i, dg, oi] - self.pref[j, dg, oj])
                    delta += W["W_cyclisch"] * (int(oj != self.cyc[i, dg]) + int(oi != self.cyc[j, dg])
                                                - int(oi != self.cyc[i, dg]) - int(oj != self.cyc[j, dg]))
                    ui = uren[i] - self.uren[oi] + self.uren[oj]
                    uj = uren[j] - self.uren[oj] + self.uren[oi]
                    if ui > self.doel_uren[i] + 1e-9 or uj > self.doel_uren[j] + 1e-9:
                        continue
                    delta += W["W_eerlijkheid"] / 8 * (abs(ui - self.doel_uren[i]) + abs(uj - self.doel_uren[j])
                                                       - abs(uren[i] - self.doel_uren[i]) - abs(uren[j] - self.doel_uren[j]))
                    d1 = int(self.type1[i]) - int(self.type1[j])
                    if d1 != 0:
                        for s, dd in ((oi, -d1), (oj, d1)):
                            if s != F:
                                delta += self.dekkingskost(cnt[dg, s], c1[dg, s] + dd, s) - self.dekkingskost(cnt[dg, s], c1[dg, s], s)
                    if delta < -1e-9:
                        R[i, dg], R[j, dg] = oj, oi
                        uren[i], uren[j] = ui, uj
                        if d1 != 0:
                            if oi != F:
                                c1[dg, oi] -= d1
                            if oj != F:
                                c1[dg, oj] += d1
                        verbeterd = True
        return verbeterd

    def automatisch(self, start, max_iter=30):
        """Verticaal startrooster -> afwisselend horizontale fase en verticale
        ruil tot geen van beide nog iets verbetert (lokaal optimum)."""
        R = start.copy()
        it = 0
        for it in range(max_iter):
            a = self.horizontaal(R)
            b = self.verticale_ruil(R)
            if not (a or b):
                break
        return R, it + 1

    def simulated_annealing(self, start=None, iteraties=2000000, T0=20.0, Teind=0.05, seed=SEED,
                            ruil_kans=0.3, koel_elke=10):
        """Simulated annealing (les meta-heuristieken), vertrekkend van het CYCLISCHE ROOSTER van case D (+ verlof):..."""
        rnd = random.Random(seed)
        N, H, W = self.N, self.H, self.W
        Wv, Wc, We = W["W_voorkeur"], W["W_cyclisch"], W["W_eerlijkheid"] / 8
        R0 = self.startrooster() if start is None else start.copy()
        R = [list(map(int, row)) for row in R0]
        pref = self.pref.tolist()
        cyc = self.cyc.tolist()
        mag = self.mag.tolist()
        uren_s = [int(u) for u in self.uren]
        doel = [float(x) for x in self.doel_uren]
        is1 = [int(x) for x in self.type1]
        hist = [int(x) for x in self.hist]
        hist_n = [int(x) for x in self.hist_n]
        maxn = self.maxn
        cnt_np, c1_np = self.tellingen(R0)
        cnt, c1 = cnt_np.tolist(), c1_np.tolist()
        uren = [sum(uren_s[o] for o in R[i]) for i in range(N)]
        maxw, maxc = self.maxw, self.maxc
        dk = self.dekkingskost

        def reeks_ok(i, dg):
            rij = R[i]
            links, d = 0, dg - 1
            while d >= 0 and rij[d] != F:
                links += 1
                d -= 1
            if d < 0:
                links += hist[i]
            rechts, d = 0, dg + 1
            while d < H and rij[d] != F:
                rechts += 1
                d += 1
            return links + 1 + rechts <= maxc

        def nacht_ok(i, dg):
            rij = R[i]
            links, d = 0, dg - 1
            while d >= 0 and rij[d] == 2:
                links += 1
                d -= 1
            if d < 0:
                links += hist_n[i]
            rechts, d = 0, dg + 1
            while d < H and rij[d] == 2:
                rechts += 1
                d += 1
            return links + 1 + rechts <= maxn

        def cel_ok(i, dg, o):
            if not mag[i][dg][o]:
                return False
            if o != F:
                rij = R[i]
                if rij[dg] == F:
                    w0 = dg - dg % 7
                    if sum(1 for x in rij[w0:w0 + 7] if x != F) >= maxw or not reeks_ok(i, dg):
                        return False
                if o < 2 and dg > 0 and rij[dg - 1] == 2:
                    return False
                if o == 2 and dg < H - 1 and rij[dg + 1] < 2:
                    return False
                if o == 2 and maxn and rij[dg] != 2 and not nacht_ok(i, dg):
                    return False
            return True

        def fair(i, du):
            return We * (abs(uren[i] + du - doel[i]) - abs(uren[i] - doel[i]))

        huidig = self.evalueer(R0)["totaal"]
        beste_val, beste = huidig, [r[:] for r in R]
        T = T0
        alpha = (Teind / T0) ** (koel_elke / max(1, iteraties))
        aanvaard = 0
        for it in range(iteraties):
            if it % koel_elke == 0 and it:
                T *= alpha
            dg = rnd.randrange(H)
            if rnd.random() < ruil_kans:
                i, j = rnd.randrange(N), rnd.randrange(N)
                oi, oj = R[i][dg], R[j][dg]
                if i == j or oi == oj or not cel_ok(i, dg, oj) or not cel_ok(j, dg, oi):
                    continue
                ci, cj = cyc[i][dg], cyc[j][dg]
                delta = Wv * (pref[i][dg][oj] + pref[j][dg][oi] - pref[i][dg][oi] - pref[j][dg][oj])
                delta += Wc * ((oj != ci) + (oi != cj) - (oi != ci) - (oj != cj))
                du = uren_s[oj] - uren_s[oi]
                if uren[i] + du > doel[i] + 1e-9 or uren[j] - du > doel[j] + 1e-9:
                    continue
                delta += fair(i, du) + fair(j, -du)
                d1 = is1[i] - is1[j]
                if d1:
                    for s, dd in ((oi, -d1), (oj, d1)):
                        if s != F:
                            delta += dk(cnt[dg][s], c1[dg][s] + dd, s) - dk(cnt[dg][s], c1[dg][s], s)
                if delta <= 0 or rnd.random() < math.exp(-delta / T):
                    R[i][dg], R[j][dg] = oj, oi
                    uren[i] += du
                    uren[j] -= du
                    if d1:
                        if oi != F:
                            c1[dg][oi] -= d1
                        if oj != F:
                            c1[dg][oj] += d1
                    huidig += delta
                    aanvaard += 1
            else:
                i = rnd.randrange(N)
                oud = R[i][dg]
                o = rnd.randrange(3)
                if o >= oud:
                    o += 1
                if not cel_ok(i, dg, o):
                    continue
                c = cyc[i][dg]
                delta = Wv * (pref[i][dg][o] - pref[i][dg][oud]) + Wc * ((o != c) - (oud != c))
                if oud != F:
                    delta += dk(cnt[dg][oud] - 1, c1[dg][oud] - is1[i], oud) - dk(cnt[dg][oud], c1[dg][oud], oud)
                if o != F:
                    delta += dk(cnt[dg][o] + 1, c1[dg][o] + is1[i], o) - dk(cnt[dg][o], c1[dg][o], o)
                du = uren_s[o] - uren_s[oud]
                if uren[i] + du > doel[i] + 1e-9:
                    continue
                delta += fair(i, du)
                if delta <= 0 or rnd.random() < math.exp(-delta / T):
                    R[i][dg] = o
                    if oud != F:
                        cnt[dg][oud] -= 1
                        c1[dg][oud] -= is1[i]
                    if o != F:
                        cnt[dg][o] += 1
                        c1[dg][o] += is1[i]
                    uren[i] += du
                    huidig += delta
                    aanvaard += 1
            if huidig < beste_val - 1e-9:
                beste_val = huidig
                beste = [r[:] for r in R]
        B = np.array(beste, dtype=int)
        controle = self.evalueer(B)["totaal"]
        assert abs(controle - beste_val) < 1e-6 * max(1.0, abs(controle)), "SA: bijgehouden kost klopt niet"
        return B, aanvaard / max(1, iteraties)

    def ilp(self, tijdslimiet=None, start=None, gap=None, optionele_nieuwe=False, threads=None):
        """Exact model met dezelfde doelfunctie en regels."""
        W, H, N = self.W, self.H, self.N
        Wk, Wp = W.get("W_kost", 0.0), W.get("W_pat", 0.0)
        m = pulp.LpProblem("rooster", pulp.LpMinimize)
        x = {(i, dg, s): pulp.LpVariable(f"x_{i}_{dg}_{s}", cat="Binary")
             for i in range(N) for dg in range(H) for s in SHIFTS if self.mag[i, dg, s]}

        def X(i, dg, s):
            return x.get((i, dg, s), 0)
        y = {i: pulp.LpVariable(f"y_{i}", cat="Binary") for i in range(N) if optionele_nieuwe and self.nieuw[i]}
        tek = {(dg, s): pulp.LpVariable(f"t_{dg}_{s}", 0) for dg in range(H) for s in SHIFTS}
        tek1 = {(dg, s): pulp.LpVariable(f"t1_{dg}_{s}", 0) for dg in range(H) for s in SHIFTS}
        tekN = {(dg, s): pulp.LpVariable(f"tN_{dg}_{s}", 0) for dg in range(H) for s in SHIFTS}
        ovb = {(dg, s): pulp.LpVariable(f"o_{dg}_{s}", 0) for dg in range(H) for s in SHIFTS}
        dp = {i: pulp.LpVariable(f"dp_{i}", 0, 0) for i in range(N)}
        dm = {i: pulp.LpVariable(f"dm_{i}", 0) for i in range(N)}
        obj = []
        for i in range(N):
            for dg in range(H):
                werk = pulp.lpSum(X(i, dg, s) for s in SHIFTS)
                m += werk <= (y[i] if i in y else 1)
                obj.append(W["W_voorkeur"] * (self.pref[i, dg, F] + pulp.lpSum(
                    (self.pref[i, dg, s] - self.pref[i, dg, F]) * X(i, dg, s) for s in SHIFTS)))
                cs = self.cyc[i, dg]
                obj.append(W["W_cyclisch"] * ((1 - X(i, dg, cs)) if cs != F else werk))
                if dg < H - 1:
                    m += X(i, dg, 2) + X(i, dg + 1, 0) <= 1
                    m += X(i, dg, 2) + X(i, dg + 1, 1) <= 1
                if Wk:
                    obj.append(Wk * pulp.lpSum(float(self.premie[i, dg, s]) * X(i, dg, s) for s in SHIFTS))
            for w in range(0, H, 7):
                m += pulp.lpSum(X(i, dg, s) for dg in range(w, min(H, w + 7)) for s in SHIFTS) <= self.maxw
            L = self.maxc + 1
            for eind in range(H):
                begin = eind - L + 1
                voor = min(int(self.hist[i]), max(0, -begin))
                if begin < 0 and voor == 0:
                    continue
                m += (pulp.lpSum(X(i, dg, s) for dg in range(max(0, begin), eind + 1) for s in SHIFTS)
                      <= self.maxc - voor)
            if self.maxn:
                for eind in range(H):
                    begin = eind - self.maxn
                    voor = min(int(self.hist_n[i]), max(0, -begin))
                    if begin < 0 and voor == 0:
                        continue
                    m += pulp.lpSum(X(i, dg, 2) for dg in range(max(0, begin), eind + 1)) <= self.maxn - voor
            if self.rust_na_nacht:
                # P33: na de laatste nacht van een reeks (nacht op dg, geen nacht op dg+1) zijn dg+1 .. dg+k vrij.
                # dg+1 is al vrij door het verbod nacht -> vroeg/laat; hier dus dg+2 .. dg+k.
                for dg in range(H - 1):
                    for j in range(2, self.rust_na_nacht + 1):
                        if dg + j < H:
                            m += (X(i, dg, 2) - X(i, dg + 1, 2)
                                  + pulp.lpSum(X(i, dg + j, s) for s in SHIFTS)) <= 1
            doel = float(self.doel_uren[i]) * (y[i] if i in y else 1)
            m += (pulp.lpSum(float(self.uren[s]) * X(i, dg, s) for dg in range(H) for s in SHIFTS)
                  - doel == dp[i] - dm[i])
            obj.append(W["W_eerlijkheid"] / 8 * (dp[i] + dm[i]))
            if Wk:
                obj.append(Wk * float(self.contractloon[i]) * (y[i] if i in y else 1))
                obj.append(Wk * float(self.basis_uur[i] * self.I["overuren_factor"]) * dp[i])
        for dg in range(H):
            for s in SHIFTS:
                tot = pulp.lpSum(X(i, dg, s) for i in range(N))
                t1 = pulp.lpSum(X(i, dg, s) for i in range(N) if self.type1[i])
                m += tot + tek[dg, s] >= self.minr[s]
                m += t1 + tek1[dg, s] >= self.t1min
                m += tot + tekN[dg, s] >= self.aanwezig_min[s]
                m += tot - ovb[dg, s] <= self.boven[s]
                obj.append(W["W_tekort"] * (tek[dg, s] + tek1[dg, s]) + W["W_onder_N"] * tekN[dg, s]
                           + W["W_overbezetting"] * ovb[dg, s])
                if Wp:
                    ext = pulp.LpVariable(f"ext_{dg}_{s}", 0)
                    m += ext <= tot + tek[dg, s] - self.minr[s]
                    obj.append(-Wp * ext)
        m += pulp.lpSum(obj)
        if start is not None:
            for (i, dg, s), v in x.items():
                v.setInitialValue(1 if start[i, dg] == s else 0)
            for i, v in y.items():
                v.setInitialValue(1)
        t0 = time.time()
        s = solver(tijdslimiet, gap, threads)
        try:
            s.warmStart = start is not None
        except Exception:
            pass
        m.solve(s)
        R = np.full((N, H), F, dtype=int)
        for (i, dg, s_), v in x.items():
            if v.value() is not None and v.value() > 0.5:
                R[i, dg] = s_
        gebruikt = np.array([(y[i].value() or 0) > 0.5 if i in y else True for i in range(N)], dtype=bool)
        grens, status = None, pulp.LpStatus[m.status]
        try:
            info = m.solverModel.getInfo()
            grens = info.mip_dual_bound
            if str(m.solverModel.getModelStatus()).endswith("kOptimal"):
                status = "optimal" if info.mip_gap < 1e-6 else f"within gap ({100 * info.mip_gap:.2f}%)"
            else:
                status = f"time limit, gap {100 * info.mip_gap:.1f}%"
        except Exception:
            pass
        return R, status, time.time() - t0, grens, gebruikt


SWEEP_BEREIK = dict(W_kost=(0.002, 0.2), W_pat=(0.0, 40.0), W_voorkeur=(0.2, 5.0), W_cyclisch=(0.1, 10.0))


def sweep_gewichten(n, seed=SEED):
    """Trekt n gewichtensets (reproduceerbaar, Latin hypercube-achtig: elke gewichtsas wordt in n gelijke stukken..."""
    rnd = random.Random(seed)
    assen = {}
    for k, (lo, hi) in SWEEP_BEREIK.items():
        perm = list(range(n))
        rnd.shuffle(perm)
        vals = []
        for p in perm:
            u = (p + rnd.random()) / n
            vals.append(lo + u * (hi - lo) if k == "W_pat" else math.exp(math.log(lo) + u * (math.log(hi) - math.log(lo))))
        assen[k] = vals
    sets = [dict(W_kost=assen["W_kost"][k], W_pat=assen["W_pat"][k], W_voorkeur=assen["W_voorkeur"][k],
                 W_cyclisch=assen["W_cyclisch"][k], W_overbezetting=0.0) for k in range(n)]
    if n >= 10:
        sets[0] = dict(W_kost=SWEEP_BEREIK["W_kost"][1], W_pat=0.0, W_voorkeur=0.2, W_cyclisch=0.1, W_overbezetting=0.0)
        sets[1] = dict(W_kost=0.0, W_pat=SWEEP_BEREIK["W_pat"][1], W_voorkeur=5.0, W_cyclisch=1.0, W_overbezetting=0.0)
    return sets


_SW = {}


def _sweep_init(I, d, actief, tijd, gap):
    _SW.update(I=I, d=d, actief=actief, tijd=tijd, gap=gap)


def _sweep_een(args):
    k, g = args
    ro = Rooster(_SW["I"], _SW["d"], _SW["actief"], g)
    R, status, t, _, gebr = ro.ilp(_SW["tijd"], gap=_SW["gap"], optionele_nieuwe=True)
    e = ro.evalueer(R, gebr)
    keep = ("kost", "kost_contract", "kost_premies", "kost_overuren", "kost_onbenut", "uren_onbenut", "aanwervingen_fte",
            "aanwervingen_n", "tekort", "tekort_t1", "diensten_met_tekort", "boven_min", "bezettingsgraad", "voorkeur",
            "gem_voorkeur_per_dag", "vt", "vt_per_dag", "afw_cyclisch", "afstand_pct", "afw_extra", "afw_geschrapt",
            "afw_ander", "eerlijkheid", "fte_betaald")
    uit = {k2: (float(e[k2]) if not isinstance(e[k2], (int, np.integer)) else int(e[k2])) for k2 in keep}
    uit.update(nr=k + 1, rekentijd=t, status=status, **{f"g_{a}": float(b) for a, b in g.items()})
    return uit


def gewichtensweep(I, d, actief, n, tijd=20, gap=None):
    """Lost n keer het ILP-rooster op met andere gewichten (en optionele aanwervingen)."""
    sets = sweep_gewichten(n)
    taken = list(enumerate(sets))
    gap = I["mip_gap"] if gap is None else gap
    res = None
    kernen = max(1, (os.cpu_count() or 2) - 0)
    t0 = time.time()
    if kernen > 1 and n > 4:
        try:
            import multiprocessing as mp
            with mp.get_context("spawn").Pool(kernen, initializer=_sweep_init, initargs=(I, d, actief, tijd, gap)) as pool:
                res = []
                for k, r in enumerate(pool.imap(_sweep_een, taken)):
                    res.append(r)
                    if (k + 1) % max(1, n // 10) == 0:
                        print(f"    sweep {k + 1}/{n} ({time.time() - t0:.0f} s)")
        except Exception as fout:
            print(f"    (parallel run failed: {fout}; running one by one)")
            res = None
    if res is None:
        _sweep_init(I, d, actief, tijd, gap)
        res = []
        for k, tk in enumerate(taken):
            res.append(_sweep_een(tk))
            if (k + 1) % max(1, n // 10) == 0:
                print(f"    sweep {k + 1}/{n} ({time.time() - t0:.0f} s)")
    for a in res:
        a["pareto"] = not any(
            (b["kost"] <= a["kost"] and b["boven_min"] >= a["boven_min"] and b["vt"] >= a["vt"]
             and b["tekort"] + b["tekort_t1"] <= a["tekort"] + a["tekort_t1"])
            and (b["kost"] < a["kost"] - 1e-6 or b["boven_min"] > a["boven_min"] or b["vt"] > a["vt"] + 1e-6)
            for b in res)
    return dict(runs=res, prijzen=prijs_per_punt(res), alternatieven=kies_alternatieven(res), rekentijd=time.time() - t0)


def sweep_sleutel(I, d):
    """Bezetting waarmee een sweep gemaakt is: lijnen per dienst. Een bewaarde sweep met een andere bezetting wordt niet getoond."""
    return "/".join(str(q) for q in I["eis"][d]["Q"])


def bewaar_sweep(sweep, I):
    """Bewaart de sweep-roosters, zodat --no-sweep E7 zonder herberekening kan tonen."""
    import json
    data = {d: dict(rekentijd=sw["rekentijd"], runs=sw["runs"], lijnen=sweep_sleutel(I, d)) for d, sw in sweep.items()}
    with open(SWEEP_BESTAND, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=1)


def laad_sweep(I):
    """Laadt de bewaarde sweep-roosters; prijs per punt en richtingen worden opnieuw afgeleid."""
    import json
    if not os.path.exists(SWEEP_BESTAND):
        return {}
    with open(SWEEP_BESTAND, encoding="utf-8") as f:
        data = json.load(f)
    uit = {}
    for d, sw in data.items():
        if sw.get("lijnen") != sweep_sleutel(I, d):
            print(f"\nE7: saved weight sweep of department {d} belongs to other staffing "
                  f"(lines {sw.get('lijnen', 'case D')} instead of {sweep_sleutel(I, d)}): not shown. Run without --no-sweep.")
            continue
        runs = sorted(sw["runs"], key=lambda x: x["nr"])
        uit[d] = dict(runs=runs, prijzen=prijs_per_punt(runs), alternatieven=kies_alternatieven(runs),
                      rekentijd=sw["rekentijd"])
    return uit


def prijs_per_punt(runs):
    """Prijs van één tevredenheidspunt = helling van de efficiënte grens."""
    P = [r for r in runs if r["pareto"] and r["tekort"] + r["tekort_t1"] == 0]
    basis = "Pareto-efficient rosters without shortage"
    if len(P) < 6:
        P = [r for r in runs if r["tekort"] + r["tekort_t1"] == 0]
        basis = "all rosters without shortage"
    if len(P) < 4:
        return None
    X = np.array([[1.0, r["boven_min"], r["vt"]] for r in P])
    yv = np.array([r["kost"] for r in P])
    coef, *_ = np.linalg.lstsq(X, yv, rcond=None)
    pred = X @ coef
    r2 = 1 - ((yv - pred) ** 2).sum() / max(1e-9, ((yv - yv.mean()) ** 2).sum())
    los = {}
    for k in ("boven_min", "vt", "afstand_pct"):
        xv = np.array([r[k] for r in P])
        if xv.std() > 1e-9:
            los[k] = float(np.polyfit(xv, yv, 1)[0])
    return dict(n=len(P), basis=basis, a=float(coef[0]), eur_per_pat=float(coef[1]), eur_per_vt=float(coef[2]),
                r2=float(r2), los=los)


def kies_alternatieven(runs):
    """Enkele 'richtingen' voor het management, gekozen uit de Pareto-roosters zonder tekort: goedkoopste, meest..."""
    P = [r for r in runs if r["pareto"] and r["tekort"] + r["tekort_t1"] == 0] or \
        [r for r in runs if r["tekort"] + r["tekort_t1"] == 0] or runs
    if not P:
        return []

    def norm(k, r, hoog_goed):
        v = [x[k] for x in P]
        lo, hi = min(v), max(v)
        if hi - lo < 1e-9:
            return 0.0
        z = (r[k] - lo) / (hi - lo)
        return 1 - z if hoog_goed else z
    alt = [("Cheapest roster", min(P, key=lambda r: (r["kost"], -r["vt"]))),
           ("Most patient satisfaction", max(P, key=lambda r: (r["boven_min"], -r["kost"]))),
           ("Most nurse satisfaction", max(P, key=lambda r: (r["vt"], -r["kost"]))),
           ("Closest to cyclic roster", min(P, key=lambda r: (r["afstand_pct"], r["kost"]))),
           ("Balanced", min(P, key=lambda r: math.sqrt(norm("kost", r, False) ** 2
                                                                     + norm("boven_min", r, True) ** 2
                                                                     + norm("vt", r, True) ** 2)))]
    return alt


METHODEN = ["Cyclic roster D (leave applied)", "Vertical (current manual method)", "Automatic heuristic",
            "Simulated annealing", "Exact ILP", "Automatic, without new hires"]


def basis_uurloon(I, n):
    """Basisuurloon van een verpleegkundige type 1 of 2, uit het bestaande loonmodel."""
    return I["loon"][(n["type"], 0)][0] / I["betaalde_uren"][0]


def herorientatiekost(I, n):
    """Eenmalige kost van een definitieve overplaatsing naar een ander departement."""
    basis = basis_uurloon(I, n)
    basis_t1 = I["loon"][(1, 0)][0] / I["betaalde_uren"][0]
    return float(I["herorient_diensten"] * 8 * (
        (1 - I["herorient_productiviteit"]) * basis
        + I["herorient_begeleiding"] * basis_t1
    ))


def float_dienstkost(I, n):
    """Eenmalige/productiviteitskost per dienst buiten het eigen departement (voor case F)."""
    return float(8 * (1 - I["float_productiviteit"]) * basis_uurloon(I, n))


def pool_kost(I, pool):
    """Contractloon (4 weken) van verpleegkundigen in de floating pool: zij staan op de loonlijst
    maar hebben geen lijn in een departement (geen ontslagen, feedback prof)."""
    H = int(I["horizon_dagen"])
    return float(sum(n["rate"] * I["uren_per_fte_week"] * H / 7 * I["loon"][(n["type"], 0)][0] / I["betaalde_uren"][0]
                     for n in pool))


DREMPELS = [1, 2, 3, 4, 5, 6, 8, 10, 15, 20, 50]
WENS_SETS = [(5, 1), (5, 2), (5, 5), (8, 5), (10, 1), (10, 5)]


def giano_maten(I, toew, info):
    """Maten van een toewijzing voor de gevoeligheid: wie geplaatst, verhuisd, aangeworven, gebroken wensen, loonkost."""
    actief = [n for d in DEPTS for n in toew[d]["actief"]]
    eigen = [n for n in actief if not n["nieuw"]]
    pool = [n for d in DEPTS for n in toew[d]["pool"]]
    dop = int(I["dagen_op"])
    dienst = sum(1 for n in eigen if n["voorkeur_dienst"] is not None and n["voorkeur_dienst"] != n["lijn"][1])
    dagen = sum(len(n["dagen_vrij"] & patroon_dagen(n["lijn"][0], dop)) + len(n["dagen_werk"] - patroon_dagen(n["lijn"][0], dop))
                for n in eigen)
    nieuw = [n for n in actief if n["nieuw"]]
    return dict(geplaatst=len(eigen), verhuisd=sum(1 for n in eigen if n["stap"] == "2b"), pool=len(pool),
                aanw_n=len(nieuw), aanw_fte=sum(n["rate"] for n in nieuw), score=sum(n["score"] for n in eigen),
                dienstwens_gebroken=dienst, dagwens_gebroken=dagen,
                loonkost_jaar=pool_kost(I, actief + pool) * 13)


def gevoeligheid_giano(I, lijnen):
    """Drempel (= F + H) en strafkosten voor wensen in Giano; telkens het hele ziekenhuis met overplaatsing."""
    uit = dict(drempel=[], wensen=[])
    for naam, wijz in [(("drempel", x), dict(drempel=x)) for x in DREMPELS] + \
                      [(("wensen", w), dict(P_geen_voorkeur=w[0], P_dag=w[1])) for w in WENS_SETS]:
        I2 = dict(I, waarschuwingen=[], P_kan_niet=1000, **wijz)
        toew, info = giano_alle(I2, lijnen)
        m = giano_maten(I2, toew, info)
        m["waarde"] = naam[1]
        m["basis"] = (naam[0] == "drempel" and naam[1] == I["drempel"]) or \
                     (naam[0] == "wensen" and naam[1] == (I["P_geen_voorkeur"], I["P_dag"]))
        uit[naam[0]].append(m)
    return uit


ONDER_N_DEPTS = ("B", "D")


def gevoeligheid_onder_N(I, res, ilp_tijd, gap):
    """E9: exact rooster met en zonder de extra straf per verpleegkundige onder N (zelfde tijdslimiet als E4)."""
    uit = []
    for d in ONDER_N_DEPTS:
        r = res["rooster"][d]
        ro = r["ro"]
        naam = METHODEN[4] if METHODEN[4] in r["uit"] else METHODEN[3]
        R_met = r["uit"][naam][0]
        ro0 = Rooster(I, d, ro.v, dict(W_onder_N=0))
        try:
            R_zonder, status, tt, _, _ = ro0.ilp(ilp_tijd, start=R_met, gap=gap)
            if not ro0.is_haalbaar(R_zonder):
                raise ValueError("infeasible roster")
        except Exception as fout:
            print(f"  ! {d} without penalty below N: ILP failed ({fout})")
            continue
        for variant, R, st in (("Without penalty below N", R_zonder, status),
                               (f"With penalty below N ({I['W_onder_N']:.0f} per nurse)", R_met, r["uit"][naam][2])):
            e = ro.evalueer(R)
            uit.append(dict(dept=d, variant=variant, status=st, buffer=e["tekort"] + e["tekort_t1"],
                            onder_N_diensten=e["onder_N_diensten"], onder_N_personen=e["onder_N_personen"],
                            detail=", ".join(f"day {dg} {s} -{n}" for dg, s, n in e["onder_N_detail"]) or "-",
                            voorkeur=e["voorkeur"], afstand_pct=e["afstand_pct"], eerlijkheid=e["eerlijkheid"],
                            kost_jaar=e["kost"] * I["weken_per_jaar"] / 4))
            x = uit[-1]
            print(f"  {d} {variant:40s} margin used {x['buffer']:3d} below N {x['onder_N_diensten']} shifts/"
                  f"{x['onder_N_personen']} nurses aversion {x['voorkeur']:5.0f} cost {x['kost_jaar'] / 1e6:5.3f} M ({st})")
    return uit


def gevoeligheid_type1(I, res, ilp_tijd, gap):
    """Zelfde staffing, maandrooster (ILP) met minimum 0, 1 of 2 type-1 verpleegkundigen per dienst (1 = regel van de case)."""
    uit = []
    for t in (0, 1, 2):
        I2 = dict(I, waarschuwingen=[], t1_min_rooster=t)
        for d in DEPTS:
            ro = Rooster(I2, d, res["toew"][d]["actief"])
            ilp_basis = res["rooster"][d]["uit"].get(METHODEN[4])
            if t == int(I["t1_min_rooster"]) and ilp_basis is not None:
                R, status = ilp_basis[0], ilp_basis[2]
            else:
                try:
                    R, status, _, _, _ = ro.ilp(tijd_kort(ilp_tijd), gap=max(gap, 0.01))
                except Exception as fout:
                    print(f"  ! type 1 = {t} {d}: ILP failed ({fout}), heuristic used")
                    R, _ = ro.automatisch(ro.verticaal())
                    status = "heuristic"
            e = ro.evalueer(R)
            uit.append(dict(t1=t, dept=d, status=status, **{k: e[k] for k in (
                "tekort", "tekort_t1", "pct_gedekt", "boven_min", "sterke_aversie", "voorkeur", "uren_onbenut", "kost",
                "afstand_pct", "totaal")}))
            print(f"  type 1 = {t} {d}: shortage {e['tekort']:3d} type 1 shortage {e['tekort_t1']:3d} covered "
                  f"{100 * e['pct_gedekt']:5.1f}% strong aversion {e['sterke_aversie']:3d}")
    return uit


LIT_SCENARIOS = [
    ("Literature (base)", {}),
    ("Absence factor 1.22: lower bound, NHS standard [S12]", dict(afwezigheidsfactor=1.22)),
    ("Absence factor 1.27: RCN [S13]", dict(afwezigheidsfactor=1.27)),
    ("Absence factor 1.34: upper bound, NHS practice [S12]", dict(afwezigheidsfactor=1.34)),
    ("Handover 30 minutes instead of 20 [S10]", dict(P18=30)),
    ("Long-term sickness included, P6 = 1 [S2]", dict(P6=1)),
    ("Fatigue fully counted in N, P17 = 1 [S8] [S9]", dict(P17=1)),
]


def gevoeligheid_nachten(I, res, ilp_tijd, gap):
    """E9: zelfde staffing, maandrooster (ILP) met maximum 2, 3 of 4 opeenvolgende nachten of geen grens (P30)."""
    uit = []
    basis = int(I["lit"].get("P30") or 0)
    for mx in (2, 3, 4, 0):
        I2 = dict(I, waarschuwingen=[], lit=dict(I["lit"], P30=mx))
        for d in DEPTS:
            ro = Rooster(I2, d, res["toew"][d]["actief"])
            ilp_basis = res["rooster"][d]["uit"].get(METHODEN[4])
            if mx == basis and ilp_basis is not None:
                R, status = ilp_basis[0], ilp_basis[2]
            else:
                try:
                    R, status, _, _, _ = ro.ilp(tijd_kort(ilp_tijd), gap=max(gap, 0.01))
                except Exception as fout:
                    print(f"  ! max nights = {mx} {d}: ILP failed ({fout}), heuristic used")
                    R, _ = ro.automatisch(ro.verticaal())
                    status = "heuristic"
            e = ro.evalueer(R)
            reeks = [0] * 8
            for i in range(ro.N):
                k = int(ro.hist_n[i]) if mx else 0
                for dg in range(ro.H):
                    if R[i, dg] == 2:
                        k += 1
                    else:
                        if k:
                            reeks[min(k, 7)] += 1
                        k = 0
                if k:
                    reeks[min(k, 7)] += 1
            langste = max([j for j in range(8) if reeks[j]] or [0])
            uit.append(dict(maxn=mx, dept=d, status=status, langste=langste,
                            reeksen_4plus=int(sum(reeks[4:])), **{k: e[k] for k in (
                                "tekort", "tekort_t1", "onder_N_personen", "pct_gedekt", "sterke_aversie", "voorkeur",
                                "afw_cyclisch", "afstand_pct", "eerlijkheid", "totaal")}))
            print(f"  max nights = {mx or 'none'} {d}: below R {e['tekort']:3d} below N {e['onder_N_personen']:3d} "
                  f"strong aversion {e['sterke_aversie']:3d} changes {e['afw_cyclisch']:4d} longest night run {langste}")
    return uit


def gevoeligheid_literatuur(I, res, ilp_tijd, gap):
    """E9: scenario's rond de literatuurbuffers. Per scenario nieuwe eisen (N, P, Q, X), nieuwe lijnen, Giano
    (met transfers en aanwervingen) en per departement een exact maandrooster."""
    uit = []
    for naam, wijz in LIT_SCENARIOS:
        eis = literatuur_eis(I, wijz)
        L = dict(I["lit"], **{k: v for k, v in wijz.items() if k.startswith("P")})
        I2 = dict(I, waarschuwingen=[], eis=eis, lit=L)
        if wijz:
            lijnen = {d: roosterlijnen(I2, d) for d in DEPTS}
            toew, info = giano_alle(I2, {d: lijnen[d]["lijnen"] for d in DEPTS})
        else:
            lijnen, toew, info = res["D"], res["toew"], res["pool_info"]
        L = dict(I["lit"], **{k: v for k, v in wijz.items() if k.startswith("P")})
        for d in DEPTS:
            actief = toew[d]["actief"]
            if wijz:
                ro = Rooster(I2, d, actief)
                try:
                    R, status, tt, _, _ = ro.ilp(tijd_kort(ilp_tijd) or 60, gap=max(gap, 0.01))
                except Exception as fout:
                    print(f"  ! {naam} {d}: ILP failed ({fout}), heuristic used")
                    R, _ = ro.automatisch(ro.verticaal())
                    status, tt = "heuristic", 0
                e = ro.evalueer(R)
            else:
                e, status, tt = res["verg"][(d, METHODEN[4] if (d, METHODEN[4]) in res["verg"] else METHODEN[2])], "base", 0
            nieuw = [n for n in actief if n["nieuw"]]
            pool_n = len(toew[d]["pool"])
            pool_jaar = pool_kost(I, toew[d]["pool"]) * I["weken_per_jaar"] / 4
            uit.append(dict(scenario=naam, dept=d, factor=eis[d]["factor"], overdracht=L["P18"], langdurig=L["P6"],
                            pool_n=pool_n, pool_jaar=pool_jaar, kost_pool_jaar=e["kost"] * I["weken_per_jaar"] / 4 + pool_jaar,
                            onder_N_diensten=e["onder_N_diensten"], onder_N_personen=e["onder_N_personen"],
                            N=sum(eis[d]["N"]), P=sum(eis[d]["P"]), Q=sum(eis[d]["Q"]), T1=sum(eis[d]["T1"]),
                            eis_P="/".join(map(str, eis[d]["P"])), lijnen=lijnen[d]["n"],
                            aanw_n=len(nieuw), aanw_fte=sum(n["rate"] for n in nieuw), verhuisd=len(toew[d]["in_"]),
                            pool=info["pool"], tekort=e["tekort"], tekort_t1=e["tekort_t1"],
                            diensten_met_tekort=e["diensten_met_tekort"], kost_jaar=e["kost"] * I["weken_per_jaar"] / 4,
                            lijnkost=lijnkost_jaar(I, eis, d), budget=I["budget"][d], status=status, rekentijd=tt))
            x = uit[-1]
            print(f"  {naam[:44]:44s} {d}: P {x['eis_P']:8s} lines {x['lijnen']:3d} hires {x['aanw_n']:2d} pool {pool_n} "
                  f"margin used {x['tekort'] + x['tekort_t1']:3d} below N {x['onder_N_diensten']} shifts/{x['onder_N_personen']} nurses "
                  f"cost incl. pool {x['kost_pool_jaar'] / 1e6:5.2f} M ({x['kost_pool_jaar'] / x['budget']:.0%} of budget)")
    return uit


def inlever_ids(I, actief):
    """Personeelsnummers in het formaat van het inleverbestand. Nieuwe aanwervingen krijgen
    30 + type + departement + volgend nummer (bv. 302A033), na het hoogste bestaande nummer."""
    hoogste = {}
    for d in DEPTS:
        for n in I["verpl"][d]:
            x = n["id"]
            if len(x) >= 7 and x[3] in DEPTS and x[4:].isdigit():
                hoogste[x[3]] = max(hoogste.get(x[3], 0), int(x[4:]))
    ids = []
    for n in actief:
        if n["nieuw"]:
            hoogste[n["dept"]] = hoogste.get(n["dept"], 0) + 1
            ids.append(f"30{n['type']}{n['dept']}{hoogste[n['dept']]:03d}")
        else:
            ids.append(n["id"])
    return ids


def schrijf_inleverbestand(I, res, bron=INLEVER_BRON, doel=INLEVER_DOEL):
    """Vult het invulbestand van de cursus (bladen 'Case D CyclicRosterDepX Output' en 'Case E ..."""
    if not os.path.exists(bron):
        print(f"  (submission file skipped: {bron} not found)")
        return None
    wb = openpyxl.load_workbook(bron)
    code = {0: 1, 1: 2, 2: 3, F: 0}
    H = int(I["horizon_dagen"])
    info = {}
    hoogste_ids = {}
    for d in DEPTS:
        rr = res["rooster"][d]
        ro = rr["ro"]
        R = (rr["uit"].get(METHODEN[4]) or rr["uit"][METHODEN[2]])[0]
        ids = inlever_ids(I, ro.v)
        n_v = len(ro.v)
        ws = wb[f"Case D CyclicRosterDep{d} Output"]
        for row in ws.iter_rows(min_row=4, max_row=max(ws.max_row, 4)):
            for c in row:
                c.value = None
        ws["A1"] = n_v
        for i in range(n_v):
            for dg in range(H):
                ws.cell(4 + i, 1 + dg, code[int(ro.cyc0[i, dg])])
        ws = wb[f"Case E Preferences Dep{d} Output"]
        for row in ws.iter_rows(min_row=3, max_row=max(ws.max_row, 3)):
            for c in row:
                c.value = None
        for i, n in enumerate(ro.v):
            ws.cell(3 + i, 1, ids[i])
            p5 = n.get("pref5") or [[I["voorkeur_nieuw"]] * 5 for _ in range(H)]
            for dg in range(H):
                for k in range(5):
                    ws.cell(3 + i, 2 + 5 * dg + k, p5[dg][k])
            ws.cell(3 + i, 142, n["rate"])
            ws.cell(3 + i, 143, n["type"])
        ws = wb[f"Case E MonthlyRosterDep{d} Output"]
        for row in ws.iter_rows(min_row=4, max_row=max(ws.max_row, 4)):
            for c in row:
                c.value = None
        ws["A1"] = n_v
        for i in range(n_v):
            ws.cell(4 + i, 1, ids[i])
            for dg in range(H):
                ws.cell(4 + i, 2 + dg, code[int(R[i, dg])])
        info[d] = dict(n=n_v, nieuw=[x for x, n in zip(ids, ro.v) if n["nieuw"]])
    ws = wb["Case E Constraints Output"]
    for b in range(4):
        o = 28 * b
        ws.cell(4 + o, 1, 0)
        ws.cell(4 + o, 2, int(I["uren_per_fte_week"] * H / 7 / I["betaalde_uren"][0]))
        ws.cell(8 + o, 1, 1)
        ws.cell(8 + o, 2, int(I["max_opeenvolgend"]))
        for k in range(3):
            ws.cell(12 + o + k, 1, 1)
            ws.cell(12 + o + k, 2, int(I["max_opeenvolgend"]))
            ws.cell(20 + o + k, 1, 0)
            ws.cell(20 + o + k, 2, int(I["uren_per_fte_week"] * H / 7 / I["betaalde_uren"][0]))
        maxn = int(I["lit"].get("P30") or 0)  # third shift type = Night: max nights in a row (P30)
        if maxn:
            ws.cell(14 + o, 2, min(maxn, int(I["max_opeenvolgend"])))
        ws.cell(27 + o, 1, "NO")
    for blad in wb.worksheets:
        blad.freeze_panes = None
    while True:
        try:
            wb.save(doel)
            break
        except PermissionError:
            antw = input(f"{os.path.basename(doel)} is open in Excel. Close it and press Enter (q = skip): ")
            if antw.strip().lower() == "q":
                return None
    print(f"  Submission file written: {doel}")
    return info


def los_op():
    t_start = time.time()
    I = lees_inputs()
    print("Inputs read and checked.")
    gap = I["mip_gap"]
    ilp_tijd = 20 if SNEL else (int(I["ilp_tijdslimiet"]) or None)
    sa_it = int(I["sa_iteraties"] // (4 if SNEL else 1))
    res = dict(I=I, oud=analyse_oud_rooster(I), D={}, ilp_toew={}, rooster={}, verg={}, gevoelig=[], vraag=[])
    H = int(I["horizon_dagen"])
    res["vakantie"] = {}
    for d in DEPTS:
        cd = [n["rate"] * I["uren_per_fte_week"] * H / 7 / I["betaalde_uren"][0] for n in I["verpl"][d]]
        vak = [max(0.0, c - (H - n["verlof"].sum())) for c, n in zip(cd, I["verpl"][d])]
        res["vakantie"][d] = sum(vak) / max(1e-9, sum(cd))
    print("Holiday (share of contract days): " + ", ".join(f"{d} {100 * v:.1f}%" for d, v in res["vakantie"].items())
          + "  (realistic: 1/12 = 8.3%)")

    for d in DEPTS:
        res["D"][d] = roosterlijnen(I, d)
        D, e = res["D"][d], I["eis"][d]
        print(f"E1 lines dept {d}: {D['n']} lines ({D['t1']} T1 / {D['t2']} T2; case D {I['lijnen_case_d'].get(d):.0f}), "
              f"present N {e['N']}, scheduled P {e['P']}, lines Q {e['Q']}, weekly cost {D['weekkost']:.0f} EUR")
        res["ilp_toew"][d] = ilp_toewijzing(I, d, D["lijnen"])
    res["toew"], res["pool_info"] = giano_alle(I, {d: res["D"][d]["lijnen"] for d in DEPTS})
    pi = res["pool_info"]
    print(f"E3 Giano + transfers: floating pool {pi['pool']} of {pi['eigen_totaal']} nurses "
          f"({100 * pi['pct']:.1f}%, limit {pi['plafond']}), reorientation cost {pi['herorient_kost']:,.0f} EUR")

    for d in DEPTS:
        t = res["toew"][d]
        actief = t["actief"]
        n_nieuw = sum(n["nieuw"] for n in actief)
        print(f"\n=== Department {d} ===  {len(actief) - n_nieuw} current nurses ({len(t['in_'])} "
              f"transferred in), {n_nieuw} new hires ({sum(n['rate'] for n in actief if n['nieuw']):.2f} FTE)")
        ro = Rooster(I, d, actief)
        res.setdefault("roosterdoel", {})[d] = dict(N=list(ro.aanwezig_min), P=list(ro.P_plan), R=list(ro.minr),
                                                    **ro.marge)
        m = ro.marge
        print(f"  roster target R {ro.minr} (N {ro.aanwezig_min}, P {ro.P_plan}): margin {100 * m['marge']:.1f}% = "
              f"unplanned {100 * m['onvoorzien']:.1f}% + plannable {100 * m['planbaar']:.1f}% - already in roster "
              f"{100 * m['zichtbaar']:.1f}%; max {ro.maxn or 'no limit'} nights in a row; {ro.rust_na_nacht} days off after nights")
        uit = {}
        R0 = ro.startrooster(nachtgrens=False)
        uit[METHODEN[0]] = (R0, 0.0, "")
        t0 = time.time()
        Rv = ro.verticaal()
        uit[METHODEN[1]] = (Rv, time.time() - t0, "")
        t0 = time.time()
        Ra, it = ro.automatisch(Rv)
        uit[METHODEN[2]] = (Ra, time.time() - t0, f"{it} iterations")
        t0 = time.time()
        Rs, acc = ro.simulated_annealing(None, sa_it, I["sa_T0"], I["sa_Teind"])
        uit[METHODEN[3]] = (Rs, time.time() - t0, f"{sa_it:,} steps, {100 * acc:.0f}% accepted")
        beste_start = min((Ra, Rs), key=lambda R: ro.evalueer(R)["totaal"])
        try:
            Ri, status, ti, grens, _ = ro.ilp(ilp_tijd, start=beste_start, gap=gap)
            # Met de rustregel (P33) volgen de heuristieken die regel niet: dan telt enkel of het ILP-rooster haalbaar is.
            if ro.is_haalbaar(Ri) and (ro.rust_na_nacht or
                                       ro.evalueer(Ri)["totaal"] <= ro.evalueer(beste_start)["totaal"] + 1e-6):
                uit[METHODEN[4]] = (Ri, ti, status)
            else:
                print(f"  ! ILP gave no better feasible roster (status: {status}); the best heuristic roster is used.")
                grens = None
        except Exception as fout:
            print(f"  ! ILP failed ({fout}); the best heuristic roster is used.")
            grens = None
        eigen = [n for n in actief if not n["nieuw"]]
        ro_e = Rooster(I, d, eigen)
        Re, _ = ro_e.automatisch(ro_e.verticaal())
        res["rooster"][d] = dict(ro=ro, uit=uit, ro_eigen=ro_e, R_eigen=Re, ilp_grens=grens,
                                 pool_jaar=pool_kost(I, t["pool"]) * I["weken_per_jaar"] / 4)
        for naam, (R, tt, info) in uit.items():
            assert naam == METHODEN[0] or ro.is_haalbaar(R), f"{naam} is not feasible!"
            e = ro.evalueer(R)
            e.update(rekentijd=tt, info=info)
            res["verg"][(d, naam)] = e
            print(f"  {naam:32s} penalty {e['totaal']:8.0f} | below R {e['tekort'] + e['tekort_t1']:3d} | "
                  f"below N {e['onder_N_diensten']}/{e['onder_N_personen']} | "
                  f"above min {e['boven_min']:4d} | aversion {e['voorkeur']:5.0f} | dist. cyclic {100 * e['afstand_pct']:4.1f}% | "
                  f"fairness {e['eerlijkheid']:5.1f} | cost {e['kost']:8.0f} | {tt:5.1f}s {info}")
        e = ro_e.evalueer(Re)
        e.update(rekentijd=0, info="current nurses only (incl. transfers)")
        res["verg"][(d, METHODEN[5])] = e
        print(f"  {METHODEN[5]:32s} penalty {e['totaal']:8.0f} | shortage {e['tekort'] + e['tekort_t1']:3d}")

    print("\n=== E6 weight sets (department A, automatic method) ===")
    basis = dict(I["gewichten"])
    sets = [("Base case (table 9.18)", {}),
            ("Cyclic roster ignored (weight 0)", dict(W_cyclisch=0)),
            ("Cyclic roster more important (weight 5)", dict(W_cyclisch=5)),
            ("Fairness weighs more (weight 20)", dict(W_eerlijkheid=20)),
            ("Overstaffing not penalised (weight 0)", dict(W_overbezetting=0))]
    actA = res["toew"]["A"]["actief"]
    for naam, wijz in sets:
        g = dict(basis, **wijz)
        ro = Rooster(I, "A", actA, g)
        R, _ = ro.automatisch(ro.verticaal())
        e_eigen = ro.evalueer(R)
        e_basis = Rooster(I, "A", actA, basis).evalueer(R)
        res["gevoelig"].append((naam, g, e_eigen, e_basis))
        print(f"  {naam:48s} shortage {e_eigen['tekort'] + e_eigen['tekort_t1']:3d} above min {e_eigen['boven_min']:4d} "
              f"aversion {e_eigen['voorkeur']:6.0f} dist. {100 * e_eigen['afstand_pct']:4.1f}% fairness {e_eigen['eerlijkheid']:6.1f}")

    print("\n=== E8 demand sensitivity (ILP, fixed staffing) ===")
    scen = [("Demand -10%", 0.9, 0.0), ("Base case", 1.0, 0.0), ("Demand +10%", 1.1, 0.0),
            ("Demand +20%", 1.2, 0.0), ("Demand +25%", 1.25, 0.0), ("5% extra absence", 1.0, 0.05)]
    for naam, f, ziek in scen:
        for d in DEPTS:
            actief = res["toew"][d]["actief"]
            if ziek:
                rnd = random.Random(SEED + ord(d))
                actief = [dict(n) for n in actief]
                for n in actief:
                    n["verlof_plan"] = n["verlof"]
                    v = n["verlof"].copy()
                    for dg in range(int(I["horizon_dagen"])):
                        if not v[dg] and rnd.random() < ziek:
                            v[dg] = True
                    n["verlof"] = v
            minb, minN = vraag_scenario(I, d, f)
            ro = Rooster(I, d, actief, min_bezetting=minb, min_aanwezig=minN)
            try:
                R, status, tt, _, _ = ro.ilp(tijd_kort(ilp_tijd), gap=max(gap, 0.01))
            except Exception as fout:
                print(f"  ! {naam} {d}: ILP failed ({fout}), heuristic used")
                R, _ = ro.automatisch(ro.verticaal())
                status, tt = "heuristic", 0
            e = ro.evalueer(R)
            res["vraag"].append(dict(scenario=naam, factor=f, ziek=ziek, dept=d, minr=ro.minr, status=status, rekentijd=tt, **{
                k: e[k] for k in ("tekort", "tekort_t1", "diensten_met_tekort", "onder_N_diensten", "onder_N_personen",
                                  "boven_min", "bezettingsgraad", "uren_onbenut",
                                  "kost_onbenut", "kost", "vt_per_dag", "gem_voorkeur_per_dag", "eerlijkheid", "afstand_pct",
                                  "uren_over")}))
            print(f"  {naam:36s} {d}: target R {ro.minr} below R {e['tekort'] + e['tekort_t1']:3d} above min {e['boven_min']:4d} "
                  f"unused {e['uren_onbenut']:6.0f} h  cost {e['kost']:8.0f}  ({tt:4.1f}s)")

    print("\n=== E9 sensitivity: literature buffer scenarios (new lines, Giano and exact rosters) ===")
    res["gevoelig_lit"] = gevoeligheid_literatuur(I, res, ilp_tijd, gap)

    print("\n=== E9 sensitivity: Giano threshold and wishes, minimum type 1 ===")
    res["gevoelig_giano"] = gevoeligheid_giano(I, {d: res["D"][d]["lijnen"] for d in DEPTS})
    for k in ("drempel", "wensen"):
        for m in res["gevoelig_giano"][k]:
            print(f"  {'threshold' if k == 'drempel' else 'wishes'} {m['waarde']}: placed {m['geplaatst']} transferred {m['verhuisd']} "
                  f"pool {m['pool']} hires {m['aanw_n']} ({m['aanw_fte']:.2f} FTE) broken shift/day wishes "
                  f"{m['dienstwens_gebroken']}/{m['dagwens_gebroken']}")
    res["gevoelig_type1"] = gevoeligheid_type1(I, res, ilp_tijd, gap)

    print("\n=== E9 sensitivity: maximum consecutive night shifts (P30) ===")
    res["gevoelig_nachten"] = gevoeligheid_nachten(I, res, ilp_tijd, gap)

    print("\n=== E9 sensitivity: penalty below N (exact roster with and without) ===")
    res["gevoelig_onder_N"] = gevoeligheid_onder_N(I, res, ilp_tijd, gap)

    res["sweep"] = {}
    if not GEEN_SWEEP:
        n = int(arg_waarde("--sweep", 24 if SNEL else int(I["sweep_runs"])))
        depts = [x for x in str(arg_waarde("--sweep-dept", "".join(I["sweep_dept"]))).upper() if x in DEPTS] or ["A"]
        for d in depts:
            print(f"\n=== E7 weight sweep department {d}: {n} rosters ===")
            sw = gewichtensweep(I, d, res["toew"][d]["actief"], n, tijd=10 if SNEL else 20)
            res["sweep"][d] = sw
            p = sw["prijzen"]
            print(f"  done in {sw['rekentijd']:.0f} s; {sum(r['pareto'] for r in sw['runs'])} Pareto-efficient rosters")
            if p:
                print(f"  price: {p['eur_per_pat']:.0f} EUR per extra nurse shift, {p['eur_per_vt']:.1f} EUR per "
                      f"nurse satisfaction point (R2 = {p['r2']:.2f})")
        if not SNEL:
            bewaar_sweep(res["sweep"], I)
    else:
        res["sweep"] = laad_sweep(I)
        if res["sweep"]:
            print(f"\nE7: weight sweep results loaded from {os.path.basename(SWEEP_BESTAND)} (not recalculated)")
    res["rekentijd"] = time.time() - t_start
    return res


def main():
    try:
        resultaten = los_op()
    except InputFout as fout:
        print("\nERROR IN THE INPUTS\n" + str(fout))
        sys.exit(1)
    from excel_export import schrijf_excel, maak_grafieken
    try:
        maak_grafieken(resultaten, GRAFIEKEN)
    except Exception as fout:
        print(f"  (PNG charts not made: {fout})")
    while True:
        try:
            schrijf_excel(resultaten, BESTAND)
            break
        except PermissionError:
            antw = input("Case_E.xlsx is open in Excel. Close it and press Enter (or type q to stop): ")
            if antw.strip().lower() == "q":
                sys.exit(1)
    try:
        schrijf_inleverbestand(resultaten["I"], resultaten)
        from maak_inleverbestand import maak, maak_sjabloon
        maak()  # template sheets + sheets with extra analyses, without Overview/Nurses/Preferences
        maak_sjabloon()  # only the 16 template sheets, in the course's own file (Case E Output)
    except Exception as fout:
        print(f"  ! submission file not written: {fout}")
    print(f"\nDone in {resultaten['rekentijd']:.0f} s. Results are in {BESTAND}")


if __name__ == "__main__":
    main()
