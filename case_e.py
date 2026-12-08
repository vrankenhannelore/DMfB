# -*- coding: utf-8 -*-
"""
case_e.py  -  Case E: Shift Scheduling (tactische fase), M.-Mathilde ziekenhuis
===============================================================================

Volledige oplossing van Case E in Python (i.p.v. de C++-template van de cursus).

Wat lost dit script op?  (zie hoofdstuk 6 van de casefolder)
---------------------------------------------------------------------------
  E0  Analyse van het HUIDIGE cyclische rooster (tabel 9.17).
  E1  Het nieuwe cyclische rooster uit case D (beleid S1) opnieuw uitrekenen
      (twee-staps methode van Pedro) -> anonieme roosterlijnen.
  E2  Stap 0 van Giano: het FTE-budget opsplitsen per type, roosterlijn en dienst.
  E3  Stap 1-3 van Giano: verpleegkundigen toewijzen aan roosterlijnen, met een
      extra stap 2b (overplaatsing tussen departementen) zodat de floating pool
      klein blijft (max. ~2%, feedback prof). + ILP-benchmark.
  E4  Het maandrooster (28 dagen), vertrekkend van het cyclische rooster van D:
        (a) de HUIDIGE manuele 'verticale' methode (sectie 6.2) = benchmark
        (b) de GEAUTOMATISEERDE methode: verticaal + horizontaal + verticale ruil
        (c) SIMULATED ANNEALING (meta-heuristiek, start = cyclisch rooster D)
        (d) een exact ILP-model (HiGHS, tolerance gap) als benchmark
  E5  Vergelijking van de methoden: strafkost, patiënt- en verpleegkundigen-
      tevredenheid, realistische personeelskost en AFSTAND TOT HET CYCLISCHE
      ROOSTER van case D.
  E6  Gevoeligheid voor enkele gewichtensets (departement A).
  E7  GEWICHTENSWEEP: veel roosters met andere gewichten voor kost, patiënt-
      en verpleegkundigentevredenheid -> trade-off-grafieken en de prijs van
      één tevredenheidspunt.
  E8  Gevoeligheid voor de VRAAG (geen buffer in het rooster: wat als de vraag
      of de afwezigheid verandert?).
  E10 GEVOELIGHEID van eigen keuzes: drempel van Giano (= F + H), strafkosten
      voor wensen in Giano, minimum type 1 per dienst in het maandrooster.
  Daarnaast schrijft het script het INLEVERBESTAND van de cursus
  (Case_E_inleverbestand.xlsx) met onze cyclische roosters, voorkeuren,
  regels en maandroosters.
  E9  BUFFERSWEEP: is 25% buffer (case D) nodig? Buffer 0/10/15/20/25% ->
      nieuwe lijnen, Giano, ILP-maandrooster, kost, onbenutte uren, dekking.
      Telkens ook het scenario VERLOF WEIGERBAAR (straf 100 per geweigerde
      verlofdag, tabel 9.18) naast de basisregel 'verlof altijd toegekend'.

Inputs:   Case_E.xlsx, bladen 'In_...' en 'gegeven'  (gemaakt door bouw_inputs.py)
Outputs:  dezelfde Case_E.xlsx (resultaatbladen) + map 'grafieken' (PNG's)

Benodigd:  pip install numpy openpyxl "pulp==2.9.0" highspy matplotlib
           (pulp 3+/4+ heeft een andere API; matplotlib is optioneel, enkel voor de PNG's)
Draaien:   python case_e.py                 (alles, enkele minuten)
           python case_e.py --snel          (korte versie: kleine sweep, korte limieten)
           python case_e.py --sweep 1000    (sweep met 1000 roosters, ongeveer een uur)
           python case_e.py --geen-sweep    (zonder E7)
           python case_e.py --geen-buffersweep   (zonder E9)

Codering van de opties per dag (overal in de code):
    0 = E (Early 06-15, 9u, 8 betaalde u)
    1 = L (Late 15-21, 6u, 6 betaalde u)
    2 = N (Night 21-06, 9u, 8 betaalde u)
    3 = F (vrij)
"""
import math
import os
import random
import sys
import time

import numpy as np
import openpyxl
import pulp

HIER = os.path.dirname(os.path.abspath(__file__))
BESTAND = os.path.join(HIER, "Case_E.xlsx")
GRAFIEKEN = os.path.join(HIER, "grafieken")
INLEVER_BRON = os.path.join(HIER, "bronbestanden", "Case_E_input_ingevuld.xlsx")   # invulbestand cursus (A-D ingevuld)
INLEVER_DOEL = os.path.join(HIER, "Case_E_inleverbestand.xlsx")

DEPTS = ["A", "B", "C", "D"]
OPT = ["E", "L", "N", "F"]          # index 0..3
SHIFTS = [0, 1, 2]                  # E, L, N
F = 3
DAGNAAM = ["ma", "di", "wo", "do", "vr", "za", "zo"]
WEEKEND = {5, 6}                    # za, zo  (aanname: Day 1 = maandag)
SEED = 2026                         # vaste seed -> reproduceerbare resultaten


def arg_waarde(naam, standaard=None):
    """Leest '--naam waarde' of '--naam=waarde' van de opdrachtregel."""
    for k, a in enumerate(sys.argv):
        if a == naam and k + 1 < len(sys.argv):
            return sys.argv[k + 1]
        if a.startswith(naam + "="):
            return a.split("=", 1)[1]
    return standaard


SNEL = "--snel" in sys.argv
GEEN_SWEEP = "--geen-sweep" in sys.argv
GEEN_BUFFERSWEEP = "--geen-buffersweep" in sys.argv


class InputFout(Exception):
    """Fout in de inputs die het model niet zelf kan oplossen (duidelijke melding)."""


# =============================================================================
# 0. HULPFUNCTIES
# =============================================================================
def solver(tijdslimiet=None, gap=None, threads=None):
    """Kies een MILP-solver. tijdslimiet None of 0 = GEEN tijdslimiet: de solver
    stopt pas als de oplossing bewezen binnen de gap ligt (reproduceerbaar). HiGHS (pip install highspy) heeft de voorkeur:
    snel en gratis. Anders CBC (zit bij de meeste pulp-installaties).
    gap = relatieve tolerantie (bv. 0.005 = stop zodra de oplossing bewezen
    binnen 0,5% van het optimum ligt)."""
    kandidaten = []
    tijdslimiet = tijdslimiet or None                     # 0 -> geen limiet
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
    raise RuntimeError("Geen MILP-solver gevonden: pip install highspy")


def tijd_kort(t):
    """Tijdslimiet voor de extra ILP's (E8-E10): None blijft None (geen limiet), anders hoogstens 30 s."""
    return None if not t else min(t, 30)


def zoek_rij(ws, tekst, kolom=1, vanaf=1):
    for r in range(vanaf, ws.max_row + 1):
        v = ws.cell(r, kolom).value
        if isinstance(v, str) and v.strip().startswith(tekst):
            return r
    raise InputFout(f"'{tekst}' niet gevonden in blad {ws.title} (kolom {kolom}). Draai eerst bouw_inputs.py.")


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


# Standaardwaarden: als een parameter ontbreekt of leeg is in Excel, valt het
# model hierop terug (met een waarschuwing) i.p.v. te crashen.
STANDAARD = dict(buffer=0.25, eenmaal_afronden=1, t1_min_rooster=1, dagen_op=5, horizon_dagen=28, max_werkdagen_week=6,
                 max_opeenvolgend=6, uren_per_fte_week=40, weken_per_jaar=52, weekendfactor=1.35,
                 loon_late9u_T1=176, loon_late9u_T2=132,
                 W_tekort=100, W_voorkeur=1, W_overbezetting=20, W_cyclisch=1, W_eerlijkheid=5,
                 P_kan_niet=10, P_geen_voorkeur=5, P_dag=1, drempel=10, P_substitutie=3, voorkeur_nieuw=5,
                 buffer_rooster=0.0, max_floating=0.02, overuren_factor=1.0, mip_gap=0.005, ilp_tijdslimiet=0,
                 sa_iteraties=2000000, sa_T0=20.0, sa_Teind=0.05, sweep_runs=500,
                 herorient_diensten=3, herorient_productiviteit=0.5, herorient_begeleiding=0.25,
                 float_productiviteit=0.75)


# =============================================================================
# 1. INPUTS INLEZEN + CONTROLEREN (robuust tegen datafouten)
# =============================================================================
def lees_inputs():
    if not os.path.exists(BESTAND):
        raise InputFout(f"{BESTAND} niet gevonden. Zet case_e.py in dezelfde map als Case_E.xlsx.")
    try:
        wb = openpyxl.load_workbook(BESTAND, data_only=True)
    except PermissionError:
        raise InputFout("Case_E.xlsx is geopend in Excel. Sluit het bestand en draai opnieuw.")
    for blad in ("In_Parameters", "gegeven"):
        if blad not in wb.sheetnames:
            raise InputFout(f"Blad '{blad}' ontbreekt in Case_E.xlsx. Draai eerst bouw_inputs.py.")
    I = {"waarschuwingen": []}
    waarsch = I["waarschuwingen"]

    # In_Parameters bevat Excel-FORMULES (FTE per lijn, cyclische bezetting, lonen).
    # openpyxl rekent formules niet uit; daarom lezen we enkel de basisgetallen en
    # rekenen we de afgeleide waarden hier met EXACT dezelfde formule opnieuw uit.
    ws = wb["In_Parameters"]
    for rr in range(1, ws.max_row + 1):
        n, v = ws.cell(rr, 1).value, ws.cell(rr, 2).value
        if isinstance(n, str) and n.strip() in STANDAARD:
            g = getal(v)
            if g is not None:
                I[n.strip()] = g
        if n == "sweep_dept" and v:
            I["sweep_dept"] = [d for d in str(v).upper() if d in DEPTS]
    for k, v in STANDAARD.items():
        if k not in I:
            I[k] = v
            if k not in ("loon_late9u_T1", "loon_late9u_T2"):       # die staan als formule-bron
                waarsch.append(f"Parameter '{k}' ontbreekt of is geen getal in In_Parameters: standaardwaarde {v} gebruikt.")
    I.setdefault("sweep_dept", ["A"])
    r = zoek_rij(ws, "Code")
    I["betaalde_uren"] = [getal(ws.cell(r + 1 + i, 6).value, d) for i, d in enumerate((8, 6, 8))]
    # = betaalde uren x dagen_op / uren_per_fte_week   (Excel: =F5*$B$23/$B$28)
    I["fte_lijn"] = [u * I["dagen_op"] / I["uren_per_fte_week"] for u in I["betaalde_uren"]]
    I["t1_min_cyclisch"] = math.ceil(round(I["t1_min_rooster"] * (1 + I["buffer"]), 9))
    I["factor_6u"] = I["betaalde_uren"][1] / I["betaalde_uren"][0]
    r = zoek_rij(ws, "Dept")
    I["min"], I["cyc"], I["vraag_c"], I["vraag_gem"] = {}, {}, {}, {}
    for i in range(4):
        d = ws.cell(r + 1 + i, 1).value
        I["min"][d] = [getal(ws.cell(r + 1 + i, k).value) for k in (2, 3, 4)]
        # onafgeronde vraag van case C (kolom L-N, naast 'Dept' in kolom K)
        if ws.cell(r, 11).value == "Dept" and ws.cell(r + 1 + i, 11).value == d:
            I["vraag_c"][d] = [getal(ws.cell(r + 1 + i, k).value) for k in (12, 13, 14)]
            g = [getal(ws.cell(r + 1 + i, k).value) for k in (15, 16, 17)]
            if all(x is not None for x in g):
                I["vraag_gem"][d] = g                  # gemiddelde vraag (SL 50%), enkel voor E8
    r = zoek_rij(ws, "Type_dienst")
    I["loon"] = {}
    for i in range(6):
        naam = ws.cell(r + 1 + i, 1).value                    # bv. T1_E
        t, s = int(naam[1]), OPT.index(naam[3])
        weekdag = (I[f"loon_late9u_T{t}"] * I["factor_6u"]) if s == 1 else getal(ws.cell(r + 1 + i, 2).value)
        I["loon"][(t, s)] = (weekdag, None if weekdag is None else weekdag * I["weekendfactor"])
    r = zoek_rij(ws, "Budget 2026")
    I["budget"] = {ws.cell(r + 2 + i, 1).value: getal(ws.cell(r + 2 + i, 2).value) for i in range(4)}
    I["gewichten"] = dict(W_tekort=I["W_tekort"], W_voorkeur=I["W_voorkeur"],
                          W_overbezetting=I["W_overbezetting"], W_cyclisch=I["W_cyclisch"],
                          W_eerlijkheid=I["W_eerlijkheid"])

    # --- verpleegkundigen + voorkeurmatrix per departement -----------------
    H = int(I["horizon_dagen"])
    I["verpl"], I["oud_rooster"], I["oud_eis"] = {}, {}, {}
    ws = wb["gegeven"]          # links verpleegkundigen (A-M), rechts voorkeuren (vanaf P)
    for d in DEPTS:
        rd = zoek_rij(ws, f"Departement {d}")
        r0 = zoek_rij(ws, "ID", vanaf=rd)
        lijst = []
        rr = r0 + 1
        while ws.cell(rr, 1).value:
            c = [ws.cell(rr, k).value for k in range(1, 14)]
            try:
                dv = [DAGNAAM.index(x.strip()) for x in str(c[11] or "").split(",") if x.strip()]
                dw = [DAGNAAM.index(x.strip()) for x in str(c[12] or "").split(",") if x.strip()]
            except ValueError:
                raise InputFout(f"Verpleegkundige {c[0]} (dept {d}): dagen_vrij/dagen_werk moeten dagen zijn als 'ma,di' "
                                f"(gevonden: '{c[11]}' / '{c[12]}').")
            vd = str(c[10]).strip().upper() if c[10] else None
            if vd and vd not in OPT[:3]:
                waarsch.append(f"{c[0]}: voorkeur_dienst '{c[10]}' onbekend (E/L/N): genegeerd.")
                vd = None
            lijst.append(dict(id=str(c[0]).strip(), type=getal(c[1]), rate=getal(c[2]), stip=c[3], oud=str(c[4] or ""),
                              kan=[bool(c[6]), bool(c[7]), bool(c[8])], geen_weekend=bool(c[9]),
                              voorkeur_dienst=(OPT.index(vd) if vd else None),
                              dagen_vrij=set(dv), dagen_werk=set(dw), nieuw=False, herkomst=d, dept=d))
            rr += 1
        r1 = zoek_rij(ws, "Oude cyclische bezettingseis", vanaf=rd)
        I["oud_eis"][d] = [ws.cell(r1 + 1, k).value for k in range(1, 15)]
        # voorkeuren: kolommen per dag E,D,L,N,F -> wij houden E,L,N,F (D = 'Day' bestaat niet meer)
        PK = 16                                                  # voorkeuren vanaf kolom P
        pref, pref5 = {}, {}
        rr = zoek_rij(ws, f"Departement {d}", kolom=PK) + 2
        while ws.cell(rr, PK).value:
            nid = str(ws.cell(rr, PK).value).strip()
            m = np.zeros((H, 4))
            for dag in range(H):
                blok = [getal(ws.cell(rr, PK + 1 + dag * 5 + j).value) for j in range(5)]  # E D L N F
                m[dag] = [blok[0], blok[2], blok[3], blok[4]] if None not in (blok[0], blok[2], blok[3], blok[4]) \
                    else [np.nan] * 4
            pref[nid] = m
            pref5[nid] = [[getal(ws.cell(rr, PK + 1 + dag * 5 + j).value) for j in range(5)] for dag in range(H)]
            rr += 1
        for n in lijst:
            if n["id"] not in pref:
                raise InputFout(f"Verpleegkundige {n['id']} (dept {d}) heeft geen rij in de voorkeurmatrix (blad 'gegeven', vanaf kolom P).")
            n["pref"] = pref[n["id"]]
            n["pref5"] = pref5[n["id"]]                         # E, D, L, N, F zoals in tabel 9.20 (inleverbestand)
        I["verpl"][d] = lijst
    controleer_inputs(I)
    return I


def cyclische_eis(I, d, buffer):
    """Eis per dienst voor de cyclische roosterlijnen (case D) bij een gegeven buffer.
    eenmaal_afronden = 1: ROUNDUP(onafgeronde vraag C x (1 + buffer))  -> één keer afronden, op het einde.
    eenmaal_afronden = 0: ROUNDUP(ROUNDUP(vraag C) x (1 + buffer))     -> zoals ons Excel van case D (dubbel).
    round(.., 9) vangt zwevendekommafouten op (bv. 4 x 1,25 = 5,000000001 mag geen 6 worden)."""
    basis = I["vraag_c"][d] if I["eenmaal_afronden"] and d in I["vraag_c"] else I["min"][d]
    return [math.ceil(round(m * (1 + buffer), 9)) for m in basis]


def vraag_scenario(I, d, f, bron="sl"):
    """Minimum per dienst voor een scenario van E8.
    bron 'sl' : vraag bij het service level (= vraag van case C) x f
    bron 'gem': gemiddelde vraag (service level 50%) x f
    Telkens de ONAFGERONDE vraag (piekdag) x f en dan één keer naar boven afronden (eenmaal_afronden).
    Met eenmaal_afronden = 0 (of zonder onafgeronde vraag) de oude manier: afgerond minimum x f, naar het
    dichtste geheel (bij +25% naar boven, = cyclische eis van case D)."""
    if bron == "gem":
        return [math.ceil(round(x * f, 9)) for x in I["vraag_gem"][d]]
    if I["eenmaal_afronden"] and d in I["vraag_c"]:
        return [math.ceil(round(x * f, 9)) for x in I["vraag_c"][d]]
    if abs(f - 1.25) < 1e-9:
        return cyclische_eis(I, d, 0.25)
    return [int(math.floor(m * f + 0.5)) for m in I["min"][d]]


def controleer_inputs(I):
    """Robuustheid (case F): vang datafouten op met een duidelijke boodschap.
    Herstelbare fouten worden verbeterd + gemeld (waarschuwing), echte fouten
    stoppen het model met uitleg waar de fout zit."""
    fouten, w = [], I["waarschuwingen"]
    H = int(I["horizon_dagen"])
    if H % 7 != 0 or H <= 0:
        fouten.append(f"horizon_dagen = {H}: moet een veelvoud van 7 zijn (de voorkeurmatrix loopt over 28 dagen).")
    for k in ("W_tekort", "W_voorkeur", "W_overbezetting", "W_cyclisch", "W_eerlijkheid"):
        if I[k] < 0:
            fouten.append(f"Gewicht {k} = {I[k]} is negatief.")
    if not (0 <= I["buffer_rooster"] <= 1):
        fouten.append(f"buffer_rooster = {I['buffer_rooster']}: verwacht een waarde tussen 0 en 1.")
    if not (0 <= I["max_floating"] <= 0.2):
        fouten.append(f"max_floating = {I['max_floating']}: verwacht een aandeel tussen 0 en 0,2.")
    if not (0 <= I["herorient_productiviteit"] <= 1):
        fouten.append(f"herorient_productiviteit = {I['herorient_productiviteit']}: verwacht een fractie tussen 0 en 1.")
    if I["herorient_diensten"] < 0:
        fouten.append(f"herorient_diensten = {I['herorient_diensten']}: verwacht 0 of meer.")
    if not (0 <= I["herorient_begeleiding"] <= 1):
        fouten.append(f"herorient_begeleiding = {I['herorient_begeleiding']}: verwacht een fractie tussen 0 en 1.")
    if not (0 <= I["float_productiviteit"] <= 1):
        fouten.append(f"float_productiviteit = {I['float_productiviteit']}: verwacht een fractie tussen 0 en 1.")
    if not (0 <= I["mip_gap"] < 1):
        fouten.append(f"mip_gap = {I['mip_gap']}: verwacht een fractie (bv. 0,005 = 0,5%).")
    for (t, s), (wk, we) in I["loon"].items():
        if wk is None or wk <= 0:
            fouten.append(f"Loon type {t} dienst {OPT[s]} ontbreekt of is <= 0 (In_Parameters).")
    for d in DEPTS:
        if d not in I["min"] or any(m is None or m < 0 for m in I["min"][d]):
            fouten.append(f"Minimale bezetting van departement {d} ontbreekt of is negatief (In_Parameters).")
        else:
            I["min"][d] = [int(math.ceil(m)) for m in I["min"][d]]
            v = I["vraag_c"].get(d)
            if I["eenmaal_afronden"] and (v is None or any(x is None for x in v)):
                w.append(f"Onafgeronde vraag van case C ontbreekt voor departement {d} (In_Parameters K-N): "
                         "eis D wordt dubbel afgerond zoals in case D. Draai bouw_inputs.py.")
                I["vraag_c"].pop(d, None)
            elif v is not None and [int(math.ceil(round(x, 9))) for x in v] != I["min"][d]:
                fouten.append(f"Departement {d}: onafgeronde vraag C {v} past niet bij het minimum {I['min'][d]} "
                              "(naar boven afgerond moet dat gelijk zijn).")
            I["cyc"][d] = cyclische_eis(I, d, I["buffer"])
        if not I["budget"].get(d):
            w.append(f"Budget van departement {d} ontbreekt: de budgettoets wordt overgeslagen.")
        ids = [n["id"] for n in I["verpl"][d]]
        for x in set(i for i in ids if ids.count(i) > 1):
            fouten.append(f"ID {x} komt meer dan eens voor in departement {d}.")
        for n in I["verpl"][d]:
            if n["type"] not in (1, 2):
                fouten.append(f"{n['id']}: type = {n['type']} (moet 1 of 2 zijn).")
            else:
                n["type"] = int(n["type"])
            if n["rate"] is None or not (0 < n["rate"] <= 1):
                fouten.append(f"{n['id']}: tewerkstelling = {n['rate']} (moet tussen 0 en 1 liggen, bv. 0,75).")
            if not any(n["kan"]):
                fouten.append(f"{n['id']}: mag geen enkele dienst doen (kan_E, kan_L en kan_N zijn alle drie leeg).")
            p = n["pref"]
            if np.isnan(p).any():
                dagen = sorted(set(int(x) + 1 for x in np.where(np.isnan(p))[0]))
                w.append(f"{n['id']}: lege voorkeurscores op dag {dagen[:5]}...: vervangen door 5 (onverschillig).")
                p[np.isnan(p)] = 5
            raar = (p < 0) | ((p > 9) & (p < 100)) | (p > 100)
            if raar.any():
                w.append(f"{n['id']}: {int(raar.sum())} voorkeurscore(s) buiten 0-9 of 100: begrensd tot 0-9.")
                p[raar] = np.clip(p[raar], 0, 9)
            # 100 = verlof / gevraagde vrije dag: verwacht in alle drie de diensten tegelijk
            v100 = (p[:, :3] >= 100)
            half = v100.any(1) & ~v100.all(1)
            if half.any():
                w.append(f"{n['id']}: op {int(half.sum())} dag(en) staat 100 bij een deel van de diensten: behandeld als "
                         "'die dienst niet' (niet als verlof).")
            n["verlof"] = v100.all(1)
            if n["verlof"].all():
                w.append(f"{n['id']}: de hele maand verlof.")
    for x in w:
        print("  ! " + x)
    if fouten:
        raise InputFout("Het model stopt omdat de inputs fouten bevatten:\n  - " + "\n  - ".join(fouten))


# =============================================================================
# E0. ANALYSE VAN HET HUIDIGE (OUDE) CYCLISCHE ROOSTER  (tabel 9.17)
# =============================================================================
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


# =============================================================================
# E1. CYCLISCH ROOSTER UIT CASE D (beleid S1) - twee-staps methode van Pedro
# =============================================================================
def case_d_lijnen(I, d):
    """Herberekent case D (S1) voor departement d.
    Stap 1: minimaal aantal roosterlijnen zodat elke dienst elke dag de
            cyclische bezetting haalt.
    Stap 2: die lijnen goedkoopst verdelen over type 1 en type 2
            (min. 2 type-1 per dienst per dag, aantal lijnen per dienst <= stap 1).
    Resultaat: y[(t, p, s)] = aantal lijnen van type t, startdag p, dienst s."""
    R = I["cyc"][d]
    dop = int(I["dagen_op"])
    pat = {p: patroon_dagen(p, dop) for p in range(7)}

    m1 = pulp.LpProblem("D_stap1", pulp.LpMinimize)
    x = {(p, s): pulp.LpVariable(f"x_{p}_{s}", 0, cat="Integer") for p in range(7) for s in SHIFTS}
    m1 += pulp.lpSum(x.values())
    for s in SHIFTS:
        for w in range(7):
            m1 += pulp.lpSum(x[p, s] for p in range(7) if w in pat[p]) >= R[s]
    m1.solve(solver(None))
    X = {s: round(sum(x[p, s].value() for p in range(7))) for s in SHIFTS}

    def kost(t, p, s):
        return sum(I["loon"][(t, s)][1 if w in WEEKEND else 0] for w in pat[p])

    m2 = pulp.LpProblem("D_stap2", pulp.LpMinimize)
    y = {(t, p, s): pulp.LpVariable(f"y_{t}_{p}_{s}", 0, cat="Integer")
         for t in (1, 2) for p in range(7) for s in SHIFTS}
    m2 += pulp.lpSum(kost(t, p, s) * y[t, p, s] for (t, p, s) in y)
    for s in SHIFTS:
        for w in range(7):
            m2 += pulp.lpSum(y[t, p, s] for t in (1, 2) for p in range(7) if w in pat[p]) >= R[s]
            m2 += pulp.lpSum(y[1, p, s] for p in range(7) if w in pat[p]) >= I["t1_min_cyclisch"]
        m2 += pulp.lpSum(y[t, p, s] for t in (1, 2) for p in range(7)) <= X[s]
    m2.solve(solver(None))
    Y = {k: int(round(v.value())) for k, v in y.items() if v.value() and v.value() > 0.5}
    weekkost = sum(kost(t, p, s) * n for (t, p, s), n in Y.items())
    return dict(lijnen=Y, stap1=X, weekkost=weekkost,
                n=sum(Y.values()), t1=sum(n for (t, _, _), n in Y.items() if t == 1),
                t2=sum(n for (t, _, _), n in Y.items() if t == 2))


# =============================================================================
# E2 + E3. FTE-BUDGET OPSPLITSEN EN VERPLEEGKUNDIGEN TOEWIJZEN (Giano)
# =============================================================================
def fte_budget(I, lijnen, d=None):
    """Stap 0: één budgetcomponent per (type, patroon, dienst).
    FTE = aantal lijnen x FTE van een lijn (Early/Night 1,0; Late 0,75)."""
    comps = []
    for (t, p, s), n in sorted(lijnen.items()):
        comps.append(dict(t=t, p=p, s=s, lijnen=n, fte=n * I["fte_lijn"][s], rest=n * I["fte_lijn"][s], dept=d))
    # Volgorde waarin Giano de componenten vult (onze keuze, zie Keuzes-blad):
    # eerst type 1 (schaarste), dan Night -> Early -> Late, dan startdag.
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
    """Preference score van Giano (sectie 6.4, stap 1).
      + P_kan_niet (10) als de verpleegkundige die dienst/dagen niet mag doen
      + P_geen_voorkeur (5) als ze uitdrukkelijk een ANDERE dienst verkiest
      + P_dag (1) per ongewenste werkdag in het patroon
      + P_dag (1) per gewenste werkdag die NIET in het patroon zit"""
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


def kies(I, kandidaten, c, voorkeur_type=None):
    """Keuzeregel: (1) liefst iemand wiens tewerkstelling in het resterende
    budget past (geen overschot), (2) eigen type, (3) laagste score,
    (4) hoogste tewerkstelling (minder mensen per lijn), (5) ID (deterministisch)."""
    past = [n for n in kandidaten if n["rate"] <= c["rest"] + EPS]
    pool = past or kandidaten
    return min(pool, key=lambda n: ((n["type"] != voorkeur_type) if voorkeur_type else 0,
                                    voorkeurscore(I, n, c["p"], c["s"]), -n["rate"], n["id"]))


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
    # ---- Stap 1: toewijzen aan voorkeurslijnen (score < drempel) ----------
    for c in comps:
        while c["rest"] > EPS:
            kand = [n for n in verpl if n["lijn"] is None and n["type"] == c["t"]
                    and voorkeurscore(I, n, c["p"], c["s"]) < I["drempel"]]
            if not kand:
                break
            wijs_toe(I, kies(I, kand, c), c, 1)
    # ---- Stap 2: resterend budget vullen met wie nog vrij is --------------
    # Nieuw t.o.v. stap 1: een type-1 verpleegkundige mag een type-2-lijn
    # nemen (zij heeft alle competenties van type 2). Omgekeerd niet.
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
    """Stap 0-3 van Giano voor alle departementen samen.
    Stap 2b (NIEUW, feedback prof): wie in zijn eigen departement geen lijn
    krijgt, wordt eerst definitief OVERGEPLAATST naar een lijn die in een ander
    departement nog open staat, vóór er extern aangeworven wordt. Zo blijft de
    floating pool klein (plafond max_floating, ~2%) en dalen de aanwervingen.
    Stap 3: aanwerven voor wat dan nog open staat."""
    H = int(I["horizon_dagen"])
    alle, comps = [], {}
    for d in DEPTS:
        v, c = giano_stap12(I, d, lijnen_per_dept[d])
        alle += v
        comps[d] = c
    # ---- Stap 2b: overplaatsing tussen departementen ----------------------
    for d in DEPTS:
        for c in comps[d]:
            while c["rest"] > EPS:
                kand = [n for n in alle if n["lijn"] is None and n["herkomst"] != d
                        and (n["type"] == c["t"] or (c["t"] == 2 and n["type"] == 1))
                        and voorkeurscore(I, n, c["p"], c["s"]) < I["drempel"]]
                if not kand:
                    break
                wijs_toe(I, kies(I, kand, c, voorkeur_type=c["t"]), c, "2b")
    # ---- Stap 3: aanwerven ------------------------------------------------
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
    # ---- Floating pool (overschot): plafond max_floating -----------------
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
        I["waarschuwingen"].append(f"Floating pool: {len(pool)} verpleegkundigen, meer dan het plafond van {plafond} "
                                   f"({100 * I['max_floating']:.0f}%). Zie E3.")
    return res, info


def ilp_toewijzing(I, d, lijnen):
    """Benchmark: dezelfde toewijzing (eigen departement) maar exact (ILP).
    min  som(score)  + P_substitutie per type-1 op type-2-lijn
         + 100 per aan te werven FTE + 2 per FTE overschot"""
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


# =============================================================================
# E4. HET MAANDROOSTER (28 dagen)
# =============================================================================
class Rooster:
    """Alle gegevens + de doelfunctie van het maandrooster van één departement.

    Harde regels (altijd voldaan):
      - max. 1 dienst per dag (volgt uit de codering)
      - verlof / gevraagde vrije dag (score 100) wordt altijd toegekend
      - contract: 'No early', 'Only late', 'No weekend' worden gerespecteerd
      - max. 6 werkdagen per kalenderweek en max. 6 OPEENVOLGENDE werkdagen
        (ook over de weekgrens; de dagen vóór dag 1 volgen het cyclische rooster)
      - na een nachtdienst geen Early of Late de dag erna (rusttijd)
      - GEEN OVERUREN: niemand werkt meer betaalde uren dan zijn doeluren
        (tewerkstelling x 160 u, lager bij vakantie). Groepsbeslissing 01/12/2026.
    Zachte doelen (strafkosten uit In_Parameters):
      1 tekort onder het minimum (+ type-1 minimum), 2 voorkeuren,
      3 overbezetting boven de bovengrens (= het MINIMUM, geen buffer),
      4 afwijking cyclisch rooster, 5 eerlijkheid (afwijking van de doeluren).
    Enkel in de gewichtensweep (E7) komen er twee termen bij:
      W_kost (per EUR personeelskost) en W_pat (beloning per extra verpleegkundige-
      dienst boven het minimum = patiënttevredenheid)."""

    def __init__(self, I, d, verpl, gewichten=None, min_bezetting=None, buffer_rooster=None, verlof_hard=True):
        self.I, self.d, self.v = I, d, verpl
        # verlof_hard=False (scenario E9): een verlofdag mag toch ingepland worden. De score 100 uit
        # tabel 9.20 blijft staan, dus elke geweigerde verlofdag kost 100 x W_voorkeur = 100 strafpunten
        # (= 'leave' 100 in tabel 9.18, even zwaar als één ontbrekende verpleegkundige).
        self.verlof_hard = verlof_hard
        self.N, self.H = len(verpl), int(I["horizon_dagen"])
        self.W = dict(I["gewichten"])
        self.W.update(gewichten or {})
        self.W.setdefault("W_kost", 0.0)
        self.W.setdefault("W_pat", 0.0)
        self.minr = list(min_bezetting or I["min"][d])
        b = I["buffer_rooster"] if buffer_rooster is None else buffer_rooster
        # bovengrens: daarboven telt elke verpleegkundige als overbezetting. Zonder aangepaste vraag
        # (min_bezetting) = de cyclische eis van case D bij buffer b, met dezelfde afronding als E1
        # (eenmaal_afronden); bij b = 0 is dat gewoon het minimum.
        self.boven = (cyclische_eis(I, d, b) if min_bezetting is None
                      else [math.ceil(round(m * (1 + b), 9)) for m in self.minr])
        self.t1min = int(I["t1_min_rooster"])
        self.maxw = int(I["max_werkdagen_week"])
        self.maxc = int(I.get("max_opeenvolgend") or 6)
        self.uren = np.array(list(I["betaalde_uren"]) + [0]).astype(int)    # 8, 6, 8, 0
        self.eenh = (self.uren // 2).astype(int)                            # in blokjes van 2 u
        self.type1 = np.array([n["type"] == 1 for n in verpl], dtype=bool)
        self.nieuw = np.array([bool(n["nieuw"]) for n in verpl], dtype=bool)
        self.pref = np.array([n["pref"] for n in verpl]).reshape(self.N, self.H, 4)  # N x H x 4
        self.verlof = np.array([n["verlof"] for n in verpl], dtype=bool).reshape(self.N, self.H)
        # --- uren en loon ------------------------------------------------------
        # Contracturen per 4 weken = tewerkstelling x 160 u (betaald, ook bij verlof).
        # Een '100' in de voorkeurmatrix = gevraagde vrije dag. Een voltijdse heeft
        # sowieso 8 vrije dagen per 4 weken; pas wanneer iemand MEER vrije dagen
        # vraagt dan zijn contract hem geeft, is het verschil vakantie en dalen
        # zijn doeluren. (Vroegere versie: pro rata per verlofdag -> te weinig uren.)
        self.contract_uren = np.array([n["rate"] * I["uren_per_fte_week"] * self.H / 7 for n in verpl])
        self.beschikbaar = self.H - self.verlof.sum(1)
        self.doel_uren = np.minimum(self.contract_uren, I["betaalde_uren"][0] * self.beschikbaar)
        self.vakantie_uren = self.contract_uren - self.doel_uren
        # basisuurloon = weekloon Early / betaalde uren (T1 20 EUR/u, T2 15 EUR/u)
        self.basis_uur = np.array([I["loon"][(n["type"], 0)][0] / I["betaalde_uren"][0] for n in verpl])
        self.contractloon = self.contract_uren * self.basis_uur
        # premie = loon van de dienst (tabel 9.16, incl. nacht- en weekendtoeslag) - basisloon van die uren
        self.premie = np.zeros((self.N, self.H, 4))
        for i, n in enumerate(verpl):
            for dag in range(self.H):
                we = 1 if dag % 7 in WEEKEND else 0
                for s in SHIFTS:
                    self.premie[i, dag, s] = I["loon"][(n["type"], s)][we] - self.uren[s] * self.basis_uur[i]
        dop = int(I["dagen_op"])
        # toegelaten opties per verpleegkundige en dag
        self.mag = np.ones((self.N, self.H, 4), dtype=bool)
        for i, n in enumerate(verpl):
            for dag in range(self.H):
                for s in SHIFTS:
                    weigerbaar = (not verlof_hard) and n["verlof"][dag]
                    if (n["verlof"][dag] and verlof_hard) or not n["kan"][s] or (n["geen_weekend"] and dag % 7 in WEEKEND) \
                            or (n["pref"][dag, s] >= 100 and not weigerbaar):
                        self.mag[i, dag, s] = False
        # cyclisch rooster herhaald over 4 weken (cyc0 = zuiver, cyc = met verlof)
        self.cyc0 = np.full((self.N, self.H), F, dtype=int)
        for i, n in enumerate(verpl):
            p, s = n["lijn"]
            for dag in range(self.H):
                if dag % 7 in patroon_dagen(p, dop):
                    self.cyc0[i, dag] = s
        # Op een verlofdag is 'vrij' de cyclische toestand: verlof is geen
        # afwijking die het rooster kan vermijden, dus niet bestraffen.
        self.cyc = self.cyc0.copy()
        self.cyc[self.verlof] = F
        # Werkdagen op rij net VOOR dag 1 (= einde van de vorige week volgens het
        # cyclische rooster). Zo telt de regel 'max. 6 op rij' ook over de start.
        self.hist = np.zeros(self.N, dtype=int)
        for i, n in enumerate(verpl):
            pd_ = patroon_dagen(n["lijn"][0], dop)
            k = 0
            while k < 7 and (6 - k) in pd_:
                k += 1
            self.hist[i] = min(k, self.maxc)

    def startrooster(self):
        """Cyclisch rooster van case D met enkel het verlof, de contractregels en de contracturen
        toegepast. Een deeltijdse (bv. 0,75) heeft een volledige 5-dagenlijn (sectie 6.4): de diensten
        boven zijn doeluren worden geschrapt (geen overuren), daar waar de bezetting het hoogst is."""
        R = self.cyc.copy()
        R[~np.take_along_axis(self.mag, R[:, :, None], 2)[:, :, 0]] = F
        return self.schrap_overuren(R)

    def schrap_overuren(self, R):
        """Harde regel 'geen overuren': schrap bij wie te veel uren heeft telkens de dienst met de
        grootste overbezetting t.o.v. het minimum (gelijke stand: hoogste aversie, dan vroegste dag).
        Een dienst schrappen breekt nooit een andere harde regel."""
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

    # ---------- doelfunctie --------------------------------------------------
    def dekkingskost(self, c, c1, s):
        W = self.W
        return (W["W_tekort"] * max(0, self.minr[s] - c) + W["W_tekort"] * max(0, self.t1min - c1)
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
        """REALISTISCHE personeelskost over de horizon (4 weken), feedback prof:
        iedereen op de loonlijst kost geld, ook wie met verlof is of minder
        ingepland wordt dan zijn contract.
          contractloon  = contracturen x basisuurloon (incl. betaald verlof)
          + premies     = nacht/Late/weekend-toeslag van de gewerkte diensten (tabel 9.16)
          + overuren    = uren boven de doeluren x basisuurloon x overuren_factor
        Niet gebruikte aanwervingen (gewichtensweep) kosten niets."""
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
        """AFSTANDSMAAT t.o.v. het cyclische rooster van case D (feedback prof:
        'meet hoe ver je rooster van het cyclische rooster afwijkt').
        Vergelijkt cel per cel (verpleegkundige x dag) met het cyclische rooster;
        verlofdagen tellen apart (die zijn niet te vermijden).
          extra_werkdag   : cyclisch vrij, nu een dienst
          geschrapte_dag  : cyclisch een dienst, nu vrij (geen verlof)
          andere_dienst   : beide dagen gewerkt, maar een andere dienst
          afstand_pct     = afwijkende cellen / alle niet-verlofcellen
          afstand_bezetting = som |bezetting - cyclische bezetting| / som cyclische bezetting
        Een niet gebruikte aanwerving telt als geschrapte lijn (al haar dagen)."""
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
        vt = float((5 - av)[g].sum())                       # verpleegkundigentevredenheid (0 = onverschillig)
        uren = self.uren[R].sum(1)
        eerl = float((np.abs(uren - self.doel_uren) * g).sum() / 8)
        afst = self.afstand_cyclisch(R, g)
        k = self.kosten(R, g)
        u = self.uren[:3]
        bez_graad = float((cnt * u).sum() / max(1, (mn * u).sum() * self.H))
        totaal = (W["W_tekort"] * (tekort + tekort_t1) + W["W_voorkeur"] * pref
                  + W["W_overbezetting"] * over + W["W_cyclisch"] * afst["afw_cyclisch"] + W["W_eerlijkheid"] * eerl)
        diensten_tekort = int(((cnt < mn) | (c1 < self.t1min)).sum())
        n_g = max(1, int(g.sum()))
        geweigerd = (R != F) & self.verlof
        n_verlof = int(self.verlof[g].sum())
        e = dict(totaal=float(totaal), tekort=tekort, tekort_t1=tekort_t1, diensten_met_tekort=diensten_tekort,
                 overbezetting=over, boven_min=boven_min, bezettingsgraad=bez_graad, voorkeur=pref,
                 gem_voorkeur_per_dag=pref / (n_g * self.H), vt=vt, vt_per_dag=vt / (n_g * self.H),
                 eerlijkheid=eerl, max_afw_uren=float((np.abs(uren - self.doel_uren) * g).max()) if self.N else 0.0,
                 diensten=int((R[g] != F).sum()), gebruikt=g,
                 pct_gedekt=1 - diensten_tekort / (3 * self.H),
                 verlof_dagen=n_verlof, verlof_geweigerd=int(geweigerd[g].sum()),
                 verlof_toegekend=1 - int(geweigerd[g].sum()) / max(1, n_verlof),
                 voorkeur_excl_verlof=float(av[g][~geweigerd[g]].sum()),
                 sterke_aversie=int(((av >= 7) & (av < 100) & (R != F))[g].sum()))
        e.update(afst)
        e.update(k)
        # loonkost van enkel de gewerkte diensten (oude maatstaf, ter vergelijking)
        e["loonkost_diensten"] = float(sum(self.I["loon"][(n["type"], int(R[i, dg]))][1 if dg % 7 in WEEKEND else 0]
                                           for i, n in enumerate(self.v) for dg in range(self.H) if R[i, dg] != F))
        return e

    # ---------- harde regels ------------------------------------------------
    def week_telling(self, R, i, dag):
        w0 = (dag // 7) * 7
        return int((R[i, w0:w0 + 7] != F).sum())

    def mag_toevoegen(self, R, i, dag, s):
        """Mag verpleegkundige i (nu vrij op `dag`) dienst s krijgen?"""
        if not self.mag[i, dag, s]:
            return False
        if not self.uren_ok(R, i, self.uren[s]):                    # geen overuren
            return False
        if self.week_telling(R, i, dag) >= self.maxw:
            return False
        if not self.reeks_ok(R, i, dag):                            # max. 6 op rij
            return False
        if s in (0, 1) and dag > 0 and R[i, dag - 1] == 2:          # nacht -> geen E/L
            return False
        if s == 2 and dag < self.H - 1 and R[i, dag + 1] in (0, 1):
            return False
        return True

    def is_haalbaar(self, R):
        for i in range(self.N):
            if not self.uren_ok(R, i, 0):                           # geen overuren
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
            for dag in range(self.H):
                reeks = reeks + 1 if R[i, dag] != F else 0
                if reeks > self.maxc:
                    return False
        return True

    # ---------- (a) VERTICALE methode = huidige manuele werkwijze ------------
    def verticaal(self, seed=SEED):
        """Sectie 6.2, stappen 1-6.
        1 vertrek van het cyclische rooster
        2 verlof altijd toekennen (die dag vrij)
        3 weekendnachten, 4 andere nachten, 5 weekend-dagdiensten (E, L),
        6 andere dagdiensten: telkens bijsturen.
          - te veel (boven de bovengrens = het minimum): houd wie de dienst
            het liefst doet; schrap wie de hoogste aversie heeft
          - te weinig (onder het minimum of geen type 1): voeg toe wie de
            hoogste aversie heeft tegen een vrije dag; gelijke stand -> loting."""
        rnd = random.Random(seed)
        R = self.startrooster()                                                   # stap 1-2
        dagen = range(self.H)
        we = [dg for dg in dagen if dg % 7 in WEEKEND]
        wk = [dg for dg in dagen if dg % 7 not in WEEKEND]
        volgorde = [(we, [2]), (wk, [2]), (we, [0, 1]), (wk, [0, 1])]           # stap 3-6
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

    # ---------- (b1) HORIZONTALE fase: per verpleegkundige optimaal ----------
    def beste_rij(self, R, i):
        """Dynamische programmering over de 28 dagen voor verpleegkundige i,
        met de roosters van alle anderen vast. Toestand = (gisteren nacht?,
        werkdagen deze week, werkdagen op rij, gewerkte uren tot nu). EXACT voor
        één persoon: de horizontale fase kan het rooster nooit slechter maken."""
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
        V = np.full((2, self.maxw + 1, C, HU), np.inf)
        V[0, 0, int(self.hist[i]), 0] = 0.0
        ouders = []
        for dg in range(H):
            Vn = np.full_like(V, np.inf)
            par = np.full(V.shape, -1, dtype=np.int32)
            for p in (0, 1):
                for k in range(self.maxw + 1):
                    for r in range(C):
                        rij = V[p, k, r]
                        if not np.isfinite(rij).any():
                            continue
                        kb = 0 if dg % 7 == 0 else k
                        for o in range(4):
                            c = dagkost[dg, o]
                            if not np.isfinite(c) or (p == 1 and o in (0, 1)):
                                continue
                            nk = kb + (o != F)
                            nr = r + 1 if o != F else 0
                            if nk > self.maxw or nr > self.maxc:
                                continue
                            np_ = 1 if o == 2 else 0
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
        eind[..., uren_as > self.doel_uren[i] + 1e-9] = np.inf        # geen overuren (harde regel)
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

    # ---------- (b2) VERTICALE RUIL: diensten wisselen op dezelfde dag -------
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
                    if ui > self.doel_uren[i] + 1e-9 or uj > self.doel_uren[j] + 1e-9:   # geen overuren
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

    # ---------- (c) SIMULATED ANNEALING (meta-heuristiek) ---------------------
    def simulated_annealing(self, start=None, iteraties=2000000, T0=20.0, Teind=0.05, seed=SEED,
                            ruil_kans=0.3, koel_elke=10):
        """Simulated annealing (les meta-heuristieken), vertrekkend van het
        CYCLISCHE ROOSTER van case D (+ verlof): 'start with the cyclic
        schedule, then start to optimize'.

        Representatie: matrix verpleegkundige x dag met een optie E/L/N/F.
        Buurt (neighbourhood), telkens één willekeurige zet:
          - celwijziging (70%): één verpleegkundige krijgt op één dag een andere
            optie (bv. Early -> vrij, vrij -> Night)
          - verticale ruil (30%): twee verpleegkundigen wisselen hun opdracht
            op dezelfde dag (bezetting blijft gelijk)
        Een zet die een harde regel breekt wordt niet uitgevoerd, dus elk
        tussenrooster is haalbaar.
        Aanvaarding: verbetering altijd; verslechtering delta met kans
        exp(-delta / T). Temperatuur T daalt elke `koel_elke` (10) stappen met
        een vaste factor van T0 naar Teind (hete metaal = diversificatie,
        koud metaal = intensificatie). Het beste rooster ooit wordt bewaard."""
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
            if rnd.random() < ruil_kans:                     # ---- verticale ruil
                i, j = rnd.randrange(N), rnd.randrange(N)
                oi, oj = R[i][dg], R[j][dg]
                if i == j or oi == oj or not cel_ok(i, dg, oj) or not cel_ok(j, dg, oi):
                    continue
                ci, cj = cyc[i][dg], cyc[j][dg]
                delta = Wv * (pref[i][dg][oj] + pref[j][dg][oi] - pref[i][dg][oi] - pref[j][dg][oj])
                delta += Wc * ((oj != ci) + (oi != cj) - (oi != ci) - (oj != cj))
                du = uren_s[oj] - uren_s[oi]
                if uren[i] + du > doel[i] + 1e-9 or uren[j] - du > doel[j] + 1e-9:     # geen overuren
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
            else:                                            # ---- celwijziging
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
                if uren[i] + du > doel[i] + 1e-9:                                       # geen overuren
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

    # ---------- (d) EXACT ILP-model (benchmark) ----------------------------
    def ilp(self, tijdslimiet=None, start=None, gap=None, optionele_nieuwe=False, threads=None):
        """Exact model met dezelfde doelfunctie en regels.
        optionele_nieuwe=True (gewichtensweep): het model beslist zelf welke
        aanwervingen van Giano echt nodig zijn (y_i = 1: aanwerven). Een
        aanwerving kost haar volledige contractloon (W_kost per EUR)."""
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
        ovb = {(dg, s): pulp.LpVariable(f"o_{dg}_{s}", 0) for dg in range(H) for s in SHIFTS}
        dp = {i: pulp.LpVariable(f"dp_{i}", 0, 0) for i in range(N)}     # overuren = 0 (harde regel)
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
                m += tot - ovb[dg, s] <= self.boven[s]
                obj.append(W["W_tekort"] * (tek[dg, s] + tek1[dg, s]) + W["W_overbezetting"] * ovb[dg, s])
                if Wp:                                   # beloning per verpleegkundige boven het minimum
                    ext = pulp.LpVariable(f"ext_{dg}_{s}", 0)
                    m += ext <= tot + tek[dg, s] - self.minr[s]
                    obj.append(-Wp * ext)
        m += pulp.lpSum(obj)
        if start is not None:                      # warme start met een heuristisch rooster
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
        try:                                   # enkel bij HiGHS beschikbaar
            info = m.solverModel.getInfo()
            grens = info.mip_dual_bound
            if str(m.solverModel.getModelStatus()).endswith("kOptimal"):
                status = "optimaal" if info.mip_gap < 1e-6 else f"binnen gap ({100 * info.mip_gap:.2f}%)"
            else:
                status = f"tijdslimiet, gap {100 * info.mip_gap:.1f}%"
        except Exception:
            pass
        return R, status, time.time() - t0, grens, gebruikt


# =============================================================================
# E7. GEWICHTENSWEEP (veel roosters -> trade-off-grafieken)
# =============================================================================
SWEEP_BEREIK = dict(W_kost=(0.002, 0.2), W_pat=(0.0, 40.0), W_voorkeur=(0.2, 5.0), W_cyclisch=(0.1, 10.0))


def sweep_gewichten(n, seed=SEED):
    """Trekt n gewichtensets (reproduceerbaar, Latin hypercube-achtig: elke
    gewichtsas wordt in n gelijke stukken verdeeld en elk stuk komt één keer
    voor). W_kost, W_voorkeur en W_cyclisch log-uniform (verhoudingen tellen),
    W_pat uniform. W_tekort (100) en W_eerlijkheid (5) blijven vast; de
    overbezettingsstraf valt weg omdat de kost nu expliciet in euro meetelt."""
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
    # twee ankerpunten: 'zo goedkoop mogelijk' en 'kost speelt geen rol'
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
    """Lost n keer het ILP-rooster op met andere gewichten (en optionele
    aanwervingen). Gebruikt alle processorkernen (multiprocessing); lukt dat
    niet (bv. beperkte omgeving), dan gewoon na elkaar."""
    sets = sweep_gewichten(n)
    taken = list(enumerate(sets))
    gap = I["mip_gap"] if gap is None else gap
    res = None
    kernen = max(1, (os.cpu_count() or 2) - 0)
    t0 = time.time()
    if kernen > 1 and n > 4:
        try:
            import multiprocessing as mp
            # 'spawn' (zoals op Windows): elke werker start vers. Met 'fork' (Linux-standaard)
            # erven de werkers de threads van de HiGHS-solver uit het hoofdproces en lopen ze vast.
            with mp.get_context("spawn").Pool(kernen, initializer=_sweep_init, initargs=(I, d, actief, tijd, gap)) as pool:
                res = []
                for k, r in enumerate(pool.imap(_sweep_een, taken)):
                    res.append(r)
                    if (k + 1) % max(1, n // 10) == 0:
                        print(f"    sweep {k + 1}/{n} ({time.time() - t0:.0f} s)")
        except Exception as fout:
            print(f"    (parallel rekenen lukt niet: {fout}; ik reken na elkaar)")
            res = None
    if res is None:
        _sweep_init(I, d, actief, tijd, gap)
        res = []
        for k, tk in enumerate(taken):
            res.append(_sweep_een(tk))
            if (k + 1) % max(1, n // 10) == 0:
                print(f"    sweep {k + 1}/{n} ({time.time() - t0:.0f} s)")
    # Pareto-efficiënt: geen ander rooster is goedkoper EN minstens even goed
    # voor patiënten EN verpleegkundigen (en zonder meer tekorten).
    for a in res:
        a["pareto"] = not any(
            (b["kost"] <= a["kost"] and b["boven_min"] >= a["boven_min"] and b["vt"] >= a["vt"]
             and b["tekort"] + b["tekort_t1"] <= a["tekort"] + a["tekort_t1"])
            and (b["kost"] < a["kost"] - 1e-6 or b["boven_min"] > a["boven_min"] or b["vt"] > a["vt"] + 1e-6)
            for b in res)
    return dict(runs=res, prijzen=prijs_per_punt(res), alternatieven=kies_alternatieven(res), rekentijd=time.time() - t0)


def prijs_per_punt(runs):
    """Prijs van één tevredenheidspunt = helling van de efficiënte grens.
    Lineaire regressie over de Pareto-roosters zonder tekort:
        kost = a + b x patiëntpunten + c x verpleegkundigenpunten
    b = EUR (per 4 weken) per extra verpleegkundige-dienst boven het minimum,
    c = EUR per verpleegkundigentevredenheidspunt."""
    P = [r for r in runs if r["pareto"] and r["tekort"] + r["tekort_t1"] == 0]
    basis = "Pareto-roosters zonder tekort"
    if len(P) < 6:
        P = [r for r in runs if r["tekort"] + r["tekort_t1"] == 0]
        basis = "alle roosters zonder tekort (te weinig Pareto-punten)"
    if len(P) < 4:
        return None
    X = np.array([[1.0, r["boven_min"], r["vt"]] for r in P])
    yv = np.array([r["kost"] for r in P])
    coef, *_ = np.linalg.lstsq(X, yv, rcond=None)
    pred = X @ coef
    r2 = 1 - ((yv - pred) ** 2).sum() / max(1e-9, ((yv - yv.mean()) ** 2).sum())
    # ook per variabele apart (eenvoudiger uit te leggen)
    los = {}
    for k in ("boven_min", "vt", "afstand_pct"):
        xv = np.array([r[k] for r in P])
        if xv.std() > 1e-9:
            los[k] = float(np.polyfit(xv, yv, 1)[0])
    return dict(n=len(P), basis=basis, a=float(coef[0]), eur_per_pat=float(coef[1]), eur_per_vt=float(coef[2]),
                r2=float(r2), los=los)


def kies_alternatieven(runs):
    """Enkele 'richtingen' voor het management, gekozen uit de Pareto-roosters
    zonder tekort: goedkoopste, meest patiëntvriendelijke, meest verpleeg-
    kundigvriendelijke, dichtst bij het cyclische rooster, en een evenwicht
    (kleinste genormaliseerde afstand tot het ideale punt)."""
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
    alt = [("Goedkoopste rooster", min(P, key=lambda r: (r["kost"], -r["vt"]))),
           ("Meeste patiënttevredenheid", max(P, key=lambda r: (r["boven_min"], -r["kost"]))),
           ("Meeste verpleegkundigentevredenheid", max(P, key=lambda r: (r["vt"], -r["kost"]))),
           ("Dichtst bij het cyclische rooster", min(P, key=lambda r: (r["afstand_pct"], r["kost"]))),
           ("Evenwicht (aanbevolen)", min(P, key=lambda r: math.sqrt(norm("kost", r, False) ** 2
                                                                     + norm("boven_min", r, True) ** 2
                                                                     + norm("vt", r, True) ** 2)))]
    return alt


# =============================================================================
# HOOFDPROGRAMMA
# =============================================================================
METHODEN = ["0. Cyclisch rooster D, enkel verlof en contracturen toegepast", "1. Huidige methode: verticaal (manueel)",
            "2. Automatisch: verticaal + horizontaal + ruil", "3. Simulated annealing (start = cyclisch D)",
            "4. Exact ILP-model (HiGHS)", "5. Automatisch, ZONDER aanwervingen"]


# =============================================================================
# E9. BUFFERSWEEP (+ scenario verlof weigerbaar)
# =============================================================================
BUFFERS = [0.0, 0.10, 0.15, 0.20, 0.25, 0.30, 0.40, 0.50]   # 5% geeft dezelfde lijnen als 10% (afronden naar boven)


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


def buffersweep(I, basis_res, ilp_tijd, gap):
    """Is de 25%-buffer van case D nodig? (feedback prof: 'is 25% genoeg? Dat weet je pas na case E')
    Per buffer b: cyclische eis = cyclische_eis(I, d, b) (ceil(onafgeronde vraag C x (1 + b)) bij eenmaal_afronden) en type-1-eis ceil(1 x (1 + b)) -> nieuwe
    lijnen (case D, S1) -> Giano met overplaatsing -> exact ILP-maandrooster per departement.
    Het maandrooster dekt altijd enkel het minimum van case C (geen buffer in het rooster).
    Telkens twee varianten: verlof altijd toegekend (regel van het ziekenhuis, sectie 6.2) en
    verlof weigerbaar tegen 100 strafpunten per dag (tabel 9.18).
    Kost ziekenhuis = personeelskost van de 4 departementen + loon van wie in de floating pool zit.
    Bij b = buffer van In_Parameters (25%) hergebruiken we het ILP-rooster uit E4 (zelfde cijfers als E5)."""
    uit, t0 = [], time.time()
    for b in BUFFERS:
        I2 = dict(I)
        I2["waarschuwingen"] = []
        I2["buffer"] = b
        I2["t1_min_cyclisch"] = math.ceil(round(I["t1_min_rooster"] * (1 + b), 9))
        I2["cyc"] = {d: cyclische_eis(I, d, b) for d in DEPTS}
        is_basis = abs(b - I["buffer"]) < 1e-9
        if is_basis:
            lijnen = {d: basis_res["D"][d] for d in DEPTS}
            toew, info = basis_res["toew"], basis_res["pool_info"]
        else:
            lijnen = {d: case_d_lijnen(I2, d) for d in DEPTS}
            toew, info = giano_alle(I2, {d: lijnen[d]["lijnen"] for d in DEPTS})
        pool = [n for d in DEPTS for n in toew[d]["pool"]]
        for hard in (True, False):
            rij = dict(buffer=b, verlof_hard=hard, eis={d: I2["cyc"][d] for d in DEPTS}, t1_cyc=I2["t1_min_cyclisch"],
                       pool=len(pool), kost_pool=pool_kost(I, pool),
                       herorient_kost=sum(toew[d]["herorient_kost"] for d in DEPTS), dept={})
            for d in DEPTS:
                actief = toew[d]["actief"]
                ro = Rooster(I2, d, actief, verlof_hard=hard)
                ilp_basis = basis_res["rooster"].get(d, {}).get("uit", {}).get(METHODEN[4])
                if is_basis and hard and ilp_basis is not None:
                    R, status, tt = ilp_basis[0], ilp_basis[2], ilp_basis[1]
                else:
                    try:
                        R, status, tt, _, _ = ro.ilp(tijd_kort(ilp_tijd), gap=max(gap, 0.01))
                    except Exception as fout:
                        print(f"  ! buffer {b:.0%} {d}: ILP mislukt ({fout}), heuristiek gebruikt")
                        R, _ = ro.automatisch(ro.verticaal())
                        status, tt = "heuristiek", 0.0
                e = ro.evalueer(R)
                nieuw = [n for n in actief if n["nieuw"]]
                rij["dept"][d] = dict(lijnen=lijnen[d]["n"], mensen=len(actief), aanw_n=len(nieuw),
                                      aanw_fte=sum(n["rate"] for n in nieuw), in_=len(toew[d]["in_"]),
                                      uit=len(toew[d]["uit"]), status=status, rekentijd=tt, **{
                    k: e[k] for k in ("kost", "tekort", "tekort_t1", "diensten_met_tekort", "pct_gedekt", "boven_min",
                                      "uren_onbenut", "kost_onbenut", "voorkeur_excl_verlof", "sterke_aversie",
                                      "verlof_dagen", "verlof_geweigerd", "verlof_toegekend", "eerlijkheid", "afstand_pct",
                                      "totaal")})
            ds = rij["dept"].values()
            rij.update(lijnen=sum(x["lijnen"] for x in ds), mensen=sum(x["mensen"] for x in ds) + len(pool),
                       aanw_n=sum(x["aanw_n"] for x in ds), aanw_fte=sum(x["aanw_fte"] for x in ds),
                       kost=sum(x["kost"] for x in ds) + rij["kost_pool"],
                       tekort=sum(x["tekort"] + x["tekort_t1"] for x in ds),
                       pct_gedekt=sum(x["pct_gedekt"] for x in ds) / len(DEPTS),
                       uren_onbenut=sum(x["uren_onbenut"] for x in ds),
                       kost_onbenut=sum(x["kost_onbenut"] for x in ds) + rij["kost_pool"],
                       sterke_aversie=sum(x["sterke_aversie"] for x in ds),
                       verlof_toegekend=1 - sum(x["verlof_geweigerd"] for x in ds) / max(1, sum(x["verlof_dagen"] for x in ds)),
                       verlof_geweigerd=sum(x["verlof_geweigerd"] for x in ds))
            uit.append(rij)
            print(f"  buffer {100 * b:3.0f}% verlof {'altijd toegekend' if hard else 'weigerbaar    '}: lijnen {rij['lijnen']:3d} "
                  f"mensen {rij['mensen']:3d} aanw {rij['aanw_fte']:5.2f} FTE pool {rij['pool']:2d} | kost/jaar "
                  f"{rij['kost'] * 13:10,.0f} | gedekt {100 * rij['pct_gedekt']:5.1f}% tekort {rij['tekort']:3d} | onbenut "
                  f"{rij['uren_onbenut']:6,.0f} u | verlof toegekend {100 * rij['verlof_toegekend']:5.1f}%")
    return dict(rijen=uit, rekentijd=time.time() - t0)


# =============================================================================
# E10. GEVOELIGHEID VAN EIGEN KEUZES (Giano en type-1-minimum)
# =============================================================================
DREMPELS = [1, 2, 3, 4, 5, 6, 8, 10, 15, 20, 50]
WENS_SETS = [(5, 1), (5, 2), (5, 5), (8, 5), (10, 1), (10, 5)]     # (P_geen_voorkeur, P_dag)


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
    """Drempel (= F + H) en strafkosten voor wensen in Giano; telkens het hele ziekenhuis met overplaatsing.
    'Kan niet' krijgt hier 1000 i.p.v. 10, zodat een drempel boven 10 nooit een verboden lijn toelaat
    (bij drempel 10 is dat hetzelfde als de basis)."""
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


def gevoeligheid_herorientatie(I, lijnen):
    """E10-sensitiviteit voor de eenmalige heroriënteringskost."""
    toew, info = giano_alle(dict(I, waarschuwingen=[]), lijnen)
    verhuisd = [n for d in DEPTS for n in toew[d]["in_"]]
    pool_maand_kost = pool_kost(I, verhuisd)
    uit = []
    for e in (0.25, 0.50, 0.75):
        for diensten in (1, 3, 5):
            I2 = dict(I, herorient_productiviteit=e, herorient_diensten=diensten)
            totaal = sum(herorientatiekost(I2, n) for n in verhuisd)
            coefficient = sum(
                8 * ((1 - e) * basis_uurloon(I2, n)
                     + I2["herorient_begeleiding"] * I2["loon"][(1, 0)][0] / I2["betaalde_uren"][0])
                for n in verhuisd
            )
            breakeven = pool_maand_kost / coefficient if coefficient > 0 else float("inf")
            uit.append(dict(productiviteit=e, diensten=diensten, verhuisd=len(verhuisd),
                            kost=totaal, pool_maand_kost=pool_maand_kost,
                            goedkoper_dan_pool=totaal < pool_maand_kost,
                            breakeven_diensten=breakeven))
    return uit


def gevoeligheid_type1(I, res, ilp_tijd, gap):
    """Zelfde staffing, maandrooster (ILP) met minimum 0, 1 of 2 type-1 verpleegkundigen per dienst.
    2 = het niveau van case D (1 x 1,25 naar boven afgerond)."""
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
                    print(f"  ! type 1 = {t} {d}: ILP mislukt ({fout}), heuristiek gebruikt")
                    R, _ = ro.automatisch(ro.verticaal())
                    status = "heuristiek"
            e = ro.evalueer(R)
            uit.append(dict(t1=t, dept=d, status=status, **{k: e[k] for k in (
                "tekort", "tekort_t1", "pct_gedekt", "boven_min", "sterke_aversie", "voorkeur", "uren_onbenut", "kost",
                "afstand_pct", "totaal")}))
            print(f"  type 1 = {t} {d}: tekort {e['tekort']:3d} type-1-tekort {e['tekort_t1']:3d} gedekt "
                  f"{100 * e['pct_gedekt']:5.1f}% sterke aversie {e['sterke_aversie']:3d}")
    return uit


# =============================================================================
# INLEVERBESTAND VAN DE CURSUS
# =============================================================================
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
    """Vult het invulbestand van de cursus (bladen 'Case D CyclicRosterDepX Output' en 'Case E ... Output')
    met onze resultaten: cyclisch rooster per verpleegkundige (28 dagen), voorkeuren (tabel 9.20, E D L N F),
    tewerkstelling en type, de regels (Constraints) en het aanbevolen maandrooster (exact ILP).
    Codes zoals de template: 0 = vrij, 1 = Early, 2 = Late, 3 = Night. Cases A-C blijven zoals in de bron."""
    if not os.path.exists(bron):
        print(f"  (inleverbestand overgeslagen: {bron} niet gevonden)")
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
    for b in range(4):                     # één blok van 28 rijen per departement, overal dezelfde regels
        o = 28 * b
        ws.cell(4 + o, 1, 0)
        ws.cell(4 + o, 2, int(I["uren_per_fte_week"] * H / 7 / I["betaalde_uren"][0]))   # 20 diensten van 8 u
        ws.cell(8 + o, 1, 1)
        ws.cell(8 + o, 2, int(I["max_opeenvolgend"]))
        for k in range(3):
            ws.cell(12 + o + k, 1, 1)
            ws.cell(12 + o + k, 2, int(I["max_opeenvolgend"]))
            ws.cell(20 + o + k, 1, 0)
            ws.cell(20 + o + k, 2, int(I["uren_per_fte_week"] * H / 7 / I["betaalde_uren"][0]))
        ws.cell(27 + o, 1, "NO")
    while True:
        try:
            wb.save(doel)
            break
        except PermissionError:
            antw = input(f"{os.path.basename(doel)} is geopend in Excel. Sluit het en druk op Enter (q = overslaan): ")
            if antw.strip().lower() == "q":
                return None
    print(f"  Inleverbestand geschreven: {doel}")
    return info


def los_op():
    t_start = time.time()
    I = lees_inputs()
    print("Inputs gelezen en gecontroleerd.")
    gap = I["mip_gap"]
    ilp_tijd = 20 if SNEL else (int(I["ilp_tijdslimiet"]) or None)     # 0 = geen tijdslimiet
    sa_it = int(I["sa_iteraties"] // (4 if SNEL else 1))
    res = dict(I=I, oud=analyse_oud_rooster(I), D={}, ilp_toew={}, rooster={}, verg={}, gevoelig=[], vraag=[])
    # Representatieve maand? vakantie = gevraagde vrije dagen boven de normale vrije dagen van het contract
    H = int(I["horizon_dagen"])
    res["vakantie"] = {}
    for d in DEPTS:
        cd = [n["rate"] * I["uren_per_fte_week"] * H / 7 / I["betaalde_uren"][0] for n in I["verpl"][d]]
        vak = [max(0.0, c - (H - n["verlof"].sum())) for c, n in zip(cd, I["verpl"][d])]
        res["vakantie"][d] = sum(vak) / max(1e-9, sum(cd))
    print("Vakantie (aandeel contractdagen): " + ", ".join(f"{d} {100 * v:.1f}%" for d, v in res["vakantie"].items())
          + "  (realistisch: 1/12 = 8,3%)")

    for d in DEPTS:
        res["D"][d] = case_d_lijnen(I, d)
        D = res["D"][d]
        print(f"E1 case D (S1) dept {d}: {D['n']} lijnen ({D['t1']} T1 / {D['t2']} T2), weekkost {D['weekkost']:.0f} EUR")
        res["ilp_toew"][d] = ilp_toewijzing(I, d, D["lijnen"])
    res["toew"], res["pool_info"] = giano_alle(I, {d: res["D"][d]["lijnen"] for d in DEPTS})
    pi = res["pool_info"]
    print(f"E3 Giano + overplaatsing: floating pool {pi['pool']} van {pi['eigen_totaal']} verpl. "
          f"({100 * pi['pct']:.1f}%, plafond {pi['plafond']}), heroriënteringskost "
          f"{pi['herorient_kost']:,.0f} EUR")

    for d in DEPTS:
        t = res["toew"][d]
        actief = t["actief"]
        n_nieuw = sum(n["nieuw"] for n in actief)
        print(f"\n=== Departement {d} ===  {len(actief) - n_nieuw} eigen/overgeplaatste verpl. (waarvan {len(t['in_'])} "
              f"overgeplaatst), {n_nieuw} aanwervingen ({sum(n['rate'] for n in actief if n['nieuw']):.2f} FTE)")
        ro = Rooster(I, d, actief)
        uit = {}
        R0 = ro.startrooster()
        uit[METHODEN[0]] = (R0, 0.0, "")
        t0 = time.time()
        Rv = ro.verticaal()
        uit[METHODEN[1]] = (Rv, time.time() - t0, "")
        t0 = time.time()
        Ra, it = ro.automatisch(Rv)
        uit[METHODEN[2]] = (Ra, time.time() - t0, f"{it} iteraties")
        t0 = time.time()
        Rs, acc = ro.simulated_annealing(None, sa_it, I["sa_T0"], I["sa_Teind"])
        uit[METHODEN[3]] = (Rs, time.time() - t0, f"{sa_it:,} stappen, {100 * acc:.0f}% aanvaard".replace(",", "."))
        beste_start = min((Ra, Rs), key=lambda R: ro.evalueer(R)["totaal"])
        try:
            Ri, status, ti, grens, _ = ro.ilp(ilp_tijd, start=beste_start, gap=gap)
            if ro.is_haalbaar(Ri) and ro.evalueer(Ri)["totaal"] <= ro.evalueer(beste_start)["totaal"] + 1e-6:
                uit[METHODEN[4]] = (Ri, ti, status)
            else:
                print(f"  ! ILP gaf geen beter haalbaar rooster (status: {status}); het beste heuristische rooster wordt gebruikt.")
                grens = None
        except Exception as fout:                          # robuust: solver-probleem -> heuristiek blijft
            print(f"  ! ILP mislukt ({fout}); het beste heuristische rooster wordt gebruikt.")
            grens = None
        eigen = [n for n in actief if not n["nieuw"]]
        ro_e = Rooster(I, d, eigen)
        Re, _ = ro_e.automatisch(ro_e.verticaal())
        res["rooster"][d] = dict(ro=ro, uit=uit, ro_eigen=ro_e, R_eigen=Re, ilp_grens=grens)
        for naam, (R, tt, info) in uit.items():
            assert naam.startswith("0.") or ro.is_haalbaar(R), f"{naam} is niet haalbaar!"
            e = ro.evalueer(R)
            e.update(rekentijd=tt, info=info)
            res["verg"][(d, naam)] = e
            print(f"  {naam:47s} straf {e['totaal']:8.0f} | tekort {e['tekort'] + e['tekort_t1']:3d} | "
                  f"boven min {e['boven_min']:4d} | aversie {e['voorkeur']:5.0f} | afst.cycl {100 * e['afstand_pct']:4.1f}% | "
                  f"eerl {e['eerlijkheid']:5.1f} | kost {e['kost']:8.0f} | {tt:5.1f}s {info}")
        e = ro_e.evalueer(Re)
        e.update(rekentijd=0, info="enkel huidige verpleegkundigen (+ overgeplaatsten)")
        res["verg"][(d, METHODEN[5])] = e
        print(f"  {METHODEN[5]:47s} straf {e['totaal']:8.0f} | tekort {e['tekort'] + e['tekort_t1']:3d}")

    # ---------------- E6: enkele gewichtensets (dept A) ---------------------
    print("\n=== E6 gewichtensets (departement A, automatische methode) ===")
    basis = dict(I["gewichten"])
    sets = [("Basis (tabel 9.18, geen buffer)", {}, None),
            ("Cyclisch rooster genegeerd (W_cyclisch = 0)", dict(W_cyclisch=0), None),
            ("Cyclisch rooster belangrijker (W_cyclisch = 5)", dict(W_cyclisch=5), None),
            ("Eerlijkheid zwaar (W_eerlijkheid = 20)", dict(W_eerlijkheid=20), None),
            ("Overbezetting niet bestraft (W_overbezetting = 0)", dict(W_overbezetting=0), None),
            ("Oude aanpak: buffer tot cyclische eis D 'gratis' (buffer_rooster = 0,25)", {}, I["buffer"])]
    actA = res["toew"]["A"]["actief"]
    for naam, wijz, buf in sets:
        g = dict(basis, **wijz)
        ro = Rooster(I, "A", actA, g, buffer_rooster=buf)
        R, _ = ro.automatisch(ro.verticaal())
        e_eigen = ro.evalueer(R)
        e_basis = Rooster(I, "A", actA, basis).evalueer(R)
        res["gevoelig"].append((naam, g, e_eigen, e_basis, buf))
        print(f"  {naam:60s} tekort {e_eigen['tekort'] + e_eigen['tekort_t1']:3d} boven min {e_eigen['boven_min']:4d} "
              f"aversie {e_eigen['voorkeur']:6.0f} afst {100 * e_eigen['afstand_pct']:4.1f}% eerl {e_eigen['eerlijkheid']:6.1f}")

    # ---------------- E8: gevoeligheid voor de vraag -------------------------
    print("\n=== E8 gevoeligheid voor de vraag (ILP, staffing vast) ===")
    # 'sl' = vraag bij het service level (66%/55%, = case C); 'gem' = gemiddelde vraag (service level 50%)
    scen = [("Vraag bij SL -10%", 0.9, 0.0, "sl"), ("Basis: vraag bij SL (minimum case C)", 1.0, 0.0, "sl"),
            ("Vraag bij SL +10%", 1.1, 0.0, "sl"), ("Vraag bij SL +20%", 1.2, 0.0, "sl"),
            ("Vraag bij SL +25% (= cyclische eis case D)", 1.25, 0.0, "sl"),
            ("Gemiddelde vraag (SL 50%)", 1.0, 0.0, "gem"), ("Gemiddelde vraag +10%", 1.1, 0.0, "gem"),
            ("Gemiddelde vraag +20%", 1.2, 0.0, "gem"),
            ("Extra afwezigheid 5% (ziekte), vraag bij SL", 1.0, 0.05, "sl")]
    if not I["vraag_gem"]:
        print("  ! gemiddelde vraag ontbreekt (In_Parameters O-Q): scenario's 'gemiddelde vraag' overgeslagen")
        scen = [x for x in scen if x[3] != "gem"]
    for naam, f, ziek, bron in scen:
        for d in DEPTS:
            actief = res["toew"][d]["actief"]
            if ziek:
                rnd = random.Random(SEED + ord(d))
                actief = [dict(n) for n in actief]
                for n in actief:                  # extra afwezigheidsdagen (vaste seed)
                    v = n["verlof"].copy()
                    for dg in range(int(I["horizon_dagen"])):
                        if not v[dg] and rnd.random() < ziek:
                            v[dg] = True
                    n["verlof"] = v
            minb = vraag_scenario(I, d, f, bron)
            ro = Rooster(I, d, actief, min_bezetting=minb)
            try:
                R, status, tt, _, _ = ro.ilp(tijd_kort(ilp_tijd), gap=max(gap, 0.01))
            except Exception as fout:
                print(f"  ! {naam} {d}: ILP mislukt ({fout}), heuristiek gebruikt")
                R, _ = ro.automatisch(ro.verticaal())
                status, tt = "heuristiek", 0
            e = ro.evalueer(R)
            res["vraag"].append(dict(scenario=naam, factor=f, ziek=ziek, bron=bron, dept=d, minr=minb, status=status, rekentijd=tt, **{
                k: e[k] for k in ("tekort", "tekort_t1", "diensten_met_tekort", "boven_min", "bezettingsgraad", "uren_onbenut",
                                  "kost_onbenut", "kost", "vt_per_dag", "gem_voorkeur_per_dag", "eerlijkheid", "afstand_pct",
                                  "uren_over")}))
            print(f"  {naam:42s} {d}: min {minb} tekort {e['tekort'] + e['tekort_t1']:3d} boven min {e['boven_min']:4d} "
                  f"onbenut {e['uren_onbenut']:6.0f} u  kost {e['kost']:8.0f}  ({tt:4.1f}s)")

    # ---------------- E9: buffersweep + verlof weigerbaar ---------------------
    res["buffersweep"] = None
    if not GEEN_BUFFERSWEEP:
        print("\n=== E9 buffersweep (lijnen case D met 0-25% buffer) + verlof weigerbaar (ILP) ===")
        res["buffersweep"] = buffersweep(I, res, ilp_tijd, gap)
        print(f"  klaar in {res['buffersweep']['rekentijd']:.0f} s")

    # ---------------- E10: gevoeligheid eigen keuzes ---------------------------
    print("\n=== E10 gevoeligheid: drempel en wensen in Giano, minimum type 1 ===")
    res["gevoelig_giano"] = gevoeligheid_giano(I, {d: res["D"][d]["lijnen"] for d in DEPTS})
    for k in ("drempel", "wensen"):
        for m in res["gevoelig_giano"][k]:
            print(f"  {k} {m['waarde']}: geplaatst {m['geplaatst']} verhuisd {m['verhuisd']} pool {m['pool']} aanw "
                  f"{m['aanw_n']} ({m['aanw_fte']:.2f} FTE) gebroken dienst/dag {m['dienstwens_gebroken']}/{m['dagwens_gebroken']}")
    res["gevoelig_type1"] = gevoeligheid_type1(I, res, ilp_tijd, gap)
    res["gevoelig_herorient"] = gevoeligheid_herorientatie(I, {d: res["D"][d]["lijnen"] for d in DEPTS})
    for m in res["gevoelig_herorient"]:
        print(f"  herorient e={m['productiviteit']:0.2f} diensten={m['diensten']}: "
              f"kost {m['kost']:,.0f} EUR, goedkoper dan 1 maand pool-loon "
              f"{'ja' if m['goedkoper_dan_pool'] else 'nee'}, "
              f"break-even {m['breakeven_diensten']:.1f} diensten")

    # ---------------- E7: gewichtensweep -------------------------------------
    res["sweep"] = {}
    if not GEEN_SWEEP:
        n = int(arg_waarde("--sweep", 24 if SNEL else int(I["sweep_runs"])))
        depts = [x for x in str(arg_waarde("--sweep-dept", "".join(I["sweep_dept"]))).upper() if x in DEPTS] or ["A"]
        for d in depts:
            print(f"\n=== E7 gewichtensweep departement {d}: {n} roosters ===")
            sw = gewichtensweep(I, d, res["toew"][d]["actief"], n, tijd=10 if SNEL else 20)   # E7: wel een limiet (20 s per rooster), anders duurt de sweep uren
            res["sweep"][d] = sw
            p = sw["prijzen"]
            print(f"  klaar in {sw['rekentijd']:.0f} s; {sum(r['pareto'] for r in sw['runs'])} Pareto-roosters")
            if p:
                print(f"  prijs: {p['eur_per_pat']:.0f} EUR per extra verpleegkundige-dienst, {p['eur_per_vt']:.1f} EUR per "
                      f"tevredenheidspunt verpleegkundigen (R2 = {p['r2']:.2f}, {p['basis']})")
    res["rekentijd"] = time.time() - t_start
    return res


def main():
    try:
        resultaten = los_op()
    except InputFout as fout:
        print("\nFOUT IN DE INPUTS\n" + str(fout))
        sys.exit(1)
    from excel_export import schrijf_excel, maak_grafieken
    try:
        maak_grafieken(resultaten, GRAFIEKEN)
    except Exception as fout:                        # PNG's zijn optioneel (matplotlib)
        print(f"  (PNG-grafieken niet gemaakt: {fout})")
    while True:
        try:
            schrijf_excel(resultaten, BESTAND)
            break
        except PermissionError:
            antw = input("Case_E.xlsx is geopend in Excel. Sluit het en druk op Enter (of typ q om te stoppen): ")
            if antw.strip().lower() == "q":
                sys.exit(1)
    try:
        schrijf_inleverbestand(resultaten["I"], resultaten)
    except Exception as fout:
        print(f"  ! inleverbestand niet geschreven: {fout}")
    print(f"\nKlaar in {resultaten['rekentijd']:.0f} s. Resultaten staan in {BESTAND}")


if __name__ == "__main__":
    main()
