# -*- coding: utf-8 -*-
"""
bouw_inputs.py  -  Stap 0 van Case E: alle inputs verzamelen in één Excel-bestand
==================================================================================

Wat doet dit script?
    Het leest de resultaten van onze eerdere cases (A, B, C, D) en de gegevens
    van de case (exhibits, tabel 9.16, 9.17 en 9.20) en schrijft ze naar de
    input-bladen van  Case_E.xlsx.  Daarna leest  case_e.py  ALLEEN dat
    Excel-bestand. Zo staat elke input op één zichtbare plaats en kan je een
    waarde in Excel aanpassen en het model opnieuw draaien.

Bronbestanden (map  bronbestanden/):
    - Tables_exhibits.xlsx              : tabellen van de case (9.16, 9.17, 9.20)
    - Case_ABC_met_Scenario6_EWMA.xlsx  : onze oplossing van case A, B en C
    - case_D.xlsx                       : onze oplossing van case D
    - DMBMemo2_Group2.pdf               : memo 2 (keuzes van case C en D)

Gebruik:
    python bouw_inputs.py           (maakt/overschrijft de Input-bladen in Case_E.xlsx)
"""
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

HIER = os.path.dirname(os.path.abspath(__file__))
BRON = os.path.join(HIER, "bronbestanden")
DOEL = os.path.join(HIER, "Case_E.xlsx")

DEPTS = ["A", "B", "C", "D"]
DAGEN = ["ma", "di", "wo", "do", "vr", "za", "zo"]   # Day 1 = maandag (aanname)

BLAUW = Font(color="1F4E99")                 # gegeven / input
VET = Font(bold=True)
TITEL = Font(bold=True, size=13)
KOP = PatternFill("solid", fgColor="D9E1F2")
GEEL = PatternFill("solid", fgColor="FFF2CC")  # aanpasbare keuze


# ----------------------------------------------------------------------------
# Hulpfuncties
# ----------------------------------------------------------------------------
def zoek_rij(ws, tekst, kolom=1):
    """Geef het rijnummer waar kolom `kolom` met `tekst` begint (zoeken op label
    i.p.v. vaste celadressen: robuuster als iemand een rij toevoegt)."""
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, kolom).value
        if isinstance(v, str) and v.strip().startswith(tekst):
            return r
    raise ValueError(f"'{tekst}' niet gevonden in blad {ws.title}")


def schrijf_tabel(ws, rij, kop, rijen, kolom=1, invoer=True):
    """Schrijf een tabel met kopregel; geeft de eerste vrije rij erna terug."""
    for j, k in enumerate(kop):
        c = ws.cell(rij, kolom + j, k)
        c.font = VET
        c.fill = KOP
    for i, r in enumerate(rijen, start=1):
        for j, v in enumerate(r):
            c = ws.cell(rij + i, kolom + j, v)
            if invoer and j > 0 and isinstance(v, (int, float)):
                c.font = BLAUW
    return rij + len(rijen) + 2


def breedtes(ws, w):
    for i, b in enumerate(w, start=1):
        ws.column_dimensions[get_column_letter(i)].width = b


# ----------------------------------------------------------------------------
# Vertaling van de tekstkolom "Cyclical preferences / Contract Stipulations"
# (tabel 9.17) naar vlaggen die het model kan gebruiken.
# ----------------------------------------------------------------------------
def vertaal_stipulatie(tekst):
    """Geeft een dict met:
         kan_E/kan_L/kan_N : 1 = mag die dienst doen, 0 = contractueel verboden
         geen_weekend      : 1 = mag nooit op za/zo werken (contract)
         voorkeur_dienst   : 'E', 'L', 'N' of ''  (zachte voorkeur)
         dagen_vrij        : dagen die de verpleegkundige liefst NIET werkt
         dagen_werk        : dagen die de verpleegkundige liefst WEL werkt
       Keuze: 'No ...' en 'Only ...' zijn contractbepalingen -> HARD;
              'Preference ...' is een wens -> ZACHT (strafpunten)."""
    t = (tekst or "").strip().lower()
    out = dict(kan_E=1, kan_L=1, kan_N=1, geen_weekend=0,
               voorkeur_dienst="", dagen_vrij="", dagen_werk="")
    vrij, werk = [], []
    if t in ("", "/"):
        return out
    if "no early" in t:
        out["kan_E"] = 0
    if "only late" in t:
        out["kan_E"] = 0
        out["kan_N"] = 0
        out["voorkeur_dienst"] = "L"
    if "no weekend" in t:
        out["geen_weekend"] = 1
    if "preference for night" in t:
        out["voorkeur_dienst"] = "N"
    if "preference for early" in t:
        out["voorkeur_dienst"] = "E"
    if "preference for late" in t:
        out["voorkeur_dienst"] = "L"
    if "weekend day off" in t:
        vrij += ["za", "zo"]
    if "weekend day on" in t:
        werk += ["za", "zo"]
    namen = dict(monday="ma", tuesday="di", wednesday="wo", thursday="do", friday="vr")
    # "Tuesday day off, Thursday day on" -> splits per deel op komma
    for deel in re.split(r",", t):
        gevonden = [afk for eng, afk in namen.items() if eng in deel]
        if "day off" in deel:
            vrij += gevonden
        elif "day on" in deel:
            werk += gevonden
    out["dagen_vrij"] = ",".join(dict.fromkeys(vrij))
    out["dagen_werk"] = ",".join(dict.fromkeys(werk))
    return out


# ----------------------------------------------------------------------------
def main():
    ex = openpyxl.load_workbook(os.path.join(BRON, "Tables_exhibits.xlsx"), data_only=True)
    abc = openpyxl.load_workbook(os.path.join(BRON, "Case_ABC_met_Scenario6_EWMA.xlsx"), data_only=True)
    cd = openpyxl.load_workbook(os.path.join(BRON, "case_D.xlsx"), data_only=True)

    # Bestaand Case_E.xlsx openen (resultaatbladen blijven dan bewaard) of nieuw maken
    if os.path.exists(DOEL):
        wb = openpyxl.load_workbook(DOEL)
        for naam in list(wb.sheetnames):
            if naam.startswith("In_") or naam == "gegeven":
                del wb[naam]
    else:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

    # ======================================================================
    # In_Herkomst : welke input uit welke case (A, B, C, D) komt
    # ======================================================================
    ws = wb.create_sheet("In_Herkomst_ABCD")
    ws["A1"] = "Herkomst van alle inputs van Case E (wat nemen we over uit case A, B, C en D?)"
    ws["A1"].font = TITEL
    rij = 3
    # --- Case A: vraag per blok van 3 uur (is de basis van case C) --------
    c_ov = abc["C_Overzicht"]
    r0 = zoek_rij(c_ov, "Staffing requirement (nurses per 3-hour block")
    blokken = [c_ov.cell(r0 + 1, k).value for k in range(2, 10)]
    vraag = []
    for i in range(4):
        rr = r0 + 2 + i
        vraag.append([c_ov.cell(rr, 1).value] + [c_ov.cell(rr, k).value for k in range(2, 11)])
    ws.cell(rij, 1, "CASE A  ->  vraag naar verpleegkundigen per blok van 3 uur (piekdag, 66% service level, huidig OK-schema). "
                    "Wordt NIET rechtstreeks gebruikt in E, maar is de basis van de minimale bezetting van case C.").font = VET
    rij = schrijf_tabel(ws, rij + 1, ["Dept"] + blokken + ["Verpl.-uren/dag"], vraag)

    # --- Case B: budget 2026 (60% service level) --------------------------
    b_ov = abc["B_Overzicht"]
    rb = zoek_rij(b_ov, "Voorgesteld budget 2026")
    budget = {d: round(b_ov.cell(rb, 2 + i).value, 2) for i, d in enumerate(DEPTS)}
    ws.cell(rij, 1, "CASE B  ->  voorgesteld budget 2026 per departement (60% service level). "
                    "Gebruikt om de loonkost van het nieuwe rooster te toetsen.").font = VET
    rij = schrijf_tabel(ws, rij + 1, ["Dept", "Budget 2026 (EUR)"], [[d, budget[d]] for d in DEPTS])

    # --- Case C: ploegensysteem en minimale bezetting ---------------------
    rc = zoek_rij(c_ov, "Recommended: mix")
    minbez = {}
    for i in range(4):
        rr = rc + 2 + i
        minbez[c_ov.cell(rr, 1).value] = [c_ov.cell(rr, k).value for k in (2, 3, 4)]
    ws.cell(rij, 1, "CASE C  ->  aanbevolen ploegensysteem (scenario 6): Early 06-15 (9u), Late 15-21 (6u), Night 21-06 (9u) "
                    "en het MINIMUM aantal verpleegkundigen per dienst.").font = VET
    rij = schrijf_tabel(ws, rij + 1, ["Dept", "Early (E)", "Late (L)", "Night (N)"],
                        [[d] + minbez[d] for d in DEPTS])

    # --- Case C: ONAFGERONDE vraag per dienst (piekdag) ----------------------
    # C_Dept_X_9h rij 'Nurses' = WU/100 per blok op de piekdag (nog niet afgerond);
    # de rij eronder ('Requirement') is ROUNDUP. Dienst = zwaarste blok, zoals
    # C_Overzicht: Early = MAX(06-09, 09-12, 12-15), Late = MAX(15-18, 18-21),
    # Night = MAX(21-24, 00-03, 03-06). Nodig om maar EEN keer af te ronden (in D).
    vraag_c = {}
    for d in DEPTS:
        cw = abc[f"C_Dept_{d}_9h"]
        rn = zoek_rij(cw, "Nurses")
        blok = [cw.cell(rn, k).value for k in range(2, 10)]      # 00-03 .. 21-24
        vraag_c[d] = [max(blok[2:5]), max(blok[5:7]), max(blok[7], blok[0], blok[1])]
        # controle: naar boven afgerond moet dit exact het minimum van C_Overzicht geven
        for v, m in zip(vraag_c[d], minbez[d]):
            assert -(-v // 1) == m or abs(v - m) < 1e-9, f"onafgeronde vraag C {d} ({v}) past niet bij minimum {m}"
    ws.cell(rij, 1, "CASE C  ->  ONAFGERONDE vraag per dienst op de piekdag (C_Dept_X_9h rij 'Nurses', vóór ROUNDUP). "
                    "Naar boven afgerond = het minimum hierboven. Met eenmaal_afronden = 1 is de eis van D = "
                    "ROUNDUP(deze vraag x (1 + buffer)): één keer afronden, op het einde.").font = VET
    rij = schrijf_tabel(ws, rij + 1, ["Dept", "Early (E)", "Late (L)", "Night (N)"],
                        [[d] + vraag_c[d] for d in DEPTS])

    # --- Bufferanalyse: GEMIDDELDE vraag per dienst (service level 50%) op de piekdag -----
    # Buf_Vraag: per dept x dag x blok de gemiddelde vraag (kolom H, WU) en de vraag bij het
    # service level (kolom M, WU = de workload van C_Model). Per dienst: piekdag en zwaarste blok,
    # net als case C. Enkel gebruikt in E8 (gevoeligheid voor de vraag).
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
    for d in DEPTS:          # controle: vraag bij SL uit de bufferanalyse = onafgeronde vraag van case C
        assert all(abs(a - b) < 1e-6 for a, b in zip(sl[d], vraag_c[d])), f"Buf_Vraag past niet bij case C ({d})"
    vraag_gem = gem
    ws.cell(rij, 1, "BUFFERANALYSE (Buffer_analyse.xlsx, blad Buf_Vraag)  ->  GEMIDDELDE vraag per dienst op de piekdag "
                    "(service level 50%, geen veiligheidsmarge), onafgerond. Enkel gebruikt in E8 als scenario "
                    "'gemiddelde vraag'.").font = VET
    rij = schrijf_tabel(ws, rij + 1, ["Dept", "Early (E)", "Late (L)", "Night (N)"],
                        [[d] + vraag_gem[d] for d in DEPTS])

    # --- Case D: buffer, type-1 minimum, beleid S1 ---------------------------
    di = cd["D_Inputs"]
    buffer = di.cell(zoek_rij(di, "Availability buffer"), 2).value
    t1min_cyc = di.cell(zoek_rij(di, "Type 1 minimum per shift"), 3).value
    rr = zoek_rij(di, "Required nurses after buffer")
    cycbez = {di.cell(rr + 2 + i, 1).value: [di.cell(rr + 2 + i, k).value for k in (2, 3, 4)] for i in range(4)}
    ws.cell(rij, 1, "CASE D (Excel, dubbel afgerond)  ->  cyclische bezetting = AFGEROND minimum x (1 + 25% buffer), opnieuw "
                    "naar boven afgerond; minstens 2 type-1 per dienst in het cyclisch rooster; beleid S1 (5 op / 2 af, "
                    "geen identiek weekend).").font = VET
    rij = schrijf_tabel(ws, rij + 1, ["Dept", "Early (E)", "Late (L)", "Night (N)"],
                        [[d] + cycbez[d] for d in DEPTS])
    bd = cd["D_Budget_2step"]
    s1 = []
    for r in range(1, bd.max_row + 1):
        if bd.cell(r, 1).value == "S1":
            s1.append([bd.cell(r, 4).value, bd.cell(r, 5).value, bd.cell(r, 6).value, bd.cell(r, 7).value,
                       bd.cell(r, 8).value, bd.cell(r, 9).value])
    ws.cell(rij, 1, "CASE D  ->  resultaat S1 (twee-staps methode van Pedro). Ter controle: met eenmaal_afronden = 0 rekent "
                    "case_e.py dit opnieuw uit en moet het dezelfde aantallen en kost vinden.").font = VET
    rij = schrijf_tabel(ws, rij + 1, ["Dept", "Lijnen (verpl.)", "Type 1", "Type 2", "Weekkost (EUR)", "Jaarkost (EUR)"], s1)
    breedtes(ws, [10, 16, 12, 12, 14, 14, 12, 12, 12, 16])

    # ======================================================================
    # In_Parameters (deel 1): parameters die case_e.py inleest
    # ======================================================================
    ws = wb.create_sheet("In_Parameters")
    ws["A1"] = "Algemene inputs voor case_e.py (blauw = overgenomen uit case/eerdere cases, geel = eigen keuze, aanpasbaar)"
    ws["A1"].font = TITEL
    ws["A3"] = "Diensten (case C, scenario 6)"
    ws["A3"].font = VET
    # FTE van een lijn = FORMULE: betaalde uren x 5 dagen / 40 uur (cel B28 = uren_per_fte_week, zie verder)
    schrijf_tabel(ws, 4, ["Code", "Naam", "Start", "Einde", "Lengte (u)", "Betaalde uren", "FTE van een 5-dagenlijn"],
                  [["E", "Early", "06:00", "15:00", 9, 8, None],
                   ["L", "Late", "15:00", "21:00", 6, 6, None],
                   ["N", "Night", "21:00", "06:00", 9, 8, None]])
    ws["I5"] = "9u-dienst = 8 betaalde uren + 1 uur pauze (memo 2). FTE = betaalde uren x 5 / 40 (formule): 1,0 voor E en N, 0,75 voor L."

    ws["A10"] = "Bezetting per dienst per dag"
    ws["A10"].font = VET
    rows = []
    for d in DEPTS:
        rows.append([d] + minbez[d] + [None, None, None])
    schrijf_tabel(ws, 11, ["Dept", "Min E", "Min L", "Min N", "Cycl E", "Cycl L", "Cycl N"], rows)
    # onafgeronde vraag van case C (kolommen K-M), basis voor eenmaal afronden
    schrijf_tabel(ws, 11, ["Dept", "Vraag C E", "Vraag C L", "Vraag C N", "Gem. vraag E", "Gem. vraag L", "Gem. vraag N"],
                  [[d] + vraag_c[d] + vraag_gem[d] for d in DEPTS], kolom=11)
    ws["A16"] = ("Min = case C: de VRAAG die het maandrooster moet dekken (tekort wordt zwaar bestraft) = ROUNDUP(vraag C). "
                 "Vraag C (L-N) = onafgeronde vraag op de piekdag (C_Dept_X_9h); Gem. vraag (O-Q) = gemiddelde vraag (service level 50%) op de piekdag, enkel voor E8. Cycl = FORMULE, enkel voor de staffing (roosterlijnen): "
                 "eenmaal_afronden = 1 -> AFRONDEN.NAAR.BOVEN(vraag C x (1 + buffer)), één keer afronden; "
                 "= 0 -> AFRONDEN.NAAR.BOVEN(min x (1 + buffer)) zoals case D (dubbel afgerond). "
                 "In het maandrooster telt elke verpleegkundige boven het minimum als overbezetting (buffer_rooster = 0, feedback prof).")

    ws["A18"] = "Overige parameters"
    ws["A18"].font = VET
    par = [
        ["buffer", buffer, "Case D: beschikbaarheidsbuffer"],
        ["eenmaal_afronden", 1, "1 = één keer afronden: eis D = ROUNDUP(onafgeronde vraag C x (1 + buffer)). "
                                "0 = oude aanpak case D: ROUNDUP(ROUNDUP(vraag C) x (1 + buffer)), dubbel afgerond (144 lijnen)"],
        ["t1_min_rooster", 1, "Case (hoofdstuk 5): minstens 1 type-1 verpleegkundige per dienst en per dag (minimum in het maandrooster)"],
        ["t1_min_cyclisch", None, "Case D: FORMULE = 1 x (1 + buffer) naar boven afgerond = 2 type-1 per dienst in het cyclische rooster"],
        ["dagen_op", 5, "Case D, beleid S1: 5 dagen op / 2 af (voorkeur Annabelle + aanbeveling memo 2)"],
        ["identiek_weekend", 0, "Case D, beleid S1: geen identiek-weekend-regel"],
        ["horizon_dagen", 28, "Tabel 9.20: voorkeurmatrix over 28 dagen (4 weken)"],
        ["max_werkdagen_week", 6, "Case E 6.2: maximaal 6 werkdagen per week"],
        ["max_opeenvolgend", 6, "Template-code prof (Constraints-bestand): maximaal 6 opeenvolgende werkdagen, ook over de weekgrens en over de start van de maand (vorige week volgens het cyclische rooster)"],
        ["uren_per_fte_week", 40, "Voltijds = 40 betaalde uren per week"],
        ["weken_per_jaar", 52, "Zoals in case D"],
        ["weekendfactor", 1.35, "Tabel 9.16: elk weekendloon = 1,35 x het weekloon (voor alle diensten en types)"],
        ["factor_6u", None, "FORMULE = betaalde uren Late / betaalde uren Early = 6/8 (eigen aanname uit case D: 6u-dienst = 6/8 van het 9u-loon)"],
        ["loon_late9u_T1", None, "Tabel 9.16: Late 9-hr shift, type 1, weekdag"],
        ["loon_late9u_T2", None, "Tabel 9.16: Late 9-hr shift, type 2, weekdag"],
    ]
    rij = schrijf_tabel(ws, 19, ["Parameter", "Waarde", "Uitleg / bron"], par)
    prow = {ws.cell(rr, 1).value: rr for rr in range(20, 20 + len(par))}
    ref = {k: f"$B${v}" for k, v in prow.items()}

    # --- formules: FTE per lijn, cyclische bezetting, t1_min_cyclisch, factor_6u
    for i in range(3):
        ws.cell(5 + i, 7, f"=F{5 + i}*{ref['dagen_op']}/{ref['uren_per_fte_week']}")
    for i in range(4):
        for k, kol in enumerate("BCD"):
            raw = "LMN"[k]                                 # onafgeronde vraag C in kolom L-N
            ws.cell(12 + i, 5 + k, f"=ROUNDUP(IF({ref['eenmaal_afronden']}=1,{raw}{12 + i},{kol}{12 + i})"
                                   f"*(1+{ref['buffer']}),0)")
    ws[ref["t1_min_cyclisch"].replace("$", "")] = f"=ROUNDUP({ref['t1_min_rooster']}*(1+{ref['buffer']}),0)"
    ws[ref["factor_6u"].replace("$", "")] = "=F6/F5"

    ws.cell(rij, 1, "Loon per dienst (EUR), tabel 9.16; weekend = weekloon x weekendfactor; Late 6u = Late 9u x factor_6u (formules)").font = VET
    w = ex["Exhibit 4"]
    r = zoek_rij(w, "Table 9.16")
    loon = {}
    for rr in range(r + 1, r + 20):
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
    for k in ("loon_late9u_T1", "loon_late9u_T2", "weekendfactor"):
        ws[ref[k].replace("$", "")].font = BLAUW
    # controle: klopt de weekendfactor 1,35 voor ELKE dienst in tabel 9.16?
    for (typ, naam), (wk, we) in loon.items():
        assert abs(we - 1.35 * wk) < 1e-6, f"weekendfactor klopt niet voor {typ} {naam}"
    lrows = []
    for typ in (1, 2):
        lrows.append([f"T{typ}_E", loon[(typ, "Early")][0], None])
        lrows.append([f"T{typ}_L", None, None])
        lrows.append([f"T{typ}_N", loon[(typ, "Night")][0], None])
    r0 = rij + 1
    rij = schrijf_tabel(ws, r0, ["Type_dienst", "Weekdag", "Weekend"], lrows)
    for i, (naam, _, _) in enumerate(lrows):
        rr = r0 + 1 + i
        if naam.endswith("_L"):
            ws.cell(rr, 2).value = f"={ref['loon_late9u_T' + naam[1]]}*{ref['factor_6u']}"
        ws.cell(rr, 3, f"=B{rr}*{ref['weekendfactor']}")

    ws.cell(rij, 1, "Budget 2026 (case B, 60% service level)").font = VET
    schrijf_tabel(ws, rij + 1, ["Dept", "Budget (EUR)"], [[d, budget[d]] for d in DEPTS])
    for rr in range(19, 34):
        if ws.cell(rr, 1).value in ("t1_min_rooster", "horizon_dagen", "eenmaal_afronden"):
            ws.cell(rr, 2).fill = GEEL
    breedtes(ws, [18, 12, 10, 10, 10, 12, 12, 4, 60])

    # ======================================================================
    # In_Parameters (deel 2): strafkosten van de kwaliteitsmaatstaven (tabel 9.18)
    # ======================================================================
    # zelfde blad In_Parameters, onder de algemene parameters
    R0 = ws.max_row + 3
    ws.cell(R0, 1, "Strafkosten (gewichten) van de kwaliteitsmaatstaven van het maandrooster  -  AANPASBAAR").font = TITEL
    ws.cell(R0 + 1, 1).value = ("Bron: tabel 9.18 (Nurse scheduling objectives and penalty costs, exhibit 5). Enkel 'Comply with the cyclical "
                "roster' staat er als 'To be decided': die waarde kiezen we zelf (geel).")
    gew = [
        ["W_tekort", 100, "per ontbrekende verpleegkundige onder het MINIMUM (case C) en per ontbrekende type-1",
         "Tabel 9.18: 'Satisfy the minimum coverage requirements' = 100."],
        ["W_voorkeur", 1, "per aversiepunt (tabel 9.20: 1 = sterk gewenst, 5 = onverschillig, 9 = sterke aversie)",
         "Tabel 9.18: 'Comply with nurses' wishes and requests' = range 1 to 9, dus de aversiescore zelf telt (gewicht 1)."],
        ["W_overbezetting", 20, "per verpleegkundige BOVEN de bovengrens = minimum x (1 + buffer_rooster); met buffer_rooster = 0 is dat BOVEN HET MINIMUM",
         "Tabel 9.18: 'Minimize the surplus number of nurses' = 20. Feedback prof: in case E geen buffer meer, enkel de vraag dekken; een veranderende vraag test je met een gevoeligheidsanalyse (blad E8)."],
        ["W_cyclisch", 1, "per dag waarop het maandrooster afwijkt van het cyclische rooster",
         "Tabel 9.18: 'To be decided'. Eigen keuze 1: de scheduler is 'only slightly interested', dus even zwaar als 1 aversiepunt. E6 test 0 en 5."],
        ["W_eerlijkheid", 5, "per 8 uur (1 dienst-equivalent) afwijking van de doeluren = tewerkstelling x 160 u per 4 weken, enkel verminderd als de gevraagde vrije dagen (100) meer zijn dan de normale vrije dagen (= vakantie)",
         "Tabel 9.18: 'Fairness' = 5 (per dienst afwijking van het aantal diensten volgens tewerkstelling)."],
    ]
    rij = schrijf_tabel(ws, R0 + 3, ["Gewicht", "Waarde", "Eenheid", "Waarom deze waarde?"], gew)
    for rr in range(R0 + 4, R0 + 9):
        ws.cell(rr, 2).fill = GEEL
    ws.cell(rij, 1, "Parameters van de toewijzingsprocedure van Giano (sectie 6.4)").font = VET
    gia = [
        ["P_kan_niet", 10, "verpleegkundige kan/mag die dienst of dagen niet (contract)", "Waarde uit de case (e.g. 10)"],
        ["P_geen_voorkeur", 5, "verpleegkundige heeft een uitgesproken voorkeur voor een ANDERE dienst", "Waarde uit de case (e.g. 5)"],
        ["P_dag", 1, "per ongewenste werkdag in het patroon, of per gewenste werkdag die ontbreekt", "'small penalty' -> 1"],
        ["drempel", 10, "niet toewijzen als score >= drempel", "Zo kan iemand die het niet MAG nooit toegewezen worden"],
        ["P_substitutie", 3, "(enkel ILP-benchmark) type 1 op een type-2-lijn", "Type 1 kan type-2-werk doen maar is duurder"],
        ["voorkeur_nieuw", 5, "aversiescore van nieuw aangeworven verpleegkundigen voor elke dienst/dag", "Case 6.4: 'all equal and indifferent (5)'"],
    ]
    rij = schrijf_tabel(ws, rij + 1, ["Parameter", "Waarde", "Betekenis", "Waarom?"], gia)
    # Parameters die na de feedback van de prof (memo 2 + les meta-heuristieken) zijn toegevoegd
    ws.cell(rij, 1, "Parameters na feedback prof (geen buffer, kost, floating, solver, meta-heuristiek, gewichtensweep)").font = VET
    fb = [
        ["buffer_rooster", 0, "buffer BOVEN het minimum die in het maandrooster niet als overbezetting telt",
         "Feedback: case E zonder buffer (enkel de vraag dekken). 0,25 = onze oude aanpak (cyclische eis case D gratis)."],
        ["herorient_diensten", 3, "aantal inwerkdiensten bij een definitieve overplaatsing",
         "Eigen keuze: 3 diensten van 8 uur. Eenmalige kost = diensten × 8 u × (productiviteitsverlies plus begeleiding)."],
        ["herorient_productiviteit", 0.5, "productiviteit tijdens inwerkdiensten na definitieve overplaatsing",
         "Gnanlet & Gilland (2014), European Journal of Operational Research 238(1), 254-269, doi:10.1016/j.ejor.2014.03.033."],
        ["herorient_begeleiding", 0.25, "fractie van een inwerkdienst besteed door een vaste type-1-collega aan begeleiding",
         "Eigen keuze: 25% van elke inwerkdienst wordt begeleid tegen het basisuurloon van type 1."],
        ["float_productiviteit", 0.75, "productiviteit bij één dienst in een andere afdeling (case F)",
         "Logica voor case F: nog niet actief in E8/E9, omdat er zonder nieuwe floating-logica geen diensten buiten het eigen departement worden berekend."],
        ["max_floating", 0.02, "maximaal aandeel van alle verpleegkundigen in de floating pool",
         "Feedback: floating nurses enkel minimaal, plafond ongeveer 2% (voorbeeld Brussels Airlines)."],
        ["overuren_factor", 1, "loon van een uur boven de doeluren t.o.v. het basisuurloon",
         "Eigen aanname: overuren aan het gewone uurloon (geen toeslag); zet 1,5 voor een overurentoeslag van 50%."],
        ["mip_gap", 0.005, "relatieve tolerantie van het ILP (0,005 = 0,5% van het optimum)",
         "Feedback: tolerance gap 0,2 à 0,5 (gelezen als procent). Bespaart rekentijd, kost hoogstens 0,5% kwaliteit."],
        ["ilp_tijdslimiet", 0, "seconden per ILP (0 = GEEN tijdslimiet)", "Geen limiet: elk ILP stopt pas als het bewezen binnen mip_gap ligt, zodat elke run dezelfde (juiste) roosters geeft. Een getal > 0 zet een veiligheidsgrens (E8-E10 hoogstens 30 s)."],
        ["sa_iteraties", 2000000, "aantal stappen van simulated annealing per departement", "Genoeg om de temperatuur rustig af te koelen (zie Keuzes)."],
        ["sa_T0", 20, "starttemperatuur simulated annealing", "Bij de start wordt een verslechtering van 20 strafpunten nog in ~37% van de gevallen aanvaard (diversificatie)."],
        ["sa_Teind", 0.05, "eindtemperatuur simulated annealing", "Op het einde worden bijna enkel verbeteringen aanvaard (intensificatie)."],
        ["sweep_runs", 500, "aantal roosters in de gewichtensweep (E7)", "Feedback: veel oplossingen genereren (tot ~1000). Met --sweep 1000 op de opdrachtregel draai je er 1000 (ongeveer dubbel zo lang)."],
        ["sweep_dept", "A", "departement(en) voor de gewichtensweep", "A = pilot (sectie 6) en het departement met de meeste aanwervingen."],
    ]
    schrijf_tabel(ws, rij + 1, ["Parameter", "Waarde", "Betekenis", "Waarom?"], fb)
    for rr in range(rij + 2, rij + 2 + len(fb)):
        ws.cell(rr, 2).fill = GEEL
    breedtes(ws, [18, 12, 12, 12, 12, 12, 12, 4, 60, 4, 8, 11, 11, 11, 12, 12, 12])
    # Notities van de groep (uit hun versie van Case_E.xlsx) behouden
    for rr in range(1, ws.max_row + 1):
        if ws.cell(rr, 1).value == "W_cyclisch":
            ws.cell(rr, 10, "sensitiviteitsanalyse")
        if ws.cell(rr, 1).value == "P_dag":
            ws.cell(rr, 11, '"')

    # ======================================================================
    # Per departement: verpleegkundigen (tabel 9.17) en voorkeuren (tabel 9.20)
    # ======================================================================
    # Blad 'gegeven' (zoals in de versie van de groep): links de verpleegkundigen
    # (kolom A-M), rechts vanaf kolom P de voorkeurmatrix, op dezelfde rijen.
    wsv = wb.create_sheet("gegeven")
    wsv["A1"] = ("Verpleegkundigen per departement (tabel 9.17) + vertaling van de stipulaties naar modelvlaggen "
                 "(kolommen G-M, aanpasbaar). Eén blok per departement: A, B, C, D.")
    wsv["A1"].font = TITEL
    wsp = wsv
    PK = 16                                       # voorkeuren starten in kolom P
    wsp.cell(1, PK, "Voorkeurmatrix (tabel 9.20) per departement: aversiekost per dag (1-28) en dienst E/D/L/N/F. "
                    "100 = verlof (altijd toegekend). Kolom D (Day) wordt niet gebruikt: het nieuwe systeem heeft E/L/N.").font = TITEL
    rv, rp = 3, 3
    for d in DEPTS:
        ch = ex[f"Department {d} - Nurse Char."]
        pr = ex[f"Department {d} - Preferences"]
        ws = wsv
        rp = rv                                   # voorkeurblok naast het verpleegkundigenblok
        ws.cell(rv, 1, f"Departement {d}").font = TITEL
        kop = ["ID", "Type", "Tewerkstelling", "Stipulatie (origineel)", "Huidig cyclisch rooster (12u, wk1: dag1 S1..dag7 S2)", "",
               "kan_E", "kan_L", "kan_N", "geen_weekend", "voorkeur_dienst", "dagen_vrij", "dagen_werk"]
        rows = []
        oud_req = None
        for r in ch.iter_rows(min_row=1, values_only=True):
            if r[0] and str(r[0]).startswith("30"):
                st = vertaal_stipulatie(r[17])
                oud = "".join("1" if v == 1 else "." for v in r[1:15])
                rows.append([r[0], r[16], r[15], (r[17] or "").strip(), oud, "",
                             st["kan_E"], st["kan_L"], st["kan_N"], st["geen_weekend"], st["voorkeur_dienst"],
                             st["dagen_vrij"], st["dagen_werk"]])
            if r[0] == "Overall cyclical coverage requirements":
                oud_req = list(r[1:15])
        rij = schrijf_tabel(ws, rv + 1, kop, rows)
        ws.cell(rij, 1, "Oude cyclische bezettingseis (12u-systeem, S1 = nacht 18-06, S2 = dag 06-18), dag1 S1 .. dag7 S2:").font = VET
        for j, v in enumerate(oud_req):
            ws.cell(rij + 1, 1 + j, v).font = BLAUW
        rv = rij + 4
        breedtes(ws, [10, 6, 13, 45, 18, 2, 7, 7, 7, 12, 14, 12, 12])

        ws = wsp
        ws.cell(rp, PK, f"Departement {d}").font = TITEL
        kop = ["ID"] + [f"d{dd}_{s}" for dd in range(1, 29) for s in "EDLNF"] + ["Tewerkstelling", "Type"]
        for j, k in enumerate(kop):
            c = ws.cell(rp + 1, PK + j, k)
            c.font = VET
            c.fill = KOP
        i = rp + 2
        for r in pr.iter_rows(min_row=1, values_only=True):
            if r[0] and str(r[0]).startswith("30"):
                for j, v in enumerate(r[:143]):
                    ws.cell(i, PK + j, v)
                i += 1
        assert i <= rv, "voorkeurblok mag niet onder het volgende departement lopen"

    # Volgorde: In_-bladen vooraan na eventuele Overzicht/Keuzes
    wb.calculation.fullCalcOnLoad = True   # Excel rekent alle formules uit bij openen
    wb.save(DOEL)
    print("Input-bladen geschreven naar", DOEL)


if __name__ == "__main__":
    main()
