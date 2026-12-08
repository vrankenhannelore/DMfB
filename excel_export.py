# -*- coding: utf-8 -*-
"""
excel_export.py  -  schrijft alle resultaten van case_e.py naar Case_E.xlsx
=========================================================================
De input-bladen ('In_...' en 'gegeven') blijven ongewijzigd; alle andere bladen
worden opnieuw aangemaakt. Teksten van 'Overzicht' en 'Keuzes_en_motivatie'
staan hier, zodat de cijfers erin altijd overeenkomen met de laatste run.
maak_grafieken() maakt daarnaast PNG-grafieken (Engels, voor het rapport).
"""
import os

import numpy as np
import openpyxl
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from case_e import DAGNAAM, DEPTS, F, METHODEN, OPT, SWEEP_BEREIK, patroon_dagen

VET = Font(bold=True)
TITEL = Font(bold=True, size=14)
SUB = Font(bold=True, size=12, color="1F4E99")
KOP = PatternFill("solid", fgColor="D9E1F2")
KLEUR = {0: PatternFill("solid", fgColor="FFF2CC"),     # E  geel
         1: PatternFill("solid", fgColor="F8CBAD"),     # L  oranje
         2: PatternFill("solid", fgColor="BDD7EE"),     # N  blauw
         3: None}
VERLOF = PatternFill("solid", fgColor="D9D9D9")
ROOD = PatternFill("solid", fgColor="FF9999")
GROEN = PatternFill("solid", fgColor="C6EFCE")
ORANJE = PatternFill("solid", fgColor="FFD966")
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center")
DUN = Side(style="thin", color="BFBFBF")
RAND = Border(left=DUN, right=DUN, top=DUN, bottom=DUN)

M_CYC, M_VERT, M_AUTO, M_SA, M_ILP, M_ZA = METHODEN
METHODE_KORT = {M_CYC: "Cyclisch D (+verlof)", M_VERT: "Verticaal (manueel)", M_AUTO: "Automatisch (heuristiek)",
                M_SA: "Simulated annealing", M_ILP: "Exact ILP", M_ZA: "Autom. zonder aanwerving"}
BLAUW_LICHT, BLAUW, ORANJE_HEX = "9DC8F7", "257DE0", "F47230"


# ----------------------------------------------------------------------------
def pool_kost(I, pool):
    """Zelfde vierwekelijkse loonberekening als case_e.pool_kost."""
    H = int(I["horizon_dagen"])
    return float(sum(n["rate"] * I["uren_per_fte_week"] * H / 7
                     * I["loon"][(n["type"], 0)][0] / I["betaalde_uren"][0]
                     for n in pool))


def tabel(ws, rij, kop, rijen, kolom=1, fmt=None):
    for j, k in enumerate(kop):
        c = ws.cell(rij, kolom + j, k)
        c.font = VET
        c.fill = KOP
        c.alignment = Alignment(wrap_text=True, vertical="center")
        c.border = RAND
    for i, r in enumerate(rijen, start=1):
        for j, v in enumerate(r):
            if isinstance(v, (np.integer, np.bool_)):
                v = int(v)
            elif isinstance(v, (np.floating,)):
                v = float(v)
            c = ws.cell(rij + i, kolom + j, v)
            c.border = RAND
            if fmt and j < len(fmt) and fmt[j]:
                c.number_format = fmt[j]
    return rij + len(rijen) + 2


def breedtes(ws, w):
    for i, b in enumerate(w, start=1):
        ws.column_dimensions[get_column_letter(i)].width = b


def tekst(ws, rij, t, font=None, kolommen=10, hoogte=None):
    c = ws.cell(rij, 1, t)
    if font:
        c.font = font
    c.alignment = WRAP
    if kolommen > 1:
        ws.merge_cells(start_row=rij, start_column=1, end_row=rij, end_column=kolommen)
    if hoogte:
        ws.row_dimensions[rij].height = hoogte
    return rij + 1


def patroon_str(p):
    dg = patroon_dagen(p)
    return " ".join(DAGNAAM[w] if w in dg else "--" for w in range(7))


def eur(x):
    return f"{x:,.0f}".replace(",", ".")


def kies_aanbevolen(V, d):
    return M_ILP if (d, M_ILP) in V else M_AUTO


# ----------------------------------------------------------------------------
def schrijf_excel(res, pad):
    I = res["I"]
    wb = openpyxl.load_workbook(pad)
    # Zonder gewichtensweep (--geen-sweep) blijft het E7-blad van de vorige run staan (E7 hangt enkel af van de
    # staffing en de roosters van departement A, niet van E8-E10), samen met zijn conclusie in Overzicht.
    behoud_e7 = not res.get("sweep") and "E7_Afwegingen" in wb.sheetnames
    if behoud_e7 and "Overzicht" in wb.sheetnames:
        for row in wb["Overzicht"].iter_rows(values_only=True):
            v = row[0]
            if isinstance(v, str) and v.startswith("• Afwegingen (E7"):
                res["e7_oud"] = v[2:] + " [E7 uit de vorige run met gewichtensweep]"
    for naam in list(wb.sheetnames):
        if not (naam.startswith("In_") or naam == "gegeven" or (behoud_e7 and naam == "E7_Afwegingen")):
            del wb[naam]
    # Case D-referentie uit het herkomstblad (ter controle van E1)
    ref_d = {}
    if "In_Herkomst_ABCD" in wb.sheetnames:
        hk = wb["In_Herkomst_ABCD"]
        for r in range(1, hk.max_row + 1):
            if hk.cell(r, 1).value in DEPTS and isinstance(hk.cell(r, 6).value, (int, float)) and hk.cell(r, 5).value \
                    and isinstance(hk.cell(r, 2).value, (int, float)) and hk.cell(r, 2).value > 20:
                ref_d[hk.cell(r, 1).value] = [hk.cell(r, k).value for k in range(2, 7)]
    I["ctrl_ok"] = all(ref_d.get(d, [None] * 5)[0] == res["D"][d]["n"]
                       and abs((ref_d.get(d, [0] * 5)[3] or 0) - res["D"][d]["weekkost"]) < 1 for d in DEPTS)

    V = res["verg"]
    # ---- celverwijzingen voor de Excel-formules ---------------------------
    alg = wb["In_Parameters"]

    def alg_rij(label, kolom=1):
        for rr in range(1, alg.max_row + 1):
            if alg.cell(rr, kolom).value == label:
                return rr
        return None
    r_code = alg_rij("Code")
    UREN = {s: f"In_Parameters!$F${r_code + 1 + s}" for s in (0, 1, 2)}
    FTE = {s: f"In_Parameters!$G${r_code + 1 + s}" for s in (0, 1, 2)}
    WEKEN = f"In_Parameters!$B${alg_rij('weken_per_jaar')}" if alg_rij("weken_per_jaar") else "52"
    r_bud = [rr for rr in range(1, alg.max_row + 1) if alg.cell(rr, 1).value == "Dept"][-1]
    BUDGET = {alg.cell(r_bud + 1 + i, 1).value: f"In_Parameters!$B${r_bud + 1 + i}" for i in range(4)}
    GEW = {alg.cell(rr, 1).value: f"In_Parameters!$B${rr}" for rr in range(1, alg.max_row + 1)
           if isinstance(alg.cell(rr, 1).value, str) and alg.cell(rr, 1).value.startswith("W_")}
    E5_METH = (M_CYC, M_VERT, M_AUTO, M_SA, M_ILP, M_ZA)
    E5RIJ, rr = {}, 4
    for d in DEPTS:
        for m in E5_METH:
            if (d, m) in V:
                E5RIJ[(d, m)] = rr
                rr += 1
    # E5-kolommen (naam -> letter) zodat formules leesbaar blijven
    E5KOL = ["Dept", "Methode", "Totale strafkost", "% boven ILP", "Tekort (onder min.)", "Tekort type 1",
             "Diensten met tekort", "Overbezetting (boven min.)", "Bezettingsgraad (uren t.o.v. min.)",
             "Som aversie", "Gem. aversie per verpl.-dag", "Verpl.-tevredenheid (som 5 - aversie)",
             "Eerlijkheid (dienst-equiv.)", "Max. afwijking doeluren (u)", "Onbenutte uren",
             "AFSTAND tot cyclisch D (% cellen)", "Afwijkende cellen", "w.v. extra werkdag", "w.v. geschrapte werkdag",
             "w.v. andere dienst", "Verpl. zonder afwijking", "Afstand bezetting (%)", "Aantal diensten",
             "Contractloon 4 w (incl. verlof)", "Premies 4 w", "Overuren 4 w", "Personeelskost 4 w",
             "Personeelskost jaar", "Budget case B", "% van budget", "w.v. onbenutte uren (EUR, 4 w)",
             "Oude maatstaf: loon gewerkte diensten 4 w", "Rekentijd (s)", "Info"]
    KL = {k: get_column_letter(j + 1) for j, k in enumerate(E5KOL)}

    # ======================================================================
    # Overzicht
    # ======================================================================
    ws = wb.create_sheet("Overzicht", 0)
    breedtes(ws, [30, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14])
    r = tekst(ws, 1, "CASE E  -  Shift Scheduling (tactische fase)  -  M.-Mathilde ziekenhuis", TITEL)
    r = tekst(ws, r, "Opgelost in Python (case_e.py). Alle inputs uit case A-D staan in de bladen 'In_...' en 'gegeven'; "
                     "elke keuze staat met motivatie in 'Keuzes_en_motivatie'. Versie na de feedback van de prof "
                     "(memo 2 + les meta-heuristieken): geen buffer in het maandrooster, realistische kost, afstand tot "
                     "het cyclische rooster, simulated annealing, gewichtensweep en vraaggevoeligheid.", hoogte=45)
    r += 1
    if I.get("waarschuwingen"):
        r = tekst(ws, r, "Waarschuwingen bij het inlezen (het model heeft deze zelf opgevangen)", SUB)
        for w in I["waarschuwingen"]:
            r = tekst(ws, r, "! " + w, hoogte=30)
        r += 1
    r = tekst(ws, r, "De vraag van Annabelle (hoofdstuk 6)", SUB)
    r = tekst(ws, r, "1) Ligt het slechte maandrooster aan de staffing (cyclisch rooster) of aan de manier van roosteren? "
                     "2) Hoe koppelen we de echte verpleegkundigen aan de nieuwe, anonieme roosterlijnen van case D (Giano)? "
                     "3) Doet een geautomatiseerde roostermethode beter dan de manuele verticale methode? "
                     "Extra (prof): welke afweging tussen kost, patiënt- en verpleegkundigentevredenheid, en hoe ver "
                     "wijkt het rooster af van het cyclische rooster?", hoogte=60)
    r += 1
    r = tekst(ws, r, "Stappenplan en bladen", SUB)
    stappen = [
        ["In_Herkomst_ABCD", "Wat nemen we over uit case A, B, C en D (met bron)"],
        ["In_Parameters", "Parameters, diensten, bezetting, lonen, budget, strafkosten tabel 9.18, Giano en (onderaan) de nieuwe parameters na feedback; geel = aanpasbaar"],
        ["gegeven", "Per departement de verpleegkundigen (tabel 9.17) en rechts (vanaf kolom P) de voorkeurmatrix (tabel 9.20)"],
        ["E0_Oud_rooster", "Analyse van het huidige 12u-cyclisch rooster"],
        ["E1_E2_Lijnen_en_budget", "Stap 0 Giano: roosterlijnen uit case D (S1) en het FTE-budget"],
        ["E3_Toewijzing", "Stap 1-3 Giano + stap 2b overplaatsing tussen departementen; floating pool (plafond 2%)"],
        ["E4_Roosters", "Maandroosters (28 dagen): exact ILP, simulated annealing, automatisch en manueel verticaal"],
        ["E5_E6_Vergelijking", "E5: alle maatstaven per methode, incl. afstand tot cyclisch D en realistische kost; E6: enkele gewichtensets"],
        ["E7_Afwegingen", "Gewichtensweep: veel roosters, trade-off-grafieken, prijs van een tevredenheidspunt, alternatieven"],
        ["E8_Vraaggevoeligheid", "Wat als de vraag of de afwezigheid verandert (geen buffer in het rooster)?"],
        ["E9_Buffer_en_verlof", "Is 25% buffer nodig? Buffer 0-50% (nieuwe lijnen, Giano, ILP-rooster) en verlof altijd toegekend of weigerbaar"],
        ["E10_Gevoeligheid", "Gevoeligheid van eigen keuzes: drempel van Giano (= F + H), strafkosten voor wensen, minimum type 1 per dienst"],
        ["Case_E_inleverbestand.xlsx", "Apart bestand: het invulbestand van de cursus met onze cyclische roosters, voorkeuren, regels en maandroosters (exact ILP)"],
    ]
    r = tabel(ws, r, ["Blad", "Inhoud"], stappen)
    for rr in range(r - len(stappen) - 1, r - 1):
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=10)

    r = tekst(ws, r, "Kernresultaten per departement (maandrooster = exact ILP, tenzij anders vermeld)", SUB)
    rijen = []
    for d in DEPTS:
        t = res["toew"][d]
        nieuw = [n for n in t["actief"] if n["nieuw"]]
        ma = kies_aanbevolen(V, d)
        ev, ea, es, ei = V[(d, M_VERT)], V[(d, M_AUTO)], V[(d, M_SA)], V[(d, ma)]
        rijen.append([d, res["D"][d]["n"], sum(c["fte"] for c in t["comps"]), sum(n["rate"] for n in res["I"]["verpl"][d]),
                      len(t["in_"]), len(t["uit"]), len(nieuw), sum(n["rate"] for n in nieuw), len(t["pool"]),
                      ev["totaal"], ea["totaal"], es["totaal"], ei["totaal"],
                      ei["tekort"] + ei["tekort_t1"], ei["afstand_pct"], ei["uren_onbenut"],
                      ei["kost"] * 13, ei["kost"] * 13 / I["budget"][d] if I["budget"].get(d) else None])
    r = tabel(ws, r, ["Dept", "Lijnen case D", "FTE-budget", "FTE eigen staf", "Overgeplaatst IN", "Overgeplaatst UIT",
                      "Aanwervingen (#)", "Aanwervingen (FTE)", "Floating pool",
                      "Strafkost verticaal", "Strafkost automatisch", "Strafkost SA", "Strafkost ILP",
                      "Tekorten ILP", "Afstand tot cyclisch D", "Onbenutte uren (4 w)", "Personeelskost jaar", "% budget"],
              rijen, fmt=[None, "0", "0.00", "0.00", "0", "0", "0", "0.00", "0", "#,##0", "#,##0", "#,##0", "#,##0", "0",
                          "0.0%", "#,##0", "#,##0", "0.0%"])
    ws.row_dimensions[r - len(rijen) - 2].height = 45
    for i, d in enumerate(DEPTS):
        rr = r - len(rijen) - 1 + i
        e5 = lambda m, k: f"E5_E6_Vergelijking!{KL[k]}{E5RIJ[(d, m)]}"
        ws.cell(rr, 10, f"={e5(M_VERT, 'Totale strafkost')}")
        ws.cell(rr, 11, f"={e5(M_AUTO, 'Totale strafkost')}")
        ws.cell(rr, 12, f"={e5(M_SA, 'Totale strafkost')}")
        ma = kies_aanbevolen(V, d)
        ws.cell(rr, 13, f"={e5(ma, 'Totale strafkost')}")
        ws.cell(rr, 17, f"={e5(ma, 'Personeelskost jaar')}")
        ws.cell(rr, 18, f"={e5(ma, '% van budget')}")

    r = tekst(ws, r, "Conclusies", SUB)
    for c in conclusies(res):
        r = tekst(ws, r, "• " + c, hoogte=max(30, 15 * (len(c) // 120 + 1)))
    r += 1
    r = tekst(ws, r, "Hoe opnieuw draaien?", SUB)
    r = tekst(ws, r, "pip install numpy openpyxl \"pulp==2.9.0\" highspy matplotlib   ->   python case_e.py "
                     "(python case_e.py --snel voor een korte test, --sweep 1000 voor de volledige gewichtensweep). "
                     "Wijzig gewichten of parameters in de gele cellen van In_Parameters en draai case_e.py opnieuw. "
                     "bouw_inputs.py is enkel nodig als de bronbestanden veranderen. "
                     f"Laatste run: {res['rekentijd']:.0f} seconden.", hoogte=60)

    # ======================================================================
    # Keuzes en motivatie
    # ======================================================================
    ws = wb.create_sheet("Keuzes_en_motivatie", 1)
    ws["A1"] = "Alle modelkeuzes en waarom (in volgorde van het stappenplan). Nieuw na feedback prof = gemarkeerd met [feedback]."
    ws["A1"].font = TITEL
    tabel(ws, 3, ["#", "Onderdeel", "Keuze", "Waarom", "Alternatief / gevolg"], keuzes(res))
    breedtes(ws, [4, 18, 55, 70, 50])
    for row in ws.iter_rows(min_row=4):
        for c in row:
            c.alignment = WRAP

    # ======================================================================
    # E0 Oud rooster
    # ======================================================================
    ws = wb.create_sheet("E0_Oud_rooster")
    ws["A1"] = "E0  -  Huidig cyclisch rooster (12u: S1 = nacht 18-06, S2 = dag 06-18) t.o.v. de cyclische bezettingseis (tabel 9.17)"
    ws["A1"].font = TITEL
    r = 3
    kop = ["Dept", "Rij"] + [f"{DAGNAAM[k // 2]} {'S1' if k % 2 == 0 else 'S2'}" for k in range(14)] + ["Boven", "Gelijk", "Onder"]
    for d in DEPTS:
        o = res["oud"][d]
        rows = [[d, "Ingepland"] + o["gepland"] + [o["boven"], o["gelijk"], o["onder"]],
                [d, "Cyclische eis"] + o["eis"] + ["", "", ""],
                [d, "Verschil"] + [g - e for g, e in zip(o["gepland"], o["eis"])] + ["", "", ""],
                [d, "Waarvan type 1"] + o["t1"] + ["", "", ""]]
        r0 = r
        r = tabel(ws, r, kop, rows)
        for k in range(14):
            c = ws.cell(r0 + 3, 3 + k)
            c.fill = ROOD if c.value < 0 else (GROEN if c.value == 0 else ORANJE)
            kl = get_column_letter(3 + k)
            c.value = f"={kl}{r0 + 1}-{kl}{r0 + 2}"
        bereik = f"C{r0 + 3}:P{r0 + 3}"
        ws.cell(r0 + 1, 17, f'=COUNTIF({bereik},">0")')
        ws.cell(r0 + 1, 18, f'=COUNTIF({bereik},0)')
        ws.cell(r0 + 1, 19, f'=COUNTIF({bereik},"<0")')
    r = tekst(ws, r, "Lezing: oranje = meer verpleegkundigen dan nodig, groen = precies de eis, rood = te weinig. "
                     "De bezetting in het huidige cyclische rooster volgt de eis niet (sectie 6.3).", kolommen=19, hoogte=30)
    breedtes(ws, [6, 14] + [7] * 14 + [8, 8, 8])

    # ======================================================================
    # E1/E2 budget
    # ======================================================================
    ws = wb.create_sheet("E1_E2_Lijnen_en_budget")
    for rr, t in [(5, "evt sensitiviteitsanalyse doen voor de volgorde maar nu wel valid argument"),
                  (6, "Eerst type 1: type-1-verpleegkundigen zijn schaars en mogen ook type-2-plaatsen innemen. Vul je eerst type 2, dan “verbruik” je soms type 1’s op plaatsen die type 2 ook kan, en blijven type-1-lijnen leeg. Die kan je alleen met dure aanwervingen vullen, want een type 2 mag geen type-1-plaats nemen."),
                  (7, "Dan Night, Early, Late: nachten zijn het moeilijkst te vullen. Veel verpleegkundigen hebben “No nights” of verkiezen dag. Door ze eerst te vullen, kies je uit de grootste groep kandidaten die wél nachten willen. Dat is dezelfde logica als de verticale methode van de case, die ook met de nachten begint. Late (6u, 0,75 FTE) is het makkelijkst en komt laatst."),
                  (8, "Dan de startdag: dat is alleen om de volgorde vast en reproduceerbaar te maken.")]:
        ws.cell(rr, 12, t)
    r = 1
    ws.cell(r, 1, "E2  -  Stap 0 van Giano: FTE-budget per vaardigheidstype x roosterlijn x dienst, en hoe het gevuld werd").font = TITEL
    r += 2
    for d in DEPTS:
        t = res["toew"][d]
        r = tekst(ws, r, f"Departement {d}", SUB)
        rows = []
        for c in t["comps"]:
            leden = [n for n in t["actief"] if n["comp"] is c]
            rows.append([c["t"], OPT[c["s"]], patroon_str(c["p"]), c["lijnen"], c["fte"],
                         sum(n["rate"] for n in leden if n["stap"] == 1),
                         sum(n["rate"] for n in leden if n["stap"] == 2),
                         sum(n["rate"] for n in leden if n["stap"] == "2b"),
                         sum(n["rate"] for n in leden if n["stap"] == 3),
                         -c["rest"], ", ".join(n["id"] for n in leden)])
        r0 = r
        r = tabel(ws, r, ["Type", "Dienst", "Werkdagen", "Lijnen", "FTE-budget", "FTE stap 1", "FTE stap 2 (subst.)",
                          "FTE stap 2b (overplaatsing)", "FTE stap 3 (aanwerving)", "Overschot FTE",
                          "Toegewezen verpleegkundigen"], rows,
                  fmt=[None, None, None, "0", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", None])
        for i, row in enumerate(rows):
            rr = r0 + 1 + i
            ws.cell(rr, 5, f"=D{rr}*{FTE[OPT.index(row[1])]}")
            ws.cell(rr, 10, f"=F{rr}+G{rr}+H{rr}+I{rr}-E{rr}")
        ws.cell(r - 1, 3, "Totaal").font = VET
        for k in range(4, 11):
            kl = get_column_letter(k)
            c = ws.cell(r - 1, k, f"=SUM({kl}{r0 + 1}:{kl}{r - 2})")
            c.font = VET
            c.number_format = "0.00"
        r += 1
    breedtes(ws, [10, 14, 26, 10, 12, 12, 14, 14, 14, 12, 100])

    # ======================================================================
    # E3 toewijzing
    # ======================================================================
    pi = res["pool_info"]
    sam = []
    for d in DEPTS:
        t = res["toew"][d]
        il = res["ilp_toew"][d]
        eigen = [n for n in t["actief"] if not n["nieuw"] and n["herkomst"] == d]
        sam.append([d, "Giano + overplaatsing", len(eigen), sum(n["score"] for n in eigen),
                    sum(1 for n in eigen if n["stap"] == 2), len(t["in_"]), len(t["uit"]),
                    sum(n["rate"] for n in t["actief"] if n["nieuw"]), t["overschot"], len(t["pool"]),
                    t["herorient_kost"]])
        sam.append([d, "Exact ILP (eigen dept., benchmark)", il["n_toegewezen"], il["score"], il["subst"], None, None,
                    il["aanwerving_fte"], il["overschot_fte"], il["pool"], 0])
    verhuisd = [n for d in DEPTS for n in res["toew"][d]["in_"]]
    pool_loon_verhuisd_4w = pool_kost(I, verhuisd)
    sam.append(["Totaal", "Giano + overplaatsing", None, None, None,
                sum(len(res["toew"][d]["in_"]) for d in DEPTS),
                sum(len(res["toew"][d]["uit"]) for d in DEPTS),
                sum(sum(n["rate"] for n in res["toew"][d]["actief"] if n["nieuw"]) for d in DEPTS),
                sum(res["toew"][d]["overschot"] for d in DEPTS),
                len(pool), pi["herorient_kost"]])
    ws = wb.create_sheet("E3_Toewijzing")
    ws["A1"] = "E3  -  Verpleegkundigen toewijzen aan roosterlijnen (Giano stap 1-3 + stap 2b overplaatsing)"
    ws["A1"].font = TITEL
    r = tekst(ws, 3, "Samenvatting", SUB, kolommen=11)
    r = tabel(ws, r, ["Dept", "Methode", "Eigen verpl. in eigen dept.", "Som voorkeurscores", "Type 1 op type-2-lijn",
                      "Overgeplaatst IN", "Overgeplaatst UIT", "Aan te werven FTE", "Overschot FTE", "Floating pool",
                      "Heroriënteringskost (eenmalig, €)"], sam,
              fmt=[None, None, "0", "0", "0", "0", "0", "0.00", "0.00", "0", "#,##0"])
    r = tekst(ws, r, f"Floating pool: {pi['pool']} van {pi['eigen_totaal']} verpleegkundigen ({100 * pi['pct']:.1f}%), plafond "
                     f"{pi['plafond']} (= {100 * I['max_floating']:.0f}%, feedback prof). Vroeger gingen 10 verpleegkundigen "
                     "van C en D naar de pool (7%). Nu worden ze in stap 2b eerst definitief overgeplaatst naar een open lijn "
                     "in een ander departement, vóór er extern aangeworven wordt: dat vermindert de aanwervingen en houdt "
                     "de flexibele pool binnen het plafond. Floating is een laatste redmiddel (vaardigheden, geen vaste "
                     "ploeg, gevolgen voor tevredenheid).", kolommen=10, hoogte=75)
    r = tekst(ws, r,
              f"Heroriënteringskost: totaal {pi['herorient_kost']:,.0f} EUR eenmalig "
              f"({100 * I['herorient_productiviteit']:.0f}% productiviteit tijdens {int(I['herorient_diensten'])} inwerkdiensten van 8 uur, "
              f"{100 * I['herorient_begeleiding']:.0f}% begeleiding door een vaste type-1-collega). "
              f"Ter vergelijking: het loon van deze overgeplaatste verpleegkundigen als zij in de pool zouden blijven, "
              f"is {pool_loon_verhuisd_4w:,.0f} EUR over 4 weken. "
              "Het alternatief van meer extern aanwerven moet apart worden vergeleken met het resterende aanwervings- en opleidingsbudget.",
              kolommen=10, hoogte=55)
    r = tekst(ws, r, "Lezing ILP-benchmark: Giano vult de componenten één voor één. Het ILP kijkt (per departement) naar alle "
                     "componenten tegelijk en heeft daardoor minder aanwervingen nodig; de aanwervingen voor het maandrooster "
                     "komen wel uit de procedure van de case. In de gewichtensweep (E7) beslist het model bovendien zelf "
                     "welke aanwervingen echt nodig zijn.", kolommen=10, hoogte=60)
    r += 1
    for d in DEPTS:
        t = res["toew"][d]
        r = tekst(ws, r, f"Departement {d}: toewijzing per verpleegkundige", TITEL, kolommen=10)
        rows = []
        for n in sorted(t["actief"], key=lambda n: n["id"]):
            p, s = n["lijn"]
            stap = {1: "1 (voorkeur)", 2: "2 (aanvulling)", "2b": f"2b (overgeplaatst uit {n['herkomst']})",
                    3: "3 (aanwerving)"}[n["stap"]]
            rows.append([n["id"], n["type"], n["rate"], n["stip"], OPT[s], patroon_str(p), n["comp"]["t"], n["score"], stap])
        r = tabel(ws, r, ["ID", "Type", "Tewerkstelling", "Stipulatie / wens", "Dienst", "Werkdagen", "Type van de lijn",
                          "Voorkeurscore", "Stap"], rows, fmt=[None, None, "0.00", None, None, None, None, "0", None])
        r = tekst(ws, r, f"Departement {d}: floating pool", SUB, kolommen=9)
        prow = [[n["id"], n["type"], n["rate"], n["stip"], round(n["gem_aversie"], 2)] for n in t["pool"]]
        r = tabel(ws, r, ["ID", "Type", "Tewerkstelling", "Stipulatie / wens", "Gem. aversie"], prow or [["(geen)"]])
        r += 1
    breedtes(ws, [12, 30, 13, 45, 12, 26, 12, 12, 26, 12, 18])

    # ======================================================================
    # E4 roosters
    # ======================================================================
    ws = wb.create_sheet("E4_Roosters")
    ws["A1"] = ("E4  -  Maandroosters 28 dagen (dag 1 = maandag). E = Early 06-15, L = Late 15-21, N = Night 21-06, "
                "leeg = vrij, v = verlof/gevraagde vrije dag (grijs)")
    ws["A1"].font = TITEL
    ws["A2"] = ("Vet-cursief = afwijking van het cyclische rooster van case D. Bezettingsrijen: rood = onder het minimum (of geen "
                "type 1), groen = precies het minimum (de vraag), oranje = boven het minimum (overbezetting, geen buffer).")
    inhoud_rij = 4
    ws.cell(inhoud_rij, 1, "Inhoud (klik om te springen):").font = VET
    links = []
    r = inhoud_rij + 1 + len(DEPTS) * 4 + 2
    for d in DEPTS:
        ro = res["rooster"][d]["ro"]
        uit = res["rooster"][d]["uit"]
        ws.cell(r, 1, f"DEPARTEMENT {d}").font = Font(bold=True, size=16, color="1F4E99")
        r += 2
        for m in [m for m in (M_ILP, M_SA, M_AUTO, M_VERT) if m in uit]:
            R = uit[m][0]
            e = V[(d, m)]
            titel = {M_ILP: "AANBEVOLEN: exact ILP-rooster", M_SA: "Simulated annealing (start = cyclisch rooster D)",
                     M_AUTO: "Automatische methode (verticaal + horizontaal + ruil)",
                     M_VERT: "Huidige manuele verticale methode (benchmark)"}[m]
            links.append((f"Dept {d} - {titel}", r))
            r = tekst(ws, r, f"Dept {d} - {titel}  -  strafkost {e['totaal']:,.0f}; tekorten {e['tekort'] + e['tekort_t1']}; "
                             f"overbezetting {e['overbezetting']}; gem. aversie {e['gem_voorkeur_per_dag']:.2f}; "
                             f"afstand tot cyclisch {100 * e['afstand_pct']:.1f}% ({e['afw_cyclisch']} cellen); "
                             f"onbenutte uren {e['uren_onbenut']:,.0f}", SUB, kolommen=36)
            kop = ["ID", "Type", "Tewerkst.", "Lijn"] + [f"{dg + 1}\n{DAGNAAM[dg % 7]}" for dg in range(ro.H)] + \
                  ["Uren", "Doel uren", "Diensten", "Aversie", "Afwijk. cycl."]
            for j, k in enumerate(kop):
                c = ws.cell(r, 1 + j, k)
                c.font = VET
                c.fill = KOP
                c.alignment = Alignment(wrap_text=True, horizontal="center")
            ws.row_dimensions[r].height = 28
            r += 1
            for i, n in enumerate(ro.v):
                p, s = n["lijn"]
                ws.cell(r, 1, n["id"])
                ws.cell(r, 2, n["type"])
                ws.cell(r, 3, n["rate"])
                ws.cell(r, 4, f"{OPT[s]} {DAGNAAM[p]}")
                for dg in range(ro.H):
                    o = int(R[i, dg])
                    c = ws.cell(r, 5 + dg, OPT[o] if o != F else ("v" if n["verlof"][dg] else ""))
                    c.alignment = CENTER
                    c.border = RAND
                    if o != F:
                        c.fill = KLEUR[o]
                    elif n["verlof"][dg]:
                        c.fill = VERLOF
                    if o != ro.cyc[i, dg]:
                        c.font = Font(bold=True, italic=True, color="C00000" if o == F else "000000")
                rij_bereik = f"E{r}:{get_column_letter(4 + ro.H)}{r}"
                ws.cell(r, 5 + ro.H, f'=COUNTIF({rij_bereik},"E")*{UREN[0]}+COUNTIF({rij_bereik},"L")*{UREN[1]}'
                                     f'+COUNTIF({rij_bereik},"N")*{UREN[2]}')
                ws.cell(r, 6 + ro.H, round(float(ro.doel_uren[i]), 1))
                ws.cell(r, 7 + ro.H, f'=COUNTIF({rij_bereik},"E")+COUNTIF({rij_bereik},"L")+COUNTIF({rij_bereik},"N")')
                ws.cell(r, 8 + ro.H, float(np.take_along_axis(ro.pref[i], R[i][:, None], 1).sum()))
                ws.cell(r, 9 + ro.H, int(((R[i] != ro.cyc[i]) & ~ro.verlof[i]).sum()))
                r += 1
            cnt, c1 = ro.tellingen(R)
            r_eerste, r_laatste = r - ro.N, r - 1
            for s in (0, 1, 2):
                ws.cell(r, 1, f"Bezetting {OPT[s]}").font = VET
                ws.cell(r, 4, f"min {ro.minr[s]}")
                for dg in range(ro.H):
                    kl = get_column_letter(5 + dg)
                    c = ws.cell(r, 5 + dg, f'=COUNTIF({kl}{r_eerste}:{kl}{r_laatste},"{OPT[s]}")')
                    c.alignment = CENTER
                    c.fill = ROOD if (cnt[dg, s] < ro.minr[s] or c1[dg, s] < ro.t1min) else (
                        ORANJE if cnt[dg, s] > ro.boven[s] else GROEN)
                r += 1
            ws.cell(r, 1, "Type 1 per dienst (E/L/N)").font = VET
            for dg in range(ro.H):
                ws.cell(r, 5 + dg, "/".join(str(int(c1[dg, s])) for s in (0, 1, 2))).alignment = CENTER
            r += 3
        r += 2
    for k, (txt, doel) in enumerate(links):
        c = ws.cell(inhoud_rij + 1 + k, 1, txt)
        c.hyperlink = f"#E4_Roosters!A{doel}"
        c.font = Font(color="0563C1", underline="single")
    breedtes(ws, [11, 5, 8, 9] + [4.2] * 28 + [7, 8, 8, 8, 8])
    ws.freeze_panes = "E1"

    # ======================================================================
    # E5 vergelijking + E6 gevoeligheid
    # ======================================================================
    ws = wb.create_sheet("E5_E6_Vergelijking")
    ws["A1"] = ("E5  -  Vergelijking van de roostermethoden (28 dagen, staffing van Giano). Strafkost, tekort, overbezetting, "
                "aversie, eerlijkheid, afstand en kost: lager = beter. Bezettingsgraad en verpleegkundigentevredenheid: hoger = beter.")
    ws["A1"].font = TITEL
    rows = []
    for d in DEPTS:
        for m in E5_METH:
            if (d, m) not in V:
                continue
            e = V[(d, m)]
            rr = E5RIJ[(d, m)]
            L = lambda k: f"{KL[k]}{rr}"
            tot = (f"={GEW['W_tekort']}*({L('Tekort (onder min.)')}+{L('Tekort type 1')})+{GEW['W_voorkeur']}*{L('Som aversie')}"
                   f"+{GEW['W_overbezetting']}*{L('Overbezetting (boven min.)')}+{GEW['W_cyclisch']}*{L('Afwijkende cellen')}"
                   f"+{GEW['W_eerlijkheid']}*{L('Eerlijkheid (dienst-equiv.)')}")
            pct = f"={L('Totale strafkost')}/{KL['Totale strafkost']}{E5RIJ[(d, M_ILP)]}-1" if (d, M_ILP) in E5RIJ else None
            rows.append([d, METHODE_KORT[m], tot, pct, e["tekort"], e["tekort_t1"], e["diensten_met_tekort"],
                         e["overbezetting"], e["bezettingsgraad"], e["voorkeur"], e["gem_voorkeur_per_dag"], e["vt"],
                         e["eerlijkheid"], e["max_afw_uren"], e["uren_onbenut"],
                         e["afstand_pct"], e["afw_cyclisch"], e["afw_extra"], e["afw_geschrapt"], e["afw_ander"],
                         e["verpl_zonder_afw"], e["afstand_bezetting"], e["diensten"],
                         e["kost_contract"], e["kost_premies"], e["kost_overuren"],
                         f"={L('Contractloon 4 w (incl. verlof)')}+{L('Premies 4 w')}+{L('Overuren 4 w')}",
                         f"={L('Personeelskost 4 w')}*{WEKEN}/4", f"={BUDGET[d]}",
                         f"={L('Personeelskost jaar')}/{L('Budget case B')}", e["kost_onbenut"], e["loonkost_diensten"],
                         e["rekentijd"], e["info"]])
    r = tabel(ws, 3, E5KOL, rows,
              fmt=[None, None, "#,##0", "0.0%", "0", "0", "0", "0", "0.0%", "#,##0", "0.00", "#,##0", "0.0", "0.0",
                   "#,##0", "0.0%", "0", "0", "0", "0", "0", "0.0%", "0", "#,##0", "#,##0", "#,##0", "#,##0", "#,##0",
                   "#,##0", "0.0%", "#,##0", "#,##0", "0.0", None])
    ws.row_dimensions[3].height = 75
    for txt in [
        "Strafkost = FORMULE met de gewichten uit In_Parameters (W_tekort x tekorten + W_voorkeur x aversie + W_overbezetting "
        "x overbezetting + W_cyclisch x afwijkende cellen + W_eerlijkheid x eerlijkheid). Een gewicht wijzigen herrekent deze "
        "kolom meteen; het rooster zelf verandert pas na een nieuwe run.",
        "GEEN BUFFER (feedback): het rooster moet enkel het minimum van case C dekken; elke verpleegkundige erboven telt als "
        "overbezetting. Omdat de staffing van case D 25% buffer bevat, kan het rooster niet al die uren nuttig inzetten: dat "
        "zijn de 'onbenutte uren' (betaald, maar niet ingepland). Precies dit toont de kost van de buffer van case D.",
        "AFSTAND TOT HET CYCLISCHE ROOSTER (feedback): elke cel verpleegkundige x dag wordt vergeleken met het cyclische rooster "
        "van case D; verlofdagen tellen niet mee. Opgesplitst in extra werkdagen, geschrapte werkdagen en andere dienst. "
        "Afstand bezetting = som van |bezetting - cyclische bezetting| t.o.v. de cyclische bezetting.",
        "REALISTISCHE KOST (feedback): contractloon van IEDERE verpleegkundige (ook tijdens verlof en onbenutte uren; "
        "tewerkstelling x 160 u x basisuurloon), plus de toeslagen van de gewerkte diensten (nacht, Late, weekend, tabel 9.16) "
        "geen overuren (harde regel: niemand werkt meer dan zijn doeluren). Jaar = x 13 (52/4). De oude maatstaf (enkel gewerkte diensten) staat ernaast ter vergelijking. "
        "Representatieve maand: de gevraagde vrije dagen boven de normale vrije dagen (= vakantie) zijn " +
        ", ".join(f"{d} {100 * res['vakantie'][d]:.1f}%" for d in DEPTS) + " van de contractdagen, dicht bij 1/12 = 8,3%.",
        "Simulated annealing start van het cyclische rooster (+ verlof) en zoekt met willekeurige zetten (dienst wijzigen of "
        "twee verpleegkundigen ruilen); de temperatuur daalt elke 10 stappen. Exact ILP stopt binnen de tolerance gap "
        f"(mip_gap = {100 * I['mip_gap']:.1f}%)."]:
        r = tekst(ws, r, txt, kolommen=16, hoogte=60)
    r += 1
    ws.cell(r, 1, "E6  -  Gevoeligheid van het automatische rooster voor enkele gewichtensets (departement A)").font = TITEL
    r += 2
    rows = []
    for naam, g, e, eb, buf in res["gevoelig"]:
        rows.append([naam, g["W_tekort"], g["W_voorkeur"], g["W_overbezetting"], g["W_cyclisch"], g["W_eerlijkheid"],
                     e["tekort"] + e["tekort_t1"], e["boven_min"], e["voorkeur"], e["afstand_pct"], e["eerlijkheid"],
                     e["uren_onbenut"], e["diensten"], e["kost"] * 13, eb["totaal"]])
    r0 = r
    r = tabel(ws, r, ["Gewichtenset", "W_tekort", "W_voorkeur", "W_overbez.", "W_cyclisch", "W_eerlijkh.",
                      "Tekort", "Boven minimum", "Som aversie", "Afstand cyclisch", "Eerlijkheid", "Onbenutte uren",
                      "Diensten", "Personeelskost jaar", "Strafkost gemeten met BASIS-gewichten"], rows, kolom=2,
              fmt=[None, "0", "0", "0", "0", "0", "0", "0", "#,##0", "0.0%", "0.0", "#,##0", "0", "#,##0", "#,##0"])
    ws.row_dimensions[r0].height = 45
    for rr in range(r0 + 1, r - 1):
        ws.cell(rr, 2).alignment = WRAP
    for c in gevoeligheid_tekst(res):
        r = tekst(ws, r, "• " + c, kolommen=16, hoogte=32)
    breedtes(ws, [6, 34] + [12] * 31 + [30])

    if res.get("sweep"):
        schrijf_sweep(wb, res)
    schrijf_vraag(wb, res)
    if res.get("buffersweep"):
        schrijf_buffer(wb, res)
    if res.get("gevoelig_giano"):
        schrijf_gevoelig(wb, res)

    namen = wb.sheetnames
    vooraan = ["Overzicht", "Keuzes_en_motivatie"]
    inputs = [n for n in namen if n.startswith("In_") or n == "gegeven"]
    rest = [n for n in namen if n not in vooraan and n not in inputs]
    import re
    rest.sort(key=lambda n: int(re.match(r"E(\d+)", n).group(1)) if re.match(r"E(\d+)", n) else 99)
    wb._sheets = [wb[n] for n in vooraan + inputs + rest]
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(pad)


# ----------------------------------------------------------------------------
def as_grenzen(waarden):
    """Ronde asgrenzen rond de data (de as hoeft niet bij 0 te beginnen bij een spreidingsdiagram)."""
    import math
    lo, hi = min(waarden), max(waarden)
    breedte = (hi - lo) or abs(hi) or 1.0
    stap = 10 ** math.floor(math.log10(breedte))
    if breedte / stap < 3:
        stap /= 2
    return math.floor(lo / stap) * stap, math.ceil(hi / stap) * stap


def scatter(ws, titel, xtitel, ytitel, x_ref_alle, y_ref_alle, x_ref_par, y_ref_par, anker, x_ref_alt=None, y_ref_alt=None,
            xgr=None, ygr=None):
    ch = ScatterChart()
    if xgr:
        ch.x_axis.scaling.min, ch.x_axis.scaling.max = xgr
    if ygr:
        ch.y_axis.scaling.min, ch.y_axis.scaling.max = ygr
    ch.title = titel
    ch.style = 13
    ch.x_axis.title = xtitel
    ch.y_axis.title = ytitel
    ch.height, ch.width = 9, 15
    ch.legend.position = "b"
    for naam, xr, yr, kleur, grootte in (("Alle roosters", x_ref_alle, y_ref_alle, BLAUW_LICHT, 5),
                                         ("Pareto-efficiënt", x_ref_par, y_ref_par, BLAUW, 7),
                                         ("Voorgestelde alternatieven", x_ref_alt, y_ref_alt, ORANJE_HEX, 9)):
        if xr is None:
            continue
        s = Series(yr, xr, title=naam)
        s.marker.symbol = "circle"
        s.marker.size = max(3, grootte - 2)
        s.marker.graphicalProperties.solidFill = kleur
        s.marker.graphicalProperties.line.solidFill = kleur
        s.graphicalProperties.line.noFill = True
        ch.series.append(s)
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ws.add_chart(ch, anker)


def schrijf_sweep(wb, res):
    I = res["I"]
    ws = wb.create_sheet("E7_Afwegingen")
    breedtes(ws, [30, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 14, 12])
    r = tekst(ws, 1, "E7  -  Gewichtensweep: afweging tussen kost, patiënttevredenheid en verpleegkundigentevredenheid", TITEL, 20)
    lo = SWEEP_BEREIK
    r = tekst(ws, r, "Feedback prof: 'genereer veel oplossingen door de gewichten te variëren en toon in grafieken wat een punt "
                     "tevredenheid kost'. Elk rooster hieronder is een exact ILP-rooster (HiGHS, tolerance gap) met een andere "
                     "gewichtenset. Het model beslist daarbij zelf welke aanwervingen van Giano echt nodig zijn: een aanwerving "
                     "kost haar volledige contractloon, ook als ze weinig ingepland wordt. Gewichten (willekeurig, "
                     "reproduceerbaar, elk bereik gelijkmatig gedekt): "
                     f"W_kost {lo['W_kost'][0]}-{lo['W_kost'][1]} strafpunt per EUR, W_pat {lo['W_pat'][0]:.0f}-{lo['W_pat'][1]:.0f} "
                     f"beloning per verpleegkundige-dienst boven het minimum, W_voorkeur {lo['W_voorkeur'][0]}-{lo['W_voorkeur'][1]} "
                     f"per aversiepunt, W_cyclisch {lo['W_cyclisch'][0]}-{lo['W_cyclisch'][1]} per afwijkende cel; W_tekort "
                     f"{I['W_tekort']:.0f} en W_eerlijkheid {I['W_eerlijkheid']:.0f} vast.", kolommen=20, hoogte=90)
    r = tekst(ws, r, "Maatstaven: KOST = personeelskost per 4 weken (contractloon van iedereen op de loonlijst, incl. verlof, + "
                     "toeslagen + overuren). PATIËNTTEVREDENHEID = aantal verpleegkundige-diensten boven het minimum (meer "
                     "handen aan het bed, opvang voor onverwachte afwezigheid; tekorten worden apart getoond en zijn bijna "
                     "altijd 0). VERPLEEGKUNDIGENTEVREDENHEID = som van (5 - aversie) over alle verpleegkundige-dagen "
                     "(5 = onverschillig, dus 0 = 'niemand is blij of boos', elk punt is een vervulde wens). AFSTAND = % "
                     "cellen dat afwijkt van het cyclische rooster van case D.", kolommen=20, hoogte=75)
    r += 1
    for d, sw in res["sweep"].items():
        runs = sw["runs"]
        n_par = sum(x["pareto"] for x in runs)
        r = tekst(ws, r, f"Departement {d}: {len(runs)} roosters in {sw['rekentijd']:.0f} s, waarvan {n_par} Pareto-efficiënt "
                         "(geen ander rooster is goedkoper én beter voor patiënten én beter voor verpleegkundigen).", SUB, 20)
        p = sw["prijzen"]
        if p:
            los = p["los"]
            r = tekst(ws, r, f"PRIJS VAN EEN TEVREDENHEIDSPUNT (regressie over {p['n']} {p['basis']}, R² = {p['r2']:.2f}): "
                             f"kost = {eur(p['a'])} + {p['eur_per_pat']:.1f} x patiëntpunten + {p['eur_per_vt']:.1f} x "
                             "verpleegkundigenpunten (EUR per 4 weken). Lezing: één extra verpleegkundige-dienst boven het "
                             f"minimum kost ongeveer {eur(p['eur_per_pat'])} EUR; één extra punt verpleegkundigentevredenheid "
                             f"kost ongeveer {p['eur_per_vt']:.1f} EUR (bij een gelijk aantal patiëntpunten)."
                             + (f" Eén procentpunt dichter bij het cyclische rooster: {eur(-los['afstand_pct'] / 100)} EUR."
                                if "afstand_pct" in los else ""), kolommen=20, hoogte=60)
        r += 1
        r = tekst(ws, r, "Richtingen voor het management (gekozen uit de Pareto-roosters zonder tekort)", SUB, 20)
        alt_rows = []
        for naam, a in sw["alternatieven"]:
            alt_rows.append([naam, a["nr"], a["kost"], a["kost"] * 13, a["aanwervingen_fte"], a["tekort"] + a["tekort_t1"],
                             a["boven_min"], a["vt"], a["gem_voorkeur_per_dag"], a["afstand_pct"], a["uren_onbenut"],
                             a["eerlijkheid"], a["g_W_kost"], a["g_W_pat"], a["g_W_voorkeur"], a["g_W_cyclisch"]])
        r_alt = r
        r = tabel(ws, r, ["Richting", "Run", "Kost 4 w", "Kost jaar", "Aanwervingen gebruikt (FTE)", "Tekort",
                          "Patiëntpunten (boven min.)", "Verpl.-punten", "Gem. aversie", "Afstand cyclisch",
                          "Onbenutte uren", "Eerlijkheid", "W_kost", "W_pat", "W_voorkeur", "W_cyclisch"], alt_rows,
                  fmt=[None, "0", "#,##0", "#,##0", "0.00", "0", "0", "#,##0", "0.00", "0.0%", "#,##0", "0.0",
                       "0.000", "0.0", "0.00", "0.00"])
        ws.row_dimensions[r_alt].height = 45
        ref = res["verg"].get((d, "4. Exact ILP-model (HiGHS)"))
        if ref and sw["alternatieven"]:
            goedk = sw["alternatieven"][0][1]
            r = tekst(ws, r, f"Ter vergelijking: het basisrooster (E4, ILP met tabel 9.18 en alle aanwervingen van Giano) kost "
                             f"{eur(ref['kost'])} EUR per 4 weken met {ref['boven_min']} patiëntpunten en {ref['vt']:.0f} "
                             f"verpleegkundigenpunten. Het goedkoopste rooster zonder tekort kost {eur(goedk['kost'])} EUR "
                             f"({100 * (goedk['kost'] / ref['kost'] - 1):+.1f}%) met {goedk['aanwervingen_fte']:.2f} FTE "
                             "aanwervingen.", kolommen=20, hoogte=45)
        r += 1
        # --- tabel met alle runs (bron voor de grafieken) ---------------------
        kop = ["Run", "Pareto", "W_kost", "W_pat", "W_voorkeur", "W_cyclisch", "Kost 4 w", "Aanwervingen (FTE)",
               "Tekort", "Patiëntpunten", "Bezettingsgraad", "Verpl.-punten", "Gem. aversie", "Afstand cyclisch",
               "Extra werkdagen", "Geschrapte werkdagen", "Andere dienst", "Onbenutte uren", "Eerlijkheid",
               "Contractloon", "Premies", "Overuren", "Rekentijd (s)", "Status"]
        srt = sorted(runs, key=lambda x: x["kost"])
        rows = [[x["nr"], "ja" if x["pareto"] else "", x["g_W_kost"], x["g_W_pat"], x["g_W_voorkeur"], x["g_W_cyclisch"],
                 x["kost"], x["aanwervingen_fte"], x["tekort"] + x["tekort_t1"], x["boven_min"], x["bezettingsgraad"], x["vt"],
                 x["gem_voorkeur_per_dag"], x["afstand_pct"], x["afw_extra"], x["afw_geschrapt"], x["afw_ander"],
                 x["uren_onbenut"], x["eerlijkheid"], x["kost_contract"], x["kost_premies"], x["kost_overuren"],
                 x["rekentijd"], x["status"]] for x in srt]
        r_grafiek = r
        r = r + 40                                     # ruimte voor de grafieken
        r = tekst(ws, r, "Alle roosters van de sweep (gesorteerd op kost). Kolommen 'P' = hulpkolommen voor de grafieken "
                         "(enkel ingevuld voor Pareto-roosters).", SUB, 20)
        r0 = r
        r = tabel(ws, r, kop + ["P kost", "P patiënt", "P verpl.", "P afstand"], [
            row + ([row[6], row[9], row[11], row[13]] if row[1] == "ja" else [None] * 4) for row in rows],
            fmt=["0", None, "0.000", "0.0", "0.00", "0.00", "#,##0", "0.00", "0", "0", "0.0%", "#,##0", "0.00", "0.0%",
                 "0", "0", "0", "#,##0", "0.0", "#,##0", "#,##0", "#,##0", "0.0", None, "#,##0", "0", "#,##0", "0.0%"])
        n = len(rows)
        a, b = r0 + 1, r0 + n
        alt_r = r_alt + 1
        col = lambda k: kop.index(k) + 1
        x_alle = lambda k: Reference(ws, min_col=col(k), min_row=a, max_row=b)
        x_par = lambda j: Reference(ws, min_col=len(kop) + j, min_row=a, max_row=b)
        ka = Reference(ws, min_col=3, min_row=alt_r, max_row=alt_r + len(sw["alternatieven"]) - 1)

        def alt(k):
            return Reference(ws, min_col=k, min_row=alt_r, max_row=alt_r + len(sw["alternatieven"]) - 1)
        G = lambda k: as_grenzen([x[k] for x in runs])
        scatter(ws, f"Dept {d}: kost vs verpleegkundigentevredenheid", "Verpleegkundigentevredenheid (punten)",
                "Personeelskost per 4 weken (EUR)", x_alle("Verpl.-punten"), x_alle("Kost 4 w"), x_par(3), x_par(1),
                f"A{r_grafiek}", alt(8), ka,
                xgr=G("vt"), ygr=G("kost"))
        scatter(ws, f"Dept {d}: kost vs patiënttevredenheid", "Verpleegkundige-diensten boven het minimum",
                "Personeelskost per 4 weken (EUR)", x_alle("Patiëntpunten"), x_alle("Kost 4 w"), x_par(2), x_par(1),
                f"J{r_grafiek}", alt(7), ka,
                xgr=G("boven_min"), ygr=G("kost"))
        scatter(ws, f"Dept {d}: kost vs afstand tot cyclisch rooster D", "Afstand tot cyclisch rooster (% cellen)",
                "Personeelskost per 4 weken (EUR)", x_alle("Afstand cyclisch"), x_alle("Kost 4 w"), x_par(4), x_par(1),
                f"A{r_grafiek + 19}", alt(10), ka,
                xgr=G("afstand_pct"), ygr=G("kost"))
        scatter(ws, f"Dept {d}: patiënt- vs verpleegkundigentevredenheid", "Verpleegkundige-diensten boven het minimum",
                "Verpleegkundigentevredenheid (punten)", x_alle("Patiëntpunten"), x_alle("Verpl.-punten"), x_par(2), x_par(3),
                f"J{r_grafiek + 19}", alt(7), alt(8),
                xgr=G("boven_min"), ygr=G("vt"))
        r += 2


def schrijf_vraag(wb, res):
    ws = wb.create_sheet("E8_Vraaggevoeligheid")
    breedtes(ws, [42, 11, 8, 12, 16, 10, 12, 14, 14, 14, 14, 16, 14, 14, 14, 30])
    r = tekst(ws, 1, "E8  -  Gevoeligheid voor de vraag (feedback: geen buffer in het rooster, test een veranderende vraag apart)",
              TITEL, 15)
    r = tekst(ws, r, "De staffing (lijnen van case D + Giano, incl. aanwervingen en overplaatsingen) blijft vast; enkel de vraag "
                     "of de afwezigheid verandert. Twee vraag-bases: 'bij SL' = de vraag bij het service level 66%/55% (= case C, "
                     "piekdag) en 'gemiddeld' = de gemiddelde vraag (service level 50%, piekdag, uit de bufferanalyse). Telkens "
                     "onafgeronde vraag x factor, één keer naar boven afgerond. De gemiddelde vraag ligt ongeveer 6% onder de vraag "
                     "bij SL: 'gemiddelde vraag +10%' is dus minder dan 'vraag bij SL +10%'. Elk scenario is een exact ILP-rooster met de gewichten "
                     "van tabel 9.18 (gap 1%). Zo zie je hoeveel 'speling' de staffing heeft zonder dat die buffer in het "
                     "rooster zelf als vraag ingebouwd is. Extra afwezigheid: elke niet-verlofdag wordt met 5% kans een "
                     "afwezigheidsdag (vaste seed), bovenop het gevraagde verlof.", kolommen=15, hoogte=75)
    rows = [[v["scenario"], "gemiddeld" if v.get("bron") == "gem" else "bij SL", v["dept"], v["factor"],
             "/".join(map(str, v["minr"])), v["tekort"] + v["tekort_t1"],
             v["diensten_met_tekort"], v["boven_min"], v["bezettingsgraad"], v["uren_onbenut"], v["kost_onbenut"],
             v["kost"] * 13, v["gem_voorkeur_per_dag"], v["eerlijkheid"], v["afstand_pct"], v["status"]] for v in res["vraag"]]
    r = tabel(ws, r + 1, ["Scenario", "Vraag-basis", "Dept", "Factor vraag", "Minimum E/L/N", "Tekort", "Diensten met tekort",
                          "Boven minimum", "Bezettingsgraad", "Onbenutte uren", "Onbenut (EUR, 4 w)", "Personeelskost jaar",
                          "Gem. aversie", "Eerlijkheid", "Afstand cyclisch", "Status solver"], rows,
              fmt=[None, None, None, "0%", None, "0", "0", "0", "0.0%", "#,##0", "#,##0", "#,##0", "0.00", "0.0", "0.0%", None])
    for c in vraag_tekst(res):
        r = tekst(ws, r, "• " + c, kolommen=15, hoogte=45)


# ----------------------------------------------------------------------------
def conclusies(res):
    I, V = res["I"], res["verg"]
    c = []
    oud = res["oud"]
    c.append("Het huidige cyclische rooster (12u) volgt de eis niet: "
             + ", ".join(f"{d}: {oud[d]['boven']} boven / {oud[d]['gelijk']} op / {oud[d]['onder']} onder" for d in DEPTS)
             + " (van 14 diensten per week). Dat is een staffingprobleem, los van de roostermethode.")
    t = res["toew"]
    nieuw = {d: sum(n["rate"] for n in t[d]["actief"] if n["nieuw"]) for d in DEPTS}
    over = {d: len(t[d]["uit"]) for d in DEPTS}
    pi = res["pool_info"]
    c.append("Staffing: in plaats van de overtallige verpleegkundigen van " +
             " en ".join(f"{d} ({over[d]})" for d in DEPTS if over[d]) +
             f" naar de floating pool te sturen, plaatsen we ze over naar open lijnen in A en B (stap 2b). Floating pool: "
             f"{pi['pool']} verpleegkundigen ({100 * pi['pct']:.1f}%, plafond {100 * I['max_floating']:.0f}%). Aan te werven: "
             + ", ".join(f"{d} {nieuw[d]:.2f}" for d in DEPTS) + " FTE.")
    za = {d: V[(d, METHODEN[5])]["tekort"] + V[(d, METHODEN[5])]["tekort_t1"] for d in DEPTS}
    c.append("Zonder aanwervingen haalt zelfs de beste methode het minimum niet overal: tekorten (28 dagen) "
             + ", ".join(f"{d} {za[d]}" for d in DEPTS) + ". Extra personeel blijft dus nodig, maar zie E7: veel minder dan "
             "de lijnen van case D (met 25% buffer) suggereren.")
    winst = {d: 1 - V[(d, M_AUTO)]["totaal"] / V[(d, M_VERT)]["totaal"] for d in DEPTS}
    c.append("Methode: met dezelfde staffing doet de automatische methode het duidelijk beter dan de manuele verticale methode "
             "(strafkost " + ", ".join(f"-{100 * winst[d]:.0f}% ({d})" for d in DEPTS) + ").")
    if all((d, M_ILP) in V for d in DEPTS):
        gs = {d: V[(d, M_SA)]["totaal"] / V[(d, M_ILP)]["totaal"] - 1 for d in DEPTS}
        ga = {d: V[(d, M_AUTO)]["totaal"] / V[(d, M_ILP)]["totaal"] - 1 for d in DEPTS}
        ts = {d: V[(d, M_SA)]["rekentijd"] for d in DEPTS}
        c.append("Simulated annealing (start = cyclisch rooster D) zit " + ", ".join(f"{100 * gs[d]:.1f}% ({d})" for d in DEPTS)
                 + " boven het ILP-optimum in " + ", ".join(f"{ts[d]:.0f}" for d in DEPTS) + " s; de automatische heuristiek "
                 + ", ".join(f"{100 * ga[d]:.1f}%" for d in DEPTS) + ". Voor dit probleem vindt HiGHS het (bijna-)optimum zelf "
                 "in seconden, dus het ILP blijft de aanbevolen motor; SA is een goede, solver-vrije terugvaloptie die ook "
                 "snel veel alternatieve roosters kan maken.")
    ra = {d: V[(d, kies_aanbevolen(V, d))] for d in DEPTS}
    c.append("Geen buffer in het rooster: het rooster dekt enkel de vraag. Daardoor blijven in het aanbevolen rooster "
             + ", ".join(f"{d} {ra[d]['uren_onbenut']:,.0f}".replace(",", ".") for d in DEPTS)
             + " betaalde uren per 4 weken onbenut (" + ", ".join(f"{d} {100 * ra[d]['kost_onbenut'] / ra[d]['kost']:.0f}%" for d in DEPTS)
             + " van de personeelskost). Dat is de prijs van de 25%-buffer uit case D: nodig voor een rooster dat 'eeuwig' "
               "herhaald wordt, maar te veel voor één concreet maandrooster. E8 toont welke vraagstijging die speling opvangt.")
    c.append("Afstand tot het cyclische rooster van case D (aanbevolen rooster): "
             + ", ".join(f"{d} {100 * ra[d]['afstand_pct']:.0f}%" for d in DEPTS)
             + " van de niet-verlofcellen wijkt af, vooral door geschrapte werkdagen (geen buffer) en vervulde wensen.")
    for d, sw in res.get("sweep", {}).items():
        p, alt = sw["prijzen"], dict(sw["alternatieven"])
        if p and alt:
            g, e = alt["Goedkoopste rooster"], alt["Evenwicht (aanbevolen)"]
            ref = V[(d, kies_aanbevolen(V, d))]
            c.append(f"Afwegingen (E7, dept {d}, {len(sw['runs'])} roosters): het goedkoopste rooster zonder tekort gebruikt maar "
                     f"{g['aanwervingen_fte']:.2f} van de {sum(n['rate'] for n in res['toew'][d]['actief'] if n['nieuw']):.2f} FTE "
                     f"aanwervingen en kost {eur(g['kost'] * 13)} EUR per jaar, tegenover {eur(ref['kost'] * 13)} EUR voor het "
                     f"basisrooster met alle aanwervingen van Giano ({100 * (g['kost'] / ref['kost'] - 1):+.0f}%), dat "
                     f"{ref['uren_onbenut']:,.0f} uren onbenut laat. ".replace(",", ".") +
                     f"Extra zorg boven het minimum kost ongeveer {eur(p['eur_per_pat'])} EUR per verpleegkundige-dienst; een punt "
                     f"verpleegkundigentevredenheid ongeveer {p['eur_per_vt']:.1f} EUR. Het evenwichtsrooster "
                     f"({eur(e['kost'] * 13)} EUR, {e['aanwervingen_fte']:.2f} FTE) zet de aanwervingen wél in, maar dan als extra "
                     f"bezetting ({e['boven_min']} diensten boven het minimum). Advies: beslis over de aanwervingen op basis "
                     "van deze grafieken (hoeveel extra zorg wil het ziekenhuis betalen?) in plaats van alle lijnen van case D "
                     "automatisch extern in te vullen.")
    if not res.get("sweep") and res.get("e7_oud"):
        c.append(res["e7_oud"])
    if res.get("buffersweep"):
        c += buffer_kern(res)
    if res.get("gevoelig_giano"):
        c += gevoelig_kern(res)
    kost = {d: ra[d]["kost"] * 13 / I["budget"][d] for d in DEPTS if I["budget"].get(d)}
    c.append("Realistische personeelskost (iedereen op de loonlijst, ook tijdens verlof, + toeslagen), aanbevolen rooster, "
             "op jaarbasis t.o.v. het budget van case B: " + ", ".join(f"{d} {100 * kost[d]:.0f}%" for d in kost)
             + ". De oude maatstaf (enkel gewerkte diensten) onderschatte de kost.")
    return c


def gevoeligheid_tekst(res):
    g = res["gevoelig"]
    basis = g[0][2]
    out = []
    for naam, w, e, eb, buf in g[1:]:
        out.append(f"{naam}: tekort {e['tekort'] + e['tekort_t1']} (basis {basis['tekort'] + basis['tekort_t1']}), "
                   f"afstand cyclisch {100 * e['afstand_pct']:.1f}% (basis {100 * basis['afstand_pct']:.1f}%), eerlijkheid "
                   f"{e['eerlijkheid']:.1f} (basis {basis['eerlijkheid']:.1f}), som aversie {e['voorkeur']:.0f} "
                   f"(basis {basis['voorkeur']:.0f}), boven minimum {e['boven_min']} (basis {basis['boven_min']}).")
    out.append("Conclusie: de tekorten blijven robuust; de gewichten verschuiven vooral de afweging tussen voorkeuren, "
               "roosterstabiliteit, eerlijkheid en het inzetten van extra uren. De volledige afweging, inclusief kost, staat in E7.")
    return out


def vraag_tekst(res):
    out = []
    per = {}
    for v in res["vraag"]:
        per.setdefault(v["scenario"], []).append(v)
    for sc, lst in per.items():
        out.append(f"{sc}: tekorten " + ", ".join(f"{v['dept']} {v['tekort'] + v['tekort_t1']}" for v in lst)
                   + "; onbenutte uren " + ", ".join(f"{v['dept']} {v['uren_onbenut']:,.0f}".replace(",", ".") for v in lst) + ".")
    out.append("Lezing: zolang er onbenutte uren zijn, vangt de staffing een hogere vraag op zonder extra kost (iedereen wordt "
               "toch betaald); pas wanneer de onbenutte uren opgebruikt zijn, verschijnen tekorten. Dat is de buffer, maar dan "
               "als gevolg van de staffing en niet als vraag die het rooster moet invullen.")
    return out


# ----------------------------------------------------------------------------
def onbenut_zin(res):
    """Aandeel onbenutte personeelskost per departement bij de buffer van case D (E9, verlof toegekend)."""
    bs, I = res.get("buffersweep"), res["I"]
    rij = next((r for r in (bs or {}).get("rijen", []) if r["verlof_hard"] and abs(r["buffer"] - I["buffer"]) < 1e-9), None)
    if not rij:
        return ""
    p = [100 * x["kost_onbenut"] / x["kost"] for x in rij["dept"].values() if x["kost"]]
    return (f"In onze oplossing blijft met {100 * I['buffer']:.0f}% buffer {min(p):.0f}-{max(p):.0f}% van de personeelskost "
            "per departement onbenut. ")


def keuzes(res):
    I = res["I"]
    g = I["gewichten"]
    K = [
        ("Algemeen", "Programmeertaal Python (numpy, pulp + HiGHS) i.p.v. de C++-template.",
         "Hoofdstuk 8 laat elke taal toe. Python is leesbaar, en met pulp/HiGHS kunnen we naast de heuristieken ook een exact model draaien als controle.",
         "C++ zou sneller zijn, maar elke methode loopt hier in seconden."),
        ("Algemeen", "Alle inputs staan in Case_E.xlsx (bladen In_... en gegeven); het script leest enkel die bladen en controleert ze eerst.",
         "Eén plaats voor alle inputs. [feedback] Silke draait het model zelf: ontbrekende of foute waarden (lege voorkeur, tewerkstelling > 1, onbekend type, ontbrekend blad, Excel nog open) geven een duidelijke melding of worden opgevangen met een waarschuwing.",
         "bouw_inputs.py maakt de In_-bladen opnieuw uit de bronbestanden."),
        ("Data", "Dag 1 = maandag.", "Case D (D_Patronen) gebruikt ma-zo; zo komen de roosterlijnen overeen.",
         "Een andere startdag verandert enkel welke dagen weekend zijn."),
        ("Data", "Ploegensysteem uit case C (scenario 6): Early 06-15 (9u), Late 15-21 (6u), Night 21-06 (9u). Kolom 'D' (Day) van tabel 9.20 wordt niet gebruikt.",
         "Dit is ons aanbevolen systeem (memo 2).", ""),
        ("Data", "Een score van 100 in tabel 9.20 = gevraagde vrije dag / verlof: die dag ligt vast op 'vrij'.",
         "Sectie 6.2: 'Leave days are always granted'. 100 staat telkens in alle diensten tegelijk met F = 0.",
         "Als zachte kost zou het model in een tekortsituatie verlof kunnen schrappen; dat laat de case niet toe."),
        ("Data", "'No early shifts', 'Only late shifts' en 'No weekend shifts' (tabel 9.17) zijn HARDE contractregels; 'Preference for ...' is een zachte wens.",
         "Een verbod is een contractbepaling; de wensen zitten al in de aversiescores.", ""),
        ("Bezetting", "[feedback] GEEN BUFFER in het maandrooster: de vraag = minimum van case C (A 9/9/7, B 6/6/4, C 5/5/3, D 8/8/6); elke verpleegkundige daarboven telt als overbezetting (buffer_rooster = 0).",
         "Prof: 'In case E werk je niet met buffers, je moet enkel de vraag invullen; behandel de vraag als vast en test daarna wat er gebeurt als ze verandert'. De buffer van case D (+25%) blijft wel in de STAFFING (aantal lijnen), want een cyclisch rooster moet afwezigheden opvangen.",
         "Vroeger telde bezetting tot de cyclische eis van case D (ROUNDUP(vraag C x 1,25)) als 'buffer ingezet' en was die gratis. Die oude aanpak staat nog in E6 (buffer_rooster = 0,25). De veranderende vraag zit in E8."),
        ("Bezetting", f"Minstens {I['t1_min_rooster']:.0f} type-1 verpleegkundige per dienst in het maandrooster; {I['t1_min_cyclisch']} in het cyclische rooster.",
         "Hoofdstuk 5. Case D verhoogt dat met 25% (=2) voor de staffing.", ""),
        ("Uren", "9u-dienst = 8 betaalde uren, 6u Late = 6 betaalde uren. Een 5-dagenlijn Late = 0,75 FTE.",
         "Overgenomen uit memo 2 / case D.", ""),
        ("Uren", "[feedback] Doeluren per 4 weken = tewerkstelling x 160 u. Enkel als iemand MEER vrije dagen vraagt (100) dan zijn contract hem geeft (voltijds 8 per 4 weken), is het verschil vakantie en dalen de doeluren.",
         "Prof: 'zorg dat wie je inplant ongeveer 40 u werkt, of 20 u als deeltijds'. De 100-dagen zijn voor het grootste deel gewone vrije dagen (gemiddeld ~10 per 4 weken). De vroegere versie verminderde de doeluren per 100-dag en plande verpleegkundigen dus structureel te weinig in.",
         "Gevolg: vakantie in deze maand = " + ", ".join(f"{d} {100 * res['vakantie'][d]:.1f}%" for d in DEPTS) + " van de contractdagen, dicht bij de 1/12 (8,3%) die de prof als realistisch noemt: de maand is representatief."),
        ("Uren", "[nieuw 01/12] GEEN OVERUREN (harde regel in alle methodes en scenario's: verticaal, automatisch, simulated annealing, ILP, E6-E9): niemand werkt meer betaalde uren dan zijn doeluren.",
         "Groepsbeslissing. Een deeltijdse krijgt een volledige 5-dagenlijn (sectie 6.4); in het cyclische referentierooster (methode 0) worden de diensten boven de doeluren geschrapt waar de bezetting het hoogst is. Minder werken dan de doeluren mag wel (onbenutte uren, eerlijkheid 5 per 8 u).",
         "Gevolg: de manuele methode en het rooster zonder aanwervingen houden meer tekorten (ze dekten gaten vroeger met overuren); de ILP-roosters veranderen niet."),
        ("Kost", "[feedback] Personeelskost = contractloon van IEDEREEN op de loonlijst (tewerkstelling x 160 u x basisuurloon, ook tijdens verlof of als hij minder ingepland wordt) + toeslagen van de gewerkte diensten (nacht, Late, weekend; tabel 9.16). Overuren zijn niet toegelaten (zie 'Uren').",
         "Prof: 'ook wie met verlof is kost geld; reken niet enkel de mensen die werken'. Basisuurloon = Early-weekloon / 8 (type 1: 20 EUR/u, type 2: 15 EUR/u). Jaar = 13 x 4 weken.",
         "De kolom 'Overuren' in E5 blijft staan als controle en is overal 0. De oude maatstaf (enkel gewerkte diensten) staat in E5 ter vergelijking."),
        ("Cyclisch rooster", "Beleid S1 uit case D: 5 dagen op / 2 af, geen identiek weekend; lijnen opnieuw berekend met de twee-staps methode van Pedro.",
         "Voorkeur van Annabelle én aanbeveling van memo 2. " + (
             "Eén keer afronden (eenmaal_afronden = 1): bewust andere lijnen dan ons Excel van case D (dat rondt dubbel af); "
             "met eenmaal_afronden = 0 vindt het model exact de lijnen en weekkost van case D."
             if I.get("eenmaal_afronden") and I.get("vraag_c") else
             "Gecontroleerd: dezelfde aantallen lijnen en weekkost als ons Excel-model van case D." if I.get("ctrl_ok", True)
             else "LET OP: afwijking t.o.v. het Excel-model van case D."), ""),
        ("Cyclisch rooster", "Eis per dienst voor de roosterlijnen = ROUNDUP(onafgeronde vraag van case C x (1 + buffer)) "
                             + ("(eenmaal_afronden = 1): één keer afronden, helemaal op het einde: " if I.get("eenmaal_afronden") and I.get("vraag_c")
                                else "(eenmaal_afronden = 0 -> ROUNDUP(ROUNDUP(vraag C) x (1 + buffer)), zoals case D): ")
                             + ", ".join(f"{d} {'/'.join(str(x) for x in I['cyc'][d])}" for d in DEPTS) + ".",
         "Bufferanalyse: case C rondde de vraag af naar hele verpleegkundigen en case D rondde na de 25% buffer opnieuw af. "
         "Een afgeronde uitkomst is een beslissing, geen nieuwe input; afronden hoort één keer. Service level, piekdag, 25% buffer "
         "en 5 op / 2 af blijven hetzelfde.",
         "Het maandrooster dekt nog steeds het minimum = ROUNDUP(vraag C) (A 9/9/7, B 6/6/4, C 5/5/3, D 8/8/6): dat is voor elke dienst "
         "dezelfde, enige afronding."),
        ("Cyclisch rooster", "Part-timers krijgen een volledige 5-dagenlijn; hun extra vrije dagen worden pas in het maandrooster gepland.",
         "Sectie 6.4.", ""),
        ("Giano", "Stap 0-3 zoals in de case: budget per (type, startdag, dienst); score +10 / +5 / +1; niet toewijzen als score >= 10; volgorde type 1, Night, Early, Late; type 1 mag een type-2-lijn nemen.",
         "Letterlijk de procedure van sectie 6.4 (zie vorige versie voor de details per stap).", "De ILP-benchmark in E3 toont een volgorde-onafhankelijke toewijzing."),
        ("Giano stap 2b", "[feedback] Wie in zijn eigen departement geen lijn krijgt, wordt eerst definitief OVERGEPLAATST naar een open lijn in een ander departement (zelfde keuzeregels, score < 10), vóór er extern aangeworven wordt.",
         f"Prof: floating nurses enkel minimaal, plafond ongeveer 2% (max_floating = {100 * I['max_floating']:.0f}%). Vroeger gingen 10 van de 137 verpleegkundigen (7%) naar de pool. Een definitieve overplaatsing krijgt nu een eenmalige heroriënteringskost voor {int(I['herorient_diensten'])} inwerkdiensten van 8 uur; de inwerkproductiviteit is {100 * I['herorient_productiviteit']:.0f}% en {100 * I['herorient_begeleiding']:.0f}% van een dienst wordt begeleid door een vaste type-1-collega.",
         "Overgeplaatste verpleegkundigen houden hun eigen voorkeuren en verlof."),
        ("Heroriënteringskost", f"Eenmalige kost per definitieve overplaatsing = {int(I['herorient_diensten'])} × 8 uur × [(1 − {I['herorient_productiviteit']:.2f}) × basisuurloon van het type + {I['herorient_begeleiding']:.2f} × basisuurloon type 1]. De controles geven type 2 = 300 EUR en type 1 = 360 EUR.",
         "Gnanlet & Gilland (2014), European Journal of Operational Research 238(1), 254-269, DOI 10.1016/j.ejor.2014.03.033: lagere productiviteit bij uitwisselbaarheid tussen verpleegafdelingen.",
         "Deze eenmalige kost telt apart in E3 en E9 en niet in het jaarlijkse personeelsbudget; een toekomstige dienst in de floating pool krijgt bij case F een aparte float_dienstkost."),
        ("Giano stap 3", "Aanwerving: tewerkstelling = resterend budget, afgerond op 0,25 (min. 0,5). Voorkeuren nieuwe verpleegkundigen = 5 overal.",
         "Realistische contracten; 'all equal and indifferent' (sectie 6.4).", "In E7 beslist het model zelf welke aanwervingen nodig zijn."),
        ("Maandrooster", "Horizon 28 dagen = 4 x het cyclische weekrooster. Harde regels: 1 dienst per dag, verlof, contractregels, max. 6 werkdagen per week én op rij, geen Early/Late na Night.",
         "Sectie 6.2 + de template-code van de prof (max. 6 opeenvolgende werkdagen).", ""),
        ("Maandrooster", f"Gewichten tabel 9.18: tekort {g['W_tekort']:.0f}, voorkeur {g['W_voorkeur']:.0f} per aversiepunt, surplus {g['W_overbezetting']:.0f}, eerlijkheid {g['W_eerlijkheid']:.0f}. Cyclisch rooster ('To be decided'): {g['W_cyclisch']:.0f} per afwijkende dag.",
         "De case laat het gewicht van het cyclische rooster open ('only slightly interested').", "E6 en vooral E7 tonen het effect van andere gewichten."),
        ("Afstand", "[feedback] Afstandsmaat tot het cyclische rooster van case D: % cellen (verpleegkundige x dag, zonder verlof) dat afwijkt, opgesplitst in extra werkdag, geschrapte werkdag en andere dienst + afstand in bezetting.",
         "Prof: 'je hebt een programma nodig dat meet hoe ver je rooster van het cyclische beginrooster afwijkt'. Hoe dichter bij cyclisch, hoe meer structuur.",
         "Een niet-gebruikte aanwerving (E7) telt als geschrapte lijn."),
        ("Methoden", "Verticaal (huidige methode), automatisch (verticaal + horizontale DP + verticale ruil), SIMULATED ANNEALING en exact ILP worden op dezelfde staffing en doelfunctie vergeleken.",
         "Sectie 6.2-6.4 + [feedback] les meta-heuristieken: 'start met het cyclische rooster en optimaliseer dan'.", ""),
        ("Simulated annealing", f"[feedback] Start = cyclisch rooster D (+ verlof). Zet: dienst van één cel wijzigen (70%) of twee verpleegkundigen op dezelfde dag ruilen (30%); zetten die een harde regel breken worden overgeslagen. T van {I['sa_T0']:g} naar {I['sa_Teind']:g}, afkoelen elke 10 stappen, {int(I['sa_iteraties']):,} stappen.".replace(",", "."),
         "Representatie = de roostermatrix zelf: elke zet is klein en snel te evalueren (enkel het verschil in strafkost wordt berekend). Hete start = diversificatie, koude eindfase = intensificatie; het beste rooster ooit wordt bewaard. Vaste seed = reproduceerbaar.",
         "Een genetisch algoritme kan ook, maar crossover van twee roosters breekt makkelijk harde regels (reeksen, nachtrust); SA met haalbare zetten is eenvoudiger en robuuster."),
        ("ILP", f"[feedback] Exact ILP (HiGHS) met tolerance gap {100 * I['mip_gap']:.1f}% en warme start met het beste heuristische rooster.",
         "Prof: 'zet een tolerance gap van 0,2 à 0,5' (gelezen als procent): de solver stopt zodra bewezen is dat de oplossing hoogstens zoveel van het optimum ligt. Scheelt rekentijd, vooral in de sweep.",
         "Lukt het ILP niet (geen solver, tijdslimiet zonder oplossing), dan gebruikt het model automatisch het beste heuristische rooster."),
        ("Gewichtensweep", "[feedback] E7: veel ILP-roosters met willekeurige gewichten voor kost (per EUR), patiënttevredenheid (beloning per verpleegkundige-dienst boven het minimum), voorkeuren en cyclisch rooster; het model kiest zelf welke aanwervingen nodig zijn.",
         "Prof: 'verander de gewichten, draai het ~1000 keer en toon wat een punt tevredenheid kost'. Kost moet expliciet in euro meetellen, anders blijft de kost (vaste lonen) in elke run gelijk. Daarom zijn aanwervingen in de sweep optioneel: dát is de hefboom tussen kost en tevredenheid.",
         f"Standaard {int(I['sweep_runs'])} roosters (enkele minuten, alle processorkernen); python case_e.py --sweep 1000 voor de volledige versie."),
        ("Gewichtensweep", "Prijs van een punt = helling van de efficiënte grens: regressie van de kost op patiënt- en verpleegkundigenpunten over de Pareto-roosters zonder tekort.",
         "Pareto-efficiënt = geen ander rooster is goedkoper én beter voor patiënten én voor verpleegkundigen. Enkel die punten zijn echte keuzes.",
         "De tabel 'Richtingen' geeft concrete alternatieven: goedkoopst, meeste patiënt- of verpleegkundigentevredenheid, dichtst bij cyclisch, evenwicht."),
        ("Vraaggevoeligheid", "[feedback] E8: vraag bij het service level (= case C) -10%, +10%, +20%, +25%; gemiddelde vraag (service level 50%) +0%, +10%, +20%; en 5% extra afwezigheid, met vaste staffing. Telkens onafgeronde vraag x factor, één keer naar boven afgerond.",
         "Prof: 'behandel de vraag als vast en zeg daarna wat er gebeurt als ze verandert'.", ""),
        ("Buffer", "[nieuw] E9: buffer van case D 0, 10, 15, 20 en 25% (5% geeft dezelfde lijnen als 10%). Per buffer nieuwe lijnen (zelfde methode als case D, type-1-eis ceil(1 x (1 + buffer))), Giano met overplaatsing en een exact ILP-maandrooster; het rooster dekt altijd enkel het minimum van case C.",
         "Prof: 'is 25% genoeg? Dat weet je pas na case E'. " + onbenut_zin(res) + "De sweep toont wat elke stap buffer kost en oplevert.",
         "Wie bij een lage buffer geen lijn krijgt, gaat naar de floating pool (geen ontslagen) en wordt betaald: dat loon telt mee in de kost van het ziekenhuis. Bij 25% is het rooster exact dat van E4/E5."),
        ("Gevoeligheid", "[nieuw] E10: drempel van Giano 1 tot 50 (= F + H: straf voor aanwerven + straf voor naar de pool sturen), strafkosten voor wensen (andere dienst 5/8/10, dagwens 1/2/3/5) en minimum type 1 per dienst (0/1/2).",
         "Dit zijn eigen keuzes (de case geeft enkel voorbeelden: 'e.g. 10', 'e.g. 5', 'small penalty'). Een gevoeligheidsanalyse toont of de conclusie ervan afhangt.",
         "'Kan niet' telt in E10 als 1000 i.p.v. 10, zodat een drempel boven 10 nooit een verboden lijn toelaat (bij drempel 10 identiek aan de basis)."),
        ("Inleverbestand", "[nieuw] case_e.py vult het invulbestand van de cursus (bronbestanden/Case_E_input_ingevuld.xlsx, cases A-C al ingevuld) en schrijft Case_E_inleverbestand.xlsx: cyclisch rooster, voorkeuren E/D/L/N/F + tewerkstelling + type, regels en het maandrooster (exact ILP) per departement.",
         "Zo komt het inleverbestand altijd overeen met de laatste run. Codes zoals de template: 0 vrij, 1 Early, 2 Late, 3 Night. Nieuwe aanwervingen krijgen een personeelsnummer 301/302 + departement + volgend nummer.",
         "Regels in het blad Constraints: max 20 diensten (160 u / 8 u), max 6 op rij, geen identiek weekend. Minimum 0, want minder werken dan het contract is toegelaten (onbenutte uren); overuren zijn verboden."),
        ("Verlof", "[nieuw] E9: scenario 'verlof weigerbaar': een verlofdag mag ingepland worden tegen 100 strafpunten (de score 100 van tabel 9.20 = 'leave' 100 in tabel 9.18). Basisregel blijft: verlof altijd toegekend.",
         "Sectie 6.2 zegt dat verlof altijd toegekend wordt; tabel 9.18 geeft verlof toch een strafkost van 100, even zwaar als een tekort. Het scenario toont wat de regel kost (tekorten, vooral in D) en hoeveel verlof je moet weigeren om alles te dekken.",
         "Beleidskeuze voor het ziekenhuis: bv. 'verlof mag geweigerd worden als een dienst anders onder het minimum zakt'."),
        ("Kosten", "Budgettoets t.o.v. het budget van case B (60% service level).", "Sluit aan bij de budgetvraag van case B/D.",
         "Pool-verpleegkundigen worden niet aan een departement aangerekend."),
    ]
    return [[i + 1] + list(k) for i, k in enumerate(K)]


# ----------------------------------------------------------------------------
def maak_grafieken(res, map_):
    """PNG-grafieken voor het rapport (Engels, want het rapport is in het Engels)."""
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
    # methodevergelijking: afstand tot cyclisch vs strafkost per departement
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
    # vraaggevoeligheid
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
    # E9: buffer -> kost tegenover dekking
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
        ax.set_title("Buffer of case D (0-25%): cost against coverage, whole hospital", loc="left", fontsize=11)
        ax.legend(frameon=False, loc="upper left")
        fig.tight_layout()
        p = os.path.join(map_, "E9_buffer_cost_vs_coverage.png")
        fig.savefig(p)
        plt.close(fig)
        gemaakt.append(p)
    print(f"  {len(gemaakt)} PNG-grafieken in {map_}")
    return gemaakt


# ----------------------------------------------------------------------------
def _buf_label(b):
    return f"{100 * b:.0f}%"


def buffer_marginaal(rijen):
    """Per stap buffer (verlof altijd toegekend): extra kost en extra dekking."""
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


def nl(x, f=".1f"):
    """Getal met decimale komma (Nederlands)."""
    return format(x, f).replace(".", ",")


def buffer_kern(res):
    """Kernboodschappen van E9 (voor Overzicht en E9)."""
    rij = res["buffersweep"]["rijen"]
    I = res["I"]
    h = {r["buffer"]: r for r in rij if r["verlof_hard"]}
    w = {r["buffer"]: r for r in rij if not r["verlof_hard"]}
    basis = h.get(I["buffer"], h[max(h)])
    c = []
    c.append("Buffer (E9): " + "; ".join(
        f"{_buf_label(b)}: {eur(r['kost'] * 13)} EUR/jaar, {nl(100 * r['pct_gedekt'])}% diensten volledig gedekt, "
        f"{r['tekort']} tekorten, {eur(r['uren_onbenut'])} onbenutte uren per 4 w" for b, r in sorted(h.items()))
        + " (verlof altijd toegekend).")
    vol = [b for b in sorted(w) if w[b]["tekort"] == 0]
    if vol:
        b0 = vol[0]
        r = w[b0]
        c.append(f"Mag verlof geweigerd worden (straf 100, tabel 9.18), dan is elke dienst gedekt vanaf {_buf_label(b0)} buffer, "
                 f"met {nl(100 * r['verlof_toegekend'])}% van de verlofdagen toegekend ({r['verlof_geweigerd']} van "
                 f"{eur(sum(x['verlof_dagen'] for x in r['dept'].values()))} geweigerd). Dat kost {eur(r['kost'] * 13)} EUR per "
                 f"jaar, {eur((basis['kost'] - r['kost']) * 13)} EUR minder dan {_buf_label(I['buffer'])} buffer met verlof altijd toegekend "
                 f"({nl(100 * (r['kost'] / basis['kost'] - 1), '+.1f')}%), en de onbenutte uren dalen van {eur(basis['uren_onbenut'])} "
                 f"naar {eur(r['uren_onbenut'])} per 4 weken.")
    wb_ = w.get(I["buffer"])
    if wb_:
        dd = wb_["dept"]["D"]
        c.append(f"Bij {_buf_label(I['buffer'])} buffer haalt verlof weigerbaar ook de laatste tekorten weg (D: {basis['dept']['D']['tekort'] + basis['dept']['D']['tekort_t1']} "
                 f"-> {dd['tekort'] + dd['tekort_t1']}) door {dd['verlof_geweigerd']} van de {dd['verlof_dagen']} verlofdagen in D te "
                 f"weigeren ({nl(100 * dd['verlof_toegekend'])}% toegekend).")
    m = buffer_marginaal(rij)
    if m:
        c.append("Marginaal (verlof altijd toegekend): " + "; ".join(
            f"{_buf_label(x['van'])} -> {_buf_label(x['naar'])}: +{eur(x['extra_kost'])} EUR/jaar voor "
            f"{nl(x['extra_pp'], '+.1f')} procentpunt gedekte diensten"
            + (f" (ongeveer {eur(x['kost_per_tekort'])} EUR per vermeden tekort-dienst)" if x["kost_per_tekort"] else "")
            for x in m) + ". Elke stap buffer voegt vooral onbenutte uren toe.")
    return c


def schrijf_buffer(wb, res):
    I = res["I"]
    bs = res["buffersweep"]
    rij = bs["rijen"]
    budget = sum(I["budget"].get(d) or 0 for d in DEPTS)
    ws = wb.create_sheet("E9_Buffer_en_verlof")
    breedtes(ws, [10, 22, 22, 9, 10, 10, 11, 8, 15, 11, 11, 11, 11, 9, 12, 15, 11, 11, 12, 16])
    r = tekst(ws, 1, "E9  -  Is 25% buffer nodig? Buffersweep (0-25%) en verlof altijd toegekend of weigerbaar", TITEL, 20)
    r = tekst(ws, r, "Per buffer: cyclische eis = " + ("ONAFGERONDE vraag van case C" if I.get("eenmaal_afronden") and I.get("vraag_c") else "minimum van case C") + " x (1 + buffer), naar boven afgerond, en type 1 = ceil(1 x "
                     "(1 + buffer)) -> nieuwe roosterlijnen (case D, beleid S1) -> Giano met overplaatsing -> exact ILP-"
                     "maandrooster (gewichten tabel 9.18, gap 1%). Het maandrooster dekt altijd enkel het minimum van case C. "
                     "'Verlof weigerbaar': een verlofdag mag toch ingepland worden tegen 100 strafpunten (tabel 9.18). "
                     "Kost = personeelskost van de vier departementen + het loon van wie in de floating pool zit (wie geen lijn "
                     "krijgt, wordt niet ontslagen). De eenmalige heroriënteringskost wordt apart getoond en niet ×13 in de jaarlijkse kost. "
                     "Gnanlet & Gilland (2014), DOI 10.1016/j.ejor.2014.03.033 onderbouwt de productiviteitslogica.",
              kolommen=20, hoogte=85)
    r += 1
    r = tekst(ws, r, "Tabel 1. Ziekenhuis (vier departementen samen)", SUB, 18)
    rows = []
    for x in rij:
        rows.append([_buf_label(x["buffer"]), "altijd toegekend" if x["verlof_hard"] else "weigerbaar (straf 100)",
                     "  ".join(f"{d} {'/'.join(map(str, x['eis'][d]))}" for d in DEPTS), x["lijnen"], x["mensen"],
                     x["aanw_n"], x["aanw_fte"], x["pool"], x["herorient_kost"],
                     x["kost"] * 13, x["kost"] * 13 + x["herorient_kost"],
                     x["kost"] * 13 / budget if budget else None,
                     x["pct_gedekt"], x["tekort"], x["uren_onbenut"], x["kost_onbenut"] * 13, x["sterke_aversie"],
                     x["verlof_toegekend"], x["verlof_geweigerd"]])
    r = tabel(ws, r, ["Buffer", "Verlof", "Cyclische eis E/L/N", "Lijnen", "Verpl. (incl. pool)", "Aanwer-vingen (#)",
                      "Aanwer-vingen (FTE)", "Pool", "Heroriënteringskost (eenmalig)",
                      "Personeelskost per jaar", "Kost jaar 1 incl. heroriëntering", "% budget B",
                      "Diensten volledig gedekt", "Tekort (4 w)", "Onbenutte uren (4 w)",
                      "Onbenut + pool (EUR/jaar)", "Diensten sterke aversie (7-9)",
                      "Verlof toegekend", "Verlofdagen geweigerd"], rows,
              fmt=[None, None, None, "0", "0", "0", "0.00", "0", "#,##0", "#,##0", "#,##0", "0.0%", "0.0%", "0", "#,##0", "#,##0", "0",
                   "0.0%", "0"])
    ws.row_dimensions[r - len(rows) - 2].height = 45
    for rr in range(r - len(rows) - 1, r - 1):
        ws.cell(rr, 3).alignment = WRAP
        ws.row_dimensions[rr].height = 30
    r = tekst(ws, r, "Tabel 2. Wat kost een stap extra buffer? (verlof altijd toegekend)", SUB, 18)
    m = buffer_marginaal(rij)
    rows = [[f"{_buf_label(x['van'])} -> {_buf_label(x['naar'])}", x["extra_kost"], x["extra_pp"] / 100, x["minder_tekort"],
             x["kost_per_pp"], x["kost_per_tekort"], x["extra_onbenut"]] for x in m]
    r = tabel(ws, r, ["Stap", "Extra kost per jaar", "Extra diensten volledig gedekt (pp)", "Minder tekorten (4 w)",
                      "Kost per procentpunt", "Kost per vermeden tekort-dienst", "Extra onbenutte uren (4 w)"], rows,
              fmt=[None, "#,##0", "0.0%", "0", "#,##0", "#,##0", "#,##0"])
    ws.row_dimensions[r - len(rows) - 2].height = 45
    r = tekst(ws, r, "Tabel 3. Per departement", SUB, 18)
    rows = []
    for x in rij:
        for d in DEPTS:
            v = x["dept"][d]
            rows.append([_buf_label(x["buffer"]), "altijd toegekend" if x["verlof_hard"] else "weigerbaar", d,
                         "/".join(map(str, x["eis"][d])), v["lijnen"], v["mensen"], v["aanw_fte"], v["in_"], v["uit"],
                         v["kost"] * 13, v["kost"] * 13 / I["budget"][d] if I["budget"].get(d) else None, v["pct_gedekt"],
                         v["tekort"] + v["tekort_t1"], v["uren_onbenut"], v["sterke_aversie"], v["verlof_toegekend"],
                         v["verlof_geweigerd"], v["status"]])
    r = tabel(ws, r, ["Buffer", "Verlof", "Dept", "Cyclische eis E/L/N", "Lijnen", "Verpl.", "Aanwervingen (FTE)",
                      "Overgeplaatst IN", "Overgeplaatst UIT", "Personeelskost per jaar", "% budget B",
                      "Diensten volledig gedekt", "Tekort (4 w)", "Onbenutte uren (4 w)", "Diensten sterke aversie (7-9)",
                      "Verlof toegekend", "Verlofdagen geweigerd", "Status solver"], rows,
              fmt=[None, None, None, None, "0", "0", "0.00", "0", "0", "#,##0", "0.0%", "0.0%", "0", "#,##0", "0", "0.0%",
                   "0", None])
    ws.row_dimensions[r - len(rows) - 2].height = 45
    r = tekst(ws, r, "Wat leren we uit E9?", SUB, 18)
    for c in buffer_kern(res):
        r = tekst(ws, r, "• " + c, kolommen=18, hoogte=max(30, 15 * (len(c) // 140 + 1)))
    r = tekst(ws, r, "• Lezing: de buffer van case D zit in het aantal mensen, niet in de eis van het maandrooster. Een hogere "
                     "buffer koopt vooral onbenutte uren (betaald, niet ingepland); die vangen wel een hogere vraag of ziekte "
                     "op (E8). Verlof weigerbaar is een beleidskeuze: het ziekenhuis beslist of een paar geweigerde verlofdagen "
                     "opwegen tegen een lagere buffer.", kolommen=18, hoogte=45)
    tekst(ws, r, f"Rekentijd E9: {bs['rekentijd']:.0f} s.", kolommen=18)


# ----------------------------------------------------------------------------
def gevoelig_kern(res):
    g = res["gevoelig_giano"]
    I = res["I"]
    c = []
    dr = g["drempel"]
    basis = next(m for m in dr if m["basis"])
    stabiel = [m["waarde"] for m in dr if all(m[k] == basis[k] for k in ("geplaatst", "pool", "aanw_n", "verhuisd"))
               and abs(m["aanw_fte"] - basis["aanw_fte"]) < 1e-9]
    vanaf = min((x for x in stabiel if all(y in stabiel for y in [v["waarde"] for v in dr if v["waarde"] >= x])), default=None)
    laag = dr[0]
    c.append(f"Drempel (= F + H): bij {laag['waarde']} mogen enkel perfecte matches; dan gaan {laag['pool']} verpleegkundigen naar "
             f"de pool en worden er {laag['aanw_n']} ({nl(laag['aanw_fte'], '.2f')} FTE) aangeworven. "
             + (f"Vanaf {vanaf} is het resultaat gelijk aan onze basis (drempel {I['drempel']:.0f}): {basis['aanw_n']} aanwervingen "
                f"({nl(basis['aanw_fte'], '.2f')} FTE), pool {basis['pool']}. Onze keuze zit dus in het stabiele gebied."
                if vanaf is not None else "Het resultaat verandert ook boven onze drempel: de keuze moet verantwoord worden."))
    w = g["wensen"]
    wb_ = next(m for m in w if m["basis"])
    beste = min(w, key=lambda m: (m["dienstwens_gebroken"] + m["dagwens_gebroken"], m["aanw_fte"]))
    c.append(f"Strafkosten voor wensen: basis (andere dienst {I['P_geen_voorkeur']:.0f}, dagwens {I['P_dag']:.0f}) breekt "
             f"{wb_['dienstwens_gebroken']} dienstwensen en {wb_['dagwens_gebroken']} dagwensen met {nl(wb_['aanw_fte'], '.2f')} FTE "
             f"aanwervingen. Met {beste['waarde'][0]}/{beste['waarde'][1]} zijn dat {beste['dienstwens_gebroken']} en "
             f"{beste['dagwens_gebroken']}, met {nl(beste['aanw_fte'], '.2f')} FTE aanwervingen en een loonkost van "
             f"{eur(beste['loonkost_jaar'])} EUR per jaar (basis {eur(wb_['loonkost_jaar'])} EUR).")
    t = {}
    for x in res["gevoelig_type1"]:
        a = t.setdefault(x["t1"], dict(tekort=0, t1=0, gedekt=0.0, av=0))
        a["tekort"] += x["tekort"]
        a["t1"] += x["tekort_t1"]
        a["gedekt"] += x["pct_gedekt"] / len(DEPTS)
        a["av"] += x["sterke_aversie"]
    c.append("Minimum type 1 per dienst (zelfde staffing, ILP): " + "; ".join(
        f"{k}: {v['tekort']} ontbrekende verpleegkundigen, {v['t1']} ontbrekende type 1, {nl(100 * v['gedekt'])}% diensten "
        f"volledig gedekt, {v['av']} diensten met sterke aversie" for k, v in sorted(t.items()))
        + ". Met 2 type 1 per dienst (het niveau van case D) ontstaan type-1-gaten op dagen dat veel type 1 met verlof zijn.")
    return c


def schrijf_gevoelig(wb, res):
    g = res["gevoelig_giano"]
    ws = wb.create_sheet("E10_Gevoeligheid")
    breedtes(ws, [22, 12, 12, 10, 14, 16, 14, 16, 16, 18, 10])
    r = tekst(ws, 1, "E10  -  Gevoeligheid van eigen keuzes (Giano en type-1-minimum)", TITEL, 11)
    r = tekst(ws, r, "Telkens één keuze anders, al de rest gelijk. Tabel 1 en 2: de toewijzing van Giano voor het hele ziekenhuis "
                     "(met overplaatsing), op de lijnen van case D. Tabel 3: het maandrooster (exact ILP) met dezelfde staffing. "
                     "Loonkost = contractloon van iedereen op de loonlijst (ook de pool), per jaar.", kolommen=11, hoogte=45)
    kop = ["Geplaatst (huidig)", "Verhuisd", "Pool", "Aanwervingen (#)", "Aanwervingen (FTE)", "Som voorkeurscore",
           "Dienstwensen gebroken", "Dagwensen gebroken", "Loonkost staffing per jaar", "Basis?"]
    fmt = [None, "0", "0", "0", "0", "0.00", "0", "0", "0", "#,##0", None]

    def rij(m, label):
        return [label, m["geplaatst"], m["verhuisd"], m["pool"], m["aanw_n"], m["aanw_fte"], m["score"],
                m["dienstwens_gebroken"], m["dagwens_gebroken"], m["loonkost_jaar"], "ja" if m["basis"] else ""]
    r = tekst(ws, r + 1, "Tabel 1. Drempel van Giano (= F + H): een verpleegkundige krijgt enkel een lijn als haar score lager is", SUB, 11)
    r = tabel(ws, r, ["Drempel"] + kop, [rij(m, m["waarde"]) for m in g["drempel"]], fmt=fmt)
    ws.row_dimensions[r - len(g["drempel"]) - 2].height = 45
    r = tekst(ws, r, "Tabel 2. Strafkosten voor wensen in Giano (andere dienst / per gebroken dagwens)", SUB, 11)
    r = tabel(ws, r, ["Andere dienst / dagwens"] + kop, [rij(m, f"{m['waarde'][0]} / {m['waarde'][1]}") for m in g["wensen"]], fmt=fmt)
    ws.row_dimensions[r - len(g["wensen"]) - 2].height = 45
    r = tekst(ws, r, "Tabel 3. Minimum type 1 per dienst in het maandrooster (zelfde staffing, exact ILP)", SUB, 11)
    rows = [[x["t1"], x["dept"], x["tekort"], x["tekort_t1"], x["pct_gedekt"], x["boven_min"], x["sterke_aversie"],
             x["voorkeur"], x["kost"] * 13, x["status"]] for x in res["gevoelig_type1"]]
    r = tabel(ws, r, ["Type 1 per dienst", "Dept", "Ontbrekende verpl.", "Ontbrekende type 1", "Diensten volledig gedekt",
                      "Boven minimum", "Diensten sterke aversie (7-9)", "Som aversie", "Personeelskost per jaar", "Status solver"],
              rows, fmt=[None, None, "0", "0", "0.0%", "0", "0", "#,##0", "#,##0", None])
    ws.row_dimensions[r - len(rows) - 2].height = 45
    r = tekst(ws, r, "Tabel 4. Gevoeligheid heroriënteringskost", SUB, 11)
    hrows = [[x["productiviteit"], x["diensten"], x["verhuisd"], x["kost"],
              "ja" if x["goedkoper_dan_pool"] else "nee",
              x["pool_maand_kost"], x["breakeven_diensten"]] for x in res["gevoelig_herorient"]]
    r = tabel(ws, r, ["Productiviteit e", "Inwerkdiensten", "Overgeplaatst", "Totale eenmalige kost",
                      "Goedkoper dan pool-loon?", "1 maand pool-loon van de overgeplaatsten", "Break-even inwerkdiensten"],
              hrows, fmt=["0%", "0", "0", "#,##0", None, "#,##0", "0.0"])
    ws.row_dimensions[r - len(hrows) - 2].height = 45
    r = tekst(ws, r, "Wat leren we uit E10?", SUB, 11)
    for c in gevoelig_kern(res):
        r = tekst(ws, r, "• " + c, kolommen=11, hoogte=max(30, 15 * (len(c) // 120 + 1)))
