# Case E – Shift Scheduling (Python)

## Bestanden
| Bestand | Wat |
|---|---|
| `Case_E.xlsx` | **Alles in één Excel**: overzicht + conclusies, keuzes met motivatie, inputs uit case A–D (bladen `In_...` en `gegeven`) en alle resultaten (bladen `E0`–`E10`) |
| `case_e.py` | Het model: cyclisch rooster case D, toewijzing van Giano (+ overplaatsing), verticale / automatische methode, simulated annealing, exact ILP, gewichtensweep, vraaggevoeligheid, buffersweep + verlof weigerbaar |
| `excel_export.py` | Schrijft de resultaten, uitlegteksten en grafieken naar `Case_E.xlsx` en de map `grafieken/` |
| `Case_E_inleverbestand.xlsx` | Het invulbestand van de cursus, door `case_e.py` ingevuld: cyclische roosters, voorkeuren, regels en maandroosters (exact ILP). Bron: `bronbestanden/Case_E_input_ingevuld.xlsx` (cases A–C al ingevuld) |
| `bouw_inputs.py` | Haalt de inputs uit de bronbestanden (case A–D en exhibits) en zet ze in de `In_`-bladen |
| `grafieken/` | PNG-grafieken (Engels, voor het rapport): trade-offs E7, methoden E5, vraaggevoeligheid E8, buffer E9 |
| `bronbestanden/` | Onze eerdere Excel-bestanden, de exhibits en memo 2 |

## Draaien
```
pip install numpy openpyxl "pulp==2.9.0" highspy matplotlib
python case_e.py               # alles, inclusief gewichtensweep E7 (duurt het langst)
python case_e.py --snel        # korte test (kleine sweep), ongeveer 1 minuut
python case_e.py --sweep 1000  # gewichtensweep met 1000 roosters (ongeveer 2x zo lang)
python case_e.py --geen-sweep  # zonder blad E7, ongeveer 3 minuten
python case_e.py --geen-buffersweep  # zonder blad E9
python bouw_inputs.py          # enkel nodig als de bronbestanden veranderen
```
Let op: pulp 3.x/4.x heeft een andere API; gebruik pulp 2.9.0. matplotlib is optioneel (enkel voor de PNG's).

Gewichten of parameters aanpassen? Wijzig de gele cellen in `In_Parameters` en draai `case_e.py` opnieuw.
Sluit `Case_E.xlsx` in Excel voor je het script draait (anders vraagt het script om het te sluiten).
Foute of ontbrekende inputs geven een duidelijke melding; kleine fouten (bv. een lege voorkeurscore) worden opgevangen en staan als waarschuwing bovenaan `Overzicht`.

## Wat is er veranderd na de feedback van de prof (30/11/2026)
- **Geen buffer in het maandrooster**: het rooster dekt enkel het minimum van case C; elke verpleegkundige erboven telt als overbezetting (`buffer_rooster = 0`). De oude aanpak (buffer tot de cyclische eis gratis) staat nog in E6. Een veranderende vraag zit in **E8**.
- **Afstand tot het cyclische rooster van case D**: % afwijkende cellen (extra werkdag / geschrapte dag / andere dienst) en afstand in bezetting, voor elke methode (E5) en elk rooster van de sweep (E7).
- **Realistische kost**: contractloon van iedereen op de loonlijst (ook tijdens verlof en onbenutte uren) + toeslagen + overuren. Doeluren = tewerkstelling x 160 u; enkel echte vakantie (meer vrije dagen dan het contract geeft) verlaagt ze. De vakantie in de maand is 6,7–9,1%, dicht bij 1/12: de maand is representatief.
- **Floating pool max. 2%**: overtallige verpleegkundigen van C en D worden eerst overgeplaatst naar open lijnen in A (stap 2b), vóór er extern aangeworven wordt. Pool nu 0, aanwervingen A 11,5 FTE i.p.v. 17,5.
- **Simulated annealing** (start = cyclisch rooster D) naast verticaal, automatisch en ILP.
- **ILP met tolerance gap** (`mip_gap = 0,005`).
- **Gewichtensweep (E7)**: standaard 500 ILP-roosters met andere gewichten voor kost, patiënt- en verpleegkundigentevredenheid; het model kiest zelf hoeveel aanwervingen nodig zijn. Trade-off-grafieken, Pareto-roosters, prijs van een tevredenheidspunt en vijf alternatieven.

## Toegevoegd op 01/12/2026: buffersweep en verlof weigerbaar (blad E9)
Na de vergelijking met de andere versie van case E (`Case_E_Versie_2`). De vorige bestanden staan in `archief_versie_30nov/`. E0 tot E8 geven exact dezelfde cijfers als voorheen.
- **Buffersweep**: de buffer van case D is 0, 10, 15, 20 en 25%. Per buffer: nieuwe lijnen, Giano met overplaatsing en een exact ILP-maandrooster voor alle afdelingen. De kost bevat ook het loon van wie in de floating pool zit. Bij 25% is het rooster hetzelfde als in E4/E5.
- **Verlof weigerbaar**: een verlofdag mag ingepland worden tegen 100 strafpunten (tabel 9.18). De basisregel blijft "verlof altijd toegekend".
- Grafiek: `grafieken/E9_buffer_cost_vs_coverage.png`.
- Belangrijkste uitkomst (nog met dubbele afronding, zie 07/12): met verlof altijd toegekend geeft 25% buffer 99,4% gedekte diensten voor 5,50 M€ per jaar en 5.202 onbenutte uren per 4 weken. Mag verlof geweigerd worden, dan dekt 10% buffer alles (98,7% van het verlof toegekend) voor 5,11 M€: 394.000 € per jaar minder en 2.856 onbenutte uren.

## Toegevoegd op 01/12/2026 (namiddag): geen overuren (harde regel)
Niemand werkt meer betaalde uren dan zijn doeluren, in alle methodes en scenario's (verticaal, automatisch, SA, ILP, E6 tot E9). Het cyclische referentierooster schrapt de diensten boven de doeluren waar de bezetting het hoogst is. Vorige versie (met overuren): `archief_versie_01dec_met_overuren/`. Rekentijd nu ongeveer 10 minuten (E7 duurt langer).

## Toegevoegd op 01/12/2026 (namiddag, 2): inleverbestand en blad E10
- **Inleverbestand**: `case_e.py` vult na elke run het invulbestand van de cursus in en schrijft `Case_E_inleverbestand.xlsx`. Codes: 0 vrij, 1 Early, 2 Late, 3 Night. Nieuwe aanwervingen krijgen een personeelsnummer 301/302 + departement + volgend nummer.
- **Blad E10_Gevoeligheid**: drempel van Giano (= F + H) van 1 tot 50, strafkosten voor wensen in Giano (andere dienst 5/8/10, dagwens 1/2/3/5) en minimum type 1 per dienst (0/1/2).
- **E9** gaat nu tot 50% buffer (30, 40 en 50% erbij).

## Toegevoegd op 07/12/2026: één keer afronden en geen tijdslimiet
Na de bufferanalyse (`bronbestanden/Buffer_analyse.xlsx` en `Buffers in de zorgvraag.html`).
- **Eén keer afronden**: case C rondde de vraag per dienst af (`C_Dept_X_9h` rij 13) en case D rondde na de 25% buffer opnieuw af (`D_Inputs` B13:D16). Nu is de eis van D = ROUNDUP(onafgeronde vraag C x (1 + buffer)). De onafgeronde vraag staat in `In_Parameters` L-N. Schakelaar `eenmaal_afronden` (gele cel): 1 = één keer afronden, 0 = oude dubbele afronding (geeft exact de 144 lijnen van case D). Service level 66%/55%, piekdag, 25% buffer en 5 op / 2 af blijven hetzelfde; het maandrooster dekt nog steeds het minimum van case C.
- Geldt in E1 (lijnen), E6 (oude aanpak: bovengrens = cyclische eis D), E8 (vraag +25%) en E9 (buffersweep).
- **Geen tijdslimiet** meer voor de ILP's (`ilp_tijdslimiet = 0`): elk ILP stopt pas als het bewezen binnen de gap ligt (0,5%, in E8-E10 1%), zodat elke run dezelfde roosters geeft. Uitzondering: de gewichtensweep E7 houdt een limiet van 20 s per rooster (zonder limiet duurt de sweep uren; het is een verkenning van afwegingen).
- Resultaat (25% buffer, verlof altijd toegekend) oud -> nieuw: 144 -> 134 lijnen (A 45, B 27, C 24, D 38; type 1/2: 36/98), aanwervingen 20,25 -> 14,25 FTE, floating pool 0 -> 2, personeelskost 5,50 -> 5,31 M€ per jaar, gedekte diensten 99,4% -> 97,9%, onbenutte uren 5.202 -> 4.036 per 4 weken. Met verlof weigerbaar dekt 10% buffer alles voor 4,98 M€.
- **E8 vraaggevoeligheid aangepast**: de factor (−10% tot +25%) werkt nu op de onafgeronde vraag van case C, gevolgd door één ROUNDUP. Er zijn ook scenario's op de **gemiddelde vraag** (service level 50%, uit `Buf_Vraag` van de bufferanalyse, `In_Parameters` O-Q): gemiddeld, +10% en +20%. Kolom "Vraag-basis" in E8 geeft aan of het om "bij SL" of "gemiddeld" gaat. Tekorten B/C/D (28 dagen): basis 0/1/8, SL +10% 2/1/12, SL +20% 24/18/28, gemiddeld 0/0/2, gemiddeld +10% 0/1/8 (= basis), gemiddeld +20% 24/4/17.
- Met `--geen-sweep` blijft het blad E7_Afwegingen uit de vorige run met sweep staan, samen met de E7-conclusie in Overzicht.
