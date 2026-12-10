# Case E – Shift Scheduling

In case E maken we voor de vier departementen van het M.-Mathilde ziekenhuis een concreet maandrooster van 28 dagen. De staffing (het aantal roosterlijnen) bepalen we nu met buffers uit de literatuur: overdracht en afwezigheid, elk met een bron. Vermoeidheid pakken we aan met een roosterregel (maximaal 3 nachten na elkaar) in plaats van met extra personeel. Daarna koppelen we de echte verpleegkundigen aan die lijnen en maken we het maandrooster. Zo beantwoorden we de drie vragen van Annabelle:

1. Ligt het slechte maandrooster aan de staffing of aan de manier van roosteren?
2. Hoe koppelen we de echte verpleegkundigen aan de nieuwe, anonieme roosterlijnen?
3. Doet een automatische roostermethode het beter dan de manuele methode van vandaag?

We hebben alles in Python opgelost in plaats van met de C++-template van de cursus. Zo konden we naast de heuristieken ook een exact model (ILP) draaien om te zien hoe goed de heuristieken zijn.

## Wat staat waar?

| Bestand | Inhoud |
|---|---|
| `Case_E.xlsx` | Alle inputs en resultaten in één Excel (Engels). Begin bij het blad `Overview`. |
| `Case_E_input_template.xlsx` | **In te dienen in de map "Case E Output".** Enkel de 16 bladen van het invulbestand van de cursus, in het eigen bestand van de cursus (formaat ongewijzigd, niets toegevoegd), zodat de simulator het kan lezen. |
| `Case_E_inleverbestand.xlsx` | **Volledige resultaten (map "All Models", bron van data-appendix E).** De 16 bladen van het invulbestand van de cursus (ingevuld met onze resultaten), gevolgd door enkel de bladen met extra analyses (Assumptions, Inputs A-D, Parameters, Literature buffers, E0-E9). Overview, Nurses en Preferences staan er niet in (zelfde info als de cursusbladen). |
| `maak_inleverbestand.py` | Maakt beide bestanden opnieuw uit `Case_E.xlsx` zonder het model opnieuw op te lossen: `python maak_inleverbestand.py`. `case_e.py` doet deze stap ook zelf op het einde. |
| `Case_E_uitleg.pdf` | Uitleg bij de Excel. Let op: nog geschreven voor de oude buffer van 25%, nog niet bijgewerkt. |
| `bouw_inputs.py` | Verzamelt de inputs uit de bronbestanden en zet ze in Excel. |
| `case_e.py` | Het model zelf. |
| `excel_export.py` | Schrijft de resultaten naar Excel en maakt de grafieken. |
| `e7_sweep_results.json` | De roosters van de laatste gewichtensweep (zie E7). |
| `grafieken/` | PNG-grafieken voor het rapport. |
| `bronbestanden/` | Onze Excel van case A–D (`CURRENTCase_ABCD.xlsx`), de exhibits van de case, de literatuurbuffers (`CaseE_Input_Staffing_Buffers_v2.xlsx`, versie 2 van 9 december; het originele bestand van Arne blijft ongewijzigd ernaast staan) en memo 2. |

## Het model draaien

```
pip install numpy openpyxl "pulp==2.9.0" highspy matplotlib
python bouw_inputs.py      # enkel als er iets in bronbestanden/ verandert
python case_e.py
```

De volledige run (met gewichtensweep E7) duurt ongeveer 41 minuten, waarvan 24 minuten voor de sweep. Departement D alleen al gebruikt de volle 300 seconden van het exacte model. Met `--no-sweep` wordt E7 niet opnieuw gerekend maar uit `e7_sweep_results.json` gehaald. Dat lukt enkel als die sweep met dezelfde roosterlijnen gemaakt is; anders valt E7 weg uit de Excel. Andere opties: `--quick` voor een korte test, `--sweep 1000` voor een grotere sweep en `--sweep-dept B` voor een ander pilootdepartement. De Nederlandse opties (`--geen-sweep`, `--snel`) werken ook.

Een paar praktische dingen:
- Gebruik pulp 2.9.0; nieuwere versies hebben een andere API. HiGHS (`highspy`) is de solver. matplotlib is enkel nodig voor de PNG-grafieken.
- Sluit `Case_E.xlsx` voor je een script start, anders kan het niet schrijven.
- De buffers pas je aan in het blad `Literature buffers` (de gele cellen P1–P32), de andere instellingen in kolom B van `Parameters`. Daarna draai je `case_e.py` opnieuw.
- Is `CaseE_Input_Staffing_Buffers_v2.xlsx` opgeslagen zonder berekende waarden (bv. door een script), dan laat `bouw_inputs.py` Excel een kopie herberekenen. Het bronbestand zelf blijft ongewijzigd.
- Foute of ontbrekende inputs geven een duidelijke melding. Kleine fouten, zoals een lege voorkeurscore, vangt het model zelf op; ze staan dan als "Input warnings" in `Overview`.

## Hoe de code in elkaar zit

De code volgt het stappenplan van de case. De namen van functies en variabelen zijn in het Nederlands, de Excel en de uitvoer in de terminal in het Engels.

### 1. Inputs verzamelen (`bouw_inputs.py`)
Dit script leest onze eerdere oplossingen (case A–D), de tabellen uit de case (9.16, 9.17 en 9.20) en de literatuurbuffers, en zet alles in de inputbladen van `Case_E.xlsx`:
- `Inputs A-D`: wat we uit de vorige cases overnemen, ter vergelijking.
- `Literature buffers`: de parameters P1–P32 met hun bron, de eis per departement en dienst (N, P, Q, X) als Excel-formules, een samenvatting met loonkost en budget, en de lijst met bronnen.
- `Parameters`: diensten, strafgewichten, de instellingen van Giano en van het model.
- `Nurses`: per departement de verpleegkundigen met hun contract. De tekst uit tabel 9.17 ("No early shifts", "No weekend shifts", "Tuesday day off" …) wordt hier vertaald naar regels die het model begrijpt.
- `Preferences`: de voorkeurscores per verpleegkundige, dag en dienst.

Vanaf dan leest `case_e.py` enkel nog die Excel. Zo staat elke input op één zichtbare plaats.

### 2. Het model (`case_e.py`)
- **Inputs inlezen en controleren** (`lees_inputs`, `lees_literatuur`, `controleer_inputs`). Ontbreekt er iets of staat er een rare waarde, dan stopt het model met een duidelijke melding. Wijkt de herberekende eis af van het bronbestand, dan volgt een waarschuwing.
- **Eis uit de literatuur** (`literatuur_eis`). Per departement en dienst:
  - M = piekvraag × overdracht (vermoeidheid staat op 0: P17 = 0, zie hieronder);
  - N = M naar boven afgerond: het minimum dat echt aanwezig moet zijn;
  - P = N × afwezigheidsfactor (1/(1 − afwezigheid) = 1,314), naar boven afgerond: de basis voor de lijnen en de aanwervingen;
  - Q = 7P/5 naar boven afgerond: het aantal roosterlijnen (5 werkdagen op 7);
  - X = het minimum aantal type-1-lijnen zodat elke dag één type 1 aanwezig is.
- **Roosterdoel R** (`roostermarge`, `roosterdoel`). Het maandrooster plant niet P maar R = MIN(P, MAX(N, ⌈N / (1 − marge)⌉)). De marge = onvoorziene afwezigheid (ziekte, P31 = 7,2%) + het deel van de planbare afwezigheid (verlof, feestdagen, opleiding, eindeloopbaan, P32 = 16,7%) dat nog niet als verlofdag (score 100) in het rooster staat. Nieuwe aanwervingen hebben nog geen verlof in het rooster. Zo telt het verlof van deze maand niet dubbel. Met `rooster_marge = 0` in `Parameters` plant het model opnieuw P.
- **Maximaal aantal nachten na elkaar** (P30 = 3). Geldt als harde regel in elke methode: startrooster, verticaal, automatisch (DP en ruilen), simulated annealing en het ILP. 0 = geen grens.
- **Minstens 2 vrije dagen na een reeks nachten** (P33 = 2, bronnen [S15] HSE en [S16] Nederlandse Arbeidstijdenwet art. 5:8: 46 uur rust na 3 of meer nachten). Toegevoegd op 9 december na de opmerking van Arne over patronen 'nachten - 1 dag vrij - nachten'. Geldt alleen in het exacte ILP; de heuristieken volgen deze regel niet. Is het ILP-rooster haalbaar, dan wordt het altijd gehouden. 0 = regel uit.
- **E0 – Het huidige rooster** (`analyse_oud_rooster`). Vergelijkt het huidige 12-uursrooster met de eis.
- **E1 – Roosterlijnen** (`roosterlijnen`). Twee stappen: eerst precies Q lijnen per dienst zodat elke dag minstens P ingepland is, met zo weinig mogelijk overbezetting; daarna de goedkoopste verdeling over type 1 en type 2. Per dienst minstens max(X, 25% van Q) type-1-lijnen. Er komen evenveel type-2-lijnen van maandag tot vrijdag als er type-2-verpleegkundigen zijn die geen weekenddiensten mogen doen.
- **E2–E3 – Toewijzing van Giano** (`fte_budget`, `giano_stap12`, `giano_alle`). Verdeelt eerst het FTE-budget over de lijnen (stap 0). Daarna krijgt elke verpleegkundige een lijn met het scoresysteem uit de case (stap 1–3). Bij gelijke score gaat de lijn eerst naar wie het minst andere opties heeft, zodat bv. iemand zonder weekenddiensten zijn maandag-tot-vrijdaglijn krijgt. Wie in zijn eigen departement geen plaats heeft, wordt eerst overgeplaatst naar een open lijn elders, vóór we extern aanwerven. `ilp_toewijzing` is een exact model als vergelijkingspunt.
- **E4 – Het maandrooster** (klasse `Rooster`). Eén klasse met alle roostermethoden, zodat ze op precies dezelfde staffing en doelfunctie vergeleken worden:
  - `verticaal`: de huidige manuele methode, dag per dag.
  - `automatisch`: verticaal, daarna verbeterd per verpleegkundige (`horizontaal`) en door diensten te ruilen (`verticale_ruil`).
  - `simulated_annealing`: start van het cyclische rooster en zoekt met kleine, toegelaten wijzigingen naar betere roosters.
  - `ilp`: het exacte model met HiGHS.
  - `evalueer`: berekent voor elk rooster alle maatstaven: gebruikte marge (onder R), echte tekorten, voorkeuren, eerlijkheid, afstand tot het cyclische rooster en kost.
- **E5–E6 – Vergelijken**. Alle methoden naast elkaar, plus enkele andere gewichtensets voor departement A.
- **E7 – Gewichtensweep** (`gewichtensweep`, `prijs_per_punt`, `kies_alternatieven`). 500 roosters met telkens andere gewichten voor kost, patiëntenzorg, voorkeuren en het cyclische rooster. Daaruit halen we wat een extra punt tevredenheid kost en vijf richtingen voor het management. De roosters worden bewaard in `e7_sweep_results.json`, samen met de roosterlijnen waarmee ze gemaakt zijn.
- **E8 – Vraaggevoeligheid** (`vraag_scenario`). Wat gebeurt er met dezelfde staffing als de vraag stijgt of daalt?
- **E9 – Gevoeligheid** (`gevoeligheid_literatuur`, `gevoeligheid_giano`, `gevoeligheid_type1`, `gevoeligheid_nachten`, `gevoeligheid_onder_N`). Eerst de scenario's voor de literatuurbuffers: afwezigheidsfactor 1,22 (NHS), 1,27 (RCN), 1,314 (basis) en 1,34 (NHS-praktijk), een overdracht van 30 minuten, langdurige ziekte meegeteld (P6 = 1) en vermoeidheid volledig in N (P17 = 1). Elk scenario doorloopt opnieuw lijnen, toewijzing en rooster. Daarna de gevoeligheid van onze eigen keuzes bij Giano, het type-1-minimum en het maximum aantal nachten na elkaar (2, 3, 4 of geen grens; `gevoeligheid_nachten`), en voor B en D het exacte rooster met en zonder de extra straf onder N.
- **Inleverbestand** (`schrijf_inleverbestand` + `maak_inleverbestand.py`). Vult het invulbestand van de cursus met onze cyclische roosters, voorkeuren, regels en maandroosters en voegt daarna de bladen met extra analyses van `Case_E.xlsx` toe. `maak_sjabloon` schrijft daarnaast `Case_E_input_template.xlsx` met enkel de 16 cursusbladen. `Case_E.xlsx` blijft het werkbestand van de code (invoer + alle resultaten).
- `los_op` voert alle stappen na elkaar uit; `main` start het geheel en schrijft de resultaten weg.

### 3. Resultaten wegschrijven (`excel_export.py`)
Maakt in `Case_E.xlsx` een blad per stap (`E0 Current roster` tot `E9 Sensitivity`), plus `Overview` en `Assumptions`. Waar het kan, staan er echte Excel-formules in, bv. de strafkost in E5 rekent met de gewichten uit `Parameters` en het budget komt uit `Literature buffers`. Verander je een gewicht, dan past de strafkost zich meteen aan. Het rooster zelf verandert pas na een nieuwe run. Daarnaast maakt het script de PNG-grafieken voor het rapport.

## De belangrijkste aannames

**Vraag en staffing**
- De eis komt uit de literatuurbuffers (blad `Literature buffers`), niet meer uit de buffer van 25% en de afronding van case C/D. Samen zijn dat 154 roosterlijnen (A 51, B 33, C 26, D 44), tegenover 144 in case D.
- Vermoeidheid zit niet meer in N (P17 = 0, groepsbeslissing 9 december). Het hogere risico van lange diensten en nachten is een risico, geen extra werk; geen bron vertaalt dat één op één naar personeel. In de plaats komt een roosterregel: maximaal 3 nachten na elkaar (P30). Het risico op incidenten stijgt met 6%, 17% en 36% op de 2de, 3de en 4de nacht op rij (Folkard & Lombardi 2004, [S9]); de HSE raadt 2 à 3 nachten aan ([S15]). Vermoeidheid volledig in N blijft als scenario in E9.
- De lijnen en aanwervingen blijven op P (× 1,314), zodat de staffing alle afwezigheid over het jaar dekt. Het maandrooster plant het roosterdoel R: N plus een marge voor ziekte en voor het verlof dat nog niet in dit rooster staat (zie hierboven). N is het minimum dat echt aanwezig moet zijn.
- Komt het rooster onder R, dan is dat **gebruikte marge**, geen echt tekort. Pas onder N is er een echt tekort; dat tellen we als aantal diensten en als aantal ontbrekende verpleegkundigen.
- Beleid S1 uit case D: 5 dagen werken, 2 dagen vrij, geen identiek weekend. Dag 1 van het rooster is een maandag.
- Minstens 1 type-1-verpleegkundige per dienst, elke dag.

**Verpleegkundigen**
- Een score 100 in de voorkeurmatrix betekent verlof of een gevraagde vrije dag. Die wordt altijd toegekend, zoals de case zegt.
- "No early shifts", "Only late shifts" en "No weekend shifts" zijn harde contractregels. "Preference for …" is een wens die al in de voorkeurscores zit.
- Niemand werkt overuren. Minder werken dan het contract mag wel; die uren worden betaald maar niet ingepland ("onbenutte uren").
- Maximaal 6 werkdagen per week en op rij, maximaal 3 nachten na elkaar, en nooit een Early of Late na een Night. In het ILP ook minstens 2 vrije dagen na een reeks nachten. De cyclische lijnen van case D hebben 5 nachten op rij; het rooster knipt die op.
- Iemand met een contract van x% moet ongeveer x% van 160 uur per 4 weken werken. Vraagt iemand meer vrije dagen dan zijn contract geeft, dan is dat vakantie en dalen zijn doeluren.
- Nieuwe aanwervingen staan overal onverschillig (score 5), zoals de case voorstelt.

**Toewijzing (Giano)**
- Straffen zoals in de case: 10 als iemand een lijn niet mag doen, 5 voor een andere dienst dan gewenst, 1 per ongewenste dag. Bij een score van 10 of meer krijgt iemand de lijn niet.
- Volgorde: eerst type 1 (die zijn schaars en mogen ook type-2-werk doen), dan nachten (het moeilijkst te vullen), dan Early en Late.
- Overplaatsen gaat voor aanwerven. De floating pool blijft klein (hoogstens 2 personen).
- Een nieuwe aanwerving krijgt een contract gelijk aan het resterende budget, afgerond op 0,25 FTE.

**Doelfunctie en kost**
- Bovenop de straf onder R (100) krijgt elke verpleegkundige onder N een extra straf van 1000 (eigen keuze). Zo vermijdt het model eerst echte tekorten en gebruikt het pas daarna marge.
- Gewichten uit tabel 9.18: 100 per ontbrekende verpleegkundige (onder R), 1 per voorkeurpunt, 20 per verpleegkundige te veel, 5 per 8 uur afwijking van de doeluren. Het gewicht voor het cyclische rooster ("to be decided") hebben we op 1 gezet: de planner is er maar "slightly interested" in.
- Personeelskost = het contractloon van iedereen op de loonlijst, ook tijdens verlof, plus de toeslagen voor nacht, Late en weekend (tabel 9.16), plus de kost van de floating pool. Een jaar = 13 × 4 weken. De Excel en het rapport toetsen tegen het budget van case B: elk departement tegen zijn nood bij 66% (P26–P29), het ziekenhuis tegen het volledige budget met de centrale reserve (P34), samen € 8.066.139.
- Het exacte model stopt binnen 0,5% van het optimum of na 300 seconden per rooster. Departement D haalt die 0,5% pas na uren; na 300 s zit het op ongeveer 2%. In E8 en E9 geldt hoogstens 30 seconden per rooster, in de gewichtensweep 20 seconden.

De volledige lijst staat in het blad `Assumptions` van de Excel.

## Wat komt eruit?

| Departement | Lijnen | Aanwervingen (FTE) | Pool | Roosterdoel R (E/L/N) | Gebruikte marge (onder R) | Onder N: diensten / verpleegkundigen | Kost incl. pool per jaar | % budget case B (€ 8.066.139) |
|---|---|---|---|---|---|---|---|---|
| A | 51 | 24 (19,00) | 0 | 12/13/9 | 0 | 0 / 0 | 2,04 M€ | 85,2% |
| B | 33 | 13 (9,75) | 1 | 8/8/5 | 0 | 0 / 0 | 1,31 M€ | 77,9% |
| C | 26 | 3 (2,25) | 1 | 7/7/4 | 3 | 0 / 0 | 1,17 M€ | 83,4% |
| D | 44 | 3 (2,25) | 0 | 10/10/8 | 19 | 2 / 2 | 1,69 M€ | 67,2% |
| Totaal | 154 | 43 (33,25) | 2 | | 22 | 2 / 2 | 6,21 M€ | 77,0% |

(Finale run van 9 december, met de regel van 3 nachten en 2 vrije dagen na nachten. Departementen tegen hun eigen budget van case B, het totaal tegen € 8.066.139.)

- Zonder vermoeidheid in N geven de literatuurbuffers 154 roosterlijnen (A 51, B 33, C 26, D 44), 10 meer dan de 144 van case D en 28 minder dan de 182 van de vorige versie. 4 verpleegkundigen worden overgeplaatst naar A; de floating pool is 2 personen.
- Het maandrooster plant het roosterdoel R in plaats van P: de marge is 15,7% (D) tot 20,2% (A), want A heeft veel nieuwe aanwervingen zonder verlof in het rooster.
- Enkel D heeft echte tekorten: 2 diensten met elk 1 verpleegkundige onder N. Dat komt niet door de nachtregel (zonder nachtgrens is het hetzelfde), maar doordat D met 46 eigen verpleegkundigen en 8,5% verlof deze maand krap zit. Zonder de extra straf onder N zouden het er 5 zijn (E9).
- Maximaal 3 nachten na elkaar kost bijna niets: dezelfde dekking, ongeveer evenveel sterke aversie (E9). Zonder grens maakt het model reeksen tot 6 nachten (D).
- Vermoeidheid volledig in N (P17 = 1, scenario in E9) geeft opnieuw 182 lijnen en 7,27 M€; dan is er geen tekort onder N, maar A gaat over zijn budget.
- Een extra punt tevredenheid voor de verpleegkundigen kost ongeveer 11 € per 4 weken, een extra bezette dienst ongeveer 113 € (E7, departement A, R² = 0,89).
