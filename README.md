# Case E – Shift Scheduling

In case E maken we voor de vier departementen van het M.-Mathilde ziekenhuis een concreet maandrooster van 28 dagen. De staffing (het aantal roosterlijnen) bepalen we nu met buffers uit de literatuur: vermoeidheid, overdracht en afwezigheid, elk met een bron. Daarna koppelen we de echte verpleegkundigen aan die lijnen en maken we het maandrooster. Zo beantwoorden we de drie vragen van Annabelle:

1. Ligt het slechte maandrooster aan de staffing of aan de manier van roosteren?
2. Hoe koppelen we de echte verpleegkundigen aan de nieuwe, anonieme roosterlijnen?
3. Doet een automatische roostermethode het beter dan de manuele methode van vandaag?

We hebben alles in Python opgelost in plaats van met de C++-template van de cursus. Zo konden we naast de heuristieken ook een exact model (ILP) draaien om te zien hoe goed de heuristieken zijn.

## Wat staat waar?

| Bestand | Inhoud |
|---|---|
| `Case_E.xlsx` | Alle inputs en resultaten in één Excel (Engels). Begin bij het blad `Overview`. |
| `Case_E_inleverbestand.xlsx` | Het invulbestand van de cursus, automatisch ingevuld met onze roosters. |
| `Case_E_uitleg.pdf` | Uitleg bij de Excel. Let op: nog geschreven voor de oude buffer van 25%, nog niet bijgewerkt. |
| `bouw_inputs.py` | Verzamelt de inputs uit de bronbestanden en zet ze in Excel. |
| `case_e.py` | Het model zelf. |
| `excel_export.py` | Schrijft de resultaten naar Excel en maakt de grafieken. |
| `e7_sweep_results.json` | De roosters van de laatste gewichtensweep (zie E7). |
| `grafieken/` | PNG-grafieken voor het rapport. |
| `bronbestanden/` | Onze Excel van case A–D (`CURRENTCase_ABCD.xlsx`), de exhibits van de case, de literatuurbuffers (`CaseE_Input_Staffing_Buffers.xlsx`) en memo 2. |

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
- De buffers pas je aan in het blad `Literature buffers` (de gele cellen P1–P29), de andere instellingen in kolom B van `Parameters`. Daarna draai je `case_e.py` opnieuw.
- Is `CaseE_Input_Staffing_Buffers.xlsx` opgeslagen zonder berekende waarden (bv. door een script), dan laat `bouw_inputs.py` Excel een kopie herberekenen. Het bronbestand zelf blijft ongewijzigd.
- Foute of ontbrekende inputs geven een duidelijke melding. Kleine fouten, zoals een lege voorkeurscore, vangt het model zelf op; ze staan dan als "Input warnings" in `Overview`.

## Hoe de code in elkaar zit

De code volgt het stappenplan van de case. De namen van functies en variabelen zijn in het Nederlands, de Excel en de uitvoer in de terminal in het Engels.

### 1. Inputs verzamelen (`bouw_inputs.py`)
Dit script leest onze eerdere oplossingen (case A–D), de tabellen uit de case (9.16, 9.17 en 9.20) en de literatuurbuffers, en zet alles in de inputbladen van `Case_E.xlsx`:
- `Inputs A-D`: wat we uit de vorige cases overnemen, ter vergelijking.
- `Literature buffers`: de parameters P1–P29 met hun bron, de eis per departement en dienst (N, P, Q, X) als Excel-formules, een samenvatting met loonkost en budget, en de lijst met bronnen.
- `Parameters`: diensten, strafgewichten, de instellingen van Giano en van het model.
- `Nurses`: per departement de verpleegkundigen met hun contract. De tekst uit tabel 9.17 ("No early shifts", "No weekend shifts", "Tuesday day off" …) wordt hier vertaald naar regels die het model begrijpt.
- `Preferences`: de voorkeurscores per verpleegkundige, dag en dienst.

Vanaf dan leest `case_e.py` enkel nog die Excel. Zo staat elke input op één zichtbare plaats.

### 2. Het model (`case_e.py`)
- **Inputs inlezen en controleren** (`lees_inputs`, `lees_literatuur`, `controleer_inputs`). Ontbreekt er iets of staat er een rare waarde, dan stopt het model met een duidelijke melding. Wijkt de herberekende eis af van het bronbestand, dan volgt een waarschuwing.
- **Eis uit de literatuur** (`literatuur_eis`). Per departement en dienst:
  - M = piekvraag × vermoeidheid × overdracht;
  - N = M naar boven afgerond: het minimum dat echt aanwezig moet zijn;
  - P = N × afwezigheidsfactor (1/(1 − afwezigheid) = 1,314), naar boven afgerond: wat in het maandrooster ingepland wordt;
  - Q = 7P/5 naar boven afgerond: het aantal roosterlijnen (5 werkdagen op 7);
  - X = het minimum aantal type-1-lijnen zodat elke dag één type 1 aanwezig is.
- **E0 – Het huidige rooster** (`analyse_oud_rooster`). Vergelijkt het huidige 12-uursrooster met de eis.
- **E1 – Roosterlijnen** (`roosterlijnen`). Twee stappen: eerst precies Q lijnen per dienst zodat elke dag minstens P ingepland is, met zo weinig mogelijk overbezetting; daarna de goedkoopste verdeling over type 1 en type 2. Per dienst minstens max(X, 25% van Q) type-1-lijnen. Er komen evenveel type-2-lijnen van maandag tot vrijdag als er type-2-verpleegkundigen zijn die geen weekenddiensten mogen doen.
- **E2–E3 – Toewijzing van Giano** (`fte_budget`, `giano_stap12`, `giano_alle`). Verdeelt eerst het FTE-budget over de lijnen (stap 0). Daarna krijgt elke verpleegkundige een lijn met het scoresysteem uit de case (stap 1–3). Bij gelijke score gaat de lijn eerst naar wie het minst andere opties heeft, zodat bv. iemand zonder weekenddiensten zijn maandag-tot-vrijdaglijn krijgt. Wie in zijn eigen departement geen plaats heeft, wordt eerst overgeplaatst naar een open lijn elders, vóór we extern aanwerven. `ilp_toewijzing` is een exact model als vergelijkingspunt.
- **E4 – Het maandrooster** (klasse `Rooster`). Eén klasse met alle roostermethoden, zodat ze op precies dezelfde staffing en doelfunctie vergeleken worden:
  - `verticaal`: de huidige manuele methode, dag per dag.
  - `automatisch`: verticaal, daarna verbeterd per verpleegkundige (`horizontaal`) en door diensten te ruilen (`verticale_ruil`).
  - `simulated_annealing`: start van het cyclische rooster en zoekt met kleine, toegelaten wijzigingen naar betere roosters.
  - `ilp`: het exacte model met HiGHS.
  - `evalueer`: berekent voor elk rooster alle maatstaven: gebruikte buffer, echte tekorten, voorkeuren, eerlijkheid, afstand tot het cyclische rooster en kost.
- **E5–E6 – Vergelijken**. Alle methoden naast elkaar, plus enkele andere gewichtensets voor departement A.
- **E7 – Gewichtensweep** (`gewichtensweep`, `prijs_per_punt`, `kies_alternatieven`). 500 roosters met telkens andere gewichten voor kost, patiëntenzorg, voorkeuren en het cyclische rooster. Daaruit halen we wat een extra punt tevredenheid kost en vijf richtingen voor het management. De roosters worden bewaard in `e7_sweep_results.json`, samen met de roosterlijnen waarmee ze gemaakt zijn.
- **E8 – Vraaggevoeligheid** (`vraag_scenario`). Wat gebeurt er met dezelfde staffing als de vraag stijgt of daalt?
- **E9 – Gevoeligheid** (`gevoeligheid_literatuur`, `gevoeligheid_giano`, `gevoeligheid_type1`, `gevoeligheid_onder_N`). Eerst de scenario's voor de literatuurbuffers: afwezigheidsfactor 1,22 (NHS), 1,27 (RCN), 1,314 (basis) en 1,34 (NHS-praktijk), een overdracht van 30 minuten, en langdurige ziekte meegeteld (P6 = 1). Elk scenario doorloopt opnieuw lijnen, toewijzing en rooster. Daarna de gevoeligheid van onze eigen keuzes bij Giano en het type-1-minimum, en voor B en D het exacte rooster met en zonder de extra straf onder N.
- **Inleverbestand** (`schrijf_inleverbestand`). Vult het invulbestand van de cursus met onze cyclische roosters, voorkeuren, regels en maandroosters.
- `los_op` voert alle stappen na elkaar uit; `main` start het geheel en schrijft de resultaten weg.

### 3. Resultaten wegschrijven (`excel_export.py`)
Maakt in `Case_E.xlsx` een blad per stap (`E0 Current roster` tot `E9 Sensitivity`), plus `Overview` en `Assumptions`. Waar het kan, staan er echte Excel-formules in, bv. de strafkost in E5 rekent met de gewichten uit `Parameters` en het budget komt uit `Literature buffers`. Verander je een gewicht, dan past de strafkost zich meteen aan. Het rooster zelf verandert pas na een nieuwe run. Daarnaast maakt het script de PNG-grafieken voor het rapport.

## De belangrijkste aannames

**Vraag en staffing**
- De eis komt uit de literatuurbuffers (blad `Literature buffers`), niet meer uit de buffer van 25% en de afronding van case C/D. Samen zijn dat 182 roosterlijnen (A 61, B 40, C 31, D 50), tegenover 144 in case D.
- Het maandrooster plant per dienst P verpleegkundigen in. P bevat al de afwezigheid (ziekte, opleiding, verlof …). N is het minimum dat echt aanwezig moet zijn.
- Komt het rooster onder P, dan is dat **gebruikte buffer**, geen echt tekort. Pas onder N is er een echt tekort; dat tellen we als aantal diensten en als aantal ontbrekende verpleegkundigen.
- Het verlof van deze maand (score 100) komt bovenop P, hoewel P de afwezigheid al bevat. Daarom zakt het rooster soms onder P. Nieuwe aanwervingen hebben nog geen verlofdagen; daarom heeft A, met veel aanwervingen, het minst gebruikte buffer.
- Beleid S1 uit case D: 5 dagen werken, 2 dagen vrij, geen identiek weekend. Dag 1 van het rooster is een maandag.
- Minstens 1 type-1-verpleegkundige per dienst, elke dag.

**Verpleegkundigen**
- Een score 100 in de voorkeurmatrix betekent verlof of een gevraagde vrije dag. Die wordt altijd toegekend, zoals de case zegt.
- "No early shifts", "Only late shifts" en "No weekend shifts" zijn harde contractregels. "Preference for …" is een wens die al in de voorkeurscores zit.
- Niemand werkt overuren. Minder werken dan het contract mag wel; die uren worden betaald maar niet ingepland ("onbenutte uren").
- Maximaal 6 werkdagen per week en op rij, en nooit een Early of Late na een Night.
- Iemand met een contract van x% moet ongeveer x% van 160 uur per 4 weken werken. Vraagt iemand meer vrije dagen dan zijn contract geeft, dan is dat vakantie en dalen zijn doeluren.
- Nieuwe aanwervingen staan overal onverschillig (score 5), zoals de case voorstelt.

**Toewijzing (Giano)**
- Straffen zoals in de case: 10 als iemand een lijn niet mag doen, 5 voor een andere dienst dan gewenst, 1 per ongewenste dag. Bij een score van 10 of meer krijgt iemand de lijn niet.
- Volgorde: eerst type 1 (die zijn schaars en mogen ook type-2-werk doen), dan nachten (het moeilijkst te vullen), dan Early en Late.
- Overplaatsen gaat voor aanwerven. De floating pool blijft klein (hoogstens 2 personen).
- Een nieuwe aanwerving krijgt een contract gelijk aan het resterende budget, afgerond op 0,25 FTE.

**Doelfunctie en kost**
- Bovenop de straf onder P (100) krijgt elke verpleegkundige onder N een extra straf van 1000 (eigen keuze). Zo vermijdt het model eerst echte tekorten en gebruikt het pas daarna buffer.
- Gewichten uit tabel 9.18: 100 per ontbrekende verpleegkundige (onder P), 1 per voorkeurpunt, 20 per verpleegkundige te veel, 5 per 8 uur afwijking van de doeluren. Het gewicht voor het cyclische rooster ("to be decided") hebben we op 1 gezet: de planner is er maar "slightly interested" in.
- Personeelskost = het contractloon van iedereen op de loonlijst, ook tijdens verlof, plus de toeslagen voor nacht, Late en weekend (tabel 9.16), plus de kost van de floating pool. Een jaar = 13 × 4 weken. We toetsen tegen het budget 2026 van case B uit `CURRENTCase_ABCD.xlsx` (60% met 90% zekerheid; A 2,39, B 1,68, C 1,40 en D 2,52 M€, samen 7,99 M€). Het EWMA-budget uit het literatuurbestand staat enkel nog ter vergelijking in de nota bij P26–P29.
- Het exacte model stopt binnen 0,5% van het optimum of na 300 seconden per rooster. Departement D haalt die 0,5% pas na uren; na 300 s zit het op ongeveer 2%. In E8 en E9 geldt hoogstens 30 seconden per rooster, in de gewichtensweep 20 seconden.

De volledige lijst staat in het blad `Assumptions` van de Excel.

## Wat komt eruit?

| Departement | Lijnen | Aanwervingen (FTE) | Pool | Gebruikte buffer (onder P) | Onder N: diensten / verpleegkundigen | Kost incl. pool per jaar | % budget |
|---|---|---|---|---|---|---|---|
| A | 61 | 35 (30,00) | 0 | 0 | 0 / 0 | 2,45 M€ | 102,4% |
| B | 40 | 18 (14,50) | 0 | 33 | 0 / 0 | 1,56 M€ | 92,7% |
| C | 31 | 5 (3,75) | 1 | 0 | 0 / 0 | 1,32 M€ | 94,7% |
| D | 50 | 11 (8,50) | 0 | 26 | 0 / 0 | 2,03 M€ | 80,7% |
| Totaal | 182 | 69 (56,75) | 1 | 59 | 0 / 0 | 7,36 M€ | 92,1% |

- De literatuurbuffers geven 182 roosterlijnen, 38 meer dan de 144 van case D. Er wordt niemand overgeplaatst; de floating pool is 1 persoon (0,7%).
- Enkel A gaat over zijn budget (+2,4%), omdat het de meeste lijnen bijkrijgt. Samen blijven de vier departementen op 92,1% van het budget.
- Er zijn geen echte tekorten (onder N) meer. Zonder de extra straf onder N had B 2 diensten met 5 verpleegkundigen te weinig en D 1 dienst met 2 te weinig (E9). Met de straf verschuift het model die tekorten naar diensten die enkel buffer gebruiken: evenveel gebruikte buffer, bijna dezelfde voorkeuren en kost.
- In E9 komt enkel de lage afwezigheidsfactor 1,22 (NHS) onder N: D heeft dan 2 diensten met 4 verpleegkundigen te weinig. Alle andere scenario's blijven boven N; een overdracht van 30 minuten laat D wel veel meer buffer gebruiken (61).
- Een extra punt tevredenheid voor de verpleegkundigen kost ongeveer 1,3 € per 4 weken, een extra bezette dienst ongeveer 56 € (E7, departement A, R² = 0,68).
