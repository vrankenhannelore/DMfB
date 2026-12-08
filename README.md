# Case E – Shift Scheduling

In case E maken we voor de vier departementen van het M.-Mathilde ziekenhuis een concreet maandrooster van 28 dagen. We vertrekken van wat we in de vorige cases bepaald hebben: de vraag naar verpleegkundigen (case A en C), het budget (case B) en het cyclische rooster met de roosterlijnen (case D). Daarmee beantwoorden we de drie vragen van Annabelle:

1. Ligt het slechte maandrooster aan de staffing of aan de manier van roosteren?
2. Hoe koppelen we de echte verpleegkundigen aan de nieuwe, anonieme roosterlijnen van case D?
3. Doet een automatische roostermethode het beter dan de manuele methode van vandaag?

We hebben alles in Python opgelost in plaats van met de C++-template van de cursus. Zo konden we naast de heuristieken ook een exact model (ILP) draaien om te zien hoe goed de heuristieken zijn.

## Wat staat waar?

| Bestand | Inhoud |
|---|---|
| `Case_E.xlsx` | Alle inputs en resultaten in één Excel (Engels). Begin bij het blad `Overview`. |
| `Case_E_inleverbestand.xlsx` | Het invulbestand van de cursus, automatisch ingevuld met onze roosters. |
| `Case_E_uitleg.pdf` | Uitleg bij de Excel: het verhaal, de bladen, de aannames en de conclusies. |
| `bouw_inputs.py` | Verzamelt de inputs uit de bronbestanden en zet ze in Excel. |
| `case_e.py` | Het model zelf. |
| `excel_export.py` | Schrijft de resultaten naar Excel en maakt de grafieken. |
| `e7_sweep_results.json` | De 500 roosters van de laatste gewichtensweep (zie E7). |
| `grafieken/` | PNG-grafieken voor het rapport. |
| `bronbestanden/` | Onze Excel-bestanden van case A–D, de exhibits van de case, de bufferanalyse en memo 2. |

## Het model draaien

```
pip install numpy openpyxl "pulp==2.9.0" highspy matplotlib
python case_e.py --no-sweep
```

Dat duurt ongeveer 13 minuten. Met `--no-sweep` wordt de gewichtensweep (E7) niet opnieuw gerekend, maar uit `e7_sweep_results.json` gehaald. Wil je de sweep wel opnieuw draaien, gebruik dan gewoon `python case_e.py` (reken op een uur of meer). Andere opties: `--quick` voor een korte test, `--sweep 1000` voor een grotere sweep en `--no-buffer-sweep` om E9 over te slaan. De oude Nederlandse opties (`--geen-sweep`, `--snel`, `--geen-buffersweep`) werken nog.

Een paar praktische dingen:
- Gebruik pulp 2.9.0; nieuwere versies hebben een andere API. HiGHS (`highspy`) is de solver. matplotlib is enkel nodig voor de PNG-grafieken.
- Sluit `Case_E.xlsx` voor je het script start, anders kan het niet schrijven.
- Een parameter aanpassen (een gewicht, de buffer, de drempel van Giano …) doe je in kolom B van het blad `Parameters`. Daarna draai je `case_e.py` opnieuw.
- Foute of ontbrekende inputs geven een duidelijke melding. Kleine fouten, zoals een lege voorkeurscore, vangt het model zelf op; ze staan dan als "Input warnings" in `Overview`.
- `bouw_inputs.py` moet je enkel opnieuw draaien als er iets in de bronbestanden verandert.

## Hoe de code in elkaar zit

De code volgt het stappenplan van de case. De namen van functies en variabelen zijn in het Nederlands, de Excel en de uitvoer in de terminal in het Engels.

### 1. Inputs verzamelen (`bouw_inputs.py`)
Dit script leest onze eerdere oplossingen (case A–D), de tabellen uit de case (9.16, 9.17 en 9.20) en de bufferanalyse, en zet alles in vier bladen van `Case_E.xlsx`:
- `Inputs A-D`: wat we uit de vorige cases overnemen.
- `Parameters`: diensten, bezetting per dienst, lonen, budget, strafgewichten en modelinstellingen.
- `Nurses`: per departement de verpleegkundigen met hun contract. De tekst uit tabel 9.17 ("No early shifts", "Preference for night", "Tuesday day off" …) wordt hier vertaald naar regels die het model begrijpt.
- `Preferences`: de voorkeurscores per verpleegkundige, dag en dienst.

Vanaf dan leest `case_e.py` enkel nog die Excel. Zo staat elke input op één zichtbare plaats.

### 2. Het model (`case_e.py`)
- **Inputs inlezen en controleren** (`lees_inputs`, `controleer_inputs`). Ontbreekt er iets of staat er een rare waarde, dan stopt het model met een duidelijke melding.
- **E0 – Het huidige rooster** (`analyse_oud_rooster`). Vergelijkt het huidige 12-uursrooster met de eigen bezettingseis.
- **E1 – Roosterlijnen** (`case_d_lijnen`). Rekent case D opnieuw uit met de twee-stapsmethode van Pedro: eerst het minimum aantal lijnen zodat elke dienst gedekt is, daarna de goedkoopste verdeling over type 1 en type 2.
- **E2–E3 – Toewijzing van Giano** (`fte_budget`, `giano_stap12`, `giano_alle`). Verdeelt eerst het FTE-budget over de lijnen (stap 0). Daarna krijgt elke verpleegkundige een lijn met het scoresysteem uit de case (stap 1–3). We voegden een stap 2b toe: wie in zijn eigen departement geen plaats heeft, wordt eerst overgeplaatst naar een open lijn elders, vóór we extern aanwerven. `ilp_toewijzing` is een exact model als vergelijkingspunt.
- **E4 – Het maandrooster** (klasse `Rooster`). Eén klasse met alle roostermethoden, zodat ze op precies dezelfde staffing en doelfunctie vergeleken worden:
  - `verticaal`: de huidige manuele methode, dag per dag.
  - `automatisch`: verticaal, daarna verbeterd per verpleegkundige (`horizontaal`) en door diensten te ruilen (`verticale_ruil`).
  - `simulated_annealing`: start van het cyclische rooster en zoekt met kleine, toegelaten wijzigingen naar betere roosters.
  - `ilp`: het exacte model met HiGHS.
  - `evalueer`: berekent voor elk rooster alle maatstaven: tekorten, voorkeuren, eerlijkheid, afstand tot het cyclische rooster en kost.
- **E5–E6 – Vergelijken**. Alle methoden naast elkaar, plus enkele andere gewichtensets voor departement A.
- **E7 – Gewichtensweep** (`gewichtensweep`, `prijs_per_punt`, `kies_alternatieven`). 500 roosters met telkens andere gewichten voor kost, patiëntenzorg, voorkeuren en het cyclische rooster. Daaruit halen we wat een extra punt tevredenheid kost en vijf richtingen voor het management. De roosters worden bewaard in `e7_sweep_results.json`.
- **E8 – Vraaggevoeligheid** (`vraag_scenario`). Wat gebeurt er met dezelfde staffing als de vraag stijgt of daalt, of als er meer afwezigheid is?
- **E9 – Buffer en verlof** (`buffersweep`). Is de buffer van 25% uit case D nodig? Voor elke buffer van 0 tot 50% opnieuw lijnen, toewijzing en rooster, met verlof altijd toegekend of weigerbaar.
- **E10 – Gevoeligheid van onze eigen keuzes** (`gevoeligheid_giano`, `gevoeligheid_type1`).
- **Inleverbestand** (`schrijf_inleverbestand`). Vult het invulbestand van de cursus met onze cyclische roosters, voorkeuren, regels en maandroosters.
- `los_op` voert alle stappen na elkaar uit; `main` start het geheel en schrijft de resultaten weg.

### 3. Resultaten wegschrijven (`excel_export.py`)
Maakt in `Case_E.xlsx` een blad per stap (`E0 Current roster` tot `E10 Sensitivity`), plus `Overview` en `Assumptions`. Waar het kan, staan er echte Excel-formules in, bv. de strafkost in E5 rekent met de gewichten uit `Parameters`. Verander je een gewicht, dan past de strafkost zich meteen aan. Het rooster zelf verandert pas na een nieuwe run. Daarnaast maakt het script de PNG-grafieken voor het rapport.

## De belangrijkste aannames

**Vraag en staffing**
- Het maandrooster moet het minimum van case C dekken (A 9/9/7, B 6/6/4, C 5/5/3, D 8/8/6 voor Early/Late/Night). Elke verpleegkundige daarboven telt als overbezetting. De prof gaf als feedback dat case E geen buffer in het rooster zelf mag hebben; wat er gebeurt als de vraag verandert, testen we apart in E8.
- De buffer van 25% uit case D blijft wel in de staffing, dus in het aantal roosterlijnen. Een cyclisch rooster moet immers afwezigheden kunnen opvangen.
- We ronden de vraag maar één keer af, helemaal op het einde: eis per dienst = vraag van case C × 1,25, naar boven afgerond. In case C en D rondden we twee keer af, en elke afronding legde er stilletjes personeel bij. Met één afronding hebben we 134 roosterlijnen in plaats van 144.
- Beleid S1 uit case D: 5 dagen werken, 2 dagen vrij, geen identiek weekend. Dag 1 van het rooster is een maandag.
- Minstens 1 type-1-verpleegkundige per dienst in het maandrooster, 2 in het cyclische rooster.

**Verpleegkundigen**
- Een score 100 in de voorkeurmatrix betekent verlof of een gevraagde vrije dag. Die wordt altijd toegekend, zoals de case zegt. "Verlof weigerbaar" is enkel een scenario in E9.
- "No early shifts", "Only late shifts" en "No weekend shifts" zijn harde contractregels. "Preference for …" is een wens die al in de voorkeurscores zit.
- Niemand werkt overuren. Minder werken dan het contract mag wel; die uren worden betaald maar niet ingepland ("onbenutte uren").
- Maximaal 6 werkdagen per week en op rij, en nooit een Early of Late na een Night.
- Iemand met een contract van x% moet ongeveer x% van 160 uur per 4 weken werken. Vraagt iemand meer vrije dagen dan zijn contract geeft, dan is dat vakantie en dalen zijn doeluren. In deze maand is de vakantie 7 tot 9% van de contractdagen, dicht bij 1/12, dus de maand is representatief.
- Nieuwe aanwervingen staan overal onverschillig (score 5), zoals de case voorstelt.

**Toewijzing (Giano)**
- Straffen zoals in de case: 10 als iemand een lijn niet mag doen, 5 voor een andere dienst dan gewenst, 1 per ongewenste dag. Bij een score van 10 of meer krijgt iemand de lijn niet. In E10 zien we dat het resultaat niet verandert zolang de drempel 6 of hoger is.
- Volgorde: eerst type 1 (die zijn schaars en mogen ook type-2-werk doen), dan nachten (het moeilijkst te vullen), dan Early en Late.
- Overplaatsen gaat voor aanwerven. De floating pool blijft onder 2%, op vraag van de prof.
- Een nieuwe aanwerving krijgt een contract gelijk aan het resterende budget, afgerond op 0,25 FTE.

**Doelfunctie en kost**
- Gewichten uit tabel 9.18: 100 per ontbrekende verpleegkundige, 1 per voorkeurpunt, 20 per verpleegkundige te veel, 5 per 8 uur afwijking van de doeluren. Het gewicht voor het cyclische rooster ("to be decided") hebben we op 1 gezet: de planner is er maar "slightly interested" in.
- Personeelskost = het contractloon van iedereen op de loonlijst, ook tijdens verlof, plus de toeslagen voor nacht, Late en weekend (tabel 9.16). Een jaar = 13 × 4 weken. We toetsen tegen het budget van case B.
- Het exacte model stopt zodra het bewezen binnen 0,5% van het optimum zit, zonder tijdslimiet. Zo geeft elke run dezelfde roosters. Enkel in de gewichtensweep geldt een limiet van 20 seconden per rooster.

De volledige lijst staat in het blad `Assumptions` van de Excel.

## Wat komt eruit?

- Met dezelfde mensen en praktisch dezelfde kost doet het exacte model het veel beter dan de manuele methode. Het aandeel gewenste diensten stijgt van 42% naar 77%, en de ongewenste diensten dalen van 25% naar 4%.
- Staffing: 134 roosterlijnen, 12 verpleegkundigen van C en D overgeplaatst naar A, een floating pool van 2 personen en 19 aanwervingen (14,25 FTE).
- Personeelskost 5,31 M€ per jaar; 97,9% van de diensten is volledig gedekt.
- Een extra punt tevredenheid voor de verpleegkundigen kost ongeveer 9,8 € per 4 weken. De grootste winst komt van een goed rooster, niet van extra mensen.
- Of het rooster de gemiddelde vraag of de vraag van case C moet dekken, maakt weinig uit. Pas vanaf ongeveer 10% meer vraag lopen B en D vast.
