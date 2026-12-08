# Case E: heroriënteringskost

Het model telt bij definitieve overplaatsingen tussen departementen een eenmalige heroriënteringskost op. De standaardparameters staan als gele cellen in `In_Parameters`:

- `herorient_diensten = 3`
- `herorient_productiviteit = 0.5`
- `herorient_begeleiding = 0.25`
- `float_productiviteit = 0.75`

De kost per overgeplaatste verpleegkundige is gebaseerd op het bestaande basisuurloon:

`herorient_diensten × 8 uur × ((1 - herorient_productiviteit) × basisuurloon van het type + herorient_begeleiding × basisuurloon type 1)`

Met de standaardwaarden levert dit 300 EUR voor type 2 en 360 EUR voor type 1. De kost wordt in E3 per ontvangend departement getoond. In E9 is de eenmalige kost apart zichtbaar en telt ze niet mee in de jaarlijkse personeelskost; een kolom toont daarnaast het jaar 1 inclusief heroriëntering.

De onderbouwing volgt Gnanlet & Gilland (2014), *European Journal of Operational Research* 238(1), 254-269, DOI 10.1016/j.ejor.2014.03.033. Hun idee van lagere interdepartementale productiviteit tijdens adaptatie wordt hier vertaald naar een onkostencomponent in uren en euro.

`float_dienstkost(I, n)` is voorbereid voor case F voor een dienst buiten het eigen departement. E8 en E9 maken geen nieuwe floating-dienstlogica; alleen bestaande overplaatsingen krijgen een heroriënteringskost.
