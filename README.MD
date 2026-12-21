# Äriregistri ja MTA andmete eksportija

FastAPI veebirakendus ettevõtete andmete pärimiseks Äriregistrist ja MTA avalikust API-st ning eksportimiseks (.xlsx ja .csv).


## Kasutamine ja autoriõigus

- **Rakenduse kasutamine:** Veebirakenduse ja otsingu kasutamine tavapäraseks infootsinguks on lubatud, eeldusel et järgitakse kasutatavate andmeallikate tingimusi ja ei tehta automatiseeritud masspäringuid.
- **Lähtekoodi õigused:** © 2026 Taavi Pärtel. Kõik õigused kaitstud. Lähtekoodi kopeerimine, muutmine, edasilevitamine, avalik või kommertslik majutamine ning muul viisil taaskasutamine on lubatud ainult autori eelneval kirjalikul loal.
- **Kolmandate osapoolte allikad:** Rakendus pärib avalikke ettevõtte- ja maksuandmeid kolmandate osapoolte allikatest (sh Äriregister ja Maksu- ja Tolliamet). Vastavad andmed, kaubamärgid ja kasutustingimused kuuluvad nende omanikele; rakenduse autor ei vastuta allikate kättesaadavuse, täpsuse ega kasutaja päringute eest.
- **Andmekaitse ja päringute vastutus:** Eksporditavad tabelid võivad sisaldada avalikes registrites kuvatavaid isiku- ja esindusandmeid. Kasutaja vastutab ise päringute sageduse, eesmärgipärasuse, allalaaditud failide turvalise hoidmise ning isikuandmete kaitse (sh GDPR-i) ja registrite kasutustingimuste järgimise eest.


## Käivitamine lokaalselt

1. Klooni repositoorium:
   git clone https://github.com/taavitf/loeandmedregistritest

2. Mine projektikausta:
   cd loeandmedregistritest\

3. Loo ja aktiveeri virtuaalkeskkond:
   python -m venv .venv

   # Windows (PowerShell):
   .venv\Scripts\Activate.ps1

   # macOS / Linux:
   source .venv/bin/activate

4. Paigalda sõltuvused:
   pip install -r requirements.txt

5. Käivita server:
   uvicorn main:app --reload

6. Ava brauseris
   http://127.0.0.1:8000
