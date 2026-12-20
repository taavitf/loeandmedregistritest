# Äriregistri ja MTA andmete eksportija

FastAPI veebirakendus ettevõtete andmete pärimiseks Äriregistrist ja MTA avalikust API-st ning eksportimiseks (.xlsx ja .csv).


## Kasutamine ja autoriõigus

- **Tavakasutajale:** veebirakenduse ja otsingu kasutamine isiklikuks/tavapäraseks infootsinguks on lubatud.
- **Lähtekoodi õigused:** © 2026 Taavi Pärtel. Kõik õigused kaitstud. Lähtekoodi kopeerimine, muutmine, levitamine, majutamine või muul viisil taaskasutamine (sh teistes projektides või kommertseesmärgil) on lubatud ainult autori eelneval kirjalikul loal.
- **Kolmandate osapoolte allikad:** rakendus pärib avalikke tooteandmeid kolmandate osapoolte andmebaasidest; vastavad andmed ja kasutustingimused kuuluvad vastavatele omanikele.


## Käivitamine lokaalselt

1.Klooni repositoorium ja mine projektikausta:
   ```bash
   git clone https://github.com/taavitf/loeandmedregistritest
   cd <PROJEKTIKAUST>

2.Loo ja aktiveeri virtuaalkeskkond:
python -m venv .venv

# Windows (PowerShell):
.venv\Scripts\Activate.ps1

# macOS / Linux:
source .venv/bin/activate

3.Paigalda sõltuvused:
pip install -r requirements.txt

4.Käivita server:
```bash
uvicorn main:app --reload

5.Ava brauseris
http://127.0.0.1:8000
