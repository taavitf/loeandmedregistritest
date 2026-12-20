# Äriregistri andmete eksportija

FastAPI-põhine rakendus, mille abil saab luua tabelarvutuses kasutamiseks sobiva faili valitud ettevõtete ja/või asutuste tähtsamate andmetega

## Kasutamine ja autoriõigus

- **Tavakasutajale:** veebirakenduse ja otsingu kasutamine isiklikuks/tavapäraseks infootsinguks on lubatud.
- **Lähtekoodi õigused:** © 2026 Taavi Pärtel. Kõik õigused kaitstud. Lähtekoodi kopeerimine, muutmine, levitamine, majutamine või muul viisil taaskasutamine (sh teistes projektides või kommertseesmärgil) on lubatud ainult autori eelneval kirjalikul loal.
- **Kolmandate osapoolte allikad:** rakendus pärib avalikke tooteandmeid kolmandate osapoolte andmebaasidest; vastavad andmed ja kasutustingimused kuuluvad vastavatele omanikele.

## Käivitamine

```bash
python3 -m venv .venv
source .venv/bin/activate   # Windowsis: .venv\Scripts\activate
pip install -r requirements.txt
uvicorn main:app --reload
