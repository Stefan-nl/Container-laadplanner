# Container Laadplanner

Streamlit-webapp die een Excel-paklijst omzet naar een visueel laadplan voor containers en vrachtwagens.

## Bestanden

- `app.py` - de applicatie en laadlogica
- `requirements.txt` - benodigde Python-pakketten
- `.streamlit/config.toml` - uploadlimiet en weergave-instellingen

## Publiceren via Streamlit Community Cloud

1. Maak op GitHub een nieuwe repository, bijvoorbeeld `container-laadplanner`.
2. Upload de drie onderdelen uit dit pakket. Upload ook de map `.streamlit` met `config.toml` erin.
3. Open https://share.streamlit.io en meld je aan met GitHub.
4. Kies **Create app**.
5. Selecteer de repository en branch `main`.
6. Vul bij **Main file path** in: `app.py`.
7. Kies **Deploy**.

Na iedere wijziging die je naar GitHub uploadt, wordt de app automatisch opnieuw gepubliceerd.

## Lokaal testen op een computer waarop Python wel is toegestaan

```bash
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Verwachte paklijst

De app leest het eerste werkblad zonder kolomkopherkenning. De huidige indeling verwacht:

- ordernummer: rij 2, kolom A
- klant: rij 2, kolom C
- gegevens vanaf rij 6
- palletnummer: kolom A
- productomschrijving: kolom B
- afmetingen: kolom D
- brutogewicht: kolom G

Afmetingen moeten herkenbaar zijn als `120 x 100 x 150` of `1200 x 1000 x 1500`. Waarden boven 500 worden als millimeters behandeld en naar centimeters omgerekend.

## Gegevens en beheer

De applicatie schrijft geüploade paklijsten niet naar schijf en gebruikt geen database. Het hostingplatform verwerkt de upload wel tijdens de actieve sessie. Controleer vóór bedrijfsgebruik of het gekozen platform volgens het interne IT- en privacybeleid is toegestaan.
