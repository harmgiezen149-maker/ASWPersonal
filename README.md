# 1-op-1 actiepuntentracker

Excel-bestand om de actiepunten uit het tweewekelijkse 1-op-1 gesprek met je
leidinggevende bij te houden, met een dashboard dat laat zien wat open staat,
wat te laat is en wat afgerond is.

- **Bestand:** `1-op-1-actiepuntentracker.xlsx`
- **Bouwscript:** `build_tracker.py` (draai `python3 build_tracker.py` om het
  bestand opnieuw te genereren; daarna `recalc.py` uit de xlsx-skill om de
  formules te laten doorrekenen)
- **Controlescript:** `verify_tracker.py` — herberekent de dashboardcijfers
  onafhankelijk uit de ruwe regels en meldt afwijkingen en foutwaarden

## Opbouw

| Tabblad | Waarvoor |
|---|---|
| **Dashboard** | Kengetallen (open, te laat, afgerond, afrondingspercentage), verdeling per status / eigenaar / categorie, gespreksritme, en twee zelfvullende lijsten: *Openstaand* en *Te laat*. Rekent volledig automatisch. |
| **Actiepunten** | De centrale lijst. Eén regel per afspraak, met ID, gespreksdatum, categorie, omschrijving, eigenaar, prioriteit, status, deadline, afgerond op, voortgangsnotitie en laatste update. Kolom L t/m P zijn formules. |
| **Gesprekken** | Eén regel per gesprek: datum, type, besproken onderwerpen, uitkomsten, ontvangen feedback en je punten voor de volgende keer. Telt automatisch hoeveel actiepunten uit dat gesprek kwamen en hoeveel daarvan nog open staan. |
| **Instellingen** | Keuzelijsten (status, eigenaar, prioriteit, categorie, gesprekstype), gebruiksaanwijzing, kleurenlegenda en de instructie om de voorbeelddata te wissen. |

## Statussen

`Open` · `In behandeling` · `Wacht op ander` · `Afgerond` · `Vervallen`

`Wacht op ander` maakt zichtbaar wat niet bij jou ligt; `Vervallen` houdt de
historie compleet zonder regels te wissen.

## Werkwijze rond een gesprek

1. **Vooraf** – filter in `Actiepunten` op de niet-afgeronde statussen, of lees
   de lijst *Openstaand* op het Dashboard. Dat is je agenda.
2. **Tijdens** – werk per regel `Status`, `Voortgangsnotitie` en
   `Laatste update` bij; nieuwe afspraken komen als nieuwe regel onderaan.
3. **Achteraf** – voeg in `Gesprekken` een regel toe met datum, onderwerpen en
   uitkomsten.

## Technische keuzes

- Formules staan klaar tot rij 120 (`Actiepunten`) en rij 60 (`Gesprekken`) en
  blijven leeg zolang er geen omschrijving/datum staat.
- Gebruikt `COUNTIFS`, `SUMPRODUCT` en `INDEX`/`MATCH` in plaats van `FILTER`
  en `XLOOKUP`, zodat het bestand ook in oudere Excel-versies, Excel voor het
  web, LibreOffice en Google Sheets correct doorrekent. `MAXIFS`/`MINIFS`
  worden alleen op het Dashboard gebruikt (Excel 2019+).
- De verborgen kolommen N t/m P in `Actiepunten` bevatten de sorteersleutel en
  rangnummers waarop de dashboardlijsten zijn gebaseerd. Niet verwijderen.
- Alle "wat staat er open"-logica gebruikt `TODAY()`, dus de kleuren en
  kengetallen verspringen vanzelf mee met de datum.

## Controle

Het bestand is doorgerekend met LibreOffice: 857 formules, 0 foutwaarden.
`verify_tracker.py` vergelijkt daarna elk kengetal met een onafhankelijke
Python-herberekening uit dezelfde brongegevens; alle dertien kengetallen en
beide dashboardlijsten kwamen overeen.

Let op bij hergebruik van de omgeving: `recalc.py` heeft `libreoffice-calc`
nodig. Staat alleen `libreoffice-core` geïnstalleerd, dan mislukt het laden van
elk spreadsheet met "source file could not be loaded" en loopt de doorrekening
in een timeout; `apt-get install -y libreoffice-calc` verhelpt dat.
