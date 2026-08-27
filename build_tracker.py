"""
Bouwt '1-op-1-actiepuntentracker.xlsx': een tracker voor tweewekelijkse
1-op-1 gesprekken met de leidinggevende.

Tabbladen: Dashboard | Actiepunten | Gesprekken | Instellingen

Alle berekende cellen bevatten formules (geen vaste waarden), zodat het
bestand meebeweegt zodra er regels bijkomen of statussen wijzigen.
"""

from datetime import date

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

BESTAND = "1-op-1-actiepuntentracker.xlsx"

# Aantal rijen dat vooraf van formules wordt voorzien in het blad Actiepunten.
EERSTE_RIJ = 2
LAATSTE_RIJ = 120
# Idem voor het blad Gesprekken.
G_EERSTE_RIJ = 2
G_LAATSTE_RIJ = 60

FONT = "Arial"

# ---------------------------------------------------------------- kleuren ---
DONKERBLAUW = "1F3864"
MIDDENBLAUW = "2E5C8A"
LICHTBLAUW = "DCE6F1"
ZACHTGRIJS = "F2F2F2"
RANDGRIJS = "BFBFBF"
WIT = "FFFFFF"

ROOD_FILL = "FFC7CE"
ROOD_TEKST = "9C0006"
GEEL_FILL = "FFEB9C"
GEEL_TEKST = "9C6500"
GROEN_FILL = "C6EFCE"
GROEN_TEKST = "006100"
BLAUW_FILL = "D9E1F2"
BLAUW_TEKST = "1F3864"
GRIJS_FILL = "EDEDED"
GRIJS_TEKST = "808080"

DUN = Side(style="thin", color=RANDGRIJS)
RAND = Border(left=DUN, right=DUN, top=DUN, bottom=DUN)

DATUMFORMAAT = "dd-mm-yyyy"

# ------------------------------------------------------------ stamgegevens ---
STATUSSEN = ["Open", "In behandeling", "Wacht op ander", "Afgerond", "Vervallen"]
EIGENAREN = ["Ik", "Leidinggevende", "Samen"]
PRIORITEITEN = ["Hoog", "Midden", "Laag"]
CATEGORIEEN = [
    "Werkdruk & balans",
    "Ontwikkeling & opleiding",
    "Projecten & werkinhoud",
    "Samenwerking & team",
    "Arbeidsvoorwaarden",
    "Feedback & functioneren",
    "Overig",
]
GESPREKSTYPEN = ["Regulier 1-op-1", "Extra gesprek", "Voortgangsgesprek", "Gepland"]

# ------------------------------------------------------------ voorbeelddata ---
# Referentiedatum van de voorbeeldregels; tweewekelijks ritme.
GESPREKKEN = [
    # datum, type, besproken onderwerpen, uitkomsten/afspraken, ontvangen feedback,
    # mijn punten voor de volgende keer
    (
        date(2026, 6, 18),
        "Regulier 1-op-1",
        "Werkverdeling na vertrek collega; voortgang migratieproject",
        "Afgesproken dat de taken van de vertrokken collega tijdelijk verdeeld worden "
        "en dat we over 4 weken evalueren of dit houdbaar is.",
        "Complimenten over het oppakken van het migratieproject; aandacht gevraagd "
        "voor het eerder melden van knelpunten.",
        "Terugkoppeling vragen over de tijdelijke taakverdeling",
    ),
    (
        date(2026, 7, 2),
        "Regulier 1-op-1",
        "Opleidingsbudget; planning zomerperiode; status openstaande punten",
        "Opleidingsbudget wordt aangevraagd bij HR. Vakantieplanning is akkoord.",
        "Geen specifieke feedback; wel de vraag om notulen van het projectoverleg "
        "voortaan te delen.",
        "Status opleidingsaanvraag",
    ),
    (
        date(2026, 7, 16),
        "Regulier 1-op-1",
        "Werkdruk zomerperiode; rolverdeling in het migratieproject",
        "Besloten om twee kleinere taken uit te stellen naar september. "
        "Rolverdeling project wordt op schrift gezet.",
        "Feedback dat de communicatie richting de business scherper kan.",
        "Voorstel rolverdeling bespreken",
    ),
    (
        date(2026, 7, 30),
        "Regulier 1-op-1",
        "Terugkoppeling opleiding; voorbereiding jaargesprek",
        "Opleiding is goedgekeurd, inschrijving volgt. Jaargesprek staat gepland "
        "in november; doelen worden in september vastgelegd.",
        "Positief over de verbeterde afstemming met de business.",
        "Concept ontwikkeldoelen aanleveren",
    ),
    (
        date(2026, 8, 13),
        "Regulier 1-op-1",
        "Concept ontwikkeldoelen; capaciteit najaar; thuiswerkregeling",
        "Ontwikkeldoelen in concept besproken, aanscherping op doel 2 nodig. "
        "Thuiswerkregeling blijft ongewijzigd tot januari.",
        "Feedback om doelen concreter en meetbaarder te formuleren.",
        "Aangescherpte doelen + capaciteitsplanning najaar",
    ),
    (
        date(2026, 8, 27),
        "Regulier 1-op-1",
        "Aangescherpte ontwikkeldoelen; openstaande actiepunten; najaarsplanning",
        "Doelen zijn akkoord op hoofdlijnen. Najaarsplanning wordt volgende keer "
        "definitief gemaakt.",
        "Complimenten over de concreetheid van de bijgestelde doelen.",
        "Definitieve najaarsplanning en terugkoppeling HR",
    ),
    (
        date(2026, 9, 10),
        "Gepland",
        "",
        "",
        "",
        "",
    ),
]

# ID, gespreksdatum, categorie, omschrijving, eigenaar, prioriteit, status,
# deadline, afgerond op, voortgangsnotitie, laatste update
ACTIEPUNTEN = [
    (
        "AP-001",
        date(2026, 6, 18),
        "Werkdruk & balans",
        "Tijdelijke taakverdeling na vertrek collega vastleggen en na 4 weken evalueren",
        "Samen",
        "Hoog",
        "Afgerond",
        date(2026, 7, 16),
        date(2026, 7, 16),
        "Verdeling vastgelegd in teamoverleg en geëvalueerd op 16-07.",
        date(2026, 7, 16),
    ),
    (
        "AP-002",
        date(2026, 6, 18),
        "Projecten & werkinhoud",
        "Knelpunten migratieproject wekelijks kort terugkoppelen per mail",
        "Ik",
        "Midden",
        "Afgerond",
        date(2026, 7, 2),
        date(2026, 6, 30),
        "Vaste vrijdagmail ingericht, loopt inmiddels vanzelf.",
        date(2026, 6, 30),
    ),
    (
        "AP-003",
        date(2026, 7, 2),
        "Ontwikkeling & opleiding",
        "Opleidingsbudget aanvragen bij HR voor cursus datamanagement",
        "Leidinggevende",
        "Hoog",
        "Afgerond",
        date(2026, 7, 30),
        date(2026, 7, 28),
        "Goedgekeurd door HR op 28-07, bevestiging per mail ontvangen.",
        date(2026, 7, 28),
    ),
    (
        "AP-004",
        date(2026, 7, 2),
        "Samenwerking & team",
        "Notulen projectoverleg voortaan binnen 2 dagen delen met leidinggevende",
        "Ik",
        "Laag",
        "In behandeling",
        date(2026, 9, 30),
        None,
        "Lukt meestal; bij drukke weken schiet het er nog weleens bij in.",
        date(2026, 8, 13),
    ),
    (
        "AP-005",
        date(2026, 7, 16),
        "Projecten & werkinhoud",
        "Rolverdeling migratieproject op schrift zetten en laten bevestigen",
        "Samen",
        "Midden",
        "Wacht op ander",
        date(2026, 8, 14),
        None,
        "Concept aangeleverd op 05-08, wacht op akkoord van de projectleider.",
        date(2026, 8, 27),
    ),
    (
        "AP-006",
        date(2026, 7, 16),
        "Werkdruk & balans",
        "Twee kleinere taken formeel uitstellen naar september en herplannen",
        "Ik",
        "Midden",
        "Open",
        date(2026, 9, 4),
        None,
        "Herplanning maken zodra de najaarsplanning definitief is.",
        date(2026, 8, 27),
    ),
    (
        "AP-007",
        date(2026, 7, 30),
        "Ontwikkeling & opleiding",
        "Inschrijven voor cursus datamanagement (najaarsblok)",
        "Ik",
        "Hoog",
        "Open",
        date(2026, 8, 21),
        None,
        "Inschrijfformulier staat klaar, moet nog definitief verstuurd worden.",
        date(2026, 8, 13),
    ),
    (
        "AP-008",
        date(2026, 7, 30),
        "Feedback & functioneren",
        "Concept ontwikkeldoelen opstellen ter voorbereiding op het jaargesprek",
        "Ik",
        "Hoog",
        "Afgerond",
        date(2026, 8, 13),
        date(2026, 8, 12),
        "Concept met drie doelen aangeleverd op 12-08.",
        date(2026, 8, 12),
    ),
    (
        "AP-009",
        date(2026, 8, 13),
        "Feedback & functioneren",
        "Ontwikkeldoelen aanscherpen: doel 2 concreet en meetbaar maken",
        "Ik",
        "Hoog",
        "Afgerond",
        date(2026, 8, 26),
        date(2026, 8, 25),
        "Doel 2 herschreven met meetbare mijlpalen; akkoord op 27-08.",
        date(2026, 8, 27),
    ),
    (
        "AP-010",
        date(2026, 8, 13),
        "Arbeidsvoorwaarden",
        "Navragen bij HR of de thuiswerkregeling per januari wijzigt",
        "Leidinggevende",
        "Laag",
        "Open",
        date(2026, 10, 1),
        None,
        "Nog niet opgepakt; niet urgent, wel voor de planning van januari.",
        date(2026, 8, 27),
    ),
    (
        "AP-011",
        date(2026, 8, 13),
        "Projecten & werkinhoud",
        "Capaciteitsplanning najaar opstellen inclusief benodigde inhuur",
        "Samen",
        "Hoog",
        "In behandeling",
        date(2026, 9, 10),
        None,
        "Eerste opzet gemaakt; inhuurbehoefte moet nog onderbouwd worden.",
        date(2026, 8, 27),
    ),
    (
        "AP-012",
        date(2026, 8, 27),
        "Samenwerking & team",
        "Kennissessie migratieproject organiseren voor de rest van het team",
        "Ik",
        "Midden",
        "Open",
        date(2026, 9, 25),
        None,
        "Datum prikken zodra de najaarsplanning rond is.",
        date(2026, 8, 27),
    ),
    (
        "AP-013",
        date(2026, 7, 2),
        "Overig",
        "Deelname aan werkgroep archivering onderzoeken",
        "Ik",
        "Laag",
        "Vervallen",
        None,
        None,
        "Werkgroep is opgeheven; punt vervalt (besloten op 30-07).",
        date(2026, 7, 30),
    ),
]

# ------------------------------------------------------------------ helpers ---


def zet_kop(ws, rij, kolomtitels, breedtes=None, fill=DONKERBLAUW):
    """Schrijft een opgemaakte koprij weg."""
    for i, titel in enumerate(kolomtitels, start=1):
        cel = ws.cell(row=rij, column=i, value=titel)
        cel.font = Font(name=FONT, size=10, bold=True, color=WIT)
        cel.fill = PatternFill("solid", fgColor=fill)
        cel.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cel.border = RAND
    ws.row_dimensions[rij].height = 30
    if breedtes:
        for i, breedte in enumerate(breedtes, start=1):
            ws.column_dimensions[get_column_letter(i)].width = breedte


def titel(ws, cel, tekst, size=16):
    c = ws[cel]
    c.value = tekst
    c.font = Font(name=FONT, size=size, bold=True, color=DONKERBLAUW)


def subtitel(ws, cel, tekst):
    c = ws[cel]
    c.value = tekst
    c.font = Font(name=FONT, size=11, bold=True, color=WIT)
    c.fill = PatternFill("solid", fgColor=MIDDENBLAUW)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)


def tekst(ws, cel, waarde, size=10, bold=False, kleur="000000", italic=False):
    c = ws[cel]
    c.value = waarde
    c.font = Font(name=FONT, size=size, bold=bold, color=kleur, italic=italic)
    return c


# =============================================================================
wb = Workbook()

ws_dash = wb.active
ws_dash.title = "Dashboard"
ws_act = wb.create_sheet("Actiepunten")
ws_ges = wb.create_sheet("Gesprekken")
ws_set = wb.create_sheet("Instellingen")

# =========================================================== INSTELLINGEN ====
ws_set.sheet_properties.tabColor = "808080"
titel(ws_set, "A1", "Instellingen, legenda en gebruiksaanwijzing")

for kol, breedte in zip("ABCDEFG", [30, 26, 22, 18, 30, 4, 95]):
    ws_set.column_dimensions[kol].width = breedte

# --- keuzelijsten -------------------------------------------------------------
subtitel(ws_set, "A3", "Keuzelijsten (pas deze aan naar je eigen situatie)")
ws_set.merge_cells("A3:E3")

lijsten = [
    ("Status", STATUSSEN, "A"),
    ("Eigenaar", EIGENAREN, "B"),
    ("Prioriteit", PRIORITEITEN, "C"),
    ("Type gesprek", GESPREKSTYPEN, "D"),
    ("Categorie / thema", CATEGORIEEN, "E"),
]
for naam, waarden, kol in lijsten:
    kop = ws_set[f"{kol}4"]
    kop.value = naam
    kop.font = Font(name=FONT, size=10, bold=True, color=WIT)
    kop.fill = PatternFill("solid", fgColor=MIDDENBLAUW)
    kop.border = RAND
    for i, waarde in enumerate(waarden, start=5):
        c = ws_set[f"{kol}{i}"]
        c.value = waarde
        c.font = Font(name=FONT, size=10)
        c.fill = PatternFill("solid", fgColor=ZACHTGRIJS)
        c.border = RAND

ws_set["B5"].comment = Comment(
    "Vervang 'Ik' en 'Leidinggevende' gerust door echte namen. De keuzelijsten in "
    "het blad Actiepunten verwijzen naar dit bereik (B5:B12), dus aanpassingen "
    "werken direct door.",
    "Opzet tracker",
)
ws_set["E5"].comment = Comment(
    "Categorieën zijn vrij aanpasbaar binnen E5:E16. Het dashboard telt "
    "automatisch mee wat je hier neerzet, zolang je de eerste kolom van het "
    "dashboardoverzicht ook bijwerkt.",
    "Opzet tracker",
)

# Ruimte voor uitbreiding van de lijsten (lege cellen met dezelfde opmaak).
for kol, aantal in zip("ABCDE", [8, 8, 8, 8, 12]):
    for i in range(5, 5 + aantal):
        c = ws_set[f"{kol}{i}"]
        if c.value is None:
            c.fill = PatternFill("solid", fgColor=WIT)
            c.border = RAND
        c.font = Font(name=FONT, size=10)

tekst(
    ws_set,
    "A18",
    "Let op: de keuzelijsten lezen de bereiken A5:A12, B5:B12, C5:C12, D5:D12 en "
    "E5:E16. Zet nieuwe waarden binnen die bereiken, dan verschijnen ze vanzelf in "
    "de dropdowns.",
    size=9,
    italic=True,
    kleur="595959",
)

# --- gebruiksaanwijzing -------------------------------------------------------
subtitel(ws_set, "G3", "Zo werkt het bestand")
uitleg = [
    ("1. Voorbereiden", "Filter in 'Actiepunten' op status Open / In behandeling / Wacht op ander. Dat is je agenda voor het gesprek."),
    ("2. Tijdens het gesprek", "Werk per bestaande regel de kolommen Status, Voortgangsnotitie en Laatste update bij. Nieuwe afspraken zet je als nieuwe regel eronder."),
    ("3. Nieuwe regel", "Vul minimaal ID, Gespreksdatum, Omschrijving, Eigenaar, Status en Deadline. De grijze kolommen L t/m P rekenen zichzelf uit."),
    ("4. Afronden", "Zet Status op 'Afgerond' en vul 'Afgerond op'. De regel wordt automatisch grijs en doorgestreept en verdwijnt uit de openstaande lijsten."),
    ("5. Niet meer relevant", "Zet Status op 'Vervallen' in plaats van de regel te wissen, dan blijft de historie compleet."),
    ("6. Na het gesprek", "Voeg in 'Gesprekken' een regel toe met datum, besproken onderwerpen en uitkomsten. Het aantal actiepunten per gesprek telt zichzelf."),
    ("7. Overzicht", "Het Dashboard ververst automatisch. Geen draaitabellen die je moet vernieuwen."),
]
rij = 4
for kop, body in uitleg:
    c = ws_set.cell(row=rij, column=7, value=f"{kop}: {body}")
    c.font = Font(name=FONT, size=10)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws_set.row_dimensions[rij].height = 30
    rij += 1

subtitel(ws_set, "G12", "Kolommen die je zelf invult en kolommen die rekenen")
ws_set["G13"] = (
    "Wit = zelf invullen (kolom A t/m K in Actiepunten).  "
    "Grijs = formule, niet overschrijven (kolom L t/m P in Actiepunten, "
    "kolom G en H in Gesprekken, en het hele Dashboard)."
)
ws_set["G13"].font = Font(name=FONT, size=10)
ws_set["G13"].alignment = Alignment(wrap_text=True, vertical="top")
ws_set.row_dimensions[13].height = 30

subtitel(ws_set, "G15", "Kleurcodering")
kleuren_legenda = [
    ("Rood", "Deadline verstreken en het punt staat nog open", ROOD_FILL, ROOD_TEKST),
    ("Geel", "Deadline binnen 7 dagen, of prioriteit Hoog", GEEL_FILL, GEEL_TEKST),
    ("Groen", "Afgerond", GROEN_FILL, GROEN_TEKST),
    ("Blauw", "Wacht op iemand anders", BLAUW_FILL, BLAUW_TEKST),
    ("Grijs", "Vervallen of afgehandeld: regel is doorgestreept", GRIJS_FILL, GRIJS_TEKST),
]
rij = 16
for naam, omschrijving, fill, kleur in kleuren_legenda:
    c1 = ws_set.cell(row=rij, column=7, value=f"{naam} — {omschrijving}")
    c1.font = Font(name=FONT, size=10, color=kleur)
    c1.fill = PatternFill("solid", fgColor=fill)
    c1.border = RAND
    rij += 1

subtitel(ws_set, "G22", "Voorbeelddata verwijderen")
ws_set["G23"] = (
    "Het bestand is gevuld met voorbeeldregels. Wis ze zo: selecteer in "
    "'Actiepunten' de rijen 2 t/m 14 en in 'Gesprekken' de rijen 2 t/m 8, "
    "selecteer alleen de kolommen A t/m K (Actiepunten) respectievelijk A t/m F "
    "(Gesprekken) en druk op Delete. Wis dus NIET de hele rij en niet de grijze "
    "formulekolommen — die zijn tot rij 120 (Actiepunten) en rij 60 (Gesprekken) "
    "voorbereid en blijven vanzelf leeg zolang er geen omschrijving staat."
)
ws_set["G23"].font = Font(name=FONT, size=10)
ws_set["G23"].alignment = Alignment(wrap_text=True, vertical="top")
ws_set.row_dimensions[23].height = 60

subtitel(ws_set, "G25", "Meer regels nodig?")
ws_set["G26"] = (
    "Er staan formules klaar tot rij 120 in 'Actiepunten' en rij 60 in "
    "'Gesprekken'. Heb je meer nodig, selecteer dan de laatste ingevulde "
    "formulerij (kolom L t/m P) en sleep die naar beneden. Pas daarna in het "
    "Dashboard niets aan: dat leest de volledige bereiken."
)
ws_set["G26"].font = Font(name=FONT, size=10)
ws_set["G26"].alignment = Alignment(wrap_text=True, vertical="top")
ws_set.row_dimensions[26].height = 45

# =========================================================== ACTIEPUNTEN =====
ws_act.sheet_properties.tabColor = MIDDENBLAUW

KOPPEN_ACT = [
    "ID",
    "Gespreksdatum",
    "Categorie / thema",
    "Actiepunt (wat is er afgesproken?)",
    "Eigenaar",
    "Prioriteit",
    "Status",
    "Deadline",
    "Afgerond op",
    "Voortgangsnotitie",
    "Laatste update",
    "Dagen tot deadline",
    "Signaal",
    "srt",
    "r_open",
    "r_laat",
]
BREEDTES_ACT = [9, 14, 24, 58, 15, 11, 16, 12, 12, 52, 13, 13, 14, 10, 8, 8]
zet_kop(ws_act, 1, KOPPEN_ACT, BREEDTES_ACT)

# --- voorbeeldregels ----------------------------------------------------------
for i, regel in enumerate(ACTIEPUNTEN, start=EERSTE_RIJ):
    for k, waarde in enumerate(regel, start=1):
        c = ws_act.cell(row=i, column=k, value=waarde)
        c.font = Font(name=FONT, size=10)
        c.alignment = Alignment(vertical="top", wrap_text=(k in (4, 10)))
        c.border = RAND

# --- formulekolommen ----------------------------------------------------------
# De hulpkolom N maakt de sorteersleutel uniek door een minieme rijopslag op de
# deadline te tellen (ROW()/100000, oftewel maximaal ~1 seconde). Daardoor kan
# het rangnummer met een lichte COUNTIFS worden bepaald in plaats van met een
# array-formule, en blijft het bestand snel.
G_BER = f"$G$2:$G${LAATSTE_RIJ}"
D_BER = f"$D$2:$D${LAATSTE_RIJ}"
N_BER = f"$N$2:$N${LAATSTE_RIJ}"
M_BER = f"$M$2:$M${LAATSTE_RIJ}"

for r in range(EERSTE_RIJ, LAATSTE_RIJ + 1):
    # L: dagen tot deadline (negatief = te laat)
    ws_act.cell(
        row=r,
        column=12,
        value=(
            f'=IF(OR($D{r}="",$H{r}="",$G{r}="Afgerond",$G{r}="Vervallen"),"",'
            f"$H{r}-TODAY())"
        ),
    )
    # M: signaal
    ws_act.cell(
        row=r,
        column=13,
        value=(
            f'=IF($D{r}="","",'
            f'IF(OR($G{r}="Afgerond",$G{r}="Vervallen"),"Afgehandeld",'
            f'IF($H{r}="","Geen deadline",'
            f'IF($H{r}<TODAY(),"Te laat",'
            f'IF($H{r}<=TODAY()+7,"Deze week","Op schema")))))'
        ),
    )
    # N: unieke sorteersleutel; een lege deadline sorteert achteraan
    ws_act.cell(
        row=r,
        column=14,
        value=f'=IF($D{r}="","",IF($H{r}="",DATE(2099,1,1),$H{r})+ROW()/100000)',
    )
    # O: rangnummer binnen de openstaande punten, op deadline oplopend
    ws_act.cell(
        row=r,
        column=15,
        value=(
            f'=IF($D{r}="","",IF(OR($G{r}="Afgerond",$G{r}="Vervallen"),"",'
            f'COUNTIFS({D_BER},"<>",{G_BER},"<>Afgerond",{G_BER},"<>Vervallen",'
            f'{G_BER},"<>",{N_BER},"<"&$N{r})+1))'
        ),
    )
    # P: rangnummer binnen de te late punten
    ws_act.cell(
        row=r,
        column=16,
        value=(
            f'=IF($M{r}<>"Te laat","",'
            f'COUNTIFS({M_BER},"Te laat",{N_BER},"<"&$N{r})+1)'
        ),
    )

# --- opmaak van het volledige bereik -----------------------------------------
for r in range(EERSTE_RIJ, LAATSTE_RIJ + 1):
    for k in range(1, 17):
        c = ws_act.cell(row=r, column=k)
        c.font = Font(name=FONT, size=10)
        c.border = RAND
        c.alignment = Alignment(vertical="top", wrap_text=(k in (4, 10)))
        if k in (2, 8, 9, 11):
            c.number_format = DATUMFORMAAT
        if k in (12, 13, 14, 15, 16):
            c.fill = PatternFill("solid", fgColor=ZACHTGRIJS)
        if k in (1, 5, 6, 7, 12, 13):
            c.alignment = Alignment(vertical="top", horizontal="center")
    ws_act.row_dimensions[r].height = 30

ws_act.column_dimensions["N"].hidden = True
ws_act.column_dimensions["O"].hidden = True
ws_act.column_dimensions["P"].hidden = True

ws_act["A1"].comment = Comment(
    "Gebruik een oplopend nummer, bijvoorbeeld AP-014. Het ID is handig om in het "
    "gesprek naar een punt te verwijzen.",
    "Opzet tracker",
)
ws_act["N1"].comment = Comment(
    "Kolom N t/m P zijn hulpkolommen voor het Dashboard (sorteersleutel en "
    "rangnummers). Ze staan verborgen; niet verwijderen.",
    "Opzet tracker",
)

ws_act.auto_filter.ref = f"A1:M{LAATSTE_RIJ}"
ws_act.freeze_panes = "E2"

# --- keuzelijsten -------------------------------------------------------------
validaties = [
    ("C", "=Instellingen!$E$5:$E$16", "Kies een categorie uit de lijst op het blad Instellingen."),
    ("E", "=Instellingen!$B$5:$B$12", "Kies een eigenaar uit de lijst op het blad Instellingen."),
    ("F", "=Instellingen!$C$5:$C$12", "Kies een prioriteit uit de lijst op het blad Instellingen."),
    ("G", "=Instellingen!$A$5:$A$12", "Kies een status uit de lijst op het blad Instellingen."),
]
for kol, bron, prompt in validaties:
    dv = DataValidation(type="list", formula1=bron, allow_blank=True, showDropDown=False)
    dv.error = "Kies een waarde uit de lijst, of voeg de waarde eerst toe op het blad Instellingen."
    dv.errorTitle = "Onbekende waarde"
    dv.prompt = prompt
    dv.promptTitle = "Keuzelijst"
    ws_act.add_data_validation(dv)
    dv.add(f"{kol}{EERSTE_RIJ}:{kol}{LAATSTE_RIJ}")

for kol in ("B", "H", "I", "K"):
    dv = DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)", formula2="DATE(2100,12,31)")
    dv.error = "Vul een geldige datum in (bijvoorbeeld 10-09-2026)."
    dv.errorTitle = "Geen datum"
    ws_act.add_data_validation(dv)
    dv.add(f"{kol}{EERSTE_RIJ}:{kol}{LAATSTE_RIJ}")

# --- voorwaardelijke opmaak ---------------------------------------------------
bereik_rijen = f"A{EERSTE_RIJ}:M{LAATSTE_RIJ}"

# Afgehandelde regels: grijs en doorgestreept (eerst, zodat de rest er niet overheen valt).
ws_act.conditional_formatting.add(
    bereik_rijen,
    FormulaRule(
        formula=[f'AND($D{EERSTE_RIJ}<>"",OR($G{EERSTE_RIJ}="Afgerond",$G{EERSTE_RIJ}="Vervallen"))'],
                font=Font(color=GRIJS_TEKST, strike=True),
        fill=PatternFill(start_color=GRIJS_FILL, end_color=GRIJS_FILL, fill_type="solid"),
        stopIfTrue=True,
    ),
)
# Te laat: hele regel rood.
ws_act.conditional_formatting.add(
    bereik_rijen,
    FormulaRule(
        formula=[f'AND($D{EERSTE_RIJ}<>"",$H{EERSTE_RIJ}<>"",$H{EERSTE_RIJ}<TODAY())'],
                font=Font(color=ROOD_TEKST),
        fill=PatternFill(start_color=ROOD_FILL, end_color=ROOD_FILL, fill_type="solid"),
        stopIfTrue=True,
    ),
)
# Deadline binnen 7 dagen: geel.
ws_act.conditional_formatting.add(
    bereik_rijen,
    FormulaRule(
        formula=[
            f'AND($D{EERSTE_RIJ}<>"",$H{EERSTE_RIJ}<>"",$H{EERSTE_RIJ}<=TODAY()+7)'
        ],
                font=Font(color=GEEL_TEKST),
        fill=PatternFill(start_color=GEEL_FILL, end_color=GEEL_FILL, fill_type="solid"),
        stopIfTrue=True,
    ),
)
# Wacht op ander: blauw accent op de statuskolom.
ws_act.conditional_formatting.add(
    f"G{EERSTE_RIJ}:G{LAATSTE_RIJ}",
    FormulaRule(
        formula=[f'$G{EERSTE_RIJ}="Wacht op ander"'],
                font=Font(color=BLAUW_TEKST, bold=True),
        fill=PatternFill(start_color=BLAUW_FILL, end_color=BLAUW_FILL, fill_type="solid"),
    ),
)
# Prioriteit Hoog: vet rood.
ws_act.conditional_formatting.add(
    f"F{EERSTE_RIJ}:F{LAATSTE_RIJ}",
    FormulaRule(
        formula=[f'$F{EERSTE_RIJ}="Hoog"'],
        font=Font(color=ROOD_TEKST, bold=True)),
)

# ============================================================= GESPREKKEN ====
ws_ges.sheet_properties.tabColor = "70AD47"

KOPPEN_GES = [
    "Gespreksdatum",
    "Type gesprek",
    "Besproken onderwerpen",
    "Uitkomsten en afspraken",
    "Ontvangen feedback",
    "Mijn punten voor het volgende gesprek",
    "Nieuwe actiepunten",
    "Nog open uit dit gesprek",
]
BREEDTES_GES = [15, 18, 46, 52, 40, 40, 14, 16]
zet_kop(ws_ges, 1, KOPPEN_GES, BREEDTES_GES)

for i, regel in enumerate(GESPREKKEN, start=G_EERSTE_RIJ):
    for k, waarde in enumerate(regel, start=1):
        ws_ges.cell(row=i, column=k, value=waarde)

for r in range(G_EERSTE_RIJ, G_LAATSTE_RIJ + 1):
    # G: aantal actiepunten dat uit dit gesprek is voortgekomen
    ws_ges.cell(
        row=r,
        column=7,
        value=(
            f'=IF($A{r}="","",COUNTIFS(Actiepunten!$B$2:$B${LAATSTE_RIJ},$A{r},'
            f'Actiepunten!$D$2:$D${LAATSTE_RIJ},"<>"))'
        ),
    )
    # H: daarvan nog niet afgehandeld
    ws_ges.cell(
        row=r,
        column=8,
        value=(
            f'=IF($A{r}="","",COUNTIFS(Actiepunten!$B$2:$B${LAATSTE_RIJ},$A{r},'
            f'Actiepunten!$G$2:$G${LAATSTE_RIJ},"<>Afgerond",'
            f'Actiepunten!$G$2:$G${LAATSTE_RIJ},"<>Vervallen",'
            f'Actiepunten!$D$2:$D${LAATSTE_RIJ},"<>"))'
        ),
    )
    for k in range(1, 9):
        c = ws_ges.cell(row=r, column=k)
        c.font = Font(name=FONT, size=10)
        c.border = RAND
        c.alignment = Alignment(vertical="top", wrap_text=(k in (3, 4, 5, 6)))
        if k == 1:
            c.number_format = DATUMFORMAAT
            c.alignment = Alignment(vertical="top", horizontal="center")
        if k in (7, 8):
            c.fill = PatternFill("solid", fgColor=ZACHTGRIJS)
            c.alignment = Alignment(vertical="top", horizontal="center")
    ws_ges.row_dimensions[r].height = 48

dv = DataValidation(type="list", formula1="=Instellingen!$D$5:$D$12", allow_blank=True, showDropDown=False)
dv.prompt = "Kies een gesprekstype uit de lijst op het blad Instellingen."
dv.promptTitle = "Keuzelijst"
ws_ges.add_data_validation(dv)
dv.add(f"B{G_EERSTE_RIJ}:B{G_LAATSTE_RIJ}")

dv = DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)", formula2="DATE(2100,12,31)")
dv.error = "Vul een geldige datum in (bijvoorbeeld 10-09-2026)."
dv.errorTitle = "Geen datum"
ws_ges.add_data_validation(dv)
dv.add(f"A{G_EERSTE_RIJ}:A{G_LAATSTE_RIJ}")

# Geplande gesprekken lichtblauw markeren.
ws_ges.conditional_formatting.add(
    f"A{G_EERSTE_RIJ}:H{G_LAATSTE_RIJ}",
    FormulaRule(
        formula=[f'$B{G_EERSTE_RIJ}="Gepland"'],
                fill=PatternFill(start_color=LICHTBLAUW, end_color=LICHTBLAUW, fill_type="solid"),
    ),
)
# Gesprekken met nog openstaande punten: het aantal in rood.
ws_ges.conditional_formatting.add(
    f"H{G_EERSTE_RIJ}:H{G_LAATSTE_RIJ}",
    FormulaRule(
        formula=[f'AND($A{G_EERSTE_RIJ}<>"",$H{G_EERSTE_RIJ}>0)'],
        font=Font(color=ROOD_TEKST, bold=True)),
)

ws_ges.auto_filter.ref = f"A1:H{G_LAATSTE_RIJ}"
ws_ges.freeze_panes = "C2"

ws_ges["G1"].comment = Comment(
    "Formulekolom: telt de regels in 'Actiepunten' met deze gespreksdatum. "
    "Werkt alleen als je in 'Actiepunten' dezelfde datum gebruikt.",
    "Opzet tracker",
)

# ============================================================== DASHBOARD ====
ws_dash.sheet_properties.tabColor = DONKERBLAUW
ws_dash.sheet_view.showGridLines = False

for kol, breedte in zip("ABCDEFGHIJ", [3, 26, 13, 13, 4, 10, 60, 15, 13, 14]):
    ws_dash.column_dimensions[kol].width = breedte

titel(ws_dash, "B2", "1-op-1 gesprekken — overzicht actiepunten")
tekst(
    ws_dash,
    "B3",
    "Alles op dit blad rekent zichzelf uit op basis van de bladen 'Actiepunten' en "
    "'Gesprekken'. Niets handmatig bijwerken.",
    size=10,
    italic=True,
    kleur="595959",
)

A = f"Actiepunten!$G$2:$G${LAATSTE_RIJ}"
D_KOL = f"Actiepunten!$D$2:$D${LAATSTE_RIJ}"
H_KOL = f"Actiepunten!$H$2:$H${LAATSTE_RIJ}"
I_KOL = f"Actiepunten!$I$2:$I${LAATSTE_RIJ}"
E_KOL = f"Actiepunten!$E$2:$E${LAATSTE_RIJ}"
C_KOL = f"Actiepunten!$C$2:$C${LAATSTE_RIJ}"
GES_A = f"Gesprekken!$A$2:$A${G_LAATSTE_RIJ}"
GES_B = f"Gesprekken!$B$2:$B${G_LAATSTE_RIJ}"

NOG_OPEN = (
    f'COUNTIFS({D_KOL},"<>",{A},"<>Afgerond",{A},"<>Vervallen",{A},"<>")'
)

# --- kengetallen --------------------------------------------------------------
subtitel(ws_dash, "B5", "Kengetallen")
ws_dash.merge_cells("B5:D5")

kpi_rijen = [
    ("Totaal actiepunten", f'=COUNTIFS({D_KOL},"<>")', None),
    ("Nog openstaand", f"={NOG_OPEN}", "aandacht"),
    ("Waarvan te laat", f'=COUNTIFS({D_KOL},"<>",{A},"<>Afgerond",{A},"<>Vervallen",{H_KOL},"<"&TODAY(),{H_KOL},"<>")', "alarm"),
    ("Deadline binnen 7 dagen", f'=COUNTIFS({D_KOL},"<>",{A},"<>Afgerond",{A},"<>Vervallen",{H_KOL},">="&TODAY(),{H_KOL},"<="&TODAY()+7)', "aandacht"),
    ("Afgerond (totaal)", f'=COUNTIFS({D_KOL},"<>",{A},"Afgerond")', "goed"),
    ("Afgerond laatste 30 dagen", f'=COUNTIFS({D_KOL},"<>",{A},"Afgerond",{I_KOL},">="&TODAY()-30)', "goed"),
    ("Vervallen", f'=COUNTIFS({D_KOL},"<>",{A},"Vervallen")', None),
    ("Afrondingspercentage", f'=IFERROR(COUNTIFS({D_KOL},"<>",{A},"Afgerond")/COUNTIFS({D_KOL},"<>",{A},"<>Vervallen",{A},"<>"),0)', "percentage"),
]

rij = 6
for label, formule, soort in kpi_rijen:
    cl = ws_dash.cell(row=rij, column=2, value=label)
    cl.font = Font(name=FONT, size=10)
    cl.fill = PatternFill("solid", fgColor=ZACHTGRIJS)
    cl.border = RAND
    cl.alignment = Alignment(vertical="center", indent=1)

    cv = ws_dash.cell(row=rij, column=3, value=formule)
    cv.font = Font(name=FONT, size=14, bold=True, color=DONKERBLAUW)
    cv.alignment = Alignment(horizontal="center", vertical="center")
    cv.border = RAND
    cv.fill = PatternFill("solid", fgColor=WIT)
    if soort == "alarm":
        cv.font = Font(name=FONT, size=14, bold=True, color=ROOD_TEKST)
        cv.fill = PatternFill("solid", fgColor=ROOD_FILL)
    elif soort == "aandacht":
        cv.font = Font(name=FONT, size=14, bold=True, color=GEEL_TEKST)
        cv.fill = PatternFill("solid", fgColor=GEEL_FILL)
    elif soort == "goed":
        cv.font = Font(name=FONT, size=14, bold=True, color=GROEN_TEKST)
        cv.fill = PatternFill("solid", fgColor=GROEN_FILL)
    elif soort == "percentage":
        cv.number_format = "0%"
    ws_dash.row_dimensions[rij].height = 22
    rij += 1

# --- status- en eigenaarsoverzicht -------------------------------------------
subtitel(ws_dash, "B15", "Per status")
ws_dash.merge_cells("B15:D15")
zet_kop(ws_dash, 16, [None, "Status", "Aantal", "Aandeel"], fill=MIDDENBLAUW)
ws_dash["A16"].fill = PatternFill(fill_type=None)
ws_dash["A16"].border = Border()

rij = 17
for status in STATUSSEN:
    ws_dash.cell(row=rij, column=2, value=status).font = Font(name=FONT, size=10)
    ws_dash.cell(row=rij, column=3, value=f'=COUNTIFS({D_KOL},"<>",{A},$B{rij})')
    ws_dash.cell(
        row=rij,
        column=4,
        value=f'=IFERROR($C{rij}/COUNTIFS({D_KOL},"<>"),0)',
    )
    for k in (2, 3, 4):
        c = ws_dash.cell(row=rij, column=k)
        c.border = RAND
        c.font = Font(name=FONT, size=10)
        if k > 2:
            c.alignment = Alignment(horizontal="center")
    ws_dash.cell(row=rij, column=4).number_format = "0%"
    rij += 1

ws_dash.cell(row=rij, column=2, value="Totaal").font = Font(name=FONT, size=10, bold=True)
ws_dash.cell(row=rij, column=3, value=f"=SUM($C$17:$C${rij - 1})").font = Font(
    name=FONT, size=10, bold=True
)
ws_dash.cell(row=rij, column=3).alignment = Alignment(horizontal="center")
for k in (2, 3, 4):
    ws_dash.cell(row=rij, column=k).border = RAND
    ws_dash.cell(row=rij, column=k).fill = PatternFill("solid", fgColor=ZACHTGRIJS)

subtitel(ws_dash, "B25", "Openstaand per eigenaar")
ws_dash.merge_cells("B25:D25")
zet_kop(ws_dash, 26, [None, "Eigenaar", "Open", "Te laat"], fill=MIDDENBLAUW)
ws_dash["A26"].fill = PatternFill(fill_type=None)
ws_dash["A26"].border = Border()

rij = 27
for eigenaar in EIGENAREN:
    ws_dash.cell(row=rij, column=2, value=eigenaar).font = Font(name=FONT, size=10)
    ws_dash.cell(
        row=rij,
        column=3,
        value=f'=COUNTIFS({D_KOL},"<>",{E_KOL},$B{rij},{A},"<>Afgerond",{A},"<>Vervallen",{A},"<>")',
    )
    ws_dash.cell(
        row=rij,
        column=4,
        value=(
            f'=COUNTIFS({D_KOL},"<>",{E_KOL},$B{rij},{A},"<>Afgerond",{A},"<>Vervallen",'
            f'{H_KOL},"<"&TODAY(),{H_KOL},"<>")'
        ),
    )
    for k in (2, 3, 4):
        c = ws_dash.cell(row=rij, column=k)
        c.border = RAND
        c.font = Font(name=FONT, size=10)
        if k > 2:
            c.alignment = Alignment(horizontal="center")
    rij += 1

tekst(
    ws_dash,
    f"B{rij + 1}",
    "Staan hier andere namen? Werk dan kolom B bij naar de eigenaren op het blad "
    "Instellingen; de tellingen volgen automatisch.",
    size=9,
    italic=True,
    kleur="595959",
)

subtitel(ws_dash, "B33", "Openstaand per categorie")
ws_dash.merge_cells("B33:D33")
zet_kop(ws_dash, 34, [None, "Categorie / thema", "Open", "Totaal ooit"], fill=MIDDENBLAUW)
ws_dash["A34"].fill = PatternFill(fill_type=None)
ws_dash["A34"].border = Border()

rij = 35
for categorie in CATEGORIEEN:
    ws_dash.cell(row=rij, column=2, value=categorie).font = Font(name=FONT, size=10)
    ws_dash.cell(
        row=rij,
        column=3,
        value=f'=COUNTIFS({D_KOL},"<>",{C_KOL},$B{rij},{A},"<>Afgerond",{A},"<>Vervallen",{A},"<>")',
    )
    ws_dash.cell(row=rij, column=4, value=f'=COUNTIFS({D_KOL},"<>",{C_KOL},$B{rij})')
    for k in (2, 3, 4):
        c = ws_dash.cell(row=rij, column=k)
        c.border = RAND
        c.font = Font(name=FONT, size=10)
        if k > 2:
            c.alignment = Alignment(horizontal="center")
    rij += 1

# --- gespreksritme ------------------------------------------------------------
subtitel(ws_dash, "F5", "Gespreksritme")
ws_dash.merge_cells("F5:J5")

ritme = [
    ("Aantal gevoerde gesprekken", f'=COUNTIFS({GES_A},"<>",{GES_B},"<>Gepland")'),
    # MAXIFS/MINIFS geven 0 terug als er niets voldoet; die 0 zou als 00-01-1900
    # in beeld komen, vandaar de expliciete controle op 0.
    ("Laatste gesprek", f'=IF(_xlfn.MAXIFS({GES_A},{GES_B},"<>Gepland",{GES_A},"<="&TODAY())=0,"",'
                        f'_xlfn.MAXIFS({GES_A},{GES_B},"<>Gepland",{GES_A},"<="&TODAY()))'),
    ("Eerstvolgend gesprek", f'=IF(_xlfn.MINIFS({GES_A},{GES_A},">"&TODAY())=0,"",'
                             f'_xlfn.MINIFS({GES_A},{GES_A},">"&TODAY()))'),
    ("Dagen tot volgend gesprek", '=IFERROR(IF($G$8="","",$G$8-TODAY()),"")'),
    ("Nieuwe punten laatste gesprek", f'=IF($G$7="",0,COUNTIFS({D_KOL},"<>",Actiepunten!$B$2:$B${LAATSTE_RIJ},$G$7))'),
]
rij = 6
for label, formule in ritme:
    cl = ws_dash.cell(row=rij, column=6, value=label)
    cl.font = Font(name=FONT, size=10)
    cl.fill = PatternFill("solid", fgColor=ZACHTGRIJS)
    cl.border = RAND
    cv = ws_dash.cell(row=rij, column=7, value=formule)
    cv.font = Font(name=FONT, size=11, bold=True, color=DONKERBLAUW)
    cv.border = RAND
    cv.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    if label in ("Laatste gesprek", "Eerstvolgend gesprek"):
        cv.number_format = DATUMFORMAAT
    rij += 1

ws_dash["F6"].comment = Comment(
    "Telt de regels in 'Gesprekken' met een type anders dan 'Gepland'. Zet een "
    "toekomstig gesprek dus op type 'Gepland', dan telt het niet mee als gevoerd "
    "gesprek maar wel als eerstvolgende afspraak.",
    "Opzet tracker",
)

# --- lijst: openstaand --------------------------------------------------------
subtitel(ws_dash, "F12", "Openstaand — mee te nemen naar het volgende gesprek")
ws_dash.merge_cells("F12:J12")
zet_kop(
    ws_dash,
    13,
    [None, None, None, None, None, "ID", "Actiepunt", "Eigenaar", "Status", "Deadline"],
    fill=MIDDENBLAUW,
)
for k in range(1, 6):
    ws_dash.cell(row=13, column=k).fill = PatternFill(fill_type=None)
    ws_dash.cell(row=13, column=k).border = Border()

RANG = f"Actiepunten!$O$2:$O${LAATSTE_RIJ}"


def lijstformule(bronkolom, rangbereik, hulprij, rangkolom_dash="$F"):
    return (
        f"=IFERROR(INDEX(Actiepunten!${bronkolom}$2:${bronkolom}${LAATSTE_RIJ},"
        f"MATCH(ROWS({rangkolom_dash}$14:{rangkolom_dash}{hulprij}),{rangbereik},0)),\"\")"
    )


OPEN_START, OPEN_EIND = 14, 25
for r in range(OPEN_START, OPEN_EIND + 1):
    ws_dash.cell(row=r, column=6, value=lijstformule("A", RANG, r))
    ws_dash.cell(row=r, column=7, value=lijstformule("D", RANG, r))
    ws_dash.cell(row=r, column=8, value=lijstformule("E", RANG, r))
    ws_dash.cell(row=r, column=9, value=lijstformule("G", RANG, r))
    ws_dash.cell(
        row=r,
        column=10,
        value=(
            f"=IFERROR(IF(INDEX(Actiepunten!$H$2:$H${LAATSTE_RIJ},"
            f'MATCH(ROWS($F$14:$F{r}),{RANG},0))="","",'
            f"INDEX(Actiepunten!$H$2:$H${LAATSTE_RIJ},"
            f'MATCH(ROWS($F$14:$F{r}),{RANG},0))),"")'
        ),
    )
    for k in range(6, 11):
        c = ws_dash.cell(row=r, column=k)
        c.font = Font(name=FONT, size=10)
        c.border = RAND
        c.alignment = Alignment(vertical="center", wrap_text=(k == 7))
        if k == 10:
            c.number_format = DATUMFORMAAT
            c.alignment = Alignment(horizontal="center", vertical="center")
        if k in (6, 8, 9):
            c.alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[r].height = 26

ws_dash.conditional_formatting.add(
    f"F{OPEN_START}:J{OPEN_EIND}",
    FormulaRule(
        formula=[f'AND($J{OPEN_START}<>"",$J{OPEN_START}<TODAY())'],
                font=Font(color=ROOD_TEKST),
        fill=PatternFill(start_color=ROOD_FILL, end_color=ROOD_FILL, fill_type="solid"),
        stopIfTrue=True,
    ),
)
ws_dash.conditional_formatting.add(
    f"F{OPEN_START}:J{OPEN_EIND}",
    FormulaRule(
        formula=[f'AND($J{OPEN_START}<>"",$J{OPEN_START}<=TODAY()+7)'],
                font=Font(color=GEEL_TEKST),
        fill=PatternFill(start_color=GEEL_FILL, end_color=GEEL_FILL, fill_type="solid"),
    ),
)

tekst(
    ws_dash,
    f"F{OPEN_EIND + 1}",
    "Gesorteerd op deadline; punten zonder deadline staan onderaan. Meer dan 12 "
    "openstaande punten? Kopieer de laatste regel naar beneden.",
    size=9,
    italic=True,
    kleur="595959",
)

# --- lijst: te laat -----------------------------------------------------------
subtitel(ws_dash, "F28", "Te laat — deadline verstreken")
ws_dash.merge_cells("F28:J28")
zet_kop(
    ws_dash,
    29,
    [None, None, None, None, None, "ID", "Actiepunt", "Eigenaar", "Status", "Deadline"],
    fill=MIDDENBLAUW,
)
for k in range(1, 6):
    ws_dash.cell(row=29, column=k).fill = PatternFill(fill_type=None)
    ws_dash.cell(row=29, column=k).border = Border()

RANG_LAAT = f"Actiepunten!$P$2:$P${LAATSTE_RIJ}"
LAAT_START, LAAT_EIND = 30, 37
for r in range(LAAT_START, LAAT_EIND + 1):
    for kol_bron, kol_dash in (("A", 6), ("D", 7), ("E", 8), ("G", 9)):
        ws_dash.cell(
            row=r,
            column=kol_dash,
            value=(
                f"=IFERROR(INDEX(Actiepunten!${kol_bron}$2:${kol_bron}${LAATSTE_RIJ},"
                f'MATCH(ROWS($F$30:$F{r}),{RANG_LAAT},0)),"")'
            ),
        )
    ws_dash.cell(
        row=r,
        column=10,
        value=(
            f"=IFERROR(INDEX(Actiepunten!$H$2:$H${LAATSTE_RIJ},"
            f'MATCH(ROWS($F$30:$F{r}),{RANG_LAAT},0)),"")'
        ),
    )
    for k in range(6, 11):
        c = ws_dash.cell(row=r, column=k)
        c.font = Font(name=FONT, size=10)
        c.border = RAND
        c.alignment = Alignment(vertical="center", wrap_text=(k == 7))
        if k == 10:
            c.number_format = DATUMFORMAAT
            c.alignment = Alignment(horizontal="center", vertical="center")
        if k in (6, 8, 9):
            c.alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[r].height = 26

ws_dash.conditional_formatting.add(
    f"F{LAAT_START}:J{LAAT_EIND}",
    FormulaRule(
        formula=[f'$F{LAAT_START}<>""'],
                font=Font(color=ROOD_TEKST),
        fill=PatternFill(start_color=ROOD_FILL, end_color=ROOD_FILL, fill_type="solid"),
    ),
)

tekst(
    ws_dash,
    f"F{LAAT_EIND + 2}",
    "Blijft deze lijst leeg? Dan staat er niets over de deadline. "
    "De lijsten en kengetallen gebruiken TODAY(), dus ze verspringen vanzelf mee "
    "met de datum van vandaag.",
    size=9,
    italic=True,
    kleur="595959",
)

ws_dash.freeze_panes = "A4"

wb.save(BESTAND)
print(f"Opgeslagen: {BESTAND}")
