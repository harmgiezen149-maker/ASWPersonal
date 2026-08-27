"""
Controleert het doorgerekende bestand '1-op-1-actiepuntentracker.xlsx'.

Leest de opgeslagen uitkomsten van het Dashboard en vergelijkt die met dezelfde
logica, onafhankelijk in Python herberekend uit de ruwe regels op de bladen
'Actiepunten' en 'Gesprekken'. Zo blijkt of de formules niet alleen foutloos
evalueren, maar ook het juiste antwoord geven.

Draai dit pas nadat recalc.py het bestand heeft doorgerekend; zonder
doorrekening hebben de formulecellen nog geen opgeslagen waarde.
"""

from datetime import date, datetime, timedelta

from openpyxl import load_workbook

BESTAND = "1-op-1-actiepuntentracker.xlsx"
VANDAAG = date.today()
AFGEHANDELD = ("Afgerond", "Vervallen")
FOUTWAARDEN = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")


def als_datum(waarde):
    if isinstance(waarde, datetime):
        return waarde.date()
    return waarde


def lees_regels(wb):
    """Haalt de ingevulde regels op uit Actiepunten en Gesprekken."""
    ws = wb["Actiepunten"]
    acties = []
    for rij in ws.iter_rows(min_row=2, max_col=11, values_only=True):
        if rij[3]:  # kolom D: omschrijving
            acties.append(
                {
                    "status": rij[6],
                    "eigenaar": rij[4],
                    "deadline": als_datum(rij[7]),
                    "afgerond_op": als_datum(rij[8]),
                    "gespreksdatum": als_datum(rij[1]),
                }
            )

    ws = wb["Gesprekken"]
    gesprekken = []
    for rij in ws.iter_rows(min_row=2, max_col=2, values_only=True):
        if rij[0]:
            gesprekken.append({"datum": als_datum(rij[0]), "type": rij[1]})

    return acties, gesprekken


def verwacht(acties, gesprekken):
    openstaand = [a for a in acties if a["status"] not in AFGEHANDELD]
    te_laat = [a for a in openstaand if a["deadline"] and a["deadline"] < VANDAAG]
    binnen_week = [
        a
        for a in openstaand
        if a["deadline"] and VANDAAG <= a["deadline"] <= VANDAAG + timedelta(days=7)
    ]
    afgerond = [a for a in acties if a["status"] == "Afgerond"]
    recent = [
        a
        for a in afgerond
        if a["afgerond_op"] and a["afgerond_op"] >= VANDAAG - timedelta(days=30)
    ]
    vervallen = [a for a in acties if a["status"] == "Vervallen"]
    noemer = [a for a in acties if a["status"] != "Vervallen"]

    gevoerd = [g for g in gesprekken if g["type"] != "Gepland" and g["datum"] <= VANDAAG]
    alle_gevoerd = [g for g in gesprekken if g["type"] != "Gepland"]
    toekomstig = [g["datum"] for g in gesprekken if g["datum"] > VANDAAG]
    laatste = max((g["datum"] for g in gevoerd), default="")
    volgend = min(toekomstig) if toekomstig else ""

    return {
        "Totaal actiepunten": len(acties),
        "Nog openstaand": len(openstaand),
        "Waarvan te laat": len(te_laat),
        "Deadline binnen 7 dagen": len(binnen_week),
        "Afgerond (totaal)": len(afgerond),
        "Afgerond laatste 30 dagen": len(recent),
        "Vervallen": len(vervallen),
        "Afrondingspercentage": len(afgerond) / len(noemer) if noemer else 0,
        "Aantal gevoerde gesprekken": len(alle_gevoerd),
        "Laatste gesprek": laatste,
        "Eerstvolgend gesprek": volgend,
        "Dagen tot volgend gesprek": (volgend - VANDAAG).days if volgend else "",
        "Nieuwe punten laatste gesprek": len(
            [a for a in acties if laatste and a["gespreksdatum"] == laatste]
        ),
    }


def dashboardwaarden(wb):
    ws = wb["Dashboard"]
    waarden = {}
    for r in range(6, 14):  # kengetallen, kolom B/C
        waarden[ws.cell(row=r, column=2).value] = ws.cell(row=r, column=3).value
    for r in range(6, 11):  # gespreksritme, kolom F/G
        waarden[ws.cell(row=r, column=6).value] = ws.cell(row=r, column=7).value
    return {k: als_datum(v) for k, v in waarden.items() if k}


def main():
    wb = load_workbook(BESTAND, data_only=True)
    acties, gesprekken = lees_regels(wb)
    werkelijk = dashboardwaarden(wb)

    if all(v is None for v in werkelijk.values()):
        print("Geen doorgerekende waarden gevonden - draai eerst recalc.py.")
        return 1

    print(f"Peildatum: {VANDAAG}   Regels: {len(acties)} actiepunten, "
          f"{len(gesprekken)} gesprekken\n")
    print(f"{'Kengetal':<32}{'verwacht':>14}{'in bestand':>16}")
    print("-" * 62)

    fouten = 0
    for naam, verwachting in verwacht(acties, gesprekken).items():
        gevonden = werkelijk.get(naam)
        if isinstance(verwachting, float) and isinstance(gevonden, (int, float)):
            ok = abs(verwachting - gevonden) < 1e-6
        elif verwachting == "" and gevonden in ("", None):
            ok = True
        else:
            ok = verwachting == gevonden
        if not ok:
            fouten += 1
        print(
            f"{naam:<32}{str(verwachting):>14}{str(gevonden):>16}"
            f"{'' if ok else '   <-- WIJKT AF'}"
        )

    gevonden_fouten = [
        f"{ws.title}!{cel.coordinate} = {cel.value}"
        for ws in wb.worksheets
        for rij in ws.iter_rows()
        for cel in rij
        if isinstance(cel.value, str) and cel.value in FOUTWAARDEN
    ]
    print("-" * 62)
    print(f"Foutwaarden in het bestand: {len(gevonden_fouten)}")
    for f in gevonden_fouten[:20]:
        print("  " + f)

    ws = wb["Dashboard"]
    open_lijst = [ws.cell(row=r, column=6).value for r in range(14, 26)]
    open_lijst = [x for x in open_lijst if x]
    laat_lijst = [ws.cell(row=r, column=6).value for r in range(30, 38)]
    laat_lijst = [x for x in laat_lijst if x]
    print(f"Lijst 'Openstaand' ({len(open_lijst)}): {open_lijst}")
    print(f"Lijst 'Te laat'    ({len(laat_lijst)}): {laat_lijst}")

    return 1 if fouten or gevonden_fouten else 0


if __name__ == "__main__":
    raise SystemExit(main())
