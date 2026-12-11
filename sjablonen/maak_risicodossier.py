#!/usr/bin/env python3
"""Maakt het sjabloon Risico- en kansendossier (Excel), versie 1.2.

Gebruik: python3 maak_risicodossier.py [doelmap]
Schrijft <doelmap>/Sjabloon Risico- en kansendossier v<versie>.xlsx en weigert te overschrijven.
Vraagt openpyxl.

Bewust zonder Excel-tabellen (ListObjects): gewone bereiken met voorgevulde formules openen in elke
Excel zonder herstelmelding. Een tussengevoegde regel zonder formules wordt op het blad Totalen gemeld.
"""
import sys
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation


VERSIE = "1.2"
HIER = Path(__file__).resolve().parent
DOELMAP = Path(sys.argv[1]) if len(sys.argv) > 1 else HIER / "uit"
DOEL = DOELMAP / f"Sjabloon Risico- en kansendossier v{VERSIE}.xlsx"

RIJEN = 300
EERSTE = 5
LAATSTE = EERSTE + RIJEN - 1

DONKER = "1F3864"
KOP_KERN = PatternFill("solid", fgColor=DONKER)
KOP_OPT = PatternFill("solid", fgColor="5B7DB1")
REKEN = PatternFill("solid", fgColor="EDEDED")
VOORBEELD = PatternFill("solid", fgColor="FFF2CC")
WIT = Font(bold=True, color="FFFFFF")
DUN = Side(style="thin", color="BFBFBF")
RAND = Border(left=DUN, right=DUN, top=DUN, bottom=DUN)
ROOD = PatternFill("solid", fgColor="F4B6B6")
ORANJE = PatternFill("solid", fgColor="FCE4C4")
GROEN = PatternFill("solid", fgColor="D9EAD3")

LIJSTEN = {
    "status_risico": ["actief", "opgetreden", "vervallen", "gesloten"],
    "status_kans": ["actief", "benut", "vervallen"],
    "fasen": ["Initiatief", "Haalbaarheid en definitie", "Planvorming en ontwerp", "Voorbereiding realisatie",
              "Realisatie", "Nazorg en beheer", "Alle fasen"],
    "categorieen": ["Bestuurlijk", "Juridisch en procedureel", "Financieel en grondexploitatie", "Markt",
                    "Technisch", "Omgeving en participatie", "Organisatie en capaciteit", "Contractueel",
                    "Veiligheid en milieu"],
    "origine": ["endogeen", "exogeen"],
    "allocatie": ["Gemeente", "Ontwikkelaar", "Corporatie", "Provincie", "Andere overheid", "Derden", "Gedeeld"],
    "status_maatregel": ["open", "in uitvoering", "uitgevoerd", "effect beoordeeld", "niet uitgevoerd"],
    "status_gegevens": ["FEIT", "AFGELEID", "AANNAME", "NORM", "BESLUIT", "EXTERN"],
    "janee": ["ja", "nee"],
}
LIJSTRUIMTE = 15  # regels per lijst, zodat een gemeente waarden kan toevoegen

# (sleutel, kop, breedte, soort, kern) met soort: invul | pct | geld | dagen | klasse | lijst:<naam> | formule
R = [
    ("nr", "Nr", 6, "invul", True),
    ("status", "Status risico", 11, "lijst:status_risico", True),
    ("project", "Project of deelgebied", 16, "lijst:projecten", True),
    ("categorie", "Categorie", 17, "lijst:categorieen", True),
    ("gebeurtenis", "Gebeurtenis (het risico)", 34, "invul", True),
    ("oorzaak", "Oorzaak", 26, "invul", True),
    ("gevolg", "Gevolg", 26, "invul", True),
    ("kans", "Kans (%)", 8, "pct", True),
    ("geld", "Gevolg geld bij optreden (€)", 13, "geld", True),
    ("tijd", "Gevolg tijd bij optreden (werkdagen)", 11, "dagen", True),
    ("vw", "Verwachte waarde (€)", 13, "formule", True),
    ("score", "Risicoscore", 8, "formule", True),
    ("eigenaar", "Risico-eigenaar (naam en afdeling)", 18, "invul", True),
    ("maatregel", "Beheersmaatregel(en)", 32, "invul", True),
    ("st_maatregel", "Status maatregel", 13, "lijst:status_maatregel", True),
    ("gereed", "Gereed op", 11, "datum", True),
    ("overig", "Klasse gevolg overig 1 tot 5", 9, "klasse", False),
    ("kl_kans", "Klasse kans", 7, "formule", False),
    ("kl_gevolg", "Klasse gevolg", 7, "formule", False),
    ("fase", "Fase", 16, "lijst:fasen", False),
    ("origine", "Endogeen of exogeen", 10, "lijst:origine", False),
    ("werkpakket", "Werkpakket of kostenpost", 16, "invul", False),
    ("mijlpaal", "Raakt mijlpaal of planningsactiviteit", 16, "invul", False),
    ("allocatie", "Allocatie (wie draagt het)", 13, "lijst:allocatie", False),
    ("aandeel", "Aandeel gemeente (%)", 9, "pct", False),
    ("afgedekt", "Al afgedekt via voorziening verzekering of onvoorzien", 11, "lijst:janee", False),
    ("grex", "Risico in grondexploitatie", 10, "lijst:janee", False),
    ("eig_maatregel", "Eigenaar maatregel", 16, "invul", False),
    ("kosten", "Kosten maatregel (€)", 12, "geld", False),
    ("dekking", "Dekking maatregel en wie beslist", 22, "invul", False),
    ("kans_na", "Kans na maatregel (%)", 9, "pct", False),
    ("geld_na", "Gevolg geld na maatregel (€)", 13, "geld", False),
    ("vw_voorgenomen", "Verwachte waarde na voorgenomen maatregelen (€)", 14, "formule", False),
    ("vw_uitgevoerd", "Verwachte waarde na uitgevoerde maatregelen (€)", 14, "formule", False),
    ("vw_gemeente", "Restrisico voor rekening gemeente (€)", 14, "formule", False),
    ("st_gegevens", "Status gegevens", 10, "lijst:status_gegevens", False),
    ("ingebracht", "Ingebracht (naam en datum)", 16, "invul", False),
    ("gewijzigd", "Laatste wijziging", 11, "datum", False),
    ("toelichting", "Toelichting en bron", 28, "invul", False),
    ("rang", "Rang (hulp)", 9, "formule", False),
    ("rang_zb", "Rang zonder bedrag (hulp)", 9, "formule", False),
]
KOP = {k: h for k, h, *_ in R}


BLAD = {"Risico": "Risicoregister", "Kans": "Kansenregister", "Mutatie": "Mutaties"}


def t(sleutel, tabel="Risico", kop=None):
    """Plaatshouder voor de cel in dezelfde regel; wordt per regel ingevuld (gewone A1-verwijzingen)."""
    return "{" + sleutel + "}"


def kol(sleutel, tabel="Risico", kop=None):
    """Absoluut bereik van een kolom in een register."""
    kolommen = {"Risico": R, "Kans": K, "Mutatie": MK_GLOBAAL}[tabel]
    i = [k[0] for k in kolommen].index(sleutel) + 1
    letter = get_column_letter(i)
    return f"'{BLAD[tabel]}'!${letter}${EERSTE}:${letter}${LAATSTE}"


MK_GLOBAAL = [("datum", "Datum", 12, "datum", True), ("nr", "Nr", 8, "invul", True),
              ("soort", "Soort mutatie", 18, "lijst:soort_mutatie", True), ("wat", "Wat is er veranderd", 60, "invul", True),
              ("voor", "Verwachte waarde voor (€)", 14, "geld", True), ("na", "Verwachte waarde na (€)", 14, "geld", True),
              ("groot", "Nieuw groot risico", 12, "formule", True), ("door", "Door", 16, "invul", True)]


SCORE_KANS = "Scoretabel!$B$6:$B$10"
SCORE_GELD = "Scoretabel!$B$14:$B$18"
SCORE_TIJD = "Scoretabel!$B$22:$B$26"

F = {
    "vw": f'IF(OR({t("kans")}="",{t("geld")}=""),"",IF(AND(ISNUMBER({t("kans")}),ISNUMBER({t("geld")})),{t("kans")}*{t("geld")},"controleer invoer"))',
    "kl_kans": f'IF(ISNUMBER({t("kans")}),MATCH({t("kans")},{SCORE_KANS},1),"")',
    "kl_gevolg": (f'IF(AND(NOT(ISNUMBER({t("geld")})),NOT(ISNUMBER({t("tijd")})),NOT(ISNUMBER({t("overig")}))),"",'
                  f'MAX(IF(ISNUMBER({t("geld")}),MATCH({t("geld")},{SCORE_GELD},1),0),'
                  f'IF(ISNUMBER({t("tijd")}),MATCH({t("tijd")},{SCORE_TIJD},1),0),'
                  f'IF(ISNUMBER({t("overig")}),{t("overig")},0)))'),
    "score": f'IF(OR({t("kl_kans")}="",{t("kl_gevolg")}=""),"",{t("kl_kans")}*{t("kl_gevolg")})',
    "vw_voorgenomen": f'IF(NOT(ISNUMBER({t("vw")})),"",IF(AND(ISNUMBER({t("kans_na")}),ISNUMBER({t("geld_na")})),{t("kans_na")}*{t("geld_na")},{t("vw")}))',
    "vw_uitgevoerd": f'IF(NOT(ISNUMBER({t("vw")})),"",IF(OR({t("st_maatregel")}="uitgevoerd",{t("st_maatregel")}="effect beoordeeld"),{t("vw_voorgenomen")},{t("vw")}))',
    "vw_gemeente": (f'IF(NOT(ISNUMBER({t("vw_uitgevoerd")})),"",IF({t("afgedekt")}="ja",0,{t("vw_uitgevoerd")}*'
                    f'IF(ISNUMBER({t("aandeel")}),{t("aandeel")},IF(OR({t("allocatie")}="",{t("allocatie")}="Gemeente"),1,IF({t("allocatie")}="Gedeeld",0.5,0)))))'),
    "rang": f'IF(AND({t("status")}="actief",ISNUMBER({t("vw")})),{t("vw")}+ROW()/1000000,0)',
    "rang_zb": f'IF(AND({t("status")}="actief",NOT(ISNUMBER({t("geld")})),ISNUMBER({t("score")})),{t("score")}+ROW()/1000000,0)',
}

K = [
    ("nr", "Nr", 6, "invul", True),
    ("status", "Status kans", 11, "lijst:status_kans", True),
    ("project", "Project of deelgebied", 16, "lijst:projecten", True),
    ("categorie", "Categorie", 17, "lijst:categorieen", True),
    ("kans_gebeurtenis", "Kans (de gebeurtenis)", 34, "invul", True),
    ("aanleiding", "Aanleiding", 26, "invul", True),
    ("effect", "Effect", 26, "invul", True),
    ("waarsch", "Waarschijnlijkheid (%)", 10, "pct", True),
    ("opbrengst", "Opbrengst of besparing (€)", 13, "geld", True),
    ("tijdwinst", "Tijdwinst (werkdagen)", 10, "dagen", True),
    ("vw", "Verwachte waarde (€)", 13, "formule", True),
    ("eigenaar", "Eigenaar (naam en afdeling)", 18, "invul", True),
    ("maatregel", "Maatregel om de kans te benutten", 32, "invul", True),
    ("gereed", "Gereed op", 11, "datum", True),
    ("st_maatregel", "Status maatregel", 13, "lijst:status_maatregel", True),
    ("st_gegevens", "Status gegevens", 10, "lijst:status_gegevens", False),
    ("toelichting", "Toelichting en bron", 28, "invul", False),
    ("rang", "Rang (hulp)", 9, "formule", False),
]
KOPK = {k: h for k, h, *_ in K}
FK = {
    "vw": f'IF(OR({t("waarsch", "Kans", KOPK)}="",{t("opbrengst", "Kans", KOPK)}=""),"",IF(AND(ISNUMBER({t("waarsch", "Kans", KOPK)}),ISNUMBER({t("opbrengst", "Kans", KOPK)})),{t("waarsch", "Kans", KOPK)}*{t("opbrengst", "Kans", KOPK)},"controleer invoer"))',
    "rang": f'IF(AND({t("status", "Kans", KOPK)}="actief",ISNUMBER({t("vw", "Kans", KOPK)})),{t("vw", "Kans", KOPK)}+ROW()/1000000,0)',
}

VOORBEELDEN = [
    {"nr": "V1", "status": "actief", "project": "Deelgebied A", "categorie": "Juridisch en procedureel",
     "gebeurtenis": "Vaststelling of onherroepelijk worden van het omgevingsplan schuift op",
     "oorzaak": "Zienswijzen en mogelijk beroep tegen de omgevingsplanwijziging",
     "gevolg": "Latere start bouw en hogere plankosten", "kans": 0.3, "geld": 250000, "tijd": 60,
     "eigenaar": "[naam], team Ruimtelijke Ordening", "st_maatregel": "in uitvoering",
     "maatregel": "Vroege participatie, zorgvuldige nota van beantwoording, juridische toets van het ontwerp",
     "fase": "Voorbereiding realisatie", "origine": "exogeen", "allocatie": "Gemeente", "grex": "ja",
     "mijlpaal": "Raadsbesluit vaststelling omgevingsplan", "kans_na": 0.2, "geld_na": 250000,
     "st_gegevens": "AANNAME", "toelichting": "VOORBEELD: rij verwijderen via rechtsklik"},
    {"nr": "V2", "status": "actief", "project": "Deelgebied A", "categorie": "Technisch",
     "gebeurtenis": "Sanering of opsporing nodig voor bouwrijp maken",
     "oorzaak": "Onbekende bodemkwaliteit en niet gesprongen explosieven",
     "gevolg": "Extra kosten en vertraging bouwrijp maken", "kans": 0.2, "geld": 400000, "tijd": 40,
     "eigenaar": "[naam], team Civiele Techniek", "st_maatregel": "uitgevoerd",
     "maatregel": "Vooronderzoek bodem en explosieven in de planfase", "fase": "Voorbereiding realisatie",
     "origine": "exogeen", "allocatie": "Gemeente", "grex": "ja", "kosten": 35000, "kans_na": 0.1,
     "geld_na": 300000, "st_gegevens": "AANNAME", "toelichting": "VOORBEELD: rij verwijderen via rechtsklik"},
    {"nr": "V3", "status": "actief", "project": "Alle", "categorie": "Financieel en grondexploitatie",
     "gebeurtenis": "Programma is niet haalbaar binnen de grondexploitatie",
     "oorzaak": "Stijgende bouwkosten en rente", "gevolg": "Herziening programma of aanvullende dekking nodig",
     "kans": 0.4, "geld": 750000, "tijd": 80, "eigenaar": "[naam], team Grondzaken", "st_maatregel": "open",
     "maatregel": "Varianten met lagere kosten, fasering, afspraken over kostenverdeling",
     "fase": "Haalbaarheid en definitie", "origine": "exogeen", "allocatie": "Gedeeld", "aandeel": 0.5,
     "grex": "ja", "kans_na": 0.3, "geld_na": 500000, "st_gegevens": "AANNAME",
     "toelichting": "VOORBEELD: rij verwijderen via rechtsklik"},
    {"nr": "V4", "status": "actief", "project": "Alle", "categorie": "Bestuurlijk",
     "gebeurtenis": "Draagvlak in de raad voor de gekozen variant valt weg",
     "oorzaak": "Weerstand in de buurt en wisseling van portefeuillehouder",
     "gevolg": "Besluit over de variant schuift op of wordt heroverwogen", "kans": 0.3, "overig": 4,
     "eigenaar": "[naam], projectleider", "st_maatregel": "open",
     "maatregel": "Raad vroeg informeren, participatie zichtbaar verantwoorden", "fase": "Planvorming en ontwerp",
     "origine": "exogeen", "allocatie": "Gemeente", "st_gegevens": "AANNAME",
     "toelichting": "VOORBEELD zonder bedrag: verschijnt onder Top 10 bij de risico's zonder bedrag"},
]


def kopcel(c, tekst, kern=True):
    c.value = tekst
    c.font = WIT
    c.fill = KOP_KERN if kern else KOP_OPT
    c.border = RAND
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def titel(ws, tekst, sub=None):
    ws["A1"] = tekst
    ws["A1"].font = Font(bold=True, size=14, color=DONKER)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(italic=True, size=9, color="595959")


def validatie(ws, soort, bereik):
    if soort.startswith("lijst:"):
        naam = soort.split(":", 1)[1]
        dv = DataValidation(type="list", formula1=f"={naam}", allow_blank=True, showErrorMessage=True,
                            errorTitle="Ongeldige waarde", error="Kies een waarde uit de lijst. Lijsten pas je aan op het blad Lijsten.")
    elif soort == "pct":
        dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True,
                            showErrorMessage=True, errorTitle="Ongeldig percentage",
                            error="Vul een percentage tussen 0% en 100% in, bijvoorbeeld 30%.")
    elif soort in ("geld", "dagen"):
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                            showErrorMessage=True, errorTitle="Ongeldig getal", error="Vul een getal van 0 of meer in, zonder tekst.")
    elif soort == "klasse":
        dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True,
                            showErrorMessage=True, errorTitle="Ongeldige klasse", error="Vul een klasse van 1 tot en met 5 in.")
    elif soort == "datum":
        dv = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True,
                            showErrorMessage=True, errorTitle="Ongeldige datum", error="Vul een datum in.")
    else:
        return
    ws.add_data_validation(dv)
    dv.add(bereik)


def register(ws, kolommen, formules, naam, voorbeelden, kop):
    for i, (sleutel, tekst, breedte, soort, kern) in enumerate(kolommen, start=1):
        kopcel(ws.cell(4, i), tekst, kern)
        ws.column_dimensions[get_column_letter(i)].width = breedte
    ws.row_dimensions[4].height = 64
    letters = {k[0]: get_column_letter(i) for i, k in enumerate(kolommen, start=1)}
    for r in range(EERSTE, LAATSTE + 1):
        cellen = {k: f"{letter}{r}" for k, letter in letters.items()}
        for i, (sleutel, tekst, breedte, soort, kern) in enumerate(kolommen, start=1):
            c = ws.cell(r, i)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if sleutel in formules:
                c.value = "=" + formules[sleutel].format(**cellen)
                c.fill = REKEN
            if soort == "pct":
                c.number_format = "0%"
            elif soort == "geld" or "(€)" in tekst:
                c.number_format = "#,##0"
            elif soort == "datum":
                c.number_format = "dd-mm-yyyy"
            elif soort == "dagen":
                c.number_format = "0"
    for j, vb in enumerate(voorbeelden):
        r = EERSTE + j
        for i, (sleutel, *_rest) in enumerate(kolommen, start=1):
            if sleutel in vb:
                ws.cell(r, i, vb[sleutel])
            if sleutel not in formules:
                ws.cell(r, i).fill = VOORBEELD
    laatste_kol = get_column_letter(len(kolommen))
    for r in range(EERSTE, LAATSTE + 1):
        for i in range(1, len(kolommen) + 1):
            ws.cell(r, i).border = RAND
    ws.auto_filter.ref = f"A4:{laatste_kol}{LAATSTE}"
    for i, (sleutel, tekst, breedte, soort, kern) in enumerate(kolommen, start=1):
        validatie(ws, soort, f"{get_column_letter(i)}{EERSTE}:{get_column_letter(i)}{LAATSTE}")
    ws.freeze_panes = ws.cell(EERSTE, 3)
    # aanvullende kolommen een overzichtsniveau geven, zodat ze in te klappen zijn (breedtes blijven staan)
    optioneel = [i for i, k in enumerate(kolommen, start=1) if not k[4]]
    for i in optioneel:
        ws.column_dimensions[get_column_letter(i)].outlineLevel = 1
    for i, k in enumerate(kolommen, start=1):
        if k[0].startswith("rang"):
            ws.column_dimensions[get_column_letter(i)].hidden = True
    ws.print_title_rows = "4:4"
    laatste_kern = (optioneel[0] - 1) if optioneel else len(kolommen)
    ws.print_area = f"A1:{get_column_letter(laatste_kern)}{LAATSTE}"


def main():
    if DOEL.exists():
        print(f"Bestaat al, overgeslagen: {DOEL}")
        return
    wb = openpyxl.Workbook()

    # ------------------------------------------------ Toelichting
    tl = wb.active
    tl.title = "Toelichting"
    regels = [
        ("Risico- en kansendossier", "titel"),
        (f"Sjabloon versie {VERSIE}. Beheerd door wie de projectbeheersing doet; elke specialist brengt de risico's uit zijn vak in.", ""),
        ("Waarvoor", "kop"),
        ("Risico's en kansen van een gebiedsontwikkeling vastleggen, beheersen en volgen. Levert de top 10, de mutaties en de totalen voor de voortgangsrapportage. Levert ook de invoer voor de benodigde weerstandscapaciteit van de gemeente.", ""),
        ("Wanneer", "kop"),
        ("Bijwerken in een risicosessie per kwartaal en bij elke faseovergang. Leg bij elke rapportage de stand vast op het blad Stand vorige rapportage.", ""),
        ("Invullen", "kop"),
        ("1. Vul het blad Project in. De projecten of deelgebieden verschijnen als keuzelijst. Lijsten pas je aan op het blad Lijsten; nieuwe waarden verschijnen vanzelf in de Totalen.", ""),
        ("2. Neem op het blad Scoretabel de klassen van de gemeente over. De ingevulde grenzen zijn een aanname. Drukt de gemeente kans uit in een frequentie, vertaal die dan naar percentages.", ""),
        ("3. Beschrijf elk risico als oorzaak, gebeurtenis en gevolg. Kans in procenten, gevolg in euro's en in werkdagen. Een risico zonder bedrag (bestuurlijk, draagvlak, imago) krijgt een klasse gevolg overig van 1 tot 5.", ""),
        ("4. De donkerblauwe kolommen zijn de kern; de lichtblauwe kolommen zijn aanvullend en zijn in te klappen met het minteken boven de kolommen.", ""),
        ("5. Grijze cellen rekenen zelf. Niet overschrijven. Toont een cel 'controleer invoer', dan staat er tekst waar een getal hoort.", ""),
        ("6. Geef elk risico een eigenaar met naam en afdeling. Geef elke maatregel een eigenaar, een datum, de kosten en de dekking.", ""),
        (f"7. Nieuw risico: vul de eerstvolgende lege regel in (er zijn {RIJEN} regels met formules). Voeg geen regels tussen; een tussengevoegde regel heeft geen formules en het blad Totalen meldt dat. Sorteren mag. Regels verwijderen: rechtsklik op de rij en Verwijderen, niet leegmaken met Delete.", ""),
        ("8. Verwijder de gele voorbeeldregels V1 tot en met V4 voordat het dossier de deur uitgaat.", ""),
        ("Hoe het dossier rekent", "kop"),
        ("Verwachte waarde = kans x gevolg in geld. Deze is leidend voor de volgorde van de top 10.", ""),
        ("Risicoscore = klasse kans x klasse gevolg (1 tot 25). Klasse gevolg is de hoogste van de klassen voor geld, tijd en overig. De score geeft de kleur en ordent de risico's zonder bedrag.", ""),
        ("Na voorgenomen maatregelen: rekent met kans en gevolg na maatregel als die zijn ingevuld, anders met de verwachte waarde zonder maatregel.", ""),
        ("Na uitgevoerde maatregelen: telt een maatregel alleen mee als de status uitgevoerd of effect beoordeeld is. Dit is het restrisico.", ""),
        ("Restrisico voor rekening gemeente: restrisico x aandeel gemeente. Is het risico al afgedekt via een voorziening, verzekering of onvoorzien, dan is het 0. Is het aandeel leeg, dan geldt 100% bij Gemeente of geen allocatie, 50% bij Gedeeld (wordt gesignaleerd) en 0% bij andere partijen.", ""),
        ("Totalen en Top 10 rekenen altijd uit de regels. Elk blok heeft een controle; een rode controle betekent dat er risico's zonder of met een onbekende groep zijn.", ""),
        ("De som van verwachte waarden is een gemiddelde, geen zekerheidsniveau. Rekent de gemeente met een simulatie op een zekerheidsniveau (bijvoorbeeld 90%), lever dan de regels aan en laat de gemeente rekenen.", ""),
        ("Regels voor de cyclus", "kop"),
        ("Een opgetreden risico gaat naar de financiële prognose (nog verwacht of onvoorzien) en krijgt status opgetreden.", ""),
        ("Een risico met een kans van 90% of meer is geen risico meer maar een verwachting: neem het op in de raming en sluit het hier.", ""),
        ("Een nieuw risico boven de drempel op het blad Project wordt in de eerstvolgende rapportage apart toegelicht (blad Mutaties).", ""),
        ("Heeft de gemeente een eigen risicosysteem, typ dan de kernkolommen daarin over en gebruik dit dossier alleen voor wat dat systeem niet vraagt.", ""),
        ("Status gegevens", "kop"),
        ("FEIT: staat in een vastgesteld stuk of meting, met bron. AFGELEID: berekend uit feiten. AANNAME: inschatting van het projectteam. NORM: volgt uit wet, regel of beleid. BESLUIT: vastgelegd door een bevoegd orgaan. EXTERN: aangeleverd door een andere partij.", ""),
        ("Opbouw", "kop"),
        ("Gebaseerd op de praktijk van gemeentelijke gebiedsontwikkeling en op openbare voorbeelden, zoals de nota risicomanagement en weerbaarheid van de gemeente Enschede (2023): kans x impact, een eigenaar per risico, kansen niet salderen met risico's, restrisico na genomen maatregelen.", ""),
    ]
    for r, (tekst, soort) in enumerate(regels, start=1):
        c = tl.cell(r, 1, tekst)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if soort == "titel":
            c.font = Font(bold=True, size=16, color=DONKER)
        elif soort == "kop":
            c.font = Font(bold=True, size=11, color=DONKER)
    tl.column_dimensions["A"].width = 140

    # ------------------------------------------------ Project
    pr = wb.create_sheet("Project")
    titel(pr, "Projectgegevens")
    velden = [("Project", None), ("Gemeente", None), ("Peildatum", None), ("Versie", None),
              ("Beheerder dossier (naam)", None), ("Volgende risicosessie", None),
              ("Scoretabel van de gemeente gebruikt (ja/nee)", None), ("Zekerheidsniveau van de gemeente (bij simulatie)", None),
              ("Drempel nieuw groot risico (€)", 100000), ("Beschikbare risicoreservering of onvoorzien (€)", None)]
    for r, (v, w) in enumerate(velden, start=3):
        pr.cell(r, 1, v).font = Font(bold=True)
        c = pr.cell(r, 2, w)
        c.border = RAND
    pr["B5"].number_format = pr["B8"].number_format = "dd-mm-yyyy"
    pr["B11"].number_format = pr["B12"].number_format = "#,##0"
    pr.cell(14, 1, "Projecten of deelgebieden (keuzelijst in de registers)").font = Font(bold=True)
    for r in range(15, 25):
        pr.cell(r, 2).border = RAND
    pr["B15"], pr["B16"] = "Alle", "Deelgebied A"
    pr.column_dimensions["A"].width = 48
    pr.column_dimensions["B"].width = 40

    # ------------------------------------------------ Lijsten
    li = wb.create_sheet("Lijsten")
    titel(li, "Lijsten (pas aan op de gemeente; lege regels mogen)")
    for k, (naam, waarden) in enumerate(LIJSTEN.items(), start=1):
        li.cell(3, k, naam).font = Font(bold=True)
        for r, w in enumerate(waarden, start=4):
            li.cell(r, k, w)
        letter = get_column_letter(k)
        wb.defined_names[naam] = DefinedName(naam, attr_text=f"Lijsten!${letter}$4:${letter}${3 + LIJSTRUIMTE}")
        li.column_dimensions[letter].width = 26
    wb.defined_names["projecten"] = DefinedName("projecten", attr_text="Project!$B$15:$B$24")

    # ------------------------------------------------ Scoretabel
    st = wb.create_sheet("Scoretabel")
    titel(st, "Scoretabel (aanname: vervang door de tabel van de gemeente)",
          "Kies de grenzen passend bij de omvang van het project, bijvoorbeeld als deel van het budget of de grondexploitatie.")
    blokken = [
        (3, "Klasse kans", "Vanaf kans", "0%", [(1, 0, "zeer klein"), (2, 0.10, "klein"), (3, 0.30, "mogelijk"),
                                                (4, 0.50, "waarschijnlijk"), (5, 0.70, "zeer waarschijnlijk")]),
        (11, "Klasse gevolg geld", "Vanaf bedrag (€)", "#,##0", [(1, 0, "minder dan € 25.000"), (2, 25000, "€ 25.000 tot € 100.000"),
                                                                (3, 100000, "€ 100.000 tot € 250.000"), (4, 250000, "€ 250.000 tot € 1.000.000"),
                                                                (5, 1000000, "€ 1.000.000 of meer")]),
        (19, "Klasse gevolg tijd", "Vanaf werkdagen", "0", [(1, 0, "minder dan 10 werkdagen"), (2, 10, "10 tot 20 werkdagen"),
                                                           (3, 20, "20 tot 60 werkdagen"), (4, 60, "60 tot 120 werkdagen"),
                                                           (5, 120, "120 werkdagen of meer")]),
    ]
    for start, naam, vanaf, fmt, rijen in blokken:
        st.cell(start, 1, naam).font = Font(bold=True)
        for c, tkst in zip((1, 2, 3), ("Klasse", vanaf, "Omschrijving")):
            kopcel(st.cell(start + 2, c), tkst)
        for r, (k, v, o) in enumerate(rijen, start=start + 3):
            st.cell(r, 1, k)
            st.cell(r, 2, v).number_format = fmt
            st.cell(r, 3, o)
    st.cell(27, 1, "Risicoscore (klasse kans x klasse gevolg)").font = Font(bold=True)
    for c, tkst in zip((1, 2, 3), ("Niveau", "Vanaf score", "Kleur")):
        kopcel(st.cell(29, c), tkst)
    for r, (n, v, k) in enumerate([("laag", 1, "groen"), ("midden", 5, "oranje"), ("hoog", 10, "rood")], start=30):
        st.cell(r, 1, n), st.cell(r, 2, v), st.cell(r, 3, k)
    st.cell(34, 1, "De formules gaan uit van vijf klassen per blok. Heeft de gemeente er minder, laat dan de hoogste klasse gelijk aan de vorige.").font = Font(italic=True, size=9)
    for letter, b in zip("ABC", [14, 18, 30]):
        st.column_dimensions[letter].width = b

    # ------------------------------------------------ Risicoregister en Kansenregister
    rr = wb.create_sheet("Risicoregister", 1)
    titel(rr, "Risicoregister", "Eén regel per risico. Donkerblauw is de kern, lichtblauw is aanvullend en in te klappen. Grijze cellen rekenen zelf. Gele regels zijn voorbeelden.")
    register(rr, R, F, "Risico", VOORBEELDEN, KOP)
    L = {k: get_column_letter(i) for i, (k, *_r) in enumerate(R, start=1)}
    scorebereik = f"{L['score']}{EERSTE}:{L['score']}{LAATSTE}"
    s = f"{L['score']}{EERSTE}"
    rr.conditional_formatting.add(scorebereik, FormulaRule(formula=[f"AND(ISNUMBER({s}),{s}>=Scoretabel!$B$32)"], fill=ROOD, stopIfTrue=True))
    rr.conditional_formatting.add(scorebereik, FormulaRule(formula=[f"AND(ISNUMBER({s}),{s}>=Scoretabel!$B$31)"], fill=ORANJE, stopIfTrue=True))
    rr.conditional_formatting.add(scorebereik, FormulaRule(formula=[f"AND(ISNUMBER({s}),{s}>=Scoretabel!$B$30)"], fill=GROEN, stopIfTrue=True))

    kr = wb.create_sheet("Kansenregister", 2)
    titel(kr, "Kansenregister", "Kansen apart van risico's; ze worden niet tegen risico's weggestreept.")
    register(kr, K, FK, "Kans", [], KOPK)

    # ------------------------------------------------ Totalen
    to = wb.create_sheet("Totalen", 3)
    to["A1"] = '="Totalen "&Project!B3'
    to["A1"].font = Font(bold=True, size=14, color=DONKER)
    to["A2"] = "Alleen actieve risico's. Rekent uit het Risicoregister. Peildatum:"
    to["A2"].font = Font(italic=True, size=9, color="595959")
    to["B2"] = '=IF(Project!B5="","",Project!B5)'
    to["B2"].number_format = "dd-mm-yyyy"
    act = f'{kol("status")},"actief"'
    maten = [("Aantal", None), ("Gevolg bij optreden (€)", "geld"), ("Verwachte waarde (€)", "vw"),
             ("Na voorgenomen maatregelen (€)", "vw_voorgenomen"), ("Na uitgevoerde maatregelen (€)", "vw_uitgevoerd"),
             ("Restrisico voor rekening gemeente (€)", "vw_gemeente")]
    rij = 4

    def kopregel_tot(eerste="Groep"):
        nonlocal rij
        for i, tkst in enumerate([eerste] + [m[0] for m in maten], start=1):
            kopcel(to.cell(rij, i), tkst)
        to.row_dimensions[rij].height = 44
        rij += 1

    def maatcellen(r, extra=""):
        for i, (tkst, sleutel) in enumerate(maten, start=2):
            if sleutel is None:
                f = f"COUNTIFS({act}{extra})"
            else:
                f = f"SUMIFS({kol(sleutel)},{act}{extra})"
            c = to.cell(r, i, f"={f}" if not extra.startswith(",X") else None)
            c.number_format = "0" if sleutel is None else "#,##0"

    to.cell(rij, 1, "Totaal").font = Font(bold=True, color=DONKER)
    rij += 1
    kopregel_tot("")
    totaalrij = rij
    to.cell(rij, 1, "Alle actieve risico's").font = Font(bold=True)
    maatcellen(rij)
    rij += 1
    to.cell(rij, 1, "waarvan in de grondexploitatie")
    maatcellen(rij, f',{kol("grex")},"ja"')
    rij += 1
    to.cell(rij, 1, "waarvan overige risico's")
    for i in range(2, 2 + len(maten)):
        letter = get_column_letter(i)
        to.cell(rij, i, f"={letter}{totaalrij}-{letter}{rij - 1}").number_format = "#,##0"
    rij += 2
    to.cell(rij, 1, "Beschikbare risicoreservering of onvoorzien (€)")
    to.cell(rij, 7, "=Project!B12").number_format = "#,##0"
    rij += 1
    to.cell(rij, 1, "Ruimte na restrisico voor rekening gemeente (€)").font = Font(bold=True)
    ruimte = to.cell(rij, 7, f'=IF(Project!B12="","",Project!B12-G{totaalrij})')
    ruimte.number_format = "#,##0"
    to.conditional_formatting.add(f"G{rij}", FormulaRule(formula=[f"AND(ISNUMBER(G{rij}),G{rij}<0)"], fill=ROOD))
    rij += 2

    def groepsblok(titeltekst, labelbron, n, sleutel):
        nonlocal rij
        to.cell(rij, 1, titeltekst).font = Font(bold=True, color=DONKER)
        rij += 1
        kopregel_tot()
        start = rij
        for k in range(n):
            bron = labelbron(k)
            to.cell(rij, 1, f'=IF({bron}="","",{bron})')
            for i, (tkst, msleutel) in enumerate(maten, start=2):
                crit = f'{act},{kol(sleutel)},$A{rij}'
                f = f"COUNTIFS({crit})" if msleutel is None else f"SUMIFS({kol(msleutel)},{crit})"
                c = to.cell(rij, i, f'=IF($A{rij}="","",{f})')
                c.number_format = "0" if msleutel is None else "#,##0"
            rij += 1
        to.cell(rij, 1, "Controle: totaal min som van de groepen").font = Font(italic=True, size=9)
        for i in range(2, 2 + len(maten)):
            letter = get_column_letter(i)
            c = to.cell(rij, i, f"={letter}{totaalrij}-SUM({letter}{start}:{letter}{rij - 1})")
            c.number_format = "#,##0"
            c.font = Font(italic=True, size=9)
        to.conditional_formatting.add(f"B{rij}:{get_column_letter(1 + len(maten))}{rij}",
                                      FormulaRule(formula=[f"ROUND(B{rij},0)<>0"], fill=ROOD))
        rij += 2

    lijstkol = {naam: get_column_letter(i) for i, naam in enumerate(LIJSTEN, start=1)}
    groepsblok("Per project of deelgebied", lambda k: f"Project!$B${15 + k}", 10, "project")
    groepsblok("Per allocatie (wie draagt het)", lambda k: f"Lijsten!${lijstkol['allocatie']}${4 + k}", LIJSTRUIMTE, "allocatie")
    groepsblok("Per categorie", lambda k: f"Lijsten!${lijstkol['categorieen']}${4 + k}", LIJSTRUIMTE, "categorie")

    to.cell(rij, 1, "Signalen").font = Font(bold=True, color=DONKER)
    rij += 1
    signalen = [
        ("Regels met kans en gevolg maar zonder formules (tussengevoegde regel?)", f'COUNTIFS({kol("kans")},"<>",{kol("geld")},"<>",{kol("vw")},"")'),
        ("Regels met 'controleer invoer' (tekst waar een getal hoort)", f'COUNTIF({kol("vw")},"controleer invoer")'),
        ("Actieve risico's zonder eigenaar", f'COUNTIFS({act},{kol("eigenaar")},"")'),
        ("Actieve risico's Gedeeld zonder aandeel gemeente (50% aangenomen)", f'COUNTIFS({act},{kol("allocatie")},"Gedeeld",{kol("aandeel")},"")'),
        ("Actieve risico's met kans 90% of meer (naar de raming?)", f'COUNTIFS({act},{kol("kans")},">="&0.9)'),
        ("Opgetreden risico's (verwerken in de financiële prognose)", f'COUNTIFS({kol("status")},"opgetreden")'),
        ("Actieve risico's met verwachte waarde boven de drempel en zonder maatregel", f'COUNTIFS({act},{kol("vw")},">="&Project!$B$11,{kol("maatregel")},"")'),
    ]
    for tkst, f in signalen:
        to.cell(rij, 1, tkst)
        c = to.cell(rij, 2, f"={f}")
        to.conditional_formatting.add(f"B{rij}", FormulaRule(formula=[f"AND(ISNUMBER(B{rij}),B{rij}>0)"], fill=ORANJE))
        rij += 1
    rij += 1
    to.cell(rij, 1, "Kansen").font = Font(bold=True, color=DONKER)
    rij += 1
    to.cell(rij, 1, "Aantal actieve kansen")
    to.cell(rij, 2, f'=COUNTIFS({kol("status", "Kans", KOPK)},"actief")')
    rij += 1
    to.cell(rij, 1, "Verwachte waarde actieve kansen (€), niet gesaldeerd met risico's")
    to.cell(rij, 4, f'=SUMIFS({kol("vw", "Kans", KOPK)},{kol("status", "Kans", KOPK)},"actief")').number_format = "#,##0"
    to.column_dimensions["A"].width = 46
    for letter in "BCDEFG":
        to.column_dimensions[letter].width = 16

    # ------------------------------------------------ Top 10
    tp = wb.create_sheet("Top 10", 4)
    tp["A1"] = '="Top 10 risico\'s "&Project!B3'
    tp["A1"].font = Font(bold=True, size=14, color=DONKER)
    tp["A2"] = "Actieve risico's op volgorde van verwachte waarde; zelfde kolommen als de tabel in de kwartaalrapportage. Peildatum:"
    tp["A2"].font = Font(italic=True, size=9, color="595959")
    tp["I2"] = '=IF(Project!B5="","",Project!B5)'
    tp["I2"].number_format = "dd-mm-yyyy"

    def toptabel(startrij, kopteksten, sleutels, rangsleutel, n, tabel="Risico", kop=None):
        for i, tkst in enumerate(kopteksten, start=1):
            kopcel(tp.cell(startrij, i), tkst)
        rang = kol(rangsleutel, tabel, kop)
        for k in range(1, n + 1):
            r = startrij + k
            tp.cell(r, 1, k).border = RAND
            hulp = f"LARGE({rang},{k})"
            for i, sleutel in enumerate(sleutels, start=2):
                c = tp.cell(r, i, f'=IF({hulp}<=0,"",INDEX({kol(sleutel, tabel, kop)},MATCH({hulp},{rang},0)))')
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.border = RAND
                if "€" in kopteksten[i - 1]:
                    c.number_format = "#,##0"

    toptabel(4, ["Rang", "Nr", "Project", "Risico", "Verwachte waarde (€)", "Na uitgevoerde maatregelen (€)",
                 "Allocatie", "Eigenaar", "Beheersmaatregel", "Status maatregel"],
             ["nr", "project", "gebeurtenis", "vw", "vw_uitgevoerd", "allocatie", "eigenaar", "maatregel", "st_maatregel"],
             "rang", 10)
    tp.cell(16, 1, "Risico's zonder bedrag met de hoogste risicoscore").font = Font(bold=True, color=DONKER)
    toptabel(17, ["Rang", "Nr", "Project", "Risico", "Risicoscore", "Eigenaar", "Beheersmaatregel", "Status maatregel"],
             ["nr", "project", "gebeurtenis", "score", "eigenaar", "maatregel", "st_maatregel"], "rang_zb", 5)
    tp.cell(24, 1, "Top 5 kansen").font = Font(bold=True, color=DONKER)
    toptabel(25, ["Rang", "Nr", "Project", "Kans", "Verwachte waarde (€)", "Eigenaar", "Maatregel", "Status maatregel"],
             ["nr", "project", "kans_gebeurtenis", "vw", "eigenaar", "maatregel", "st_maatregel"], "rang", 5, "Kans", KOPK)
    for letter, b in zip("ABCDEFGHIJ", [6, 6, 16, 40, 14, 14, 14, 20, 40, 14]):
        tp.column_dimensions[letter].width = b
    tp.print_area = "A1:J30"

    # ------------------------------------------------ Stand vorige rapportage
    sv = wb.create_sheet("Stand vorige rapportage", 5)
    titel(sv, "Stand vorige rapportage", "Plak bij elke rapportage de kolom Nu als waarden in de kolom Vorige (Plakken speciaal, Waarden). Dan zie je in de volgende rapportage de verschillen.")
    for i, tkst in enumerate(["Kerncijfer", "Vorige (waarde)", "Nu", "Verschil"], start=1):
        kopcel(sv.cell(4, i), tkst)
    sv["A3"] = "Peildatum vorige rapportage"
    sv["B3"].border = RAND
    sv["B3"].number_format = "dd-mm-yyyy"
    kerncijfers = [("Aantal actieve risico's", f"Totalen!B{totaalrij}"), ("Verwachte waarde (€)", f"Totalen!D{totaalrij}"),
                   ("Na uitgevoerde maatregelen (€)", f"Totalen!F{totaalrij}"),
                   ("Restrisico voor rekening gemeente (€)", f"Totalen!G{totaalrij}"),
                   ("Verwachte waarde actieve kansen (€)", f'SUMIFS({kol("vw", "Kans", KOPK)},{kol("status", "Kans", KOPK)},"actief")')]
    for r, (tkst, f) in enumerate(kerncijfers, start=5):
        sv.cell(r, 1, tkst)
        sv.cell(r, 2).border = RAND
        sv.cell(r, 3, f"={f}")
        sv.cell(r, 4, f'=IF(B{r}="","",C{r}-B{r})')
        for c in (2, 3, 4):
            sv.cell(r, c).number_format = "#,##0"
    for i, tkst in enumerate(["Rang", "Nr vorige top 10", "Nr nu", "Nieuw in de top 10"], start=1):
        kopcel(sv.cell(11, i), tkst)
    for k in range(1, 11):
        r = 11 + k
        sv.cell(r, 1, k)
        sv.cell(r, 2).border = RAND
        sv.cell(r, 3, f"='Top 10'!B{4 + k}")
        sv.cell(r, 4, f'=IF(C{r}="","",IF(COUNTIF($B$12:$B$21,C{r})=0,"nieuw",""))')
    for letter, b in zip("ABCD", [40, 18, 18, 18]):
        sv.column_dimensions[letter].width = b

    # ------------------------------------------------ Mutaties
    mu = wb.create_sheet("Mutaties", 6)
    titel(mu, "Mutaties sinds de vorige rapportage", "Eén regel per wijziging. Nieuwe risico's boven de drempel worden in de rapportage apart toegelicht.")
    MK = MK_GLOBAAL
    KOPM = {k: h for k, h, *_ in MK}
    LIJSTEN_EXTRA = ["nieuw", "gewijzigd", "maatregel uitgevoerd", "opgetreden", "vervallen", "gesloten"]
    k_extra = len(LIJSTEN) + 1
    li.cell(3, k_extra, "soort_mutatie").font = Font(bold=True)
    for r, w in enumerate(LIJSTEN_EXTRA, start=4):
        li.cell(r, k_extra, w)
    letter = get_column_letter(k_extra)
    wb.defined_names["soort_mutatie"] = DefinedName("soort_mutatie", attr_text=f"Lijsten!${letter}${4}:${letter}${3 + LIJSTRUIMTE}")
    li.column_dimensions[letter].width = 26
    FM = {"groot": f'IF(AND({t("soort", "Mutatie", KOPM)}="nieuw",N({t("na", "Mutatie", KOPM)})>=Project!$B$11),"ja","")'}
    register(mu, MK, FM, "Mutatie", [], KOPM)
    mu.freeze_panes = "A5"

    wb.move_sheet("Lijsten", offset=10)
    for ws in wb.worksheets:
        ws.sheet_view.zoomScale = 90
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A3
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToHeight = 0
    DOELMAP.mkdir(parents=True, exist_ok=True)
    wb.save(DOEL)
    print(f"Gemaakt: {DOEL}")


if __name__ == "__main__":
    main()
