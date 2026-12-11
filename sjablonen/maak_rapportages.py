#!/usr/bin/env python3
"""Maakt de sjablonen Maandnotitie voortgang en Kwartaalrapportage (Word), versie 1.2.

Gebruik: python3 maak_rapportages.py [doelmap]
Schrijft twee .docx-bestanden in <doelmap> en weigert te overschrijven. Vraagt python-docx.

Opbouw gebaseerd op de praktijk van gemeentelijke gebiedsontwikkeling en op openbare voorbeelden:
regeling risicovolle projecten Utrecht (2025) en nota risicomanagement Enschede (2023).
De top 10 in de kwartaalrapportage heeft dezelfde kolommen als het blad Top 10 in het risico- en kansendossier.
"""
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

VERSIE = "1.2"
HIER = Path(__file__).resolve().parent
DOELMAP = Path(sys.argv[1]) if len(sys.argv) > 1 else HIER / "uit"
DONKER = RGBColor(0x1F, 0x38, 0x64)
GRIJS = RGBColor(0x7F, 0x7F, 0x7F)
STOPLICHT = "groen / oranje / rood"


# ---------------------------------------------------------------- hulpfuncties
def schaduw(cel, kleur):
    tcpr = cel._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), kleur)
    tcpr.append(shd)


def invul(par, tekst, grootte=None):
    run = par.add_run(f"[{tekst}]")
    run.italic = True
    run.font.color.rgb = GRIJS
    if grootte:
        run.font.size = Pt(grootte)
    return run


def alinea(doc, tekst=None, aanwijzing=None):
    p = doc.add_paragraph()
    if tekst:
        p.add_run(tekst)
    if aanwijzing:
        if tekst:
            p.add_run(" ")
        invul(p, aanwijzing)
    return p


def tabel(doc, koppen, rijen, breedtes, grootte=9, leeg=0):
    t = doc.add_table(rows=1, cols=len(koppen))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, k in enumerate(koppen):
        c = t.rows[0].cells[i]
        r = c.paragraphs[0].add_run(k)
        r.bold, r.font.size = True, Pt(grootte)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        schaduw(c, "1F3864")
    for rij in list(rijen) + [[""] * len(koppen)] * leeg:
        cellen = t.add_row().cells
        for i, w in enumerate(rij):
            p = cellen[i].paragraphs[0]
            if isinstance(w, tuple):
                if w[0]:
                    p.add_run(w[0]).font.size = Pt(grootte)
                if w[1]:
                    invul(p, w[1], grootte)
            elif w:
                p.add_run(str(w)).font.size = Pt(grootte)
    for rij in t.rows:
        for i, b in enumerate(breedtes):
            rij.cells[i].width = Cm(b)
    doc.add_paragraph()
    return t


def basis(titel_kort):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(10)
    st.paragraph_format.space_after = Pt(4)
    for naam, grootte in (("Heading 1", 13), ("Heading 2", 11), ("Title", 20)):
        s = doc.styles[naam]
        s.font.name = "Calibri"
        s.font.size = Pt(grootte)
        s.font.color.rgb = DONKER
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
    sec.left_margin = sec.right_margin = Cm(2.0)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    voet = sec.footer.paragraphs[0]
    voet.text = f"{titel_kort} [project] · [periode] · sjabloon v{VERSIE}"
    voet.runs[0].font.size = Pt(8)
    voet.runs[0].font.color.rgb = GRIJS
    return doc


def stoplichttabel(doc, aspecten, grootte=9):
    tabel(doc, ["Aspect", "Status", "Toelichting in één zin", "Vorige keer"],
          [[a, ("", STOPLICHT), ("", uitleg), ("", "status")] for a, uitleg in aspecten],
          [4.2, 2.8, 7.2, 2.6], grootte)


ASPECTEN = [
    ("Doelen en programma", "liggen woningen, segmenten en voorzieningen op koers?"),
    ("Geld", "binnen budget en prognose, stand onvoorzien"),
    ("Tijd", "zijn de mijlpalen haalbaar?"),
    ("Scope en kwaliteit", "levert het project wat is afgesproken?"),
    ("Organisatie en capaciteit", "zijn de rollen belegd en is er capaciteit?"),
    ("Besluitvorming en procedures", "komen besluiten op tijd, stand van procedures"),
    ("Omgeving en draagvlak", "participatie, partners, bestuurlijk"),
    ("Risico's", "verandering in de top 10 en in het restrisico"),
    ("Veiligheid, milieu en klachten", "vanaf bouw- en woonrijp maken"),
]


# ---------------------------------------------------------------- maandnotitie
def maandnotitie(doel):
    doc = basis("Maandnotitie voortgang")
    doc.add_paragraph("Maandnotitie voortgang", style="Title")
    p = doc.add_paragraph()
    invul(p, "Project · maand en jaar · datum · opgesteld door (manager projectbeheersing) · "
             "inhoudelijk verantwoordelijk (projectmanager) · voor (ambtelijk opdrachtgever)")
    alinea(doc, aanwijzing="Eén pagina. Alleen wat deze maand veranderde en wat er nodig is van de opdrachtgever. "
                           "Kleuren met de toleranties uit het laatst vastgestelde projectplan (of de projectopdracht) "
                           "en de kleurregels van de kwartaalrapportage. Verwijder de grijze aanwijzingen.")
    doc.add_heading("Kern", level=1)
    alinea(doc, aanwijzing="Drie zinnen: stand, belangrijkste verandering, wat er nodig is.")
    doc.add_heading("Stand", level=1)
    stoplichttabel(doc, [a for a in ASPECTEN if a[0] != "Veiligheid, milieu en klachten"], 8.5)
    doc.add_heading("Gevraagde besluiten en acties", level=1)
    tabel(doc, ["Besluit of actie", "Door wie", "Uiterlijk", "Gevolg als het uitblijft"],
          [[("", "omschrijving"), ("", "wie"), ("", "datum"), ("", "effect")]], [7, 3.2, 2.4, 4.4], 8.5, leeg=1)
    doc.add_heading("Mijlpalen met een afwijking", level=1)
    tabel(doc, ["Mijlpaal", "Vastgesteld", "Prognose", "Afwijking t.o.v. vastgesteld (werkdagen)", "Maatregel"],
          [[("", "mijlpaal"), ("", "datum"), ("", "datum"), ("", "+/-"), ("", "maatregel")]], [5, 2.4, 2.4, 3, 4.2], 8.5)
    doc.add_heading("Nieuwe risico's boven de drempel", level=1)
    tabel(doc, ["Nr", "Risico", "Verwachte waarde (€)", "Eigenaar", "Beheersmaatregel"],
          [[("", "nr"), ("", "gebeurtenis"), "", "", ""]], [1.2, 6.8, 2.6, 2.8, 3.6], 8.5)
    doc.add_heading("Komende maand", level=1)
    alinea(doc, aanwijzing="Belangrijkste activiteiten, college- en raadsbesluiten (met aanleverdatum) en overleggen.")
    doc.save(doel)


# ---------------------------------------------------------------- kwartaalrapportage
def kwartaalrapportage(doel):
    doc = basis("Kwartaalrapportage")
    doc.add_paragraph("Kwartaalrapportage", style="Title")
    p = doc.add_paragraph()
    invul(p, "Naam project of gebiedsontwikkeling")
    p.runs[0].font.size = Pt(15)
    tabel(doc, ["Gegeven", "Invulling"], [
        ["Periode", ("", "kwartaal en jaar")],
        ["Peildatum cijfers", ("", "datum")],
        ["Versie en status", ("", "0.1 concept / 1.0 definitief")],
        ["Opgesteld door", ("", "naam, manager projectbeheersing")],
        ["Inhoudelijk verantwoordelijk", ("", "naam, projectmanager")],
        ["Voor", ("", "MT of directie / portefeuillehouder / raad")],
        ["Toleranties (uit het laatst vastgestelde projectplan of de projectopdracht)",
         ("", "geld; tijd; doelen en programma; scope en kwaliteit; risico; raad informeren. Neem de waarden over.")],
        ["Vorige rapportage", ("", "datum en versie")],
        ["Vertrouwelijkheid", ("", "openbaar / intern / vertrouwelijk")],
    ], [5.2, 11.8])
    alinea(doc, aanwijzing="Per kwartaal aan MT of directie; bij grote projecten één keer per jaar aan de raad. "
                           "Laat een hoofdstuk weg als het deze periode niets toevoegt en zeg dat in één zin. "
                           "Verwijder alle grijze aanwijzingen voor verzending.")

    doc.add_heading("Bestuurlijke samenvatting", level=1)
    tabel(doc, ["Onderdeel", "Invulling"], [
        ["Kernboodschap", ("", "twee of drie zinnen voor de portefeuillehouder")],
        ["Wat het college moet besluiten of weten", ("", "besluit, termijn, gevolg")],
        ["Raad actief informeren", ("", "ja of nee, met reden (boven de tolerantie raad informeren?)")],
        ["Bestuurlijke risico's en gevoeligheden", ("", "uit het risicodossier, ook risico's zonder bedrag")],
        ["Communicatie", ("", "wat, naar wie, wanneer")],
    ], [5.2, 11.8])
    alinea(doc, aanwijzing="Deze tabel werkt ook los als memo voor het portefeuillehoudersoverleg.")

    doc.add_heading("1. Stand op de beheersaspecten", level=1)
    stoplichttabel(doc, ASPECTEN)
    alinea(doc, aanwijzing="Kleurregels. Groen: binnen de tolerantie, zonder dreigende overschrijding. Oranje: binnen "
                           "de tolerantie, maar een overschrijding dreigt of het team lost een afwijking zelf op. Rood: "
                           "buiten de tolerantie; besluit van de opdrachtgever nodig (hoofdstuk 2). Aspecten zonder "
                           "tolerantie (organisatie, besluitvorming, omgeving, veiligheid) kleurt de projectmanager op "
                           "eigen oordeel, met de reden in één zin.")

    doc.add_heading("2. Gevraagde besluiten en acties van de opdrachtgever", level=1)
    tabel(doc, ["Nr", "Besluit of actie", "Door wie", "Uiterlijk", "Gevolg als het uitblijft"],
          [["1", ("", "omschrijving"), ("", "ambtelijk opdrachtgever / college / raad"), ("", "datum"), ("", "effect op geld, tijd of doelen")]],
          [1, 6, 3.6, 2.2, 4.2], leeg=1)

    doc.add_heading("3. Doelen en programma", level=1)
    tabel(doc, ["Doel of programmaonderdeel", "Afgesproken", "Stand", "Prognose", "Toelichting"], [
        [("", "woningen totaal"), "", "", "", ""],
        [("", "woningen per segment (sociale huur, middenhuur, koop)"), "", "", "", ""],
        [("", "maatschappelijke voorzieningen"), "", "", "", ""],
        [("", "openbare ruimte en groen"), "", "", "", ""],
        [("", "duurzaamheid en andere ambities"), "", "", "", ""],
    ], [5.2, 2.6, 2.6, 2.6, 4])

    doc.add_heading("4. Voortgang per project of deelgebied", level=1)
    alinea(doc, aanwijzing="Herhaal dit blok per project of deelgebied.")
    tabel(doc, ["Onderdeel", "Invulling"], [
        ["Project en fase", ("", "naam; initiatief / haalbaarheid en definitie / planvorming en ontwerp / voorbereiding realisatie / realisatie / nazorg en beheer")],
        ["Bereikt dit kwartaal", ("", "producten, besluiten, mijlpalen")],
        ["Gepland volgend kwartaal", ("", "producten, besluiten, mijlpalen")],
        ["Afwijkingen en maatregelen", ("", "wat liep anders en wat doen we eraan")],
        ["Afhankelijkheden en nevenprojecten", ("", "partners, andere projecten, wijzigingen in hun planning of risico's")],
    ], [5.2, 11.8])

    doc.add_heading("5. Planning en procedures", level=1)
    doc.add_heading("Mijlpalen", level=2)
    tabel(doc, ["Mijlpaal", "Vastgesteld (baseline)", "Vorige prognose", "Huidige prognose", "Afwijking t.o.v. baseline (werkdagen)", "Toelichting en maatregel"],
          [[("", "strategische mijlpaal"), ("", "datum"), ("", "datum"), ("", "datum"), ("", "+/-"), ("", "oorzaak, maatregel, baseline opnieuw vaststellen?")]],
          [4, 2.3, 2.3, 2.3, 2.3, 3.8], 8.5, leeg=2)
    doc.add_heading("Kritiek pad en besluitvorming", level=2)
    alinea(doc, aanwijzing="Welke reeks bepaalt de einddatum en wat veranderde erin? Welke college- en raadsbesluiten "
                           "staan de komende periode gepland (vergader- en aanleverdatum)? Bijlage A geeft de standlijn.")
    doc.add_heading("Juridische procedures", level=2)
    tabel(doc, ["Procedure", "Stand", "Termijn", "Gevolg voor de planning"],
          [[("", "omgevingsplan, omgevingsvergunning, verkeersbesluit"), ("", "zienswijzen / bezwaar / beroep / onherroepelijk"), ("", "datum"), ("", "effect")]],
          [5, 4.4, 2.6, 5], leeg=1)

    doc.add_heading("6. Financiën", level=1)
    alinea(doc, aanwijzing="Realisatie en verplichtingen uit het financiële systeem van de gemeente; nog verwacht uit de "
                           "eigen prognose. Noem de peildatum, het prijspeil en of bedragen inclusief of exclusief btw zijn.")
    doc.add_heading("Werkbudget en prognose", level=2)
    tabel(doc, ["Kostensoort", "Budget", "Realisatie", "Verplich-tingen", "Nog verwacht (reserve-ringen)", "Prognose eindstand", "Restant"], [
        ["Capaciteit intern", "", "", "", "", "", ""],
        ["Capaciteit extern (inhuur)", "", "", "", "", "", ""],
        ["Advies en onderzoek", "", "", "", "", "", ""],
        ["Uitvoering en realisatie", "", "", "", "", "", ""],
        ["Overig", "", "", "", "", "", ""],
        ["Onvoorzien", "", "", "", "", "", ""],
        ["Totaal kosten", "", "", "", "", "", ""],
        ["Dekking (budget, bijdragen derden, subsidies)", "", "", "", "", "", ""],
        ["Saldo", "", "", "", "", "", ""],
    ], [4.4, 1.9, 1.9, 1.9, 2.3, 2.2, 1.9], 8.5)
    alinea(doc, aanwijzing="Prognose eindstand = realisatie + verplichtingen + nog verwacht. Restant = budget - prognose eindstand. "
                           "Noem per dekkingsbron het bedrag en de status (toegekend, aangevraagd, verwacht).")
    doc.add_heading("Post onvoorzien", level=2)
    tabel(doc, ["Stand begin periode", "Aanspraken deze periode (met reden)", "Stand einde periode", "Toereikend voor het restrisico?"],
          [["", "", "", ""]], [3.8, 6, 3.4, 3.8])
    doc.add_heading("Grondexploitatie", level=2)
    alinea(doc, aanwijzing="Alleen bij een gemeentelijke grondexploitatie. Bedragen zoals in de laatst vastgestelde herziening.")
    tabel(doc, ["Hoofdpost", "Laatste herziening", "Huidige stand", "Verschil", "Verklaring"], [
        ["Verwerving", "", "", "", ""], ["Bouw- en woonrijp maken", "", "", "", ""], ["Plankosten", "", "", "", ""],
        ["Overige kosten", "", "", "", ""], ["Rente en indexatie", "", "", "", ""], ["Grondopbrengsten", "", "", "", ""],
        ["Bijdragen en subsidies", "", "", "", ""], ["Saldo (contante waarde)", "", "", "", ""],
    ], [4.6, 2.8, 2.8, 2.4, 4.4], 8.5)
    doc.add_heading("Verloop per jaar en kasstroom", level=2)
    tabel(doc, ["Jaar", "Kosten", "Opbrengsten en dekking", "Saldo per jaar", "Cumulatief"],
          [[("", "jaar"), "", "", "", ""]], [2.4, 3.4, 4, 3.4, 3.8], 8.5, leeg=3)

    doc.add_heading("7. Scope en wijzigingen", level=1)
    alinea(doc, aanwijzing="Uit het wijzigingenregister van het projectplan (paragraaf 5.9).")
    tabel(doc, ["Nr", "Wijziging", "Effect geld", "Effect tijd", "Effect doelen en kwaliteit", "Status en besluit"],
          [[("", "W1"), ("", "omschrijving"), ("", "€"), ("", "werkdagen"), ("", "omschrijving"), ("", "voorstel / besloten / afgewezen")]],
          [1.2, 5, 2, 2, 3.6, 3.2])

    # risico's in een liggende sectie, zodat de top 10 dezelfde kolommen kan hebben als in Excel
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    doc.add_heading("8. Risico's en kansen", level=1)
    alinea(doc, aanwijzing="Neem de bladen Top 10 en Totalen over uit het risico- en kansendossier (peildatum noemen).")
    doc.add_heading("Top 10 risico's", level=2)
    tabel(doc, ["Rang", "Nr", "Project", "Risico", "Verwachte waarde (€)", "Na uitgevoerde maatregelen (€)",
                "Allocatie", "Eigenaar", "Beheersmaatregel", "Status maatregel"],
          [[str(k), "", "", "", "", "", "", "", "", ""] for k in range(1, 11)],
          [1.1, 1.2, 2.4, 5.4, 2.3, 2.5, 2.2, 2.8, 5.4, 2.2], 8)
    doc.add_heading("Risico's zonder bedrag met de hoogste risicoscore", level=2)
    tabel(doc, ["Nr", "Project", "Risico", "Risicoscore", "Eigenaar", "Beheersmaatregel"], [],
          [1.2, 2.6, 8, 2, 3.2, 8.5], 8, leeg=3)
    doc.add_heading("Mutaties sinds de vorige rapportage", level=2)
    alinea(doc, aanwijzing="Nieuwe, vervallen en opgetreden risico's en uitgevoerde maatregelen (blad Mutaties). "
                           "Licht elk nieuw risico boven de drempel apart toe. Een opgetreden risico staat in de prognose (hoofdstuk 6).")
    doc.add_heading("Totaal", level=2)
    tabel(doc, ["Kerncijfer", "Vorige rapportage", "Nu", "Verschil"], [
        ["Aantal actieve risico's", "", "", ""],
        ["Verwachte waarde (€)", "", "", ""],
        ["Na uitgevoerde maatregelen (€)", "", "", ""],
        ["Restrisico voor rekening gemeente (€)", "", "", ""],
        ["Beschikbare risicoreservering of onvoorzien (€)", "", "", ""],
    ], [9, 4, 4, 4], 8.5)
    alinea(doc, aanwijzing="Het restrisico voor rekening van de gemeente is invoer voor de benodigde weerstandscapaciteit. "
                           "Rekent de gemeente met een simulatie op een zekerheidsniveau, lever dan de regels aan; "
                           "de som van verwachte waarden is een gemiddelde.")
    doc.add_heading("Kansen", level=2)
    alinea(doc, aanwijzing="De top 5 kansen en hoe ze worden benut (blad Top 10). Kansen worden niet tegen risico's weggestreept.")

    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    doc.add_heading("9. Omgeving, participatie en communicatie", level=1)
    alinea(doc, aanwijzing="Wat is er met bewoners, partners en organisaties gedaan en wat leverde dat op? Wat is er "
                           "met de inbreng gedaan? Bestuurlijke ontwikkelingen.")
    doc.add_heading("10. Tegenspraak, audits en sturing", level=1)
    alinea(doc, aanwijzing="Uitkomsten van audits, second opinions, adviezen of toezicht en wat ermee is gedaan. "
                           "Past de projectorganisatie en de sturing nog bij de opgave?")
    doc.add_heading("11. Vooruitblik en geleerde lessen", level=1)
    alinea(doc, aanwijzing="Belangrijkste activiteiten en besluiten in het volgende kwartaal; wat we leerden en anders doen.")
    doc.add_heading("Bijlagen", level=1)
    for b in ["A. Mijlpalenplanning met standlijn (pdf uit de planning)",
              "B. Masterplanning (pdf)",
              "C. Financieel overzicht en prognose (Excel of pdf)",
              "D. Top 10 en Totalen uit het risico- en kansendossier (pdf, niet het hele dossier)"]:
        doc.add_paragraph(b, style="List Bullet")
    doc.save(doel)


def main():
    DOELMAP.mkdir(parents=True, exist_ok=True)
    for naam, maker in (("Sjabloon Maandnotitie voortgang", maandnotitie), ("Sjabloon Kwartaalrapportage", kwartaalrapportage)):
        doel = DOELMAP / f"{naam} v{VERSIE}.docx"
        if doel.exists():
            print(f"Bestaat al, overgeslagen: {doel}")
            continue
        maker(doel)
        print(f"Gemaakt: {doel}")


if __name__ == "__main__":
    main()
