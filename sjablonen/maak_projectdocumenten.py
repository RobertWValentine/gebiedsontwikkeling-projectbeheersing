#!/usr/bin/env python3
"""Maakt de sjablonen Projectopdracht en startdocument, Project Start-Up en Projectplan (Word), versie 1.1.

Gebruik: python3 maak_projectdocumenten.py [doelmap]
Schrijft drie .docx-bestanden in <doelmap> en weigert te overschrijven. Vraagt python-docx.

Openbare bronnen: regeling risicovolle projecten Utrecht (Gemeenteblad 2025 nr. 146051, artikel 7 startdocument),
handboek projectmatig werken Overbetuwe (versie 1.0, 29 oktober 2024), de IPM-rollen en deelprocessen volgens
Wermer, De kracht van een driehoek, en de IPM-rolbeschrijvingen van Den Haag (Dienst Stadsbeheer, 2016),
de notitie grondbeleid van de commissie BBV en de regels voor kostenverhaal in de Omgevingswet (afdeling 13.6).
Fasen, kostensoorten, toleranties en de kolomnamen van de risicotabel sluiten aan op de maandnotitie,
de kwartaalrapportage en het risico- en kansendossier uit deze set.
"""
import sys
from pathlib import Path

from docx.shared import Pt

from maak_rapportages import DONKER, alinea, basis, invul, tabel

VERSIE = "1.1"
HIER = Path(__file__).resolve().parent
DOELMAP = Path(sys.argv[1]) if len(sys.argv) > 1 else HIER / "uit"
BRONNEN = ("Opbouw volgens openbare bronnen: regeling risicovolle projecten Utrecht 2025 (artikel 7), handboek "
           "projectmatig werken Overbetuwe 2024, IPM-rollen volgens Wermer (De kracht van een driehoek) en Den Haag (2016).")

# Zes fasen, gelijk aan de kwartaalrapportage en het risico- en kansendossier. Per fase het besluit aan het eind.
# Producten per fase naar het doorloopschema van Overbetuwe, aangevuld voor gebiedsontwikkeling.
FASEN = [
    ("Initiatief", "projectopdracht (startbeslissing)"),
    ("Haalbaarheid en definitie", "projectplan met nota van uitgangspunten en globale raming"),
    ("Planvorming en ontwerp", "stedenbouwkundig plan, grondexploitatie (raad), overeenkomsten met partners"),
    ("Voorbereiding realisatie", "omgevingsplan (raad) of omgevingsvergunning, uitvoeringskrediet, bestek"),
    ("Realisatie", "oplevering en acceptatie van het resultaat"),
    ("Nazorg en beheer", "overdracht aan beheer, afsluiten grondexploitatie (raad), projectevaluatie"),
]

# De vijf IPM-rollen: deelprocessen volgens de werkwijze van Rijkswaterstaat (Wermer), kern aangevuld met Den Haag (2016).
ROLLEN = [
    ("Projectmanager", "projectmanagement",
     "eindverantwoordelijk voor het resultaat binnen tijd en geld, samenhang tussen de rollen, contact met de "
     "opdrachtgevers, inhoud van de bestuurlijke besluitstukken"),
    ("Manager projectbeheersing", "projectbeheersing",
     "projectplan, planning, kostenraming, risicodossier, kwaliteitssysteem, audits en reviews, documentbeheer, "
     "voortgangsrapportages, scope- en wijzigingsbeheer; voor gebiedsontwikkeling ook de grondexploitatie"),
    ("Omgevingsmanager", "conditionering, voorbereiden bestuurlijke besluitvorming, publieksparticipatie en communicatie",
     "stakeholders, participatie, communicatie, planologische procedures en vergunningen, bestuursovereenkomsten, "
     "vastgoed en grondzaken, kabels en leidingen, archeologie en explosieven, schadebehandeling"),
    ("Technisch manager", "ontwerp, effecten en techniek",
     "programma van eisen, ontwerp en toetsing, technische onderzoeken, integrale veiligheid, inbreng voor raming "
     "en overdracht aan beheer"),
    ("Contractmanager", "markt en inkoop",
     "inkoopstrategie, contracten met marktpartijen, contractbeheersing, toetsplan"),
]

SPECIALISMEN = [
    "Grondexploitatie en financiën",
    "Juridisch (overeenkomsten, procedures)",
    "Planologie en stedenbouw",
    "Verkeer, milieu, water en ecologie",
    "Participatie en communicatie",
    "Beheer openbare ruimte",
    "Vastgoed en grondzaken",
    "Inkoop",
    "Projectondersteuning (planning, dossier, verslagen)",
]

KOSTENSOORTEN = ["Capaciteit intern", "Capaciteit extern (inhuur)", "Advies en onderzoek",
                 "Uitvoering en realisatie", "Overig", "Onvoorzien"]

GREXPOSTEN = ["Verwerving", "Bouw- en woonrijp maken", "Plankosten", "Overige kosten", "Rente en indexatie",
              "Grondopbrengsten", "Bijdragen en subsidies", "Saldo (contante waarde)"]

VERTROUWELIJK = ("Stukken voor college en raad zijn in beginsel openbaar. Zet bedragen die de onderhandelingspositie "
                 "raken (grondexploitatie, grondprijzen, risico's per partij) en de stakeholderanalyse met de houding "
                 "van personen of organisaties in een vertrouwelijke bijlage. Het college of de raad kan daarop "
                 "geheimhouding opleggen. Neem persoonsgegevens alleen op als het nodig is.")


# ---------------------------------------------------------------- gedeelde onderdelen
def document(titel_kort):
    doc = basis(titel_kort)
    h3 = doc.styles["Heading 3"]
    h3.font.name, h3.font.size, h3.font.color.rgb = "Calibri", Pt(10), DONKER
    voet = doc.sections[0].footer.paragraphs[0]
    voet.runs[0].text = f"{titel_kort} [project] · [versie en datum] · sjabloon v{VERSIE}"
    return doc


def kop(doc, tekst, niveau=1):
    doc.add_heading(tekst, level=niveau)


def gegevens(doc, extra=()):
    rijen = [
        ["Projectnaam", ("", "naam project of gebiedsontwikkeling")],
        ["Programma in de begroting", ("", "programma")],
        ["Zaak- of projectnummer", ("", "nummer")],
        ["Bestuurlijk opdrachtgever", ("", "portefeuillehouder")],
        ["Ambtelijk opdrachtgever", ("", "naam, functie")],
        ["Projectmanager", ("", "naam; in sommige gemeenten projectleider")],
    ] + list(extra) + [
        ["Versie en status", ("", "0.1 concept / 1.0 vastgesteld")],
        ["Vertrouwelijkheid", ("", "openbaar / intern; vertrouwelijke bijlage ja of nee")],
    ]
    tabel(doc, ["Gegeven", "Invulling"], rijen, [5.2, 11.8])


def besluitvorming(doc, aanwijzing):
    p = doc.add_paragraph()
    p.add_run("Opstellen, akkoord en vaststelling").bold = True
    tabel(doc, ["Stap", "Wie", "Datum", "Kenmerk"], [
        ["Opgesteld", ("", "projectmanager"), ("", "datum"), ""],
        ["Akkoord", ("", "ambtelijk opdrachtgever"), ("", "datum"), ""],
        ["Vastgesteld", ("", "college / bestuurlijk opdrachtgever / ambtelijk opdrachtgever"), ("", "datum"), ("", "collegebesluit")],
        ["Raadsbesluit (indien nodig)", ("", "raad"), ("", "datum"), ("", "raadsbesluit")],
    ], [4.2, 6.4, 2.6, 3.8])
    alinea(doc, aanwijzing=aanwijzing)


def rolbelegging(doc, niveau, uren=True):
    koppen = ["Rol (IPM)", "Deelproces en kern", "Belegd bij"] + (["Uren per week"] if uren else []) + ["Status"]
    breedtes = [3.2, 7.0, 3.0] + ([1.9] if uren else []) + [2.1]
    if not uren:
        breedtes[1] += 1.9
    rijen = [[r, f"{d}: {k}", ("", "naam, afdeling of bureau")] + ([("", "uren")] if uren else [])
             + [("", "belegd / deels / niet belegd")] for r, d, k in ROLLEN]
    tabel(doc, koppen, rijen, breedtes, 8.5)
    alinea(doc, aanwijzing="Het IPM-model gaat uit van vijf rollen bij vijf mensen. Combineert één persoon rollen, "
                           "dan is dat een bewuste keuze: zet die persoon bij elke rol en noem wie dan de tegenspraak "
                           "levert. Werkt de gemeente niet met IPM, noteer dan per rol wie het werk doet. Een rol die "
                           "niet belegd is, meldt de projectmanager aan de ambtelijk opdrachtgever.")
    alinea(doc, aanwijzing="Gemeenten verdelen een paar taken verschillend. Leg vast wie de besluitstukken schrijft "
                           "(vaak de projectmanager), wie de technische conditionering doet (Rijkswaterstaat legt "
                           "conditionering geheel bij de omgevingsmanager; Amsterdam en Den Haag leggen het technische "
                           "deel bij de technisch manager) en "
                           "wie ontwikkel- en samenwerkingsovereenkomsten onderhandelt (projectmanager of contractmanager). "
                           "De grondexploitatie is een toevoeging voor gebiedsontwikkeling; het IPM-model zelf noemt haar niet.")
    kop(doc, "Specialisten, capaciteit en tegenspraak", niveau)
    rijen = [[s, ("", "naam of nog te beleggen"), ("", "rol")] for s in SPECIALISMEN]
    rijen.append(["Capaciteitsleverancier", ("", "afdelingshoofden die de mensen leveren"), ("", "projectmanager")])
    rijen.append(["Interne tegenspraak", ("", "bijvoorbeeld controller, financieel adviseur of second opinion"), ("", "ambtelijk opdrachtgever")])
    tabel(doc, ["Specialisme", "Belegd bij", "Werkt in het team van"], rijen, [6.4, 6.6, 4.0], 8.5)


def toleranties(doc):
    tabel(doc, ["Aspect", "Tolerantie", "Bij overschrijding"], [
        ["Geld", ("", "bijvoorbeeld 5% van het budget of € ..."), ("", "melden aan ambtelijk opdrachtgever met voorstel")],
        ["Tijd", ("", "bijvoorbeeld 20 werkdagen op een strategische mijlpaal"), ("", "idem")],
        ["Doelen en programma", ("", "bijvoorbeeld aantal woningen of verdeling over segmenten"), ("", "besluit bestuurlijk opdrachtgever")],
        ["Scope en kwaliteit", ("", "geen afwijking zonder besluit"), ("", "wijzigingsvoorstel (wijzigingenregister)")],
        ["Risico", ("", "nieuw risico met verwachte waarde boven € ..."), ("", "apart melden in de maandnotitie")],
        ["Raad informeren", ("", "bijvoorbeeld afwijking boven € ... of meer dan ... maanden op een strategische mijlpaal"), ("", "raadsinformatiebrief via het college")],
    ], [4.0, 7.0, 6.0], 9)
    alinea(doc, aanwijzing="Maandnotitie en kwartaalrapportage kleuren met deze toleranties uit het laatst vastgestelde "
                           "projectplan, of uit de projectopdracht zolang er geen projectplan is. De risicodrempel is "
                           "dezelfde als op het blad Project van het risico- en kansendossier.")


def bevoegdheden(doc):
    tabel(doc, ["Besluit", "Wie beslist", "Grens of bron"], [
        ["Keuzes binnen de toleranties", ("", "projectmanager"), ("", "meldt in de maandnotitie")],
        ["Afwijking buiten de toleranties, binnen het budget", ("", "ambtelijk opdrachtgever"), ("", "")],
        ["Wijziging van doel, scope of strategische mijlpaal", ("", "bestuurlijk opdrachtgever of college"), ("", "")],
        ["Extra budget of krediet", ("", "college of raad"), ("", "financiële verordening, grens € ...")],
        ["Vaststellen en herzien van de grondexploitatie", ("", "raad"), ("", "BBV; jaarlijkse actualisatie volgens de gemeente")],
        ["Opdrachten aan derden", ("", "volgens mandaatregeling"), ("", "inkoopbeleid, grens € ...")],
        ["Overeenkomsten met marktpartijen en overheden", ("", "college, of in mandaat"), ("", "mandaatregeling")],
        ["Communicatie naar buiten en pers", ("", "bestuurlijk opdrachtgever"), ("", "afspraken met communicatie")],
    ], [6.6, 5.0, 5.4], 9)


def partners(doc):
    tabel(doc, ["Partner", "Vorm van samenwerking", "Beslist over", "Vastgelegd in"],
          [[("", "ontwikkelaar, corporatie, provincie, waterschap"), ("", "overeenkomst, convenant, gemeenschappelijke regeling"),
            ("", "welke onderwerpen of fasen"), ("", "document en datum")]], [4.4, 4.4, 4.2, 4.0], 8.5, leeg=1)
    alinea(doc, aanwijzing="Noem ook de afspraken over informatie die partners vertrouwelijk delen en hoe de raad die "
                           "informatie kan krijgen.")


def fasetabel(doc, detail):
    if detail:
        rijen = [[f, b, ("", "college / raad / ambtelijk opdrachtgever"), ("", "maand of kwartaal")] for f, b in FASEN]
        tabel(doc, ["Fase", "Besluit aan het eind van de fase", "Besluit door", "Gereed"], rijen, [3.4, 7.6, 3.6, 2.4], 8.5)
    else:
        rijen = [[f, b, ("", "kwartaal en jaar")] for f, b in FASEN]
        tabel(doc, ["Fase", "Besluit aan het eind van de fase", "Voorlopig gereed"], rijen, [4.0, 10.0, 3.0], 9)
    alinea(doc, aanwijzing="Voorbeelden van besluiten; pas de fasen en besluiten aan het project aan. Bij een "
                           "faciliterend project neemt de initiatiefnemer veel producten voor zijn rekening.")


def besluitvormingsplanning(doc, leeg=3):
    tabel(doc, ["Besluit", "Orgaan", "Ambtelijke route", "Aanlever-datum", "Vergader-datum", "Wettelijke stap en termijn", "Hangt af van"],
          [[("", "besluit"), ("", "college / raad"), ("", "MT, portefeuillehouder, commissie"), ("", "datum"),
            ("", "datum"), ("", "bijvoorbeeld terinzagelegging"), ("", "onderzoek, overeenkomst, participatie")]],
          [3.2, 1.8, 2.8, 1.8, 1.8, 2.8, 2.8], 8, leeg=leeg)


def mijlpalen(doc, leeg=3):
    tabel(doc, ["Strategische mijlpaal", "Besluit door", "Datum (baseline)", "Zekerheid", "Hangt af van"],
          [[("", "mijlpaal"), ("", "orgaan"), ("", "datum"), ("", "vast / verwacht / indicatief"), ("", "stap of partij")]],
          [4.8, 3.0, 2.8, 2.8, 3.6], 8.5, leeg=leeg)


def kosten_per_fase(doc):
    fasen_kort = ["Initiatief", "Haalb. en def.", "Planvorming", "Voorb. realisatie", "Realisatie", "Nazorg"]
    rijen = [[k] + [""] * 7 for k in KOSTENSOORTEN] + [["Totaal kosten"] + [""] * 7]
    tabel(doc, ["Kostensoort"] + fasen_kort + ["Totaal"], rijen, [3.4, 1.8, 1.8, 1.8, 1.9, 1.8, 1.6, 2.0], 8)


def dekking(doc):
    tabel(doc, ["Dekkingsbron", "Bedrag", "Status", "Toelichting"], [
        [("", "budget in de begroting, krediet, reserve"), "", ("", "toegekend / aangevraagd / verwacht"), ""],
        [("", "grondopbrengsten of kostenverhaal"), "", "", ""],
        [("", "bijdragen derden, subsidies"), "", "", ""],
        ["Totaal dekking", "", "", ""],
        ["Saldo (dekking min kosten)", "", "", ""],
    ], [5.6, 2.6, 4.0, 4.8], 8.5)


def stakeholders(doc, met_houding, leeg=3):
    koppen = ["Stakeholder", "Belang", "Invloed"] + (["Houding"] if met_houding else []) + ["Aanpak", "Rol"]
    rij = [("", "bewoners, ondernemers, ontwikkelaar, corporatie, waterschap, provincie"), "", ("", "hoog / midden / laag")]
    rij += [("", "voor / neutraal / tegen")] if met_houding else []
    rij += [("", "informeren / raadplegen / adviseren / coproduceren / meebeslissen"), ("", "omgevingsmanager")]
    breedtes = [3.6, 3.0, 2.0] + ([2.2] if met_houding else []) + [4.0, 2.2]
    if not met_houding:
        breedtes[1] += 2.2
    tabel(doc, koppen, [rij], breedtes, 8.5, leeg=leeg)


def kostenverhaal_aanwijzing(doc):
    alinea(doc, aanwijzing="Kostenverhaal is onder de Omgevingswet verplicht voor kostenverhaalsplichtige activiteiten. "
                           "Op grond van de gemeente gebeurt dat via de gronduitgifte (grondexploitatie). Op grond van "
                           "derden via een anterieure overeenkomst of publiekrechtelijk via de kostenverhaalregels in het "
                           "omgevingsplan of de omgevingsvergunning voor een buitenplanse omgevingsplanactiviteit. Eén "
                           "gebied kent vaak een mix: onderscheid per deelgebied eigen grond en grond van derden.")


# ---------------------------------------------------------------- projectopdracht en startdocument
def projectopdracht(doel):
    doc = document("Projectopdracht")
    doc.add_paragraph("Projectopdracht en startdocument", style="Title")
    p = doc.add_paragraph()
    invul(p, "Naam project of gebiedsontwikkeling")
    p.runs[0].font.size = Pt(15)
    gegevens(doc, extra=[["Opgesteld door", ("", "naam, rol")]])
    besluitvorming(doc, "Wie vaststelt verschilt per gemeente: volg het handboek projectmatig werken of de "
                        "delegatieregeling. Vaak is dat het college. Vraagt het project nieuw budget boven de grens "
                        "van het college, dan beslist de raad. Bij een door de raad aangewezen groot of risicovol "
                        "project kan de raad het startdocument zelf vaststellen (zo regelt Utrecht het).")
    alinea(doc, aanwijzing="Deze projectopdracht legt de kaders van het project vast: doel, scope, geld, tijd, "
                           "kwaliteit, risico's, organisatie en communicatie. Vul in wat bij de start bekend is en zet "
                           "wat nog onbekend is als open punt in hoofdstuk 13; het projectplan werkt het uit. Stel haar "
                           "op met de ambtelijk opdrachtgever en de beoogde rolhouders. Bij een complex project kan een "
                           "korte Project Start-Up vooraf de invoer leveren. Verwijder de grijze aanwijzingen voor vaststelling.")
    alinea(doc, aanwijzing="Klein of faciliterend project: vaak volstaat deze projectopdracht zonder apart projectplan. "
                           "Vul dan hoofdstuk 1 tot en met 7, 9 en 13 in en maak planning en risico's concreet. "
                           "Groot of risicovol project: vul ook de raming per fase in (hoofdstuk 7).")
    alinea(doc, aanwijzing=VERTROUWELIJK)

    kop(doc, "1. Aanleiding")
    alinea(doc, aanwijzing="Welk probleem of welke kans ligt er? Hoe is de situatie nu? Uit welk besluit of beleid "
                           "komt de opdracht voort: coalitieakkoord, omgevingsvisie, programma, raadsbesluit of een "
                           "initiatief van een derde?")
    kop(doc, "2. Doel en beoogd effect")
    tabel(doc, ["Onderdeel", "Invulling"], [
        ["Doel", ("", "welk effect wil de gemeente bereiken, zo toetsbaar mogelijk")],
        ["Publieke waarde en bijdrage aan beleid", ("", "welk programma of welke ambitie")],
        ["Urgentie", ("", "waarom nu; wat gebeurt er als de gemeente niets doet")],
        ["Beoogd eindmoment", ("", "wanneer of bij welke gebeurtenis het project klaar is")],
    ], [5.2, 11.8])

    kop(doc, "3. Resultaat en scope")
    tabel(doc, ["Op te leveren resultaat", "Meetbaar als", "Voor wie", "Gereed"],
          [[("", "bijvoorbeeld vastgesteld omgevingsplan voor ... woningen"), ("", "toetsbaar criterium"),
            ("", "klant, gebruiker of beheerder"), ("", "jaar")]], [6.0, 4.4, 3.6, 3.0], 9, leeg=2)
    tabel(doc, ["Hoort bij het project", "Hoort er niet bij (wel afstemmen)"],
          [[("", "plangebied, onderwerpen, deelprojecten"), ("", "aanpalende projecten en onderwerpen")]], [8.5, 8.5], 9, leeg=2)
    kop(doc, "Programma en ambities", 2)
    tabel(doc, ["Onderdeel", "Opgave", "Bron"], [
        [("", "woningen totaal"), "", ("", "raadsbesluit, woonvisie")],
        [("", "woningen per segment (sociale huur, middenhuur, koop)"), "", ""],
        [("", "maatschappelijke voorzieningen"), "", ""],
        [("", "openbare ruimte en groen"), "", ""],
        [("", "duurzaamheid en andere ambities"), "", ""],
    ], [7.4, 4.8, 4.8], 9)

    kop(doc, "4. Rol van de gemeente en grondposities")
    tabel(doc, ["Vraag", "Invulling"], [
        ["Rol van de gemeente", ("", "actief (eigen grondexploitatie) / faciliterend / samenwerking met marktpartij of andere overheid; per deelgebied")],
        ["Grondposities", ("", "gemeente, ontwikkelaar, corporatie, Rijk, particulier; kaart als bijlage")],
        ["Kostenverhaal", ("", "via gronduitgifte / anterieure overeenkomst / omgevingsplan; per deelgebied")],
        ["Bestaande afspraken", ("", "overeenkomsten, intenties, eerdere besluiten")],
    ], [5.2, 11.8])
    kostenverhaal_aanwijzing(doc)

    kop(doc, "5. Fasering en mijlpalen")
    fasetabel(doc, detail=False)
    tabel(doc, ["Eerste mijlpalen", "Besluit door", "Voorlopige datum"], [
        ["Startbeslissing: deze projectopdracht", ("", "college"), ("", "datum")],
        ["Werksessie Project Start-Up", ("", "projectteam"), ("", "datum")],
        ["Projectplan voor de volgende fase", ("", "zie besluitvorming"), ("", "datum")],
        [("", "volgend besluit"), "", ""],
    ], [8.0, 5.0, 4.0], 9)
    alinea(doc, aanwijzing="De eerste fase in maanden, latere fasen in kwartalen. Zet besluiten op de vergaderdata "
                           "van college en raad en reken terug met de aanlevertermijnen. Noem hoe met vertraging "
                           "rekening is gehouden: marge, alternatieve route of afhankelijkheid van een partner.")

    kop(doc, "6. Organisatie en rolbelegging")
    kop(doc, "Rolbelegging", 2)
    rolbelegging(doc, niveau=2)
    kop(doc, "Partners en beslissingsmacht", 2)
    partners(doc)
    kop(doc, "Bevoegdheden", 2)
    bevoegdheden(doc)
    kop(doc, "Toleranties", 2)
    toleranties(doc)

    kop(doc, "7. Geld")
    alinea(doc, aanwijzing="Eerste raming, opgesteld met de financieel adviseur. Noem peildatum, prijspeil en of bedragen "
                           "inclusief of exclusief btw zijn. De kostensoorten zijn het werkbudget van het project; "
                           "verwerving en grondopbrengsten staan in de grondexploitatie.")
    tabel(doc, ["Kostensoort", "Eerste raming", "Toelichting"],
          [[k, "", ""] for k in KOSTENSOORTEN] + [["Totaal kosten", "", ""]], [5.6, 3.4, 8.0], 8.5)
    dekking(doc)
    tabel(doc, ["Vraag", "Invulling"], [
        ["Onzekerheden in raming en dekking", ("", "wat is nog onzeker en wanneer wordt het duidelijk")],
        ["Gevolgkosten beheer en onderhoud", ("", "eerste schatting per jaar na oplevering")],
        ["Besluit van de raad nodig?", ("", "ja of nee, met reden en moment")],
    ], [5.2, 11.8])
    kop(doc, "Raming per fase (groot project)", 2)
    kosten_per_fase(doc)

    kop(doc, "8. Kwaliteit")
    tabel(doc, ["Onderdeel", "Invulling"], [
        ["Wat is een goed resultaat", ("", "eisen, normen en beleid waaraan het resultaat moet voldoen")],
        ["Borging", ("", "hoe producten worden getoetst en door wie")],
        ["Tegenspraak, audits en adviseurs", ("", "wie, wanneer; hoe hun bevindingen worden gedeeld")],
    ], [5.2, 11.8], 9)

    kop(doc, "9. Risico's en kansen op hoofdlijnen")
    alinea(doc, aanwijzing="De belangrijkste vijf, ook marktrisico's. De uitwerking met kansen en bedragen staat "
                           "daarna in het risico- en kansendossier.")
    tabel(doc, ["Nr", "Gebeurtenis (het risico), oorzaak en gevolg", "Gevolg voor", "Risico-eigenaar", "Eerste maatregel"],
          [[str(i), "", ("", "geld / tijd / overig"), "", ""] for i in range(1, 6)], [0.9, 7.0, 2.4, 2.7, 4.0], 8.5)

    kop(doc, "10. Stakeholders, participatie en communicatie")
    stakeholders(doc, met_houding=False, leeg=2)
    alinea(doc, aanwijzing="Eerste aanzet voor participatie volgens het participatiebeleid van de gemeente. "
                           "Wat is al toegezegd aan bewoners of partners?")

    kop(doc, "11. Afhankelijkheden")
    tabel(doc, ["Project of partij", "Afhankelijkheid", "Wat we nodig hebben of leveren", "Contact"],
          [[("", "nevenproject, partner, nutsbedrijf"), ("", "wij van hen / zij van ons"), "", ("", "naam")]],
          [4.4, 3.4, 6.0, 3.2], 9, leeg=2)

    kop(doc, "12. Informatie en documentbeheer")
    alinea(doc, aanwijzing="Zaaknummer, projectomgeving en wie het dossier bijhoudt. Afspraken met externe partijen "
                           "over het delen van vertrouwelijke informatie.")

    kop(doc, "13. Open punten en vervolgstappen")
    tabel(doc, ["Stap of open punt", "Wie", "Uiterlijk"], [
        ["Project Start-Up voorbereiden en houden", ("", "projectmanager"), ("", "datum")],
        ["Projectplan opstellen", ("", "projectmanager en manager projectbeheersing"), ("", "datum")],
        ["Onbelegde rollen beleggen", ("", "ambtelijk opdrachtgever"), ("", "datum")],
    ], [8.4, 5.6, 3.0], 9, leeg=2)

    kop(doc, "Bijlagen")
    for b in ["Kaart plangebied en grondposities", "Eerdere besluiten en kaders", "Vertrouwelijke bijlage (indien nodig)"]:
        doc.add_paragraph(b, style="List Bullet")
    alinea(doc, aanwijzing=BRONNEN)
    doc.save(doel)


# ---------------------------------------------------------------- project start-up
PROGRAMMA = [
    ("09.00", "Opening door de opdrachtgever: opdracht, kaders en verwachtingen", "plenair", "B1"),
    ("09.15", "Kennismaking: achtergrond, inbreng en verwachtingen van ieder", "plenair", ""),
    ("09.45", "Doel, resultaat en scope", "plenair", "B1"),
    ("10.30", "Pauze", "", ""),
    ("10.45", "Rolbelegging: wie doet wat en wie ontbreekt", "plenair", "B2"),
    ("11.15", "Producten en activiteiten per fase", "groepen per rol", "B3"),
    ("12.15", "Lunch", "", ""),
    ("13.00", "Mijlpalen, besluitmomenten en kritiek pad", "plenair", "B4"),
    ("14.00", "Stakeholders en krachtenveld", "groepen", "B5"),
    ("14.30", "Risico's en kansen", "groepen, daarna plenair", "B6"),
    ("15.30", "Pauze", "", ""),
    ("15.45", "Capaciteit en geld", "plenair", "B7"),
    ("16.15", "Werkafspraken", "plenair", "B8"),
    ("16.30", "Terugkoppeling aan de opdrachtgever: uitkomsten en voorstellen", "plenair", "B9"),
    ("16.50", "Afsluiting en acties", "plenair", "B10"),
]


def psu(doel):
    doc = document("Project Start-Up")
    doc.add_paragraph("Project Start-Up", style="Title")
    p = doc.add_paragraph()
    invul(p, "Naam project · datum · locatie")
    p.runs[0].font.size = Pt(13)
    alinea(doc, aanwijzing="In de Project Start-Up (PSU) legt het beoogde projectteam in één werksessie samen de "
                           "basis voor het projectplan: doel en scope, rollen, producten, planning, risico's, geld "
                           "en werkafspraken. Het team maakt hier de inhoud; een feestelijke aftrap kan later. De PSU "
                           "volgt meestal op de vastgestelde projectopdracht. Sommige gemeenten houden haar ervoor, als "
                           "invoer voor de projectopdracht. Ook bij een nieuwe fase of een nieuw team is een PSU nuttig. "
                           "Deel A is het draaiboek, deel B het verslag.")
    tabel(doc, ["Gegeven", "Invulling"], [
        ["Project en fase", ("", "naam en fase")],
        ["Datum, tijd en duur", ("", "het programma hieronder is een dag; een klein project kan met een ochtend")],
        ["Locatie", ("", "ruimte voor plenair werk en voor groepen")],
        ["Opdrachtgever", ("", "ambtelijk opdrachtgever; bestuurlijk opdrachtgever bij opening of afsluiting")],
        ["Trekker en begeleiding", ("", "projectmanager; bij een omvangrijk project een onafhankelijke begeleider")],
        ["Verslag", ("", "naam")],
    ], [5.2, 11.8])

    kop(doc, "Deel A. Draaiboek")
    kop(doc, "Gewenste uitkomst", 2)
    alinea(doc, aanwijzing="Aan het eind liggen de onderdelen van deel B klaar om in het projectplan te verwerken. "
                           "Daarnaast een lijst met voorstellen en vragen aan de opdrachtgever.")
    kop(doc, "Deelnemers", 2)
    rijen = [[("", "naam"), r, ("", "afdeling of organisatie"), ("", "hele dag / deel"), ("", "")] for r, _, _ in ROLLEN]
    rijen.append([("", "naam"), ("", "specialist, bijvoorbeeld grondexploitatie, juridisch, planologie, beheer"), "", "", ""])
    rijen.append([("", "naam"), "Ambtelijk opdrachtgever", "", ("", "opening en afsluiting"), ("", "")])
    tabel(doc, ["Naam", "Rol", "Afdeling of organisatie", "Aanwezig", "Voorbereiding"], rijen, [3.0, 4.4, 3.6, 3.0, 3.0], 8.5, leeg=1)
    alinea(doc, aanwijzing="Nodig iedereen uit die het werk gaat doen of het later kan ophouden. Houd de groepen "
                           "klein genoeg dat iedereen meepraat.")
    kop(doc, "Voorbereiding", 2)
    tabel(doc, ["Actie", "Wie", "Uiterlijk", "Klaar"], [
        ["Projectopdracht (of concept) rondgestuurd", ("", "projectmanager"), ("", "datum"), ""],
        ["Ambtelijk opdrachtgever gebriefd over doel en verwachtingen van de PSU", ("", "projectmanager"), "", ""],
        ["Achtergrondstuk: kaart, eerdere besluiten, grondposities, lopende afspraken", ("", "projectmanager"), "", ""],
        ["Uitnodiging met programma en leesstukken", ("", "projectondersteuning"), ("", "twee weken vooraf"), ""],
        ["Vergaderschema en aanlevertermijnen van college en raad bij de hand", ("", "manager projectbeheersing"), "", ""],
        ["Risico- en kansendossier en de planning klaar om in te vullen", ("", "manager projectbeheersing"), "", ""],
        ["Ruimte, scherm, flappen, catering", ("", "projectondersteuning"), "", ""],
        ["Datum voor een vervolgsessie gereserveerd", ("", "projectmanager"), "", ""],
    ], [8.6, 3.8, 2.8, 1.8], 8.5)

    kop(doc, "Programma", 2)
    tabel(doc, ["Tijd", "Onderdeel", "Werkvorm", "Uitkomst"], [list(r) for r in PROGRAMMA], [1.6, 9.0, 3.6, 2.8], 8.5)
    alinea(doc, aanwijzing="Korte versie voor een klein project, een ochtend: doel en scope, rolbelegging, mijlpalen "
                           "en risico's. Neem ruim de tijd voor doel en scope. Maak alleen afspraken die het team ook nakomt.")

    kop(doc, "Deel B. Verslag en uitkomsten")
    alinea(doc, aanwijzing="Stuur het verslag binnen een week rond. De uitkomsten gaan in het projectplan, de risico's "
                           "in het risico- en kansendossier en de mijlpalen in de planning.")
    kop(doc, "B1. Doel, resultaat en scope", 2)
    tabel(doc, ["Onderdeel", "Gedeeld beeld", "Open vraag of verschil van inzicht"], [
        ["Doel", "", ""], ["Resultaat", "", ""], ["Hoort erbij", "", ""], ["Hoort er niet bij", "", ""],
    ], [3.4, 7.0, 6.6], 9)
    kop(doc, "B2. Rolbelegging", 2)
    alinea(doc, aanwijzing="Alleen wat verandert ten opzichte van de rolbelegging in de projectopdracht. Zet ook neer wat nog openstaat.")
    tabel(doc, ["Rol of specialisme", "Was", "Wordt", "Reden of open punt"],
          [[("", "rol"), ("", "naam"), ("", "naam"), ""]], [4.4, 3.6, 3.6, 5.4], 9, leeg=2)
    kop(doc, "B3. Producten en activiteiten per fase", 2)
    tabel(doc, ["Fase", "Product of activiteit", "Rol (IPM)", "Trekker", "Nodig van"],
          [[("", "fase"), ("", "product"), ("", "rol"), ("", "naam"), ("", "andere rol of partij")]],
          [3.0, 5.6, 2.8, 2.6, 3.0], 8.5, leeg=4)
    kop(doc, "B4. Mijlpalen en besluitmomenten", 2)
    besluitvormingsplanning(doc)
    alinea(doc, aanwijzing="Eerste opzet. De manager projectbeheersing werkt de stappen uit in de planning en laat het "
                           "kritieke pad doorrekenen.")
    kop(doc, "B5. Stakeholders en krachtenveld", 2)
    stakeholders(doc, met_houding=True)
    alinea(doc, aanwijzing="Dit verslag is intern. Neem de houding van personen of organisaties niet over in openbare stukken.")
    kop(doc, "B6. Risico's en kansen", 2)
    tabel(doc, ["Nr", "Gebeurtenis, oorzaak en gevolg", "Risico of kans", "Kans (%)", "Gevolg (€, werkdagen of omschrijving)", "Eigenaar", "Eerste maatregel"],
          [[str(i), "", ("", "risico / kans"), "", "", "", ""] for i in range(1, 7)],
          [0.8, 5.0, 1.9, 1.4, 2.8, 2.1, 3.0], 8)
    alinea(doc, aanwijzing="Neem de regels over in het risicoregister en het kansenregister; daar krijgen ze een nummer, "
                           "klassen en een verwachte waarde.")
    kop(doc, "B7. Capaciteit en geld", 2)
    tabel(doc, ["Rol of specialisme", "Uren per week deze fase", "Uren per week volgende fase", "Opmerking"],
          [[r, "", "", ""] for r, _, _ in ROLLEN] + [[("", "specialisme"), "", "", ""]], [5.2, 3.4, 3.4, 5.0], 8.5)
    alinea(doc, aanwijzing="Ook de eerste bekende kostenposten: onderzoeken, adviseurs, inhuur.")
    kop(doc, "B8. Werkafspraken", 2)
    tabel(doc, ["Afspraak", "Invulling"], [
        ["Overleggen en frequentie", ("", "kernteam, opdrachtgeversoverleg, werkgroepen")],
        ["Documenten en dossier", ("", "waar, wie beheert, naamgeving")],
        ["Acties en besluiten", ("", "één lijst, bijgehouden door ...")],
        ["Samenwerking", ("", "hoe we elkaar aanspreken en wanneer we opschalen")],
    ], [5.2, 11.8], 9)
    kop(doc, "B9. Voorstellen en vragen aan de opdrachtgever", 2)
    alinea(doc, aanwijzing="Een voorstel om de vastgestelde projectopdracht aan te passen gaat via de ambtelijk "
                           "opdrachtgever naar het projectplan (tabel Wat verandert).")
    tabel(doc, ["Nr", "Voorstel of vraag", "Reden", "Reactie opdrachtgever"],
          [["1", "", "", ""]], [1, 7, 4.5, 4.5], 9, leeg=2)
    kop(doc, "B10. Acties", 2)
    tabel(doc, ["Nr", "Actie", "Wie", "Uiterlijk"],
          [["1", "Projectplan opstellen op basis van dit verslag", ("", "projectmanager"), ("", "datum")],
           ["2", "Risico's en kansen overnemen in het risico- en kansendossier", ("", "manager projectbeheersing"), ("", "datum")],
           ["3", "Planning met kritiek pad uitwerken", ("", "manager projectbeheersing"), ("", "datum")]],
          [1, 9, 4, 3], 9, leeg=2)
    alinea(doc, aanwijzing=BRONNEN)
    doc.save(doel)


# ---------------------------------------------------------------- projectplan
def projectplan(doel):
    doc = document("Projectplan")
    doc.add_paragraph("Projectplan", style="Title")
    p = doc.add_paragraph()
    invul(p, "Naam project · beslisdocument einde fase ... / start fase ...")
    p.runs[0].font.size = Pt(15)
    gegevens(doc, extra=[["Fase", ("", "afgeronde fase en volgende fase")],
                         ["Vorige vastgestelde versie", ("", "versie en datum")],
                         ["Opgesteld door", ("", "naam, rol")]])
    besluitvorming(doc, "Wie het projectplan vaststelt verschilt per gemeente: de ambtelijk opdrachtgever, de "
                        "bestuurlijk opdrachtgever of het college. Volg het handboek of de delegatieregeling. Vraagt "
                        "de fase een besluit van college of raad over doel, geld, planning of grondexploitatie, dan "
                        "gaat dit beslisdocument als bijlage bij het voorstel mee.")
    alinea(doc, aanwijzing="Eén plan dat per fase wordt bijgewerkt. Aan het eind van elke fase gaat het als beslisdocument "
                           "naar de opdrachtgever: wat is bereikt, wat is het voorstel voor de volgende fase en wat "
                           "verandert er aan de kaders. De vastgestelde versie is de basis (baseline) voor maandnotitie "
                           "en kwartaalrapportage. Neem de tabellen uit de projectopdracht over en markeer wat verandert. "
                           "Verwijder de grijze aanwijzingen voor vaststelling.")
    alinea(doc, aanwijzing="Klein of faciliterend project: een apart projectplan is vaak niet nodig; beslis dat met de "
                           "ambtelijk opdrachtgever. Bij een faciliterend project maakt de initiatiefnemer zijn eigen plan.")
    alinea(doc, aanwijzing=VERTROUWELIJK)

    kop(doc, "Gevraagd besluit")
    tabel(doc, ["Nr", "Beslispunt"], [
        ["1", ("", "instemmen met het resultaat van de fase ... (hoofdstuk 2)")],
        ["2", ("", "vaststellen van dit projectplan voor de fase ..., met de kaders in hoofdstuk 3 tot en met 5")],
        ["3", ("", "beschikbaar stellen van budget of krediet van € ... (paragraaf 5.3)")],
        ["4", ("", "voorstel aan de raad tot vaststellen of herzien van de grondexploitatie (paragraaf 5.3)")],
        ["5", ("", "overig, bijvoorbeeld een opdracht, mandaat of geheimhouding op de vertrouwelijke bijlage")],
    ], [1.2, 15.8])
    kop(doc, "Wat verandert ten opzichte van de vorige vastgestelde versie", 2)
    tabel(doc, ["Kader", "Vastgesteld", "Voorstel nu", "Reden"], [
        ["Doel, resultaat en programma", "", "", ""],
        ["Scope", "", "", ""],
        ["Geld: budget en prognose eindstand", "", "", ""],
        ["Tijd: strategische mijlpalen", "", "", ""],
        ["Organisatie, rolbelegging en toleranties", "", "", ""],
        ["Risico's: restrisico voor rekening gemeente", "", "", ""],
    ], [5.0, 3.6, 3.6, 4.8], 8.5)
    alinea(doc, aanwijzing="Bij de eerste versie: de verschillen met de projectopdracht, ook die uit de Project Start-Up.")

    kop(doc, "1. Inleiding")
    alinea(doc, aanwijzing="Wat ging vooraf: projectopdracht (datum vaststelling), Project Start-Up, eerdere beslisdocumenten. "
                           "Vat de aanleiding samen en vul aan met wat er sindsdien veranderde.")

    kop(doc, "2. Resultaat van de afgelopen fase")
    tabel(doc, ["Product of besluit", "Gepland", "Gereed", "Afwijking en verklaring"],
          [[("", "product"), ("", "datum"), ("", "datum"), ""]], [6.0, 2.6, 2.6, 5.8], 9, leeg=2)
    alinea(doc, aanwijzing="Ook: wat leerden we en wat doen we anders? Bevindingen van auditors, adviseurs of "
                           "toezichthouders en wat ermee is gedaan.")

    kop(doc, "3. Doel, resultaat en scope")
    tabel(doc, ["Onderdeel", "Invulling"], [
        ["Doel en beoogd effect", ("", "uit de projectopdracht; wijzigingen motiveren")],
        ["Beoogd eindmoment", ("", "wanneer of bij welke gebeurtenis het project klaar is")],
    ], [5.2, 11.8])
    tabel(doc, ["Op te leveren resultaat", "Meetbaar als", "Voor wie", "Gereed"],
          [[("", "resultaat"), ("", "toetsbaar criterium"), ("", "klant, gebruiker of beheerder"), ("", "jaar")]],
          [6.0, 4.4, 3.6, 3.0], 9, leeg=2)
    tabel(doc, ["Hoort bij het project", "Hoort er niet bij (wel afstemmen)"],
          [[("", "plangebied, onderwerpen, deelprojecten"), ("", "aanpalende projecten en onderwerpen")]], [8.5, 8.5], 9, leeg=1)
    kop(doc, "Programma en ambities", 2)
    tabel(doc, ["Onderdeel", "Opgave (vastgesteld)", "Stand in het plan", "Toelichting"], [
        [("", "woningen totaal"), "", "", ""],
        [("", "woningen per segment (sociale huur, middenhuur, koop)"), "", "", ""],
        [("", "maatschappelijke voorzieningen"), "", "", ""],
        [("", "openbare ruimte en groen"), "", "", ""],
        [("", "duurzaamheid en andere ambities"), "", "", ""],
    ], [5.6, 3.6, 3.6, 4.2], 9)

    kop(doc, "4. Fasering, producten en beslismomenten")
    fasetabel(doc, detail=True)
    kop(doc, "Producten in de volgende fase", 2)
    tabel(doc, ["Product", "Rol (IPM)", "Trekker", "Besluit door", "Gereed"],
          [[("", "bijvoorbeeld nota van uitgangspunten"), ("", "rol"), ("", "naam"), ("", "orgaan"), ("", "datum")]],
          [6.0, 3.0, 2.8, 2.8, 2.4], 8.5, leeg=4)
    alinea(doc, aanwijzing="De volgende fase concreet met data, de fasen daarna in maanden of kwartalen. "
                           "Noem de uitgangspunten van de planning: inkoop, procedures, vergaderschema van college en raad.")

    kop(doc, "5. Beheersaspecten")
    kop(doc, "5.1 Organisatie", 2)
    alinea(doc, aanwijzing="Organogram van de projectorganisatie als figuur.")
    tabel(doc, ["Overleg", "Deelnemers", "Doel", "Frequentie"], [
        ["Bestuurlijk overleg", ("", "portefeuillehouder, ambtelijk opdrachtgever, projectmanager"), ("", "sturing, besluiten voorbereiden"), ("", "bijvoorbeeld maandelijks")],
        ["Opdrachtgeversoverleg", ("", "ambtelijk opdrachtgever, projectmanager"), ("", "voortgang, toleranties, opschalen"), ("", "bijvoorbeeld tweewekelijks")],
        ["Kernteam", ("", "de vijf rolhouders"), ("", "samenhang, acties en besluiten"), ("", "wekelijks")],
        ["Werkgroepen", ("", "specialisten"), ("", "inhoud per product"), ("", "naar behoefte")],
        ["Stuurgroep met partners", ("", "partners op bestuurlijk niveau"), ("", "afspraken tussen partijen"), ("", "")],
        ["Klankbordgroep", ("", "bewoners, ondernemers, organisaties"), ("", "advies en toetsing"), ("", "")],
    ], [3.6, 5.4, 4.8, 3.2], 8.5)
    kop(doc, "Rolbelegging", 3)
    rolbelegging(doc, niveau=3, uren=False)
    kop(doc, "Partners en beslissingsmacht", 3)
    partners(doc)
    kop(doc, "Bevoegdheden", 3)
    bevoegdheden(doc)
    kop(doc, "Toleranties", 3)
    toleranties(doc)

    kop(doc, "5.2 Tijd", 2)
    kop(doc, "Strategische mijlpalen (baseline)", 3)
    mijlpalen(doc)
    kop(doc, "Besluitvormingsplanning", 3)
    besluitvormingsplanning(doc)
    alinea(doc, aanwijzing="Zet elk besluit op een vergaderdatum en reken terug met de aanlevertermijn en de ambtelijke "
                           "route. Noem de wettelijke stappen en termijnen van de procedures. Welke reeks bepaalt de "
                           "einddatum (kritiek pad) en welke ruimte is er voor vertraging? De planning met kritiek pad "
                           "is bijlage A. Maak die in het planningsprogramma van de gemeente, met taken, "
                           "afhankelijkheden en het vergaderschema van college en raad. Let op: besluiten die op een "
                           "vergadering wachten, hebben minder speling dan een planningsprogramma laat zien, want "
                           "wie zijn speling gebruikt, haalt de vergadering niet en schuift naar de volgende.")

    kop(doc, "5.3 Geld", 2)
    alinea(doc, aanwijzing="Noem peildatum, prijspeil, of bedragen inclusief of exclusief btw zijn en de bron "
                           "(raming, begroting, grondexploitatie). De kostensoorten zijn het werkbudget van het project; "
                           "verwerving en grondopbrengsten staan in de grondexploitatie.")
    kop(doc, "Raming per kostensoort", 3)
    tabel(doc, ["Kostensoort", "Vastgesteld budget", "Raming nu", "Verschil", "Toelichting"],
          [[k, "", "", "", ""] for k in KOSTENSOORTEN] + [["Totaal kosten", "", "", "", ""]], [4.8, 2.8, 2.8, 2.4, 4.2], 8.5)
    kop(doc, "Raming per fase", 3)
    kosten_per_fase(doc)
    kop(doc, "Verloop per jaar", 3)
    tabel(doc, ["Jaar", "Kosten", "Dekking", "Saldo per jaar", "Cumulatief"],
          [[("", "jaar"), "", "", "", ""]], [3.0, 3.4, 3.4, 3.6, 3.6], 8.5, leeg=3)
    kop(doc, "Dekking", 3)
    dekking(doc)
    kop(doc, "Capaciteit volgende fase", 3)
    tabel(doc, ["Rol of specialisme", "Naam", "Uren per week", "Totaal uren in de fase", "Intern of extern"],
          [[r, "", "", "", ""] for r, _, _ in ROLLEN] + [[("", "specialisme"), "", "", "", ""]],
          [4.6, 3.8, 2.4, 2.8, 3.4], 8.5)
    kop(doc, "Grondexploitatie", 3)
    alinea(doc, aanwijzing="Alleen bij een eigen grondexploitatie. Dezelfde hoofdposten als in de kwartaalrapportage. "
                           "De raad stelt de grondexploitatie vast en stelt een herziening met een andere planinhoud "
                           "opnieuw vast (BBV). Neem bedragen die de onderhandelingspositie raken op in de vertrouwelijke bijlage.")
    tabel(doc, ["Hoofdpost", "Laatste vastgestelde herziening", "Dit plan", "Verschil", "Verklaring"],
          [[g, "", "", "", ""] for g in GREXPOSTEN], [4.6, 3.0, 2.6, 2.4, 4.4], 8.5)
    kop(doc, "Kostenverhaal", 3)
    kostenverhaal_aanwijzing(doc)
    kop(doc, "Gevolgkosten en onzekerheden", 3)
    alinea(doc, aanwijzing="Beheer- en onderhoudskosten na oplevering. Wat is nog onzeker in raming en dekking? "
                           "Hoe groot is de post onvoorzien?")

    kop(doc, "5.4 Risico's en kansen", 2)
    alinea(doc, aanwijzing="De vijf grootste risico's uit het blad Top 10 van het risico- en kansendossier, met de "
                           "peildatum. De volledige top 10 en de totalen zijn bijlage B.")
    tabel(doc, ["Rang", "Nr", "Risico", "Verwachte waarde (€)", "Na uitgevoerde maatregelen (€)", "Allocatie", "Eigenaar", "Beheersmaatregel"],
          [[str(i), "", "", "", "", "", "", ""] for i in range(1, 6)], [1.0, 1.0, 4.0, 2.0, 2.2, 1.8, 2.0, 3.0], 8)
    tabel(doc, ["Kerncijfer", "Bedrag (€)"], [
        ["Verwachte waarde actieve risico's", ""],
        ["Na uitgevoerde maatregelen", ""],
        ["Restrisico voor rekening gemeente", ""],
        ["Beschikbare risicoreservering of onvoorzien", ""],
    ], [11.0, 6.0], 9)

    kop(doc, "5.5 Kwaliteit", 2)
    tabel(doc, ["Onderdeel", "Invulling"], [
        ["Randvoorwaarden", ("", "wet- en regelgeving, beleid, besluiten waaraan het project moet voldoen")],
        ["Functionele eisen", ("", "wat het resultaat moet kunnen")],
        ["Eisen voor gebruik en beheer", ("", "gebruikers en beheerders")],
        ["Beperkingen voor ontwerp en uitvoering", ("", "bijvoorbeeld fasering, bereikbaarheid, materialen")],
        ["Toetsing", ("", "hoe en door wie ontwerpen, plannen en producten worden getoetst; verschillen per fase of deelproject")],
        ["Tegenspraak, audits en adviseurs", ("", "wie, wanneer; hoe hun bevindingen met opdrachtgever en raad worden gedeeld")],
        ["Raakvlakken", ("", "projecten en activiteiten van anderen die de uitvoering raken")],
    ], [5.2, 11.8], 9)

    kop(doc, "5.6 Informatie en rapportage", 2)
    tabel(doc, ["Product", "Voor", "Frequentie", "Opgesteld door"], [
        ["Actie- en besluitenlijst", "projectteam", "elk overleg", "projectondersteuning"],
        ["Maandnotitie voortgang", "ambtelijk opdrachtgever", "maandelijks", "manager projectbeheersing"],
        ["Kwartaalrapportage", "MT of directie, portefeuillehouder", "per kwartaal", "manager projectbeheersing"],
        ["Risico- en kansendossier", "projectteam en opdrachtgever", "per kwartaal en bij elke faseovergang", "manager projectbeheersing"],
        ["Raadsinformatiebrief", "raad", "boven de tolerantie raad informeren", "projectmanager"],
    ], [5.0, 4.6, 4.0, 3.4], 8.5)
    kop(doc, "Kalender planning en control", 3)
    tabel(doc, ["Moment", "Bijdrage van het project", "Aanleveren bij", "Uiterlijk"], [
        [("", "kadernota of voorjaarsnota"), ("", "prognose, nieuwe budgetbehoefte"), ("", "financiën"), ("", "datum")],
        [("", "begroting"), ("", "budget en dekking volgend jaar, paragraaf grondbeleid"), "", ""],
        [("", "tussentijdse rapportage"), ("", "afwijkingen"), "", ""],
        [("", "jaarstukken"), ("", "realisatie, paragrafen grondbeleid en weerstandsvermogen"), "", ""],
        [("", "meerjarenprognose grondexploitaties"), ("", "herziening grondexploitatie, risico's"), "", ""],
    ], [4.8, 6.2, 3.0, 3.0], 8.5)
    alinea(doc, aanwijzing="Zaaknummer, projectomgeving en wie het dossier bijhoudt. Afspraken met partners over het delen "
                           "van informatie, ook vertrouwelijke.")

    kop(doc, "5.7 Omgeving: stakeholders, participatie en communicatie", 2)
    stakeholders(doc, met_houding=False)
    alinea(doc, aanwijzing="De analyse met de houding van stakeholders hoort in de vertrouwelijke bijlage. Het "
                           "participatieplan en het communicatieplan zijn bijlagen. Noem hier wat er deze fase met "
                           "bewoners en partners gebeurt en wat er met hun inbreng is gedaan.")

    kop(doc, "5.8 Contracten en overeenkomsten", 2)
    tabel(doc, ["Overeenkomst of opdracht", "Partij", "Doel", "Stand", "Rol (IPM)", "Gereed"],
          [[("", "bijvoorbeeld anterieure overeenkomst, samenwerkingsovereenkomst, bestuursovereenkomst, opdracht aan bureau"),
            ("", "partij"), "", ("", "voorbereiding / onderhandeling / getekend"), ("", "rol"), ("", "datum")]],
          [4.8, 2.4, 2.8, 2.8, 2.2, 2.0], 8.5, leeg=2)

    kop(doc, "5.9 Wijzigingenregister", 2)
    tabel(doc, ["Nr", "Wijziging", "Effect geld", "Effect tijd", "Effect doelen en kwaliteit", "Status en besluit"],
          [[("", "W1"), ("", "omschrijving en aanvrager"), ("", "€"), ("", "werkdagen"), ("", "omschrijving"),
            ("", "voorstel / besloten / afgewezen; door wie")]],
          [1.2, 5, 2, 2, 3.6, 3.2], 8.5, leeg=2)
    alinea(doc, aanwijzing="Elke wijziging van scope, geld of planning krijgt een nummer en een besluit volgens de "
                           "bevoegdheden. De kwartaalrapportage neemt dit register over (hoofdstuk 7).")

    kop(doc, "Bijlagen")
    for b in ["A. Planning met kritiek pad (pdf uit de planning)",
              "B. Top 10 en Totalen uit het risico- en kansendossier",
              "C. Financieel overzicht",
              "D. Participatieplan en communicatieplan",
              "E. Verslag van de Project Start-Up (bij de eerste versie)",
              "F. Vertrouwelijke bijlage: grondexploitatie, grondprijzen, stakeholderanalyse (indien nodig)"]:
        doc.add_paragraph(b, style="List Bullet")
    alinea(doc, aanwijzing=BRONNEN)
    doc.save(doel)


def main():
    DOELMAP.mkdir(parents=True, exist_ok=True)
    for naam, maker in (("Sjabloon Projectopdracht en startdocument", projectopdracht),
                        ("Sjabloon Project Start-Up", psu),
                        ("Sjabloon Projectplan beslisdocument per fase", projectplan)):
        doel = DOELMAP / f"{naam} v{VERSIE}.docx"
        if doel.exists():
            print(f"Bestaat al, overgeslagen: {doel}")
            continue
        maker(doel)
        print(f"Gemaakt: {doel}")


if __name__ == "__main__":
    main()
