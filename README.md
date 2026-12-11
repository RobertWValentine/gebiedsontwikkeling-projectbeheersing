# Projectbeheersing gebiedsontwikkeling

Sjablonen en scripts voor projectbeheersing in gemeentelijke gebiedsontwikkeling. Van projectopdracht tot kwartaalrapportage, met een risico- en kansendossier. Opgezet rond de vijf rollen van Integraal Projectmanagement (IPM): projectmanager, manager projectbeheersing, omgevingsmanager, technisch manager en contractmanager.

## Wat erin zit

| Sjabloon | Bestand in `sjablonen/uit/` | Voor |
|---|---|---|
| Projectopdracht en startdocument | Word | opdrachtgevers: kaders, rolbelegging, bevoegdheden, toleranties |
| Project Start-Up | Word | projectteam: draaiboek en verslag van de werksessie |
| Projectplan, beslisdocument per fase | Word | opdrachtgevers: besluit per fase, baseline voor de rapportages |
| Risico- en kansendossier | Excel | projectteam: register, top 10, mutaties, totalen, restrisico voor rekening gemeente |
| Maandnotitie voortgang | Word | ambtelijk opdrachtgever: één pagina per maand |
| Kwartaalrapportage | Word | MT of directie en portefeuillehouder |

Een planning met kritiek pad, die besluiten op de vergaderdata van college en raad zet en een MS Project-bestand levert, volgt in een volgende versie.

## De keten

1. **Projectopdracht en startdocument**: kaders, rolbelegging, bevoegdheden en toleranties. Bij een klein of faciliterend project is dit vaak het enige plan.
2. **Project Start-Up**: het team werkt de opdracht uit; het verslag is de invoer voor het projectplan.
3. **Projectplan**: per fase bijgewerkt en aan het eind van elke fase het beslisdocument. De vastgestelde versie is de baseline.
4. **Maandnotitie en kwartaalrapportage**: kleuren met de toleranties uit het laatst vastgestelde projectplan en nemen top 10, mutaties en totalen over uit het risicodossier.

Fasen, kostensoorten, toleranties en de kolomnamen van de risicotabel zijn in alle sjablonen gelijk.

## Gebruiken

Alleen invullen: download de bestanden uit `sjablonen/uit/`. Grijze tekst tussen haken is een invulaanwijzing; verwijder die voor verzending. Pas de sjablonen aan het format van je eigen gemeente aan.

Zelf bouwen of aanpassen (Python 3.9 of nieuwer, in een git-checkout):

```
pip install -r requirements.txt
make sjablonen   # bouwt nieuwe versies in sjablonen/uit/; een bestaande versie slaat hij over
make test        # publicatie- en bouwtests
```

De scripts overschrijven nooit een bestaand bestand. Geef een map mee om ergens anders te bouwen, bijvoorbeeld `python3 sjablonen/maak_risicodossier.py /tmp/proef`.

## Bekende grenzen

- De sjablonen zijn gebouwd met python-docx en openpyxl en niet in elke versie van Word en Excel getest. Krijg je een melding bij het openen, meld het dan in een issue.
- Het risicodossier heeft 300 voorgevulde regels (5 tot en met 304). Gebruik die regels: een risico onder regel 304 telt niet mee in Totalen en Top 10.
- Gemeenten verschillen in wie wat vaststelt en in hun eigen formats. De sjablonen geven die keuzes als invulveld.

## Bronnen

- Regeling risicovolle projecten Utrecht, Gemeenteblad 2025 nr. 146051 (artikel 7, startdocument)
- Handboek projectmatig werken gemeente Overbetuwe, versie 1.0, 29 oktober 2024
- Nota risicomanagement gemeente Enschede (2023)
- Freek Wermer, De kracht van een driehoek (IPM-rollen en deelprocessen van Rijkswaterstaat)
- IPM-rolbeschrijvingen gemeente Den Haag, Dienst Stadsbeheer (2016)
- Commissie BBV, notitie grondbeleid in begroting en jaarstukken
- Omgevingswet, afdeling 13.6 (kostenverhaal)

## Meedoen

Issues en pull requests zijn welkom, vooral ervaringen uit gemeenten. Werk je met een AI-assistent, dan staan de regels voor de assistent in [AGENTS.md](AGENTS.md).

## Licentie

De scripts vallen onder de GNU Affero General Public License v3.0 ([LICENSE](LICENSE)). De sjablonen in `sjablonen/uit/` en de documentatie vallen onder Creative Commons Naamsvermelding 4.0 ([LICENSE-sjablonen](LICENSE-sjablonen)). Naamsvermelding: Robert Valentine.

Copyright 2026 Robert Valentine.
