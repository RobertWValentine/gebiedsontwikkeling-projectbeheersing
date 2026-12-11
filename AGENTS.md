# Instructies voor AI-assistenten

Dit bestand is voor AI-assistenten die deze repo gebruiken of aanpassen, zoals Claude Code, OpenAI Codex of Cursor. Praat met de gebruiker in de taal van de gebruiker. De gebruiker is meestal een projectmanager of projectbeheerser bij een gemeente. De README is de handleiding voor mensen; dit bestand zegt wat jij doet en wat je nooit doet.

## Harde regels

1. **Geen gegevens van een gemeente of opdrachtgever in deze repo.** Geen namen van projecten, personen of gemeenten, geen bedragen en geen tekst uit interne stukken. Vult de gebruiker een sjabloon in voor een echt project, dan gebeurt dat buiten deze repo. `tests/test_publicatie.py` weigert persoonlijke paden, e-mailadressen en de termen uit de privélijst: vul die lijst aan, zet de test nooit uit.
2. **Niets overschrijven.** De scripts weigeren een bestaand bestand. Verhoog bij een inhoudelijke wijziging `VERSIE` in het script, bouw opnieuw, verwijder de oude versie uit `sjablonen/uit/` en werk `CHANGELOG.md` bij.
3. **Geen Excel-tabellen in het risicodossier.** Het dossier gebruikt gewone bereiken met voorgevulde formules. Een versie met Excel-tabellen gaf bij het openen een herstelmelding.
4. **Eén bron voor gedeelde waarden.** Fasen, kostensoorten, toleranties, IPM-rollen en de kolomnamen van de risicotabel staan als constanten in de scripts. Wijzig je er één, controleer dan alle sjablonen.
5. **Open geen bestanden in Excel of Word op het scherm van de gebruiker** om iets te testen; elke melding verstoort het werk. Controleer met `make test` of met python. Vraag de gebruiker zelf te kijken als dat nodig is.
6. **Huisstijl van de teksten:** geen em-dashes en geen komma voor het woord "en". De test controleert het.
7. **Feiten met bron.** Een bewering over wetgeving, BBV of wie wat vaststelt krijgt een bron in de README. Gemeenten verschillen: maak er een keuzeveld van, geen vaste regel.

## Opbouw

- `sjablonen/maak_risicodossier.py`: risico- en kansendossier (Excel).
- `sjablonen/maak_rapportages.py`: maandnotitie en kwartaalrapportage (Word); bevat ook de gedeelde opmaakfuncties.
- `sjablonen/maak_projectdocumenten.py`: projectopdracht, Project Start-Up en projectplan (Word).
- `sjablonen/uit/`: de gebouwde sjablonen, zoals ze worden gedeeld.
- `tests/`: publicatie- en bouwtests. Namen die nooit in de repo mogen, staan in een privélijst: het geheim `WEIGERLIJST` in GitHub Actions of lokaal `tests/weigerlijst.local.txt` (niet in git). Zet die namen nooit in een bestand dat in git staat.

## Bouwen en testen

```
pip install -r requirements.txt
make test
```

Gebruik `make PY=/absoluut/pad/naar/python3 test` als de standaard-python de pakketten niet heeft; het pad moet absoluut zijn, want de Makefile wisselt van map. De tests vragen een git-checkout (`git ls-files`).
