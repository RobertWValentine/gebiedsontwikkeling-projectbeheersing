"""Publicatie- en bouwtests.

Publicatie: geen persoonlijke paden, e-mailadressen of termen uit de privé weigerlijst en de huisstijl in alle
bestanden die meegaan, ook in de tekst en metadata van de Word- en Excel-bestanden. De privélijst staat niet in
de repo: in GitHub Actions in het geheim WEIGERLIJST, lokaal in tests/weigerlijst.local.txt (niet in git).
Bouw: de scripts bouwen alle sjablonen opnieuw met dezelfde inhoud als in sjablonen/uit/, overschrijven niets
en het risicodossier heeft geen Excel-tabellen.
"""
import html
import os
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
DEZE = Path(__file__).resolve()
PRIVELIJST = ROOT / "tests" / "weigerlijst.local.txt"

PADEN = re.compile(r"/users/|/home/|/volumes/|c:\\users", re.I)
EMAIL = re.compile(r"[\w.+-]+@[\w-]+\.[a-z]{2,}", re.I)
LICENTIES = {"LICENSE", "LICENSE-sjablonen"}
SCRIPTS = ["maak_risicodossier.py", "maak_rapportages.py", "maak_projectdocumenten.py"]
UIT = ROOT / "sjablonen" / "uit"


def termen_uit(tekst):
    """Eén term per regel of gescheiden door komma's; regels die met # beginnen tellen niet."""
    return [t.strip() for regel in tekst.splitlines() if not regel.strip().startswith("#")
            for t in regel.split(",") if t.strip()]


def privetermen():
    termen = termen_uit(os.environ.get("WEIGERLIJST", ""))
    if PRIVELIJST.exists():
        termen += termen_uit(PRIVELIJST.read_text(encoding="utf-8"))
    return termen


def bestanden():
    """Alles wat git zou meenemen: gevolgde bestanden plus nieuwe die niet genegeerd worden."""
    uit = subprocess.run(["git", "ls-files", "--cached", "--others", "--exclude-standard", "-z"],
                         cwd=ROOT, capture_output=True, check=True).stdout.decode("utf-8")
    for naam in sorted(set(filter(None, uit.split("\0")))):
        pad = ROOT / naam
        if pad.is_file():
            yield pad


def docx_tekst(pad):
    doc = Document(pad)
    delen = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for rij in t.rows:
            delen.extend(c.text for c in rij.cells)
    for s in doc.sections:
        delen.extend(p.text for p in s.footer.paragraphs)
    return "\n".join(delen)


def xlsx_tekst(pad):
    wb = load_workbook(pad)
    return "\n".join(f"{ws.title}!{c.coordinate}={c.value}" for ws in wb.worksheets
                     for rij in ws.iter_rows() for c in rij if c.value is not None)


def ruwe_tekst(pad):
    """Alle tekst die in een bestand zit, met het pad erbij. Voor Word en Excel ook alle XML-delen en metadata,
    zowel ruw als zonder tags en escapes, zodat een woord dat Word over runs verdeelt of een & ook gevonden wordt."""
    delen = [str(pad.relative_to(ROOT))]
    if pad.suffix in {".docx", ".xlsx"}:
        with zipfile.ZipFile(pad) as z:
            for n in z.namelist():
                xml = z.read(n).decode("utf-8", "ignore")
                delen += [n, xml, html.unescape(re.sub(r"<[^>]+>", "", xml))]
    else:
        delen.append(pad.read_bytes().decode("utf-8", "ignore"))
    return "\n".join(delen)


def leesbare_tekst(pad):
    if pad.suffix == ".docx":
        return docx_tekst(pad)
    if pad.suffix == ".xlsx":
        return xlsx_tekst(pad)
    if pad.suffix in {".md", ".py", ".txt", ".yml"}:
        return pad.read_text(encoding="utf-8")
    return ""


class Publicatie(unittest.TestCase):
    def zoek(self, patroon, overslaan=(), toon=True):
        fouten = []
        for pad in bestanden():
            if pad.name in overslaan:
                continue
            for m in patroon.finditer(ruwe_tekst(pad)):
                rel = str(pad.relative_to(ROOT))
                fouten.append(f"{rel}: {m.group(0)}" if toon else f"{patroon.sub('***', rel)}: term uit de privélijst")
        return sorted(set(fouten))

    def test_geen_persoonlijke_paden(self):
        # dit bestand zelf bevat de patronen en telt hier niet mee
        self.assertEqual(self.zoek(PADEN, {DEZE.name}), [])

    def test_geen_emailadressen(self):
        self.assertEqual(self.zoek(EMAIL, LICENTIES | {DEZE.name}), [])

    def test_privé_weigerlijst(self):
        termen = privetermen()
        if not termen:
            if os.environ.get("GITHUB_EVENT_NAME") == "push":
                self.fail("Geheim WEIGERLIJST ontbreekt in GitHub Actions: de privécontrole kan niet draaien")
            print("::warning::Geen privé weigerlijst; deze controle draait bij de push naar main")
            self.skipTest("Geen privé weigerlijst: zet WEIGERLIJST of tests/weigerlijst.local.txt")
        patroon = re.compile("|".join(re.escape(t) for t in termen), re.I)
        # de gevonden term zelf komt niet in de uitvoer: het log van GitHub Actions is openbaar
        self.assertEqual(self.zoek(patroon, toon=False), [], "term uit de privé weigerlijst gevonden")

    def test_weigerlijst_staat_niet_in_git(self):
        self.assertNotIn(PRIVELIJST, list(bestanden()))

    def test_huisstijl(self):
        fouten = []
        for pad in bestanden():
            if pad.name in LICENTIES:
                continue
            tekst = leesbare_tekst(pad)
            if "\u2014" in tekst:
                fouten.append(f"{pad.relative_to(ROOT)}: em-dash")
            if pad.suffix in {".docx", ".xlsx", ".md"}:
                for regel in tekst.splitlines():
                    if re.search(r",\s+en\b", regel):
                        fouten.append(f"{pad.relative_to(ROOT)}: komma voor en: {regel[:80]}")
        self.assertEqual(fouten, [])


class Bouw(unittest.TestCase):
    def draai(self, script, *args):
        r = subprocess.run([sys.executable, str(script), *map(str, args)], capture_output=True, text=True,
                           cwd=script.parent)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        return r.stdout + r.stderr

    def geen_excel_tabellen(self, pad):
        wb = load_workbook(pad)
        for ws in wb.worksheets:
            self.assertFalse(ws.tables, f"Excel-tabel op blad {ws.title} in {pad.name}")
            for rij in ws.iter_rows():
                for c in rij:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        self.assertNotRegex(c.value, r"[{}\[\]]", f"{ws.title}!{c.coordinate}")

    def test_bouw_gelijk_aan_gedeelde_sjablonen_en_niet_overschrijven(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            for s in SCRIPTS:
                self.draai(ROOT / "sjablonen" / s, tmp)
            gebouwd = sorted(p.name for p in tmp.iterdir())
            gedeeld = sorted(p.name for p in UIT.iterdir() if not p.name.startswith("."))
            self.assertEqual(gebouwd, gedeeld, "sjablonen/uit/ hoort precies de huidige versies te bevatten")
            for naam in gebouwd:
                self.assertEqual(leesbare_tekst(tmp / naam), leesbare_tekst(UIT / naam),
                                 f"{naam} in sjablonen/uit/ wijkt af van wat het script nu bouwt")
                if naam.endswith(".xlsx"):
                    self.geen_excel_tabellen(tmp / naam)
                    self.geen_excel_tabellen(UIT / naam)
            tijden = {p.name: p.stat().st_mtime_ns for p in tmp.iterdir()}
            for s in SCRIPTS:
                self.assertIn("Bestaat al", self.draai(ROOT / "sjablonen" / s, tmp))
            self.assertEqual(tijden, {p.name: p.stat().st_mtime_ns for p in tmp.iterdir()})


if __name__ == "__main__":
    unittest.main()
