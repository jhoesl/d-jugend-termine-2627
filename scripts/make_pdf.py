"""Erzeugt aus der Excel-Datei PDFs der Blätter „Ansicht“ (Terminliste) und „Kalender“.

Für jede Mannschaft entstehen vier Dateien:
  d1-terminliste.pdf, d1-terminliste-spiele.pdf, d1-kalender.pdf, d1-kalender-spiele.pdf
Die Terminliste zeigt alle Termine ab heute. Benötigt LibreOffice (soffice).
Ist LibreOffice nicht installiert, wird dieser Schritt übersprungen.
"""
import os, shutil, subprocess, tempfile, datetime as dt, warnings
from pathlib import Path
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.formatting.rule import FormulaRule

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

TEAMS = ["D1", "D2", "D3"]
TEAM_COL = {"D1": 9, "D2": 10, "D3": 11}
TRAINING = {"training", "hallentraining"}

PDFS = [  # (Dateiname-Endung, Blatt, mit Training, Beschriftung)
    ("terminliste", "Ansicht", True, "Terminliste"),
    ("terminliste-spiele", "Ansicht", False, "Terminliste ohne Training"),
    ("kalender", "Kalender", True, "Kalender Dez–Jul"),
    ("kalender-spiele", "Kalender", False, "Kalender ohne Training"),
]


def finde_soffice():
    if os.environ.get("SOFFICE_CMD"):
        return os.environ["SOFFICE_CMD"].split()
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return [p]
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return [p]
    return None


def zeilen_ansicht(xlsx, team, mit_training, heute):
    """Zählt die Zeilen, die das Blatt „Ansicht“ anzeigen wird (für den Druckbereich)."""
    wb = openpyxl.load_workbook(xlsx, data_only=True, read_only=True)
    n = 0
    for row in wb["Termine"].iter_rows(min_row=5, max_row=191, max_col=11, values_only=True):
        datum = row[0]
        if not isinstance(datum, (dt.datetime, dt.date)):
            continue
        datum = datum.date() if isinstance(datum, dt.datetime) else datum
        art = str(row[3] or "").strip().lower()
        marks = [str(row[TEAM_COL[t] - 1] or "").strip().lower() == "x" for t in TEAMS]
        info_alle = art == "info" and not any(marks)
        betrifft = any(marks) if team == "Alle" else marks[TEAMS.index(team)]
        if datum < heute or not (betrifft or info_alle):
            continue
        if not mit_training and str(row[3] or "").strip().lower() in TRAINING:
            continue
        n += 1
    wb.close()
    return n


def erzeuge_pdfs(xlsx, ziel, heute=None, stand=None):
    soffice = finde_soffice()
    if not soffice:
        print("PDF: LibreOffice nicht gefunden – PDFs werden übersprungen.")
        return []
    heute = heute or dt.date.today()
    ziel = Path(ziel)
    erstellt = []
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        dateien = []
        for team in TEAMS + ["Alle"]:
            for endung, blatt, mit, _ in PDFS:
                wb = openpyxl.load_workbook(xlsx)
                if "Trainingsübersicht" in wb.sheetnames:      # wird von nichts referenziert
                    del wb["Trainingsübersicht"]
                for ws in wb.worksheets:
                    ws.sheet_view.tabSelected = ws.title == blatt
                    if ws.title != blatt:
                        # Leerer Druckbereich: LibreOffice lässt leere Seiten weg,
                        # die Blätter bleiben für die Formeln erhalten
                        ws.print_area = "AZ900:AZ900"
                        ws.print_title_rows = None
                # Info-Zeilen ohne „x“ gelten für alle Mannschaften
                T = wb["Termine"]
                for r in range(5, 192):
                    if str(T.cell(r, 4).value or "").strip().lower() == "info" and \
                       not any(str(T.cell(r, c).value or "").strip().lower() == "x" for c in (9, 10, 11)):
                        for c in (9, 10, 11):
                            T.cell(r, c).value = "x"
                # Spiele, Turniere und Feiern in der Terminliste grün hinterlegen
                gruen = PatternFill(fill_type="solid", start_color="C6EFCE", end_color="C6EFCE")
                A = wb["Ansicht"]
                rahmen = None
                for cf in A.conditional_formatting:
                    for r in cf.rules:
                        r.priority += 1                  # neue Regel soll zuerst greifen
                        if r.dxf is not None and r.dxf.border is not None and rahmen is None:
                            rahmen = r.dxf.border
                regel = FormulaRule(
                    formula=['AND($A6<>"",$D6<>"",$D6<>"Info",$D6<>"Training",$D6<>"Hallentraining")'],
                    fill=gruen, font=Font(bold=True), border=rahmen)
                regel.priority = 1
                A.conditional_formatting.add("A6:H193", regel)
                if stand:   # „Stand“ in den PDFs = letzte Änderung der Terminliste
                    wb["Termine"]["K1"] = dt.datetime.combine(stand, dt.time())
                wb.active = wb.sheetnames.index(blatt)
                ws = wb[blatt]
                modus = "mit Training" if mit else "ohne Training"
                if blatt == "Ansicht":
                    ws["C3"] = team
                    ws["E3"] = "=TODAY()"
                    ws["G3"] = None            # kein Enddatum: alle kommenden Termine
                    ws["H3"] = modus
                    n = zeilen_ansicht(xlsx, team, mit, heute)
                    ws.print_area = f"A1:H{5 + max(n, 1)}"
                else:
                    ws["G2"] = team
                    ws["O2"] = modus
                name = f"{team.lower()}-{endung}"
                pfad = tmp / f"{name}.xlsx"
                wb.save(pfad)
                dateien.append(pfad)
        profil = (tmp / "lo_profil").resolve().as_uri()
        cmd = soffice + [f"-env:UserInstallation={profil}", "--headless", "--calc",
                         "--convert-to", "pdf", "--outdir", str(tmp)] + [str(p) for p in dateien]
        subprocess.run(cmd, check=False, timeout=600,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        for p in dateien:
            pdf = p.with_suffix(".pdf")
            if pdf.exists():
                shutil.copy(pdf, ziel / pdf.name)
                erstellt.append(pdf.name)
            else:
                print("PDF fehlt:", pdf.name)
    print(f"PDF: {len(erstellt)} Dateien erstellt")
    return erstellt
