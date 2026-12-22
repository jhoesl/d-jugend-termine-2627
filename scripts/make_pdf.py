"""Erzeugt aus der Excel-Datei PDFs der Blätter „Ansicht“ (Terminliste) und „Kalender“.

Für jede Mannschaft entstehen vier Dateien:
  d1-terminliste.pdf, d1-terminliste-spiele.pdf, d1-kalender.pdf, d1-kalender-spiele.pdf
Die Terminliste zeigt alle Termine ab heute. Benötigt LibreOffice (soffice).
Ist LibreOffice nicht installiert, wird dieser Schritt übersprungen.
"""
import os, shutil, subprocess, tempfile, datetime as dt, warnings
from pathlib import Path
import openpyxl
from openpyxl.styles import PatternFill, Font, Border, Side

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


GRUEN_AUS = TRAINING | {"info"}            # alles andere (Spiel, Turnier, Feier …) wird farbig
TEAMFARBE = {"D1": "F4B6E8", "D2": "B9E6B9", "D3": "B7DFF5"}   # wie in der Excel-Liste
MEHRERE = "D9D2E9"                          # Spiel/Turnier mehrerer Mannschaften (Gesamtansicht), lavendel


def auswahl(xlsx, team, mit_training, ab=None):
    """Termine in der Reihenfolge des Blatts „Termine“ – so, wie „Ansicht“/„Kalender“ sie zeigen.
    Liefert Liste von (datum, art, teams)."""
    wb = openpyxl.load_workbook(xlsx, data_only=True, read_only=True)
    out = []
    for row in wb["Termine"].iter_rows(min_row=5, max_row=191, max_col=11, values_only=True):
        datum = row[0]
        if not isinstance(datum, (dt.datetime, dt.date)):
            continue
        datum = datum.date() if isinstance(datum, dt.datetime) else datum
        art = str(row[3] or "").strip().lower()
        marks = [str(row[TEAM_COL[t] - 1] or "").strip().lower() == "x" for t in TEAMS]
        info_alle = art == "info" and not any(marks)
        betrifft = any(marks) if team == "Alle" else marks[TEAMS.index(team)]
        if (ab and datum < ab) or not (betrifft or info_alle):
            continue
        if not mit_training and art in TRAINING:
            continue
        teams = [t for t, m in zip(TEAMS, marks) if m] or list(TEAMS)
        out.append((datum, art, teams))
    wb.close()
    return out


def farbe_fuer(teams, team):
    """Farbe eines Spiels: Farbe der gewählten Mannschaft, in der Gesamtansicht die der
    beteiligten Mannschaft – bei mehreren Mannschaften ein eigenes Hellblau."""
    if team != "Alle":
        return TEAMFARBE[team]
    return TEAMFARBE[teams[0]] if len(teams) == 1 else MEHRERE


def fill(farbe):
    return PatternFill(fill_type="solid", start_color=farbe, end_color=farbe)


def gruen_faerben(ws, blatt, termine, team):
    """Spiele, Turniere und Feiern fest in Mannschaftsfarbe hinterlegen
    (unabhängig von der LibreOffice-Version)."""
    if blatt == "Ansicht":
        for i, (_, art, teams) in enumerate(termine):
            if art and art not in GRUEN_AUS:
                f = fill(farbe_fuer(teams, team))
                for c in range(1, 9):
                    z = ws.cell(6 + i, c)
                    z.fill = f
                    z.font = Font(name=z.font.name, size=z.font.sz, bold=True)
    else:
        tage = {}
        for d, art, teams in termine:
            if art and art not in GRUEN_AUS:
                tage.setdefault(d, set()).update(teams if team == "Alle" else [team])
        for r in range(5, 36):
            for c0 in range(1, ws.max_column + 1, 4):
                d = ws.cell(r, c0).value
                if isinstance(d, dt.datetime) and d.date() in tage:
                    ts = sorted(tage[d.date()])
                    z = ws.cell(r, c0 + 2)
                    z.fill = fill(farbe_fuer(ts, team if team != "Alle" else "Alle"))
                    z.font = Font(name=z.font.name, size=z.font.sz, bold=True)
        legende(ws, team)


def legende(ws, team):
    """Legende im Kalender neu schreiben: Ferien, Feiertag, Wochenende und Mannschaftsfarben."""
    zeile = None
    for r in range(30, ws.max_row + 1):
        if str(ws.cell(r, 1).value or "").startswith("Legende"):
            zeile = r
            break
    if not zeile:
        return
    alt = {}
    for c in range(2, ws.max_column + 1):
        z = ws.cell(zeile, c)
        if isinstance(z.value, str) and z.value.strip():
            vor = ws.cell(zeile, c - 1)
            alt[z.value] = vor.fill.fgColor.rgb[-6:] if vor.fill and vor.fill.fill_type else None
    for c in range(2, ws.max_column + 1):
        z = ws.cell(zeile, c)
        z.value = None
        z.fill = PatternFill(fill_type=None)
        z.border = Border()
    eintraege = [(k, v) for k, v in alt.items() if not k.startswith("Spiel") and v]
    spiele = [(f"Spiel/Turnier {t}", TEAMFARBE[t]) for t in (TEAMS if team == "Alle" else [team])]
    if team == "Alle":
        spiele.append(("mehrere Mannschaften", MEHRERE))
    duenn = Side(style="thin", color="BFBFBF")
    ws.cell(zeile, 1).value = None              # je Monatsblock ein Eintrag: Farbfeld + Text
    col = 1
    for text, farbe in eintraege + spiele:
        if col + 2 > ws.max_column:
            break
        f = ws.cell(zeile, col + 1)
        f.fill = fill(farbe)
        f.border = Border(left=duenn, right=duenn, top=duenn, bottom=duenn)
        t = ws.cell(zeile, col + 2, text)
        t.font = Font(name="Arial", size=9)
        col += 4


def ohne_gruen_regel(wb):
    """Grüne Regel für Spieltage im Kalender entfernen – die Farben setzt jetzt das Skript."""
    if "Kalender" not in wb.sheetnames:
        return
    from openpyxl.formatting.formatting import ConditionalFormattingList
    ws = wb["Kalender"]
    neu = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        for r in cf.rules:
            if "COUNTIFS" not in "".join(r.formula or []):
                neu.add(str(cf.sqref), r)
    ws.conditional_formatting = neu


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
                ohne_gruen_regel(wb)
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
                    liste = auswahl(xlsx, team, mit, heute)
                    ws.print_area = f"A1:H{5 + max(len(liste), 1)}"
                    gruen_faerben(ws, blatt, liste, team)
                else:
                    ws["G2"] = team
                    ws["O2"] = modus
                    gruen_faerben(ws, blatt, auswahl(xlsx, team, mit), team)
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
