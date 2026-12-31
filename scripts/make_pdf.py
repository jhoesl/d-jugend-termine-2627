"""Erzeugt aus der Excel-Datei PDFs der Blätter „Ansicht“ (Terminliste) und „Kalender“.

Für jede Mannschaft entstehen vier Dateien:
  d1-terminliste.pdf, d1-terminliste-spiele.pdf, d1-kalender.pdf, d1-kalender-spiele.pdf
Die Terminliste zeigt alle Termine ab heute. Benötigt LibreOffice (soffice).
Ist LibreOffice nicht installiert, wird dieser Schritt übersprungen.
"""
import os, re, shutil, subprocess, tempfile, datetime as dt, warnings
from copy import copy
from pathlib import Path
import openpyxl
import openpyxl.utils
from openpyxl.styles import PatternFill, Font, Border, Side

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

TEAMS = ["D1", "D2", "D3"]
TEAM_COL = {"D1": 9, "D2": 10, "D3": 11}
TRAINING = {"training", "hallentraining"}
LETZTE = 400                     # letzte Terminzeile im Blatt „Termine“ (Platz für ca. 395 Termine)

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
    for row in wb["Termine"].iter_rows(min_row=5, max_row=LETZTE, max_col=11, values_only=True):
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


# ---------- Gesamtansicht: mehrere Mannschaften getrennt darstellen ----------
WOCHENTAG = ["Mo", "Di", "Mi", "Do", "Fr", "Sa", "So"]


def _t(v):
    return "" if v is None else str(v).strip()


def team_text(teams):
    return "D1 / D2 / D3" if len(teams) == 3 else " + ".join(teams)


def daten(xlsx):
    """Alle Zeilen des Blatts „Termine“ als Liste von dicts (Reihenfolge wie im Blatt)."""
    wb = openpyxl.load_workbook(xlsx, data_only=True, read_only=True)
    out = []
    for row in wb["Termine"].iter_rows(min_row=5, max_row=LETZTE, max_col=11, values_only=True):
        d = row[0]
        if not isinstance(d, (dt.datetime, dt.date)):
            continue
        d = d.date() if isinstance(d, dt.datetime) else d
        art = _t(row[3])
        marks = [_t(row[TEAM_COL[t] - 1]).lower() == "x" for t in TEAMS]
        teams = [t for t, m in zip(TEAMS, marks) if m]
        if not teams and art.lower() == "info":
            teams = list(TEAMS)
        if not teams:
            continue
        out.append(dict(datum=d, uhrzeit=_t(row[2]), art=art, titel=_t(row[5]), ort=_t(row[6]),
                        bem=_t(row[7]), teams=teams))
    wb.close()
    return out


def ist_farbig(z):
    return z["art"].lower() not in GRUEN_AUS


def kal_text(z, mit_team=True):
    """Text wie die Hilfsspalte R im Blatt „Termine“."""
    u = z["uhrzeit"]
    start = (u.split("-")[0].strip() + " ") if u else ""
    if z["art"].lower() in TRAINING:
        body = "Training " + z["ort"]
    else:
        body = (z["titel"] or z["art"]) + (f" ({z['ort']})" if z["ort"] and z["ort"] != z["titel"] else "")
    team = (" – " + team_text(z["teams"])) if mit_team else ""
    return " ".join((start + body + team).split())


def ansicht_gesamt(ws, zeilen, heute, mit):
    """Terminliste „Alle“: Spiele mehrerer Mannschaften als eigene Zeile je Mannschaft."""
    vorlage = [copy(ws.cell(6, c)._style) for c in range(1, 9)]
    liste = []
    for z in zeilen:
        if z["datum"] < heute or (not mit and z["art"].lower() in TRAINING):
            continue
        if ist_farbig(z) and len(z["teams"]) > 1:
            liste += [(z, [t]) for t in z["teams"]]
        else:
            liste.append((z, z["teams"]))
    for r in range(6, LETZTE + 2):
        for c in range(1, 9):
            ws.cell(r, c).value = None
    for i, (z, teams) in enumerate(liste):
        r = 6 + i
        werte = [dt.datetime.combine(z["datum"], dt.time()), WOCHENTAG[z["datum"].weekday()], z["uhrzeit"],
                 z["art"], team_text(teams), z["titel"], z["ort"], z["bem"]]
        for c, v in enumerate(werte, start=1):
            zelle = ws.cell(r, c)
            zelle._style = copy(vorlage[c - 1])
            zelle.value = v
        if ist_farbig(z):
            f = fill(TEAMFARBE[teams[0]] if len(teams) == 1 else MEHRERE)
            for c in range(1, 9):
                zelle = ws.cell(r, c)
                zelle.fill = f
                zelle.font = Font(name=zelle.font.name, size=zelle.font.sz, bold=True)
    ws.print_area = f"A1:H{5 + max(len(liste), 1)}"


def kalender_gesamt(ws, zeilen, mit):
    """Kalender „Alle“: Zellen fest beschreiben; spielen an einem Tag zwei Mannschaften,
    wird das Feld in zwei Hälften geteilt – links die eine, rechts die andere Mannschaft."""
    duenn = Side(style="thin", color="BFBFBF")
    rahmen = Border(left=duenn, right=duenn, top=duenn, bottom=duenn)
    tage = {}
    for z in zeilen:
        if not mit and z["art"].lower() in TRAINING:
            continue
        tage.setdefault(z["datum"], []).append(z)
    for c0 in range(1, ws.max_column + 1, 4):
        e_col, k_col = c0 + 2, c0 + 3
        el = openpyxl.utils.get_column_letter(e_col)
        kl = openpyxl.utils.get_column_letter(k_col)
        breite = (ws.column_dimensions[el].width or 25) + (ws.column_dimensions[kl].width or 3.2)
        ws.column_dimensions[el].width = breite / 2
        ws.column_dimensions[kl].width = breite / 2
        for r in range(5, 36):
            dz = ws.cell(r, c0).value
            if not isinstance(dz, dt.datetime):
                continue
            d = dz.date()
            ez, kz = ws.cell(r, e_col), ws.cell(r, k_col)
            # Feiertag aus der vorhandenen Formel übernehmen, KW in die Wochentagszelle
            m = re.match(r'^="([^"]+)"&', str(ez.value or ""))
            feiertag = m.group(1) if m else ""
            if d.weekday() == 0:
                wz = ws.cell(r, c0 + 1)
                wz.value = f"Mo\n{d.isocalendar()[1]}"
                wz.alignment = copy(wz.alignment).__class__(horizontal="center", vertical="center", wrap_text=True)
                wz.font = Font(name=wz.font.name or "Arial", size=7)
            stil = copy(ez._style)
            ez.value = kz.value = None
            evs = tage.get(d, [])
            spiel_teams = sorted({t for z in evs if ist_farbig(z) for t in z["teams"]})
            klein = Font(name="Arial", size=7, bold=bool(spiel_teams))
            ausr = copy(ez.alignment).__class__(wrap_text=True, vertical="center")
            if len(spiel_teams) == 2:
                for zelle, t in ((ez, spiel_teams[0]), (kz, spiel_teams[1])):
                    eigene = [kal_text(z, False) for z in evs if t in z["teams"]]
                    txt = "\n".join(([feiertag] if feiertag and zelle is ez else []) + eigene[:2]
                                    + ([f"(+{len(eigene) - 2})"] if len(eigene) > 2 else []))
                    zelle._style = copy(stil)
                    zelle.value = txt
                    zelle.fill = fill(TEAMFARBE[t])
                    zelle.font = klein
                    zelle.alignment = ausr
                    zelle.border = rahmen
            else:
                texte = [kal_text(z) for z in evs]
                txt = "\n".join(([feiertag] if feiertag else []) + texte[:2]
                                + ([f"(+{len(texte) - 2})"] if len(texte) > 2 else []))
                ws.merge_cells(start_row=r, start_column=e_col, end_row=r, end_column=k_col)
                ez._style = copy(stil)
                ez.value = txt
                ez.font = Font(name="Arial", size=8, bold=bool(spiel_teams))
                ez.alignment = ausr
                if spiel_teams:
                    ez.fill = fill(TEAMFARBE[spiel_teams[0]] if len(spiel_teams) == 1 else MEHRERE)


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
                for r in range(5, LETZTE + 1):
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
                    if team == "Alle":
                        ansicht_gesamt(ws, daten(xlsx), heute, mit)
                    else:
                        liste = auswahl(xlsx, team, mit, heute)
                        ws.print_area = f"A1:H{5 + max(len(liste), 1)}"
                        gruen_faerben(ws, blatt, liste, team)
                else:
                    ws["G2"] = team
                    ws["O2"] = modus
                    if team == "Alle":
                        kalender_gesamt(ws, daten(xlsx), mit)
                        legende(ws, team)
                    else:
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
