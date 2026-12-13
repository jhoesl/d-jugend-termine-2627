"""Erzeugt Kalender-Abos (ICS) und eine Startseite aus der Terminliste.

Aufruf: python scripts/make_ics.py <Ordner mit Excel-Datei> <Ausgabeordner> [Basis-URL]
Gelesen wird das Blatt „Termine“ (ab Zeile 5): A Datum, C Uhrzeit, D Art,
F Gegner/Veranstaltung, G Ort, H Bemerkung, I/J/K = „x“ für D1/D2/D3.
"""
import sys, re, subprocess, glob, hashlib, datetime as dt, os
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))   # make_pdf / make_site finden
import openpyxl
import warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

TEAMS = ["D1", "D2", "D3"]
TEAM_COL = {"D1": 9, "D2": 10, "D3": 11}
AUSSCHLIESSEN = {"info"}                 # Ferien-/Infozeilen kommen nicht ins Abo
TRAINING = {"training", "hallentraining"}
DAUER_MIN = {"training": 90, "hallentraining": 90, "spiel": 90, "freundschaftsspiel": 90,
             "turnier": 240, "hallenturnier": 240, "feier": 180, "trainingslager": 180}
TZ = "Europe/Berlin"
VTIMEZONE = """BEGIN:VTIMEZONE
TZID:Europe/Berlin
BEGIN:DAYLIGHT
TZOFFSETFROM:+0100
TZOFFSETTO:+0200
TZNAME:CEST
DTSTART:19700329T020000
RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU
END:DAYLIGHT
BEGIN:STANDARD
TZOFFSETFROM:+0200
TZOFFSETTO:+0100
TZNAME:CET
DTSTART:19701025T030000
RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU
END:STANDARD
END:VTIMEZONE""".split("\n")


def txt(v):
    return "" if v is None else str(v).strip()


def esc(s):
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def fold(line):
    b = line.encode("utf-8")
    if len(b) <= 75:
        return [line]
    out, cur = [], ""
    for ch in line:
        limit = 75 if not out else 74
        if len((cur + ch).encode("utf-8")) > limit:
            out.append(cur); cur = ch
        else:
            cur += ch
    out.append(cur)
    return [out[0]] + [" " + p for p in out[1:]]


def art_key(art):
    a = art.lower()
    for k in DAUER_MIN:
        if a.startswith(k):
            return k
    return a


def parse_zeit(datum, uhrzeit, art):
    """Liefert (start, ende) als datetime oder None für ganztägig."""
    u = uhrzeit.replace("–", "-").replace("—", "-")
    zeiten = re.findall(r"(\d{1,2})[:.](\d{2})", u)
    if not zeiten or u.lower().startswith("bis"):
        return None
    h, m = map(int, zeiten[0])
    start = dt.datetime.combine(datum, dt.time(h, m))
    if len(zeiten) >= 2:
        h2, m2 = map(int, zeiten[1])
        ende = dt.datetime.combine(datum, dt.time(h2, m2))
        if ende <= start:
            ende += dt.timedelta(days=1)
    else:
        ende = start + dt.timedelta(minutes=DAUER_MIN.get(art_key(art), 120))
    return start, ende


def lese_termine(xlsx):
    wb = openpyxl.load_workbook(xlsx, data_only=True, read_only=True)
    ws = wb["Termine"]
    termine = []
    for row in ws.iter_rows(min_row=5, max_col=11, values_only=True):
        datum = row[0]
        if not isinstance(datum, (dt.datetime, dt.date)):
            continue
        datum = datum.date() if isinstance(datum, dt.datetime) else datum
        art = txt(row[3])
        teams = [t for t in TEAMS if txt(row[TEAM_COL[t] - 1]).lower() == "x"]
        if not teams and art_key(art) == "info":
            teams = list(TEAMS)           # Info ohne „x“ gilt für alle Mannschaften
        if not teams:
            continue
        termine.append(dict(datum=datum, uhrzeit=txt(row[2]), art=art, titel=txt(row[5]),
                            ort=txt(row[6]), bem=txt(row[7]), teams=teams))
    return termine


def team_text(teams):
    return "D1 / D2 / D3" if len(teams) == 3 else " + ".join(teams)


def vevent(t, feed, team, stamp):
    if team == "Alle":
        team = team_text(t["teams"])      # im Gesamt-Abo steht vorn, wen es betrifft
    ak = art_key(t["art"])
    if ak in TRAINING:
        summary = f"{team} Training"
    elif ak == "trainingslager":
        summary = f"{team} Trainingslager"
    else:
        summary = f"{team} {t['art']}" + (f": {t['titel']}" if t["titel"] else "")
    desc = [f"Mannschaft(en): {team_text(t['teams'])}"]
    if t["uhrzeit"]:
        desc.append(f"Uhrzeit laut Plan: {t['uhrzeit']}")
    if t["bem"]:
        desc.append(t["bem"])
    key = "|".join([feed, t["datum"].isoformat(), t["art"], t["titel"], t["ort"], ",".join(t["teams"])])
    uid = hashlib.sha1(key.encode("utf-8")).hexdigest()[:20] + "@d-jugend-termine"
    lines = ["BEGIN:VEVENT", f"UID:{uid}", f"DTSTAMP:{stamp}"]
    z = parse_zeit(t["datum"], t["uhrzeit"], t["art"])
    if z:
        s, e = z
        lines += [f"DTSTART;TZID={TZ}:{s:%Y%m%dT%H%M%S}", f"DTEND;TZID={TZ}:{e:%Y%m%dT%H%M%S}"]
    else:
        lines += [f"DTSTART;VALUE=DATE:{t['datum']:%Y%m%d}",
                  f"DTEND;VALUE=DATE:{t['datum'] + dt.timedelta(days=1):%Y%m%d}",
                  "TRANSP:TRANSPARENT"]
    lines.append("SUMMARY:" + esc(summary))
    if t["ort"]:
        lines.append("LOCATION:" + esc(t["ort"]))
    lines.append("DESCRIPTION:" + esc("\n".join(desc)))
    lines.append("END:VEVENT")
    return lines


def schreibe_feed(termine, team, mit_training, pfad, stamp):
    feed = f"{team}-{'alle' if mit_training else 'spiele'}"
    name = ("D-Jugend alle Mannschaften" if team == "Alle" else f"D-Jugend {team}") + \
        ("" if mit_training else " – Spiele & Turniere")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//D-Jugend SG//Terminliste//DE",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:" + esc(name),
             f"X-WR-TIMEZONE:{TZ}", "REFRESH-INTERVAL;VALUE=DURATION:PT6H", "X-PUBLISHED-TTL:PT6H"]
    lines += VTIMEZONE
    n = 0
    for t in sorted(termine, key=lambda x: (x["datum"], x["uhrzeit"])):
        if team != "Alle" and team not in t["teams"]:
            continue
        if art_key(t["art"]) in AUSSCHLIESSEN:
            continue
        if not mit_training and art_key(t["art"]) in TRAINING:
            continue
        lines += vevent(t, feed, team, stamp); n += 1
    lines.append("END:VCALENDAR")
    out = []
    for l in lines:
        out += fold(l)
    pfad.write_bytes(("\r\n".join(out) + "\r\n").encode("utf-8"))
    return n


def letzte_aenderung(xlsx):
    """Zeitpunkt der letzten Änderung der Excel-Datei: Git-Commit, sonst Dateidatum."""
    try:
        from zoneinfo import ZoneInfo
        tz = ZoneInfo(TZ)
    except Exception:            # Windows ohne Paket „tzdata“
        tz = None
    try:
        out = subprocess.run(["git", "log", "-1", "--format=%cI", "--", os.path.basename(xlsx)],
                             cwd=os.path.dirname(os.path.abspath(xlsx)), capture_output=True,
                             text=True, timeout=20).stdout.strip()
        if out:
            t = dt.datetime.fromisoformat(out)
            return t.astimezone(tz) if tz else t
    except Exception:
        pass
    t = dt.datetime.fromtimestamp(os.path.getmtime(xlsx), dt.timezone.utc)
    return t.astimezone(tz) if tz else t.astimezone()


def main():
    # Ohne Parameter (z. B. „Run“ in PyCharm): Ordner relativ zum Projekt verwenden
    projekt = Path(__file__).resolve().parent.parent
    quelle = Path(sys.argv[1]) if len(sys.argv) > 1 else projekt / "termine"
    ziel = Path(sys.argv[2]) if len(sys.argv) > 2 else projekt / "ausgabe"
    basis = sys.argv[3] if len(sys.argv) > 3 else ""
    if basis and not basis.endswith("/"):
        basis += "/"
    dateien = [p for p in glob.glob(str(quelle / "*.xlsx")) if not os.path.basename(p).startswith("~$")]
    if not dateien:
        sys.exit("Keine Excel-Datei gefunden in " + str(quelle))
    xlsx = max(dateien, key=os.path.getmtime)
    termine = lese_termine(xlsx)
    ziel.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    anzahl = {}
    for team in TEAMS + ["Alle"]:
        for mit, datei in [(True, f"{team.lower()}.ics"), (False, f"{team.lower()}-spiele.ics")]:
            anzahl[datei] = schreibe_feed(termine, team, mit, ziel / datei, stamp)
            print(f"{datei}: {anzahl[datei]} Termine")
    try:
        from zoneinfo import ZoneInfo
        jetzt = dt.datetime.now(ZoneInfo(TZ))
    except Exception:            # Windows ohne Paket „tzdata“: lokale Uhrzeit des PCs
        jetzt = dt.datetime.now()
    geaendert = letzte_aenderung(xlsx)
    stand = geaendert.strftime("%d.%m.%Y, %H:%M Uhr")
    print("Letzte Änderung:", stand)
    try:
        from make_pdf import erzeuge_pdfs
        pdfs = erzeuge_pdfs(xlsx, ziel, jetzt.date(), geaendert.date())
    except Exception as e:      # PDFs sind ein Zusatz – Abos trotzdem veröffentlichen
        print("PDF-Erzeugung fehlgeschlagen:", e)
        pdfs = []
    from make_site import baue_seiten
    baue_seiten(ziel, basis, stand, anzahl, pdfs, termine, jetzt.date(), projekt / "assets")
    print("Quelle:", os.path.basename(xlsx))
    print("Ausgabe:", ziel)


if __name__ == "__main__":
    main()
