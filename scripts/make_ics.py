"""Erzeugt Kalender-Abos (ICS) und eine Startseite aus der Terminliste.

Aufruf: python scripts/make_ics.py <Ordner mit Excel-Datei> <Ausgabeordner> [Basis-URL]
Gelesen wird das Blatt „Termine“ (ab Zeile 5): A Datum, C Uhrzeit, D Art,
F Gegner/Veranstaltung, G Ort, H Bemerkung, I/J/K = „x“ für D1/D2/D3.
"""
import sys, re, subprocess, glob, hashlib, datetime as dt, html, os
from pathlib import Path
import openpyxl
import warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
from urllib.parse import quote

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
        if art_key(art) in AUSSCHLIESSEN:
            continue
        teams = [t for t in TEAMS if txt(row[TEAM_COL[t] - 1]).lower() == "x"]
        if not teams:
            continue
        termine.append(dict(datum=datum, uhrzeit=txt(row[2]), art=art, titel=txt(row[5]),
                            ort=txt(row[6]), bem=txt(row[7]), teams=teams))
    return termine


def team_text(teams):
    return "D1 / D2 / D3" if len(teams) == 3 else " + ".join(teams)


def vevent(t, feed, team, stamp):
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
    name = f"D-Jugend {team}" + ("" if mit_training else " – Spiele & Turniere")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//D-Jugend SG//Terminliste//DE",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:" + esc(name),
             f"X-WR-TIMEZONE:{TZ}", "REFRESH-INTERVAL;VALUE=DURATION:PT6H", "X-PUBLISHED-TTL:PT6H"]
    lines += VTIMEZONE
    n = 0
    for t in sorted(termine, key=lambda x: (x["datum"], x["uhrzeit"])):
        if team not in t["teams"]:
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


def startseite(ziel, basis, stand, anzahl, pdfs=()):
    from make_pdf import PDFS
    try:
        import segno
    except ImportError:
        segno = None
    farben = {"D1": "#F4B6E8", "D2": "#B9E6B9", "D3": "#B7DFF5"}
    karten = []
    for team in TEAMS:
        zeilen = []
        for datei, label in [(f"{team.lower()}.ics", "Alle Termine (mit Training)"),
                             (f"{team.lower()}-spiele.ics", "Nur Spiele &amp; Turniere")]:
            https = f"{basis}{datei}" if basis else datei
            webcal = re.sub(r"^https?://", "webcal://", https) if basis else datei
            google = "https://calendar.google.com/calendar/r?cid=" + quote(webcal, safe="") if basis else "#"
            qr = ""
            if segno and basis:
                qr = segno.make(webcal, error="m").svg_inline(scale=3, border=1)
            zeilen.append(f"""
      <div class="feed">
        <div class="qr">{qr}</div>
        <div>
          <h3>{label} <span class="n">{anzahl[datei]} Termine</span></h3>
          <a class="btn" href="{webcal}">iPhone / Outlook abonnieren</a>
          <a class="btn alt" href="{google}" target="_blank" rel="noopener">Google Kalender (Android)</a>
          <div class="url">{html.escape(https)}</div>
        </div>
      </div>""")
        links = [f'<a class="pdf" href="{team.lower()}-{e}.pdf" download>{lbl}</a>'
                 for e, _, _, lbl in PDFS if f"{team.lower()}-{e}.pdf" in pdfs]
        if links:
            zeilen.append('\n      <div class="downloads"><span>PDF zum Ausdrucken:</span>' + "".join(links) + "</div>")
        karten.append(f"""
    <section class="card">
      <h2><span class="badge" style="background:{farben[team]}">{team}</span></h2>{''.join(zeilen)}
    </section>""")
    seite = f"""<!doctype html>
<html lang="de"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Termine D-Jugend</title>
<style>
:root{{--ink:#1f2a37;--muted:#6b7280;--line:#e5e7eb;--bg:#f6f7f9;--card:#fff;--accent:#1F4E79}}
@media (prefers-color-scheme: dark){{:root:not([data-theme="light"]){{--ink:#e5e7eb;--muted:#9ca3af;--line:#374151;--bg:#111827;--card:#1f2937;--accent:#7fb3e6}}}}
body{{margin:0;background:var(--bg);color:var(--ink);font:16px/1.45 system-ui,-apple-system,Segoe UI,Roboto,Arial,sans-serif}}
main{{max-width:860px;margin:0 auto;padding:24px 16px 48px}}
h1{{margin:0 0 4px;font-size:1.6rem;color:var(--accent)}}
.stand{{display:inline-block;margin:4px 0 10px;padding:6px 12px;border-radius:8px;background:var(--card);border:1px solid var(--line)}}
.sub{{color:var(--muted);margin:0 0 20px}}
.card{{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px;margin:0 0 16px}}
.card h2{{margin:0 0 8px;font-size:1.1rem}}
.badge{{display:inline-block;padding:2px 12px;border-radius:6px;color:#1f2a37}}
.feed{{display:flex;gap:16px;align-items:center;padding:12px 0;border-top:1px solid var(--line)}}
.feed h3{{margin:0 0 8px;font-size:1rem}}
.n{{font-weight:400;color:var(--muted);font-size:.85rem;margin-left:6px}}
.qr svg{{display:block;background:#fff;border-radius:6px}}
.btn{{display:inline-block;margin:0 8px 8px 0;padding:8px 14px;border-radius:8px;background:var(--accent);color:#fff;text-decoration:none;font-weight:600;font-size:.92rem}}
.btn.alt{{background:transparent;color:var(--accent);border:1px solid var(--accent)}}
.url{{font-size:.78rem;color:var(--muted);word-break:break-all}}
.downloads{{border-top:1px solid var(--line);padding-top:12px;display:flex;flex-wrap:wrap;gap:8px;align-items:center}}
.downloads span{{color:var(--muted);font-size:.9rem;margin-right:4px}}
.pdf{{display:inline-block;padding:6px 12px;border-radius:8px;border:1px solid var(--line);color:var(--ink);text-decoration:none;font-size:.88rem}}
.pdf::before{{content:"↓ ";color:var(--accent)}}
.hint{{color:var(--muted);font-size:.9rem}}
@media (max-width:560px){{.feed{{flex-direction:column;align-items:flex-start}}}}
</style></head>
<body><main>
  <h1>Termine D-Jugend 2026/27</h1>
  <p class="stand">Letzte Änderung der Termine: <strong>{stand}</strong></p>
  <p class="sub">Kalender einmal abonnieren – neue und geänderte Termine kommen automatisch. Die PDF-Terminlisten zeigen alle Termine ab dem Tag der Erstellung.</p>
  {''.join(karten)}
  <p class="hint">Hinweis: Kalender-Apps aktualisieren Abos zeitversetzt (Google bis zu 24 Stunden). Kurzfristige Änderungen gibt es weiterhin über WhatsApp.<br>
  Am PC (Google): Kalender → „Weitere Kalender +“ → „Per URL“ → Adresse einfügen.</p>
</main></body></html>
"""
    (ziel / "index.html").write_text(seite, encoding="utf-8")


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
    for team in TEAMS:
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
    startseite(ziel, basis, stand, anzahl, pdfs)
    print("Quelle:", os.path.basename(xlsx))
    print("Ausgabe:", ziel)


if __name__ == "__main__":
    main()
