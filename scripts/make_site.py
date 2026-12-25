"""Baut die Webseiten: Übersicht, je eine Seite pro Mannschaft (d1/, d2/, d3/)
und eine Seite „Nächste Termine“ für alle Mannschaften."""
import re, html, shutil, datetime as dt
from pathlib import Path
from urllib.parse import quote

TEAMS = ["D1", "D2", "D3"]
TEAMFARBE = {"D1": "#F4B6E8", "D2": "#B9E6B9", "D3": "#B7DFF5"}   # wie in der Excel-Liste
TRAINING = {"training", "hallentraining"}
WOCHENTAG = ["Mo", "Di", "Mi", "Do", "Fr", "Sa", "So"]
MONAT = ["Jan", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]
MONATSNAME = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August",
              "September", "Oktober", "November", "Dezember"]

PDF_ICON = ('<svg class="pdfico" viewBox="0 0 40 48" aria-hidden="true">'
            '<path d="M4 2h22l10 10v32a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2z" fill="#fff" stroke="currentColor" stroke-width="2.5"/>'
            '<path d="M26 2v10h10" fill="none" stroke="currentColor" stroke-width="2.5"/>'
            '<rect x="0" y="24" width="30" height="14" rx="3" fill="currentColor"/>'
            '<text x="15" y="34.5" text-anchor="middle" font-family="Arial,sans-serif" font-size="10" font-weight="700" fill="#fff">PDF</text>'
            '</svg>')

CSS = """
:root{--purple:#7E4892;--red:#D7373A;--blue:#2A69B0;--ink:#1f2328;--muted:#5d636d;--line:#e2e4e8;
--bg:#f4f5f7;--card:#fff;--soft:#eef0f3;--hl:#3A3F47;--on-hl:#fff;--accent:#3A3F47}
:root[data-theme="dark"]{--ink:#e8eaed;--muted:#a3a8b0;--line:#3a3e46;
--bg:#15171b;--card:#202329;--soft:#2a2e35;--hl:#C9CDD3;--on-hl:#1f2328;--accent:#d3d7dc;color-scheme:dark}
*{box-sizing:border-box}
[hidden]{display:none !important}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,Arial,sans-serif}
a{color:var(--accent);text-underline-offset:2px}
header{background:var(--card);border-bottom:1px solid var(--line)}
.top{max-width:900px;margin:0 auto;padding:14px 16px;display:flex;gap:18px;align-items:center}
.top img.gruppe{width:84px;height:84px;border-radius:16px;object-fit:cover;flex:none;box-shadow:0 1px 4px rgba(0,0,0,.18)}
.top h1{margin:0;font-size:1.45rem;line-height:1.2}
.top h1 small{display:block;font-size:.85rem;font-weight:500;color:var(--muted);margin-top:2px}
.theme{margin-left:auto;flex:none;font:inherit;font-size:.88rem;font-weight:600;padding:7px 12px;border-radius:999px;
border:1px solid var(--line);background:var(--card);color:var(--ink);cursor:pointer;display:flex;gap:6px;align-items:center}
.theme:hover{border-color:var(--hl)}
.theme svg{width:16px;height:16px}
.tricolor{height:4px;background:linear-gradient(90deg,var(--purple) 0 33.3%,var(--red) 33.3% 66.6%,var(--blue) 66.6%)}
main{max-width:900px;margin:0 auto;padding:18px 16px 48px}
.nav{display:flex;flex-wrap:wrap;gap:8px;margin:0 0 14px}
.nav a{padding:6px 14px;border-radius:999px;border:1px solid var(--line);background:var(--card);color:var(--ink);text-decoration:none;font-weight:600;font-size:.92rem}
.nav a.on{background:var(--hl);border-color:var(--hl);color:var(--on-hl)}
.nav a .dot{display:inline-block;width:10px;height:10px;border-radius:50%;margin-right:6px;vertical-align:0}
.abohinweis{margin:-6px 0 16px;font-size:.95rem;color:var(--muted)}
.abohinweis a{font-weight:600;white-space:nowrap}
.stand{display:inline-block;margin:0 0 16px;padding:6px 12px;border-radius:8px;background:var(--card);border:1px solid var(--line);font-size:.95rem}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px;margin:0 0 16px}
.card h2{margin:0 0 4px;font-size:1.1rem}
.card .lead{margin:0 0 6px;color:var(--muted);font-size:.92rem}
.badge{display:inline-block;padding:1px 10px;border-radius:6px;color:#1f2430;font-weight:700;font-size:.9rem}
.feed{display:flex;gap:16px;align-items:center;padding:12px 0;border-top:1px solid var(--line)}
.feed h3{margin:0 0 8px;font-size:1rem}
.n{font-weight:400;color:var(--muted);font-size:.85rem;margin-left:6px}
.qr svg{display:block;background:#fff;border-radius:6px}
.btn{display:inline-block;margin:0 8px 8px 0;padding:8px 14px;border-radius:8px;background:var(--hl);color:var(--on-hl);text-decoration:none;font-weight:600;font-size:.92rem}
.btn.alt{background:transparent;color:var(--blue);border:1px solid var(--blue)}
:root[data-theme="dark"] .btn.alt{color:#8fb8ea;border-color:#8fb8ea}
.ics{font-size:.88rem;margin:2px 0 6px;padding:8px 10px;border-radius:8px;background:var(--soft)}
.hint2{font-size:.8rem;color:var(--muted);margin-top:3px}
.copy{font:inherit;font-size:.85rem;background:none;border:0;padding:0;color:var(--accent);text-decoration:underline;cursor:pointer}
.url{font-size:.78rem;color:var(--muted);word-break:break-all}
.pdfs{display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:10px;margin-top:10px}
.pdf{display:flex;gap:10px;align-items:center;padding:10px 12px;border:1px solid var(--line);border-radius:10px;text-decoration:none;color:var(--ink);background:var(--soft)}
.pdf:hover{border-color:var(--red)}
.pdf b{display:block;font-size:.95rem}
.pdf span{font-size:.8rem;color:var(--muted)}
.pdfico{width:30px;height:36px;flex:none;color:var(--red)}
.zeitwahl{display:flex;align-items:center;gap:8px;font-size:.9rem;font-weight:600;margin:6px 0 2px}
.zeitwahl select{font:inherit;font-weight:500;padding:6px 10px;border-radius:8px;border:1px solid var(--line);background:var(--card);color:var(--ink);cursor:pointer}
.filter{display:flex;gap:6px;flex-wrap:wrap;margin:8px 0 4px}
.filter button{font:inherit;font-size:.88rem;padding:5px 12px;border-radius:999px;border:1px solid var(--line);background:var(--card);color:var(--ink);cursor:pointer}
.filter button.on{background:var(--blue);border-color:var(--blue);color:#fff}
.woche{margin:14px 0 4px;font-size:.82rem;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:.04em}
.ev{display:flex;gap:12px;padding:9px 0;border-top:1px solid var(--line)}
.date{flex:none;width:58px;text-align:center;border-radius:8px;background:var(--soft);padding:4px 0;line-height:1.15}
.date b{display:block;font-size:1.15rem}
.date span{font-size:.75rem;color:var(--muted)}
.ev .t{font-weight:600}
.ev .meta{font-size:.88rem;color:var(--muted)}
.ev .tags{margin-top:3px}
.tag{display:inline-block;font-size:.75rem;padding:0 7px;border-radius:5px;margin-right:4px;color:#1f2430;font-weight:600}
.typ{display:inline-block;font-size:.72rem;padding:0 7px;border-radius:5px;margin-left:6px;vertical-align:1px;background:#fde3e3;color:#9b1c1f;font-weight:700}
.ev.train .t{font-weight:500}
.ev.info{background:var(--soft);border-radius:10px;padding:9px 8px;border-top-color:transparent;margin:4px 0}
.ev.info .t{font-weight:600}
.ev.info .date{background:var(--card)}
.ev.spiel{border-radius:10px;padding:9px 8px;border-top-color:transparent;margin:4px 0;color:#1f2328}
.ev.spiel .date{background:rgba(255,255,255,.75)}
.ev.spiel .date span,.ev.spiel .meta{color:#3a3f47}
.ev.spiel .typ{background:rgba(255,255,255,.8);color:#1f2328}
.ev.spiel .tag{box-shadow:0 0 0 1px rgba(0,0,0,.15)}
.leer{color:var(--muted);padding:10px 0}
.tiles{margin:0 0 8px;display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:12px}
.tile{display:block;background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px;text-decoration:none;color:var(--ink)}
.tile:hover{border-color:var(--hl)}
.tile .tbild{float:right;width:64px;height:64px;border-radius:12px;object-fit:cover;margin:0 0 6px 10px}
.tile h2{margin:0 0 8px;font-size:1.15rem}
.tile .next{font-size:.9rem;color:var(--muted)}
.tile .go{display:inline-block;margin-top:10px;font-weight:600;color:var(--accent)}
.hint{color:var(--muted);font-size:.88rem}
@media (max-width:560px){.qr{display:none}.feed{flex-direction:column;align-items:flex-start}.top img.gruppe{width:60px;height:60px;border-radius:12px}.theme span{display:none}.theme{padding:8px}.top{gap:12px}.top h1{font-size:1.2rem}}
"""

JS = r"""
(function(){
  var liste=document.getElementById('liste'); if(!liste) return;
  var heute=new Date(); heute.setHours(0,0,0,0);
  function iso(d){return d.getFullYear()+'-'+('0'+(d.getMonth()+1)).slice(-2)+'-'+('0'+d.getDate()).slice(-2);}
  function plus(t){return new Date(heute.getTime()+t*86400000);}
  var stTeam='Alle', stModus='alle', stZeit='4w';
  var sel=document.getElementById('zeitraum'), info=document.getElementById('zeittext');
  function bereich(){
    var m;
    if((m=/^(\d+)w$/.exec(stZeit))) return [iso(heute), iso(plus(m[1]*7-1)), 'Die kommenden '+m[1]+' Wochen'];
    if(stZeit==='alle') return [iso(heute), '9999-12-31', 'Alle kommenden Termine'];
    if(stZeit==='saison') return ['0000-01-01', '9999-12-31', 'Gesamte Saison'];
    if((m=/^m(\d{4})-(\d{2})$/.exec(stZeit))){
      var j=+m[1], mo=+m[2], letzter=new Date(j, mo, 0).getDate();
      return [m[1]+'-'+m[2]+'-01', m[1]+'-'+m[2]+'-'+('0'+letzter).slice(-2), sel.options[sel.selectedIndex].text];
    }
    return [iso(heute), iso(plus(27)), 'Die kommenden 4 Wochen'];
  }
  function zeigen(){
    var r=bereich(), h=r[0], b=r[1], sichtbar=0;
    if(info) info.textContent=r[2];
    liste.querySelectorAll('.ev').forEach(function(e){
      var ok=e.dataset.d>=h && e.dataset.d<=b;
      if(stModus==='spiele' && e.classList.contains('train')) ok=false;
      if(stTeam!=='Alle' && e.dataset.teams.split(' ').indexOf(stTeam)<0) ok=false;
      e.hidden=!ok; if(ok) sichtbar++;
    });
    liste.querySelectorAll('.wo').forEach(function(w){
      w.hidden=!w.querySelector('.ev:not([hidden])');
    });
    document.getElementById('leer').hidden=sichtbar>0;
  }
  document.querySelectorAll('.filter button').forEach(function(btn){
    btn.addEventListener('click',function(){
      var grp=btn.parentNode;
      grp.querySelectorAll('button').forEach(function(x){x.classList.remove('on');});
      btn.classList.add('on');
      if(btn.dataset.team) stTeam=btn.dataset.team;
      if(btn.dataset.modus) stModus=btn.dataset.modus;
      zeigen();
    });
  });
  if(sel){ sel.value='4w'; sel.addEventListener('change',function(){ stZeit=sel.value; zeigen(); }); }
  zeigen();
})();
"""


def e(s):
    return html.escape(str(s), quote=True)


def kopf(titel, untertitel, stand, pfad_root, aktiv, bild="gruppe-alle.jpg"):
    nav = [f'<a href="{pfad_root}index.html"{" class=on" if aktiv == "start" else ""}>Übersicht</a>']
    for t in TEAMS:
        nav.append(f'<a href="{pfad_root}{t.lower()}/"{" class=on" if aktiv == t else ""}>'
                   f'<span class="dot" style="background:{TEAMFARBE[t]}"></span>{t}</a>')
    return f"""<!doctype html>
<html lang="de" data-theme="light"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{e(titel)}</title>
<link rel="icon" href="{pfad_root}assets/favicon.png">
<script>
(function(){{var t='light';try{{t=localStorage.getItem('theme')||'light';}}catch(e){{}}
document.documentElement.setAttribute('data-theme',t);}})();
document.addEventListener('DOMContentLoaded',function(){{
  document.querySelectorAll('.copy').forEach(function(c){{
    c.addEventListener('click',function(){{
      var u=c.dataset.url, ok=function(){{c.textContent='Kopiert ✓';setTimeout(function(){{c.textContent='Adresse kopieren';}},2000);}};
      if(navigator.clipboard){{navigator.clipboard.writeText(u).then(ok,function(){{prompt('Adresse kopieren:',u);}});}}
      else{{prompt('Adresse kopieren:',u);}}
    }});
  }});
  var b=document.getElementById('theme'); if(!b) return;
  function label(){{var d=document.documentElement.getAttribute('data-theme')==='dark';
    b.querySelector('span').textContent=d?'Hell':'Dunkel'; b.setAttribute('aria-pressed',d?'true':'false');}}
  label();
  b.addEventListener('click',function(){{
    var n=document.documentElement.getAttribute('data-theme')==='dark'?'light':'dark';
    document.documentElement.setAttribute('data-theme',n);
    try{{localStorage.setItem('theme',n);}}catch(e){{}}
    label();
  }});
}});
</script>
<style>{CSS}</style></head>
<body>
<header><div class="top"><img class="gruppe" src="{pfad_root}assets/{bild}" alt="Gruppenbild {e(titel)} mit den Logos SV Seybothenreuth, TSV Kirchenlaibach-Speichersdorf und ASV Haidenaab-Göppmannsbühl">
<h1>{e(titel).replace("D-Jugend", "D&#8209;Jugend")}<small>{e(untertitel)}</small></h1>
<button id="theme" class="theme" type="button" title="Helles / dunkles Design umschalten">
<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/></svg><span>Dunkel</span></button></div><div class="tricolor"></div></header>
<main>
<nav class="nav">{''.join(nav)}</nav>
<div class="stand">Letzte Änderung der Termine: <strong>{e(stand)}</strong></div>
<p class="abohinweis">Alle Termine automatisch im eigenen Kalender auf Handy oder PC: <a href="#abo">Kalender abonnieren ↓</a></p>
"""


FUSS = """
<p class="hint">Kalender-Apps aktualisieren Abos zeitversetzt (Google bis zu 24 Stunden).
Kurzfristige Änderungen gibt es weiterhin über WhatsApp.</p>
</main><script>""" + JS + """</script></body></html>
"""


def ist_training(t):
    return t["art"].strip().lower() in TRAINING


def ist_info(t):
    return t["art"].strip().lower() == "info"


def termin_html(t, mit_teams, farbteam=None):
    d = t["datum"]
    if ist_training(t):
        titel, typ = "Training", ""
    elif ist_info(t):
        titel, typ = t["titel"] or "Info", ""
    else:
        titel = t["titel"] or t["art"]
        typ = f'<span class="typ">{e(t["art"])}</span>'
    meta = []
    if t["uhrzeit"]:
        meta.append(e(t["uhrzeit"]) + " Uhr" if re.match(r"^\d", t["uhrzeit"]) else e(t["uhrzeit"]))
    if t["ort"]:
        meta.append(e(t["ort"]))
    if t["bem"]:
        meta.append(e(t["bem"]))
    tags = ""
    if mit_teams:
        tags = '<div class="tags">' + "".join(
            f'<span class="tag" style="background:{TEAMFARBE[x]}">{x}</span>' for x in t["teams"]) + "</div>"
    cls = "ev train" if ist_training(t) else ("ev info" if ist_info(t) else "ev spiel")
    stil = ""
    if cls == "ev spiel":
        farben = [TEAMFARBE[farbteam]] if farbteam else [TEAMFARBE[x] for x in t["teams"]]
        if len(farben) == 1:
            stil = f' style="background:{farben[0]}"'
        else:   # mehrere Mannschaften: Farbstreifen nebeneinander
            n = len(farben)
            stops = ",".join(f"{c} {i*100/n:.0f}% {(i+1)*100/n:.0f}%" for i, c in enumerate(farben))
            stil = f' style="background:linear-gradient(90deg,{stops})"'
    return (f'<div class="{cls}"{stil} data-d="{d.isoformat()}" data-teams="{" ".join(t["teams"])}">'
            f'<div class="date"><span>{WOCHENTAG[d.weekday()]}</span><b>{d.day}.</b><span>{MONAT[d.month-1]}</span></div>'
            f'<div><div class="t">{e(titel)}{typ}</div><div class="meta">{" · ".join(meta)}</div>{tags}</div></div>')


def zeitraum_auswahl(termine):
    monate = sorted({(t["datum"].year, t["datum"].month) for t in termine})
    opts = ['<option value="2w">Nächste 2 Wochen</option>',
            '<option value="4w" selected>Nächste 4 Wochen</option>',
            '<option value="8w">Nächste 8 Wochen</option>',
            '<option value="alle">Alle kommenden Termine</option>']
    if monate:
        opts.append('<optgroup label="Monat">' + "".join(
            f'<option value="m{j}-{m:02d}">{MONATSNAME[m-1]} {j}</option>' for j, m in monate) + "</optgroup>")
    opts.append('<option value="saison">Gesamte Saison</option>')
    return '<select id="zeitraum">' + "".join(opts) + "</select>"


def terminliste(termine, heute, mit_teams, farbteam=None):
    auswahl = list(termine)
    auswahl.sort(key=lambda t: (t["datum"], t["uhrzeit"]))
    gruppen, out = {}, []
    for t in auswahl:
        kw = t["datum"].isocalendar()[:2]
        gruppen.setdefault(kw, []).append(t)
    for (jahr, kw), ts in gruppen.items():
        mo = dt.date.fromisocalendar(jahr, kw, 1)
        so = mo + dt.timedelta(days=6)
        out.append(f'<div class="wo"><div class="woche">KW {kw} · {mo:%d.%m.} – {so:%d.%m.%Y}</div>'
                   + "".join(termin_html(t, mit_teams, farbteam) for t in ts) + "</div>")
    return ('<div id="liste">' + "".join(out) +
            '<div id="leer" class="leer" hidden>Im gewählten Zeitraum stehen keine Termine an.</div></div>')


def feeds_html(team, basis, anzahl, rel="../"):
    try:
        import segno
    except ImportError:
        segno = None
    out = []
    for datei, label in [(f"{team.lower()}.ics", "Alle Termine (mit Training)"),
                         (f"{team.lower()}-spiele.ics", "Nur Spiele &amp; Turniere")]:
        https = f"{basis}{datei}" if basis else f"{rel}{datei}"
        webcal = re.sub(r"^https?://", "webcal://", https) if basis else https
        google = ("https://calendar.google.com/calendar/r?cid=" + quote(webcal, safe="")) if basis else "#"
        qr = segno.make(webcal, error="m").svg_inline(scale=3, border=1) if (segno and basis) else ""
        out.append(f"""
      <div class="feed"><div class="qr">{qr}</div><div>
        <h3>{label} <span class="n">{anzahl.get(datei, 0)} Termine</span></h3>
        <a class="btn" href="{webcal}">iPhone / iPad / Mac</a>
        <a class="btn alt" href="{google}" target="_blank" rel="noopener">Google Kalender (Android)</a>
        <div class="ics"><b>iCal / ICS für E-Mail-Programme</b> (Outlook, Thunderbird …):
        <a href="{e(https)}">{e(datei)}</a> · <button type="button" class="copy" data-url="{e(https)}">Adresse kopieren</button>
        <div class="hint2">Zum Abonnieren die Adresse kopieren und im Kalender unter „Kalender hinzufügen → Aus dem Internet“ einfügen.
        Die Datei nur herunterzuladen ist ein einmaliger Import ohne spätere Aktualisierung.</div></div>
        </div></div>""")
    return "".join(out)


def baue_seiten(ziel, basis, stand, anzahl, pdfs, termine, heute, assets):
    from make_pdf import PDFS
    ziel = Path(ziel)
    (ziel / "assets").mkdir(parents=True, exist_ok=True)
    for f in Path(assets).glob("*"):
        if f.is_file():
            shutil.copy(f, ziel / "assets" / f.name)

    def pdf_kacheln(kuerzel, rel):
        return "".join(
            f'<a class="pdf" href="{rel}{kuerzel}-{endung}.pdf" download>{PDF_ICON}'
            f'<div><b>{e(lbl)}</b><span>{"ab heute" if blatt == "Ansicht" else "Dezember 2026 bis Juli 2027"}</span></div></a>'
            for endung, blatt, _, lbl in PDFS if f"{kuerzel}-{endung}.pdf" in pdfs)

    def abschnitte(kuerzel, badge, rel, liste, mit_teamfilter):
        # Reihenfolge: PDFs, nächste Termine, Kalender-Abo am Ende
        html_ = ""
        links = pdf_kacheln(kuerzel, rel)
        if links:
            html_ += f"""
<section class="card"><h2>PDF zum Ausdrucken {badge}</h2><div class="pdfs">{links}</div></section>"""
        teamfilter = ('<div class="filter"><button class="on" data-team="Alle">Alle</button>'
                      + "".join(f'<button data-team="{t}">{t}</button>' for t in TEAMS) + "</div>") if mit_teamfilter else ""
        html_ += f"""
<section class="card" id="naechste"><h2>Nächste Termine {badge}</h2><p class="lead" id="zeittext">Die kommenden 4 Wochen</p>
<label class="zeitwahl">Zeitraum: {zeitraum_auswahl(liste)}</label>
{teamfilter}<div class="filter"><button class="on" data-modus="alle">Alle Termine</button><button data-modus="spiele">Nur Spiele &amp; Turniere</button></div>
{terminliste(liste, heute, mit_teamfilter, None if kuerzel == "alle" else kuerzel.upper())}</section>"""
        html_ += f"""
<section class="card" id="abo"><h2>Kalender abonnieren {badge}</h2>
<p class="lead">Einmal abonnieren – neue und geänderte Termine kommen automatisch in deinen Kalender.</p>{feeds_html(kuerzel.capitalize() if kuerzel == "alle" else kuerzel.upper(), basis, anzahl, rel)}
</section>"""
        return html_

    # Mannschaftsseiten
    for team in TEAMS:
        tt = [t for t in termine if team in t["teams"]]
        badge = f'<span class="badge" style="background:{TEAMFARBE[team]}">{team}</span>'
        seite = kopf(f"Termine D-Jugend – {team}", "Saison 2026/27", stand, "../", team, f"gruppe-{team.lower()}.jpg")
        seite += abschnitte(team.lower(), badge, "../", tt, False) + FUSS
        (ziel / team.lower()).mkdir(exist_ok=True)
        (ziel / team.lower() / "index.html").write_text(seite, encoding="utf-8")

    # Übersicht: Kacheln D1–D3, darunter PDFs, nächste Termine und Abo für alle Mannschaften
    kacheln = []
    for team in TEAMS:
        naechste = sorted([t for t in termine if team in t["teams"] and t["datum"] >= heute
                           and not ist_training(t) and not ist_info(t)], key=lambda t: (t["datum"], t["uhrzeit"]))
        if naechste:
            n = naechste[0]
            txt = f'Nächstes Spiel/Turnier: {WOCHENTAG[n["datum"].weekday()]} {n["datum"]:%d.%m.} – {e(n["titel"] or n["art"])}'
        else:
            txt = "Aktuell keine Spiele oder Turniere eingetragen"
        kacheln.append(f"""
  <a class="tile" href="{team.lower()}/"><img class="tbild" src="assets/gruppe-{team.lower()}.jpg" alt="">
  <h2><span class="badge" style="background:{TEAMFARBE[team]}">{team}</span></h2>
  <div class="next">{txt}</div><span class="go">Termine, Kalender-Abo &amp; PDFs →</span></a>""")
    badge = '<span class="badge" style="background:#D9D9D9">D1 · D2 · D3</span>'
    seite = kopf("Termine D-Jugend", "Saison 2026/27 · alle Mannschaften", stand, "", "start")
    seite += f"""
<div class="tiles">{''.join(kacheln)}
</div>
<p class="hint">Einzelne Mannschaft wählen – oder unten alle Mannschaften zusammen abonnieren.</p>
""" + abschnitte("alle", badge, "", termine, True) + FUSS
    (ziel / "index.html").write_text(seite, encoding="utf-8")

    # Alte Adresse „naechste-termine.html“ leitet auf die Übersicht weiter
    (ziel / "naechste-termine.html").write_text(
        '<!doctype html><meta charset="utf-8"><title>Weiterleitung</title>'
        '<meta http-equiv="refresh" content="0; url=index.html#naechste">'
        '<a href="index.html#naechste">Weiter zur Übersicht</a>', encoding="utf-8")
