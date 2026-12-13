# Termine D-Jugend 2026/27 – Kalender-Abos

Aus der Excel-Terminliste im Ordner `termine/` entstehen automatisch sechs Kalender-Abos
(D1, D2, D3 jeweils mit Training und nur Spiele & Turniere) plus Webseiten: Übersicht, je eine Seite für D1/D2/D3 (`/d1/` usw.) mit Abo, PDFs
und den nächsten 4 Wochen sowie „Nächste Termine“ für alle Mannschaften. Dazu PDFs zum Download
(Terminliste ab heute und Kalender Jan–Jul, jeweils mit und ohne Training).

## Termine aktualisieren
1. Excel-Datei wie gewohnt pflegen und speichern.
2. Im Repository den Ordner `termine` öffnen → „Add file“ → „Upload files“ → Datei hineinziehen → „Commit changes“.
   (Gleicher Dateiname überschreibt die alte Datei. Liegen mehrere Excel-Dateien im Ordner, wird die zuletzt geänderte genommen.)
3. Nach ca. 2–3 Minuten sind die Abos aktuell (Reiter „Actions“ zeigt einen grünen Haken).

## Was ins Abo kommt
- Alle Zeilen mit „x“ bei D1/D2/D3, außer Art „Info“ (Ferien, Hinweise).
- „Spiele & Turniere“ = alles außer „Training“ und „Hallentraining“.
- Keine Erinnerungen. Ohne Uhrzeit oder bei „bis …“ wird ein ganztägiger Termin angelegt.
- Hat ein Termin nur eine Startzeit, wird die Dauer geschätzt (Training/Spiel 90 Min., Turnier 4 Std.).

Einstellungen stehen oben in `scripts/make_ics.py`.

## Lokal testen (PyCharm)
`scripts/make_ics.py` mit „Run“ starten → Ergebnis im Ordner `ausgabe`.
PDFs entstehen lokal nur, wenn LibreOffice installiert ist – sonst wird dieser Schritt übersprungen.

Die Seite wird zusätzlich jede Nacht neu erzeugt, damit „Nächste Termine“ und die PDFs ab dem aktuellen Tag gelten.
Logo und Favicon liegen im Ordner `assets`.
