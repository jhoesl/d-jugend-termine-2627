# Termine veröffentlichen
# Committet die geänderte Excel-Terminliste im Ordner „termine“ und pusht sie zu GitHub.
# Start per Doppelklick auf „veroeffentlichen.bat“.

$ErrorActionPreference = "Continue"   # git schreibt Fortschritt nach stderr – das ist kein Fehler
Set-Location -Path $PSScriptRoot
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function Ende($text, $farbe = "Gray") {
    if ($text) { Write-Host ""; Write-Host $text -ForegroundColor $farbe }
    Write-Host ""
    Read-Host "Mit Enter schließen" | Out-Null
    exit
}

$GITEXE = (Get-Command git.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1).Source

function G {
    # führt git aus und liefert Ausgabe + Exitcode
    $out = & $GITEXE @args 2>&1 | Out-String
    return @{ Text = $out.Trim(); Code = $LASTEXITCODE }
}

Write-Host "=== Termine D-Jugend veröffentlichen ===" -ForegroundColor Cyan
Write-Host ""

# 1. Git vorhanden?
if (-not $GITEXE) {
    Ende "Git wurde nicht gefunden. Bitte Git für Windows installieren." "Red"
}

# 2. Excel-Datei noch geöffnet? (Excel legt dann eine Sperrdatei ~$… an)
$sperre = Get-ChildItem -Path "termine" -Filter '~$*' -Force -ErrorAction SilentlyContinue
if ($sperre) {
    Ende "Die Excel-Datei ist noch geöffnet. Bitte speichern, Excel schließen und das Skript erneut starten." "Yellow"
}

# 3. Richtiger Branch?
$branch = (G rev-parse --abbrev-ref HEAD).Text
if ($branch -ne "main") {
    Ende "Aktueller Branch ist '$branch', erwartet wird 'main'. Bitte in PyCharm auf 'main' wechseln." "Red"
}

# 4. Hat sich an der Terminliste etwas geändert?
$aenderungen = (G status --porcelain -- termine).Text
if (-not $aenderungen) {
    $sonst = (G status --porcelain).Text
    if ($sonst) {
        Write-Host "Hinweis: Es gibt Änderungen außerhalb des Ordners 'termine'." -ForegroundColor Yellow
        Write-Host "Diese werden von diesem Skript nicht veröffentlicht (bitte über PyCharm):"
        Write-Host $sonst
    }
    # Vielleicht liegen noch nicht gepushte Commits vor?
    G fetch origin --quiet | Out-Null
    $voraus = (G rev-list --count origin/main..main).Text
    if ($voraus -and [int]$voraus -gt 0) {
        Write-Host "Keine neuen Änderungen, aber $voraus Commit(s) sind noch nicht auf GitHub. Pushe jetzt …"
    } else {
        Ende "Keine Änderungen an der Terminliste – nichts zu veröffentlichen." "Green"
    }
} else {
    Write-Host "Geänderte Dateien:"
    Write-Host $aenderungen
    Write-Host ""

    # 5. Committen
    $zeit = Get-Date -Format "dd.MM.yyyy HH:mm"
    G add -- termine | Out-Null
    $c = G commit -m "Termine aktualisiert $zeit"
    if ($c.Code -ne 0) { Ende "Commit fehlgeschlagen:`n$($c.Text)" "Red" }
    Write-Host "Commit erstellt: Termine aktualisiert $zeit" -ForegroundColor Green
}

# 6. Neuesten Stand von GitHub holen (falls dort etwas geändert wurde)
$p = G pull --rebase --autostash origin main
if ($p.Code -ne 0) {
    G rebase --abort | Out-Null
    Ende "Abgleich mit GitHub nicht möglich (Konflikt):`n$($p.Text)`n`nBitte in PyCharm prüfen. Dein Commit ist lokal gespeichert." "Red"
}

# 7. Pushen
Write-Host "Übertrage zu GitHub …"
$push = G push origin main
if ($push.Code -ne 0) {
    Ende "Push fehlgeschlagen:`n$($push.Text)" "Red"
}
Write-Host "Fertig! Die Änderungen sind auf GitHub." -ForegroundColor Green

# 8. Adressen aus dem Repository ableiten
$url = (G remote get-url origin).Text
if ($url -match "github\.com[:/](?<owner>[^/]+)/(?<repo>[^/.]+)") {
    $owner = $Matches.owner; $repo = $Matches.repo
    $seite = "https://$($owner.ToLower()).github.io/$repo/"
    $actions = "https://github.com/$owner/$repo/actions"
    Write-Host ""
    Write-Host "Die Webseite ist in etwa 2–3 Minuten aktualisiert:"
    Write-Host "  $seite"
    Write-Host "Fortschritt: $actions"
    Write-Host ""
    $antwort = Read-Host "Fortschritt im Browser öffnen? (j/n)"
    if ($antwort -match "^[jJyY]") { Start-Process $actions }
    Ende ""
}
Ende ""
