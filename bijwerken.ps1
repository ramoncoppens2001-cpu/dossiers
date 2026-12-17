<#
.SYNOPSIS
Werkt de inventarisatie (dossiers.xlsx) bij met een nieuwe scan van T:\Dossiers en T:\Archief.

.DESCRIPTION
1. Maakt een lijst van alle bestanden op T:\Dossiers en T:\Archief (Map inventariseren.ps1, alleen lezen).
2. Vergelijkt die met dossiers.xlsx en rekent alleen de dossiers met nieuwe, gewijzigde, verdwenen of
   verplaatste bestanden opnieuw door (techniek\pipeline\bijwerken.py). De Dossierlijst wordt niet gelezen.
3. Controleert de uitkomst. Gaat er iets mis, dan blijft de oude Excel staan.
4. Zet de vorige Excel in de map .oud (met de scandatum in de naam) en de nieuwe op zijn plek.

Gebruik (zie BIJWERKEN.md):
  - in de PowerShell-runner: script "Dossiers bijwerken" (geeft door aan dit script);
  - of rechtsklik op dit bestand > Uitvoeren met PowerShell;
  - of in PowerShell, in de map dossiers:
      .\bijwerken.ps1               normaal (scan duurt circa 35 minuten)
      .\bijwerken.ps1 -ZonderScan   de vorige scan opnieuw gebruiken (bijv. als de Excel open stond)
      .\bijwerken.ps1 -Proef        alles doen behalve de Excel vervangen
#>
[CmdletBinding()]
param(
    [Parameter(HelpMessage = 'De inventarisatie-Excel. Leeg laten: de vaste dossiers.xlsx op T:')]
    [string]$Excel = 'T:\Secretariaat\Team Assistants\Werkplanning & dossierlijst\.nieuw\dossiers.xlsx',
    [Parameter(HelpMessage = 'Map voor de vorige versies. Leeg laten: .nieuw\.oud op T:')]
    [string]$OudMap = 'T:\Secretariaat\Team Assistants\Werkplanning & dossierlijst\.nieuw\.oud',
    [Parameter(HelpMessage = 'Leeg laten: T:\Dossiers')]
    [string]$Dossiers = 'T:\Dossiers',
    [Parameter(HelpMessage = 'Leeg laten: T:\Archief')]
    [string]$Archief = 'T:\Archief',
    [Parameter(HelpMessage = 'Map voor de scan en het logboek. Leeg laten: Documenten\Dossierversies')]
    [string]$Werkmap = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Dossierversies'),
    [Parameter(HelpMessage = 'Leeg laten: Map inventariseren.ps1 uit de PowerShell-runner')]
    [string]$ScanScript = (Join-Path $PSScriptRoot '..\powershell\Scripts\Map inventariseren.ps1'),
    [Parameter(HelpMessage = 'De scan van de vorige keer opnieuw gebruiken (bijv. als de Excel open stond)')]
    [switch]$ZonderScan,
    [Parameter(HelpMessage = 'Alles doen behalve de Excel vervangen; het resultaat komt in de werkmap')]
    [switch]$Proef,
    [Parameter(HelpMessage = 'Doorgaan ook als er veel bestanden verdwenen lijken')]
    [switch]$Forceer,
    [Parameter(HelpMessage = 'Alle dossiers opnieuw doorrekenen in plaats van alleen de gewijzigde')]
    [switch]$Alles,
    [Parameter(HelpMessage = 'Aan het eind niet op Enter wachten')]
    [switch]$GeenPauze
)

[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new()
$ErrorActionPreference = 'Stop'

# Wachten op Enter, zodat het venster niet meteen dichtgaat. Niet in de PowerShell-runner of een
# geplande taak: daar kan dat niet (PowerShell zonder toetsenbord) en dan slaan we het over.
function Wacht-OpEnter {
    if ($GeenPauze) { return }
    try { Read-Host 'Druk op Enter om af te sluiten' | Out-Null } catch { }
}

function Stop-Met([string]$Tekst) {
    Write-Host ''
    Write-Host $Tekst -ForegroundColor Red
    Wacht-OpEnter
    exit 1
}

$scanMap = Join-Path $Werkmap 'scan'
$csvDossiers = Join-Path $scanMap 'rapport_dossiers.csv'
$csvArchief = Join-Path $scanMap 'rapport_archief.csv'
$scanDatumBestand = Join-Path $scanMap 'scandatum.txt'
$pipeline = Join-Path $PSScriptRoot 'techniek\pipeline\bijwerken.py'

Write-Host 'Inventarisatie dossierversies bijwerken' -ForegroundColor Cyan
Write-Host "  Excel:    $Excel"
Write-Host "  Werkmap:  $Werkmap"

# --- Voorwaarden
$python = Get-Command python -ErrorAction SilentlyContinue
if (-not $python) { Stop-Met 'Python is niet gevonden. Installeer Python of vraag IT.' }
& python -c 'import openpyxl' 2>$null
if ($LASTEXITCODE -ne 0) { Stop-Met 'Het Python-pakket openpyxl ontbreekt. Installeer het met: python -m pip install --user openpyxl' }
if (-not (Test-Path -LiteralPath $pipeline)) { Stop-Met "Niet gevonden: $pipeline" }
if (-not (Test-Path -LiteralPath $Excel)) { Stop-Met "De Excel is niet gevonden: $Excel. Is de T-schijf gekoppeld?" }
New-Item -ItemType Directory -Force -Path $scanMap | Out-Null

# --- 1. Scan (eerst naar tijdelijke namen: een mislukte scan overschrijft de vorige niet)
if ($ZonderScan) {
    if (-not ((Test-Path -LiteralPath $csvDossiers) -and (Test-Path -LiteralPath $csvArchief) -and (Test-Path -LiteralPath $scanDatumBestand))) {
        Stop-Met "Er is nog geen vorige scan in $scanMap. Draai zonder -ZonderScan."
    }
    $scanDatum = (Get-Content -LiteralPath $scanDatumBestand -Raw).Trim()
    Write-Host "Vorige scan gebruiken van $scanDatum"
}
else {
    if (-not (Test-Path -LiteralPath $ScanScript)) { Stop-Met "Scanscript niet gevonden: $ScanScript" }
    foreach ($wortel in $Dossiers, $Archief) {
        if (-not (Test-Path -LiteralPath $wortel)) { Stop-Met "Map niet bereikbaar: $wortel. Is de T-schijf gekoppeld?" }
    }
    $scanDatum = Get-Date -Format 'yyyy-MM-dd HH:mm'
    $typen = '*.pdf', '*.docx', '*.doc', '*.xlsx', '*.xlsm', '*.xls'
    $klok = [Diagnostics.Stopwatch]::StartNew()
    foreach ($paar in @(@($Dossiers, $csvDossiers), @($Archief, $csvArchief))) {
        $tijdelijk = $paar[1] + '.bezig'
        Write-Host ''
        Write-Host "Scan van $($paar[0]) ..." -ForegroundColor Cyan
        & $ScanScript -Map $paar[0] -Filter $typen -RapportCsv $tijdelijk
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $tijdelijk)) { Stop-Met "De scan van $($paar[0]) is mislukt. Er is niets gewijzigd." }
    }
    foreach ($csv in $csvDossiers, $csvArchief) { Move-Item -LiteralPath ($csv + '.bezig') -Destination $csv -Force }
    Set-Content -LiteralPath $scanDatumBestand -Value $scanDatum -Encoding UTF8
    Write-Host ("Scan klaar in {0:N0} minuten" -f $klok.Elapsed.TotalMinutes)
}

# --- 2 t/m 4. Vergelijken, doorrekenen, controleren en plaatsen
Write-Host ''
$argumenten = @($pipeline, '--excel', $Excel, '--oud-map', $OudMap, '--dossiers', $csvDossiers, '--archief', $csvArchief,
    '--scandatum', $scanDatum, '--werkmap', $Werkmap)
if ($Proef) { $argumenten += '--proef' }
if ($Forceer) { $argumenten += '--forceer' }
if ($Alles) { $argumenten += '--alles' }
& python @argumenten
$code = $LASTEXITCODE

Write-Host ''
if ($code -eq 0) {
    Write-Host 'Klaar. Open in de Dossierzoeker: Nieuwste versie openen.' -ForegroundColor Green
    Write-Host "Logboek: $(Join-Path $Werkmap 'bijwerken-log.csv')"
}
else {
    Write-Host 'Niet gelukt. De oude Excel staat er nog. Lees de melding hierboven.' -ForegroundColor Red
}
Wacht-OpEnter
exit $code
