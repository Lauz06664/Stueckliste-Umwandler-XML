# Gemeinsame Pfade und Hilfsfunktionen fuer Start/Stopp/Autostart/Ueberwachung.
# Alle Pfade werden relativ zum Speicherort ermittelt -> der Ordner funktioniert ueberall.

$script:Skripte     = $PSScriptRoot
$script:Technik     = Split-Path -Parent $script:Skripte
$script:Wurzel      = Split-Path -Parent $script:Technik
$script:WatchSkript = Join-Path $script:Skripte 'Watch-Ordner.ps1'
$script:StartSkript = Join-Path $script:Skripte 'Start.ps1'
$script:PidDatei    = Join-Path $script:Skripte 'watcher.pid'
$script:ProtokollOrdner = Join-Path $script:Technik 'Protokolle'
$script:AutostartLink = Join-Path ([Environment]::GetFolderPath('Startup')) 'Stuecklisten-XML-Export.lnk'

function New-Protokoll {
    # Neue Logdatei fuer einen Start der Ueberwachung: Technik\Protokolle\2026-12-10_21-25-03.log
    if (-not (Test-Path -LiteralPath $script:ProtokollOrdner)) { [void](New-Item -ItemType Directory -Path $script:ProtokollOrdner -Force) }
    $basis = Join-Path $script:ProtokollOrdner ('{0:yyyy-MM-dd_HH-mm-ss}' -f (Get-Date))
    $pfad = "$basis.log"; $i = 2
    while (Test-Path -LiteralPath $pfad) { $pfad = "${basis}_$i.log"; $i++ }
    [void](New-Item -ItemType File -Path $pfad)
    return $pfad
}

function Get-AktuellesProtokoll {
    # Neueste Logdatei (die des letzten Starts); gibt es noch keine, wird eine angelegt
    $neueste = $null
    if (Test-Path -LiteralPath $script:ProtokollOrdner) {
        $neueste = Get-ChildItem -LiteralPath $script:ProtokollOrdner -Filter '*.log' -File |
            Sort-Object Name -Descending | Select-Object -First 1
    }
    if ($neueste) { return $neueste.FullName }
    return New-Protokoll
}

function Write-Protokoll([string]$Text, [string]$Datei) {
    if (-not $Datei) { $Datei = Get-AktuellesProtokoll }
    $zeile = '{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $Text
    try { Add-Content -LiteralPath $Datei -Value $zeile -Encoding UTF8 } catch { }
}

function Get-LaufenderWatcher {
    # Liefert den laufenden Ueberwachungsprozess fuer DIESEN Ordner (oder $null)
    if (-not (Test-Path -LiteralPath $script:PidDatei)) { return $null }
    $id = 0
    if (-not [int]::TryParse((Get-Content -LiteralPath $script:PidDatei -Raw).Trim(), [ref]$id)) { return $null }
    $proc = Get-CimInstance Win32_Process -Filter "ProcessId=$id" -ErrorAction SilentlyContinue
    if ($proc -and $proc.CommandLine -and $proc.CommandLine -like "*$($script:WatchSkript)*") { return $proc }
    return $null
}
