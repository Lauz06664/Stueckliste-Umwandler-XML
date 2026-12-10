# Gemeinsame Pfade und Hilfsfunktionen fuer Start/Stopp/Autostart/Ueberwachung.
# Alle Pfade werden relativ zum Speicherort ermittelt -> der Ordner funktioniert ueberall.

$script:Skripte     = $PSScriptRoot
$script:Technik     = Split-Path -Parent $script:Skripte
$script:Wurzel      = Split-Path -Parent $script:Technik
$script:WatchSkript = Join-Path $script:Skripte 'Watch-Ordner.ps1'
$script:StartSkript = Join-Path $script:Skripte 'Start.ps1'
$script:PidDatei    = Join-Path $script:Skripte 'watcher.pid'
$script:LogDatei    = Join-Path $script:Technik 'Protokoll.log'
$script:AutostartLink = Join-Path ([Environment]::GetFolderPath('Startup')) 'Stuecklisten-XML-Export.lnk'

function Get-LaufenderWatcher {
    # Liefert den laufenden Ueberwachungsprozess fuer DIESEN Ordner (oder $null)
    if (-not (Test-Path -LiteralPath $script:PidDatei)) { return $null }
    $id = 0
    if (-not [int]::TryParse((Get-Content -LiteralPath $script:PidDatei -Raw).Trim(), [ref]$id)) { return $null }
    $proc = Get-CimInstance Win32_Process -Filter "ProcessId=$id" -ErrorAction SilentlyContinue
    if ($proc -and $proc.CommandLine -and $proc.CommandLine -like "*$($script:WatchSkript)*") { return $proc }
    return $null
}
