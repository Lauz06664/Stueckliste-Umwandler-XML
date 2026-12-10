# Startet die Ordnerueberwachung im Hintergrund (unsichtbar).
. (Join-Path $PSScriptRoot 'Gemeinsam.ps1')

$laeuft = Get-LaufenderWatcher
if ($laeuft) {
    "Die Ueberwachung laeuft bereits (PID $($laeuft.ProcessId))."
    "Ordner: $($script:Wurzel)"
    return
}

Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -ArgumentList @(
    '-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', "`"$($script:WatchSkript)`""
)

# kurz warten und pruefen
for ($i = 0; $i -lt 20; $i++) {
    Start-Sleep -Milliseconds 500
    $laeuft = Get-LaufenderWatcher
    if ($laeuft) { break }
}
if ($laeuft) {
    "Ueberwachung gestartet (PID $($laeuft.ProcessId))."
    "Excel-Stuecklisten einfach in diesen Ordner legen: $($script:Wurzel)"
} else {
    "FEHLER: Die Ueberwachung konnte nicht gestartet werden. Siehe Protokolle in $($script:ProtokollOrdner)"
}
