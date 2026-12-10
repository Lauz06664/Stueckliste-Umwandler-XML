# Beendet die Ordnerueberwachung fuer diesen Ordner.
. (Join-Path $PSScriptRoot 'Gemeinsam.ps1')

$laeuft = Get-LaufenderWatcher
if (-not $laeuft) {
    'Die Ueberwachung laeuft nicht.'
    return
}
Stop-Process -Id $laeuft.ProcessId -Force
Remove-Item -LiteralPath $script:PidDatei -Force -ErrorAction SilentlyContinue
Write-Protokoll ("Ueberwachung per Stopp beendet (PID $($laeuft.ProcessId)).")
"Ueberwachung beendet (PID $($laeuft.ProcessId))."
