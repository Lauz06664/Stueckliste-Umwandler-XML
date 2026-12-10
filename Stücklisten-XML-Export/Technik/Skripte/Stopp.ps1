# Beendet die Ordnerueberwachung fuer diesen Ordner.
. (Join-Path $PSScriptRoot 'Gemeinsam.ps1')

$laeuft = Get-LaufenderWatcher
if (-not $laeuft) {
    'Die Ueberwachung laeuft nicht.'
    return
}
Stop-Process -Id $laeuft.ProcessId -Force
Remove-Item -LiteralPath $script:PidDatei -Force -ErrorAction SilentlyContinue
Add-Content -LiteralPath $script:LogDatei -Value ('{0:yyyy-MM-dd HH:mm:ss}  Ueberwachung per Stopp beendet (PID {1}).' -f (Get-Date), $laeuft.ProcessId) -Encoding UTF8
"Ueberwachung beendet (PID $($laeuft.ProcessId))."
