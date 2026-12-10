# Entfernt den automatischen Start bei der Windows-Anmeldung.
# Eine gerade laufende Ueberwachung laeuft weiter - zum Beenden Stopp.cmd verwenden.
. (Join-Path $PSScriptRoot 'Gemeinsam.ps1')

if (Test-Path -LiteralPath $script:AutostartLink) {
    Remove-Item -LiteralPath $script:AutostartLink -Force
    "Autostart entfernt: $($script:AutostartLink)"
} else {
    'Es war kein Autostart eingerichtet.'
}
if (Get-LaufenderWatcher) { 'Hinweis: Die Ueberwachung laeuft noch. Zum Beenden Stopp.cmd ausfuehren.' }
