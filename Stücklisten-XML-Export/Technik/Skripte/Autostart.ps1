# Richtet den automatischen Start der Ueberwachung bei der Windows-Anmeldung ein
# (Verknuepfung im Autostart-Ordner des Benutzers, keine Admin-Rechte noetig)
# und startet die Ueberwachung sofort.
. (Join-Path $PSScriptRoot 'Gemeinsam.ps1')

$shell = New-Object -ComObject WScript.Shell
$lnk = $shell.CreateShortcut($script:AutostartLink)
$lnk.TargetPath = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$lnk.Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$($script:StartSkript)`""
$lnk.WorkingDirectory = $script:Skripte
$lnk.WindowStyle = 7   # minimiert
$lnk.Description = "Stuecklisten-XML-Export: Ordnerueberwachung fuer $($script:Wurzel)"
$lnk.Save()

"Autostart eingerichtet: $($script:AutostartLink)"
"Ueberwachter Ordner:    $($script:Wurzel)"
''
& $script:StartSkript
