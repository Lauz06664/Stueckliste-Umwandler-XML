# Loescht alle erzeugten Dateien aus Parts, Bom und Bom_Ges.
# Die Excel in "Stueckliste\" bleibt erhalten - einfach erneut einlegen, um alles neu zu erzeugen.
. (Join-Path $PSScriptRoot 'Gemeinsam.ps1')

$gesamt = 0
foreach ($name in 'Parts', 'Bom', 'Bom_Ges') {
    $o = Join-Path $script:Wurzel $name
    if (-not (Test-Path -LiteralPath $o)) { "{0,-8} nicht vorhanden" -f $name; continue }
    $dateien = @(Get-ChildItem -LiteralPath $o -Force | Where-Object { $_.Name -ne '.gitkeep' })
    $dateien | Remove-Item -Recurse -Force
    "{0,-8} {1} Dateien geloescht" -f $name, $dateien.Count
    $gesamt += $dateien.Count
}
Add-Content -LiteralPath $script:LogDatei -Value ('{0:yyyy-MM-dd HH:mm:ss}  Clear: {1} Dateien aus Parts, Bom und Bom_Ges geloescht.' -f (Get-Date), $gesamt) -Encoding UTF8
