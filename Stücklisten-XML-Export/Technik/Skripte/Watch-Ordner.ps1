<#
    Ueberwacht den Ordner Stuecklisten-XML-Export aktiv.
    Sobald dort eine Excel (.xls/.xlsx/.xlsm) abgelegt wird und fertig kopiert ist:
      - XMLs erzeugen (Parts, Bom, Bom_Ges), alte Daten vorher loeschen
      - Excel nach "Stueckliste\" verschieben
      - bei Fehlern: Excel nach "Fehler\" verschieben + .log mit Fehlerbeschreibung
    Protokoll: bei jedem Start eine neue Datei Technik\Protokolle\<Datum_Uhrzeit>.log

    Nicht direkt starten - dafuer Technik\Start.cmd verwenden.
#>
param([int]$IntervallSekunden = 2)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Gemeinsam.ps1')
. (Join-Path $PSScriptRoot 'Export-Stueckliste.ps1')

$script:LogDatei = $null   # wird nach erfolgreichem Start auf die neue Logdatei gesetzt

function Write-Log([string]$Text) {
    Write-Protokoll $Text $script:LogDatei
}

function Test-DateiFrei([string]$Pfad) {
    # $true, wenn die Datei nicht mehr von Excel/Kopiervorgang gesperrt ist
    try {
        $fs = [System.IO.File]::Open($Pfad, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $fs.Dispose()
        return $true
    } catch { return $false }
}

function Invoke-Verarbeitung([System.IO.FileInfo]$Datei) {
    Write-Log "Neue Stueckliste gefunden: $($Datei.Name)"
    try {
        $e = Invoke-StuecklistenExport -ExcelPfad $Datei.FullName -Wurzel $script:Wurzel
        Write-Log ("OK: Projekt {0}, Hauptbaugruppe {1} -> Parts: {2}, Bom: {3}, Bom_Ges: {4}" -f $e.Projekt, $e.Hauptbaugruppe, $e.Parts, $e.Bom, $e.Bom_Ges)
        if ($e.Warnungen.Count -gt 0) {
            foreach ($w in $e.Warnungen) { Write-Log "  WARNUNG: $w" }
            $hinweis = Join-Path (Join-Path $script:Wurzel $script:OrdnerStueckliste) ($Datei.BaseName + '_Hinweise.txt')
            Set-Content -LiteralPath $hinweis -Value (@("Hinweise zur Verarbeitung von $($Datei.Name) am $(Get-Date -Format 'dd.MM.yyyy HH:mm'):", '') + @($e.Warnungen)) -Encoding UTF8
        }
    } catch {
        $msg = $_.Exception.Message
        Write-Log "FEHLER bei $($Datei.Name): $msg"
        $fehlerOrdner = Join-Path $script:Wurzel $script:OrdnerFehler
        if (-not (Test-Path -LiteralPath $fehlerOrdner)) { [void](New-Item -ItemType Directory -Path $fehlerOrdner -Force) }
        $ziel = Join-Path $fehlerOrdner ('{0}_{1:yyyyMMdd_HHmmss}{2}' -f $Datei.BaseName, (Get-Date), $Datei.Extension)
        try {
            if (Test-Path -LiteralPath $Datei.FullName) { Move-Item -LiteralPath $Datei.FullName -Destination $ziel -Force }
            Set-Content -LiteralPath ($ziel + '.log') -Encoding UTF8 -Value @(
                "Fehler bei der Verarbeitung von $($Datei.Name) am $(Get-Date -Format 'dd.MM.yyyy HH:mm:ss'):",
                '',
                $msg,
                '',
                'Die bisherigen Daten in Parts, Bom und Bom_Ges wurden NICHT veraendert.',
                'Excel korrigieren und erneut in den Ordner Stuecklisten-XML-Export legen.'
            )
        } catch {
            Write-Log "FEHLER: Excel konnte nicht nach Fehler\ verschoben werden: $($_.Exception.Message)"
        }
    }
}

# --- Nur eine Ueberwachung pro Ordner -------------------------------------
$sha = New-Object System.Security.Cryptography.SHA1Managed
$hash = ([BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($script:Wurzel.ToLowerInvariant())))).Replace('-', '').Substring(0, 16)
$mutex = New-Object System.Threading.Mutex($false, "Local\StuecklistenExport_$hash")
$hatMutex = $false
try { $hatMutex = $mutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $hatMutex = $true }
if (-not $hatMutex) { Write-Log 'Ueberwachung laeuft bereits - zweiter Start beendet.'; exit 0 }

$script:LogDatei = New-Protokoll
Set-Content -LiteralPath $script:PidDatei -Value $PID -Encoding ASCII
foreach ($name in $script:OrdnerStueckliste, $script:OrdnerParts, $script:OrdnerBom, $script:OrdnerBomGes) {
    $o = Join-Path $script:Wurzel $name
    if (-not (Test-Path -LiteralPath $o)) { [void](New-Item -ItemType Directory -Path $o -Force) }
}
Write-Log "Ueberwachung gestartet (PID $PID): $($script:Wurzel)"

# --- Hauptschleife --------------------------------------------------------
$gesehen = @{}   # Pfad -> Groesse|Aenderungszeit; erst verarbeiten, wenn zweimal gleich (fertig kopiert)
try {
    while ($true) {
        try {
            $dateien = @(Get-ChildItem -LiteralPath $script:Wurzel -File -ErrorAction Stop | Where-Object {
                ('.xls', '.xlsx', '.xlsm') -contains $_.Extension.ToLowerInvariant() -and -not $_.Name.StartsWith('~$')
            })
            foreach ($f in $dateien) {
                $sig = '{0}|{1}' -f $f.Length, $f.LastWriteTimeUtc.Ticks
                if ($gesehen[$f.FullName] -ne $sig) { $gesehen[$f.FullName] = $sig; continue }
                if (-not (Test-DateiFrei $f.FullName)) { continue }
                $gesehen.Remove($f.FullName)
                Invoke-Verarbeitung $f
            }
            # Eintraege fuer nicht mehr vorhandene Dateien entfernen
            foreach ($k in @($gesehen.Keys)) { if (-not (Test-Path -LiteralPath $k)) { $gesehen.Remove($k) } }
        } catch {
            Write-Log "FEHLER in der Ueberwachung: $($_.Exception.Message)"
        }
        Start-Sleep -Seconds $IntervallSekunden
    }
} finally {
    Write-Log 'Ueberwachung beendet.'
    if ($hatMutex) { $mutex.ReleaseMutex() }
}
