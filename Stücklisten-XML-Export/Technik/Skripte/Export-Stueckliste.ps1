<#
    Stuecklisten-XML-Export - eigentliche Logik

    Liest eine Stuecklisten-Excel (.xlsx, auch wenn sie .xls heisst; nur Blatt "Stueckliste")
    und erzeugt daraus:
      Parts\    eine XML pro Teil (auch Baugruppen und Hauptbaugruppe)      (Vorlage 1)
      Bom\      eine Stueckliste pro Baugruppe (Baugruppe + ihre Teile)      (Vorlage 2)
      Bom_Ges\  eine Stueckliste pro Hauptbaugruppe (+ alle 6-stelligen)     (Vorlage 3)

    Aufruf manuell (zum Testen):
      powershell -ExecutionPolicy Bypass -File Export-Stueckliste.ps1 -ExcelPath "C:\...\240059-11.xls"

    Wird vom Ueberwachungsskript (Watch-Ordner.ps1) per Dot-Sourcing eingebunden.

    Hinweis: Datei bewusst nur mit ASCII-Zeichen geschrieben (Windows PowerShell 5.1 liest
    Skripte ohne BOM als ANSI). Umlaute werden ueber [char]-Codes erzeugt.
#>
[CmdletBinding()]
param(
    [string]$ExcelPath,
    [string]$Root
)

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

# ---------------------------------------------------------------------------
# Konstanten
# ---------------------------------------------------------------------------
$script:CH_UE   = [string][char]0x00FC   # ue
$script:CH_DM   = [string][char]0x00D8   # Durchmesser-Zeichen (gross)
$script:CH_DM2  = [string][char]0x00F8   # Durchmesser-Zeichen (klein)
$script:CH_PM   = [string][char]0x00B1   # plus/minus
$script:CH_MAL  = [string][char]0x00D7   # Malzeichen
$script:Inv     = [System.Globalization.CultureInfo]::InvariantCulture

$script:OrdnerStueckliste = 'St' + $script:CH_UE + 'ckliste'
$script:OrdnerParts       = 'Parts'
$script:OrdnerBom         = 'Bom'
$script:OrdnerBomGes      = 'Bom_Ges'
$script:OrdnerFehler      = 'Fehler'

$script:NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$script:NS_REL  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$script:NS_PREL = 'http://schemas.openxmlformats.org/package/2006/relationships'

# Reihenfolge der Attribute in Parts-XML (Vorlage 1)
$script:PartsAttribute = @(
    'DIM3','ERSATZTEIL','GEWICHT','HALBZEUG','HERSTELLER','HERSTELLERNUMMER','DIM2','DIM1',
    'CLASSNAME','MATERIAL','NAME','NORM','OBERFLAECHE','DB_CREATE_DATE','DB_OWNER','OSM_VERSION_ID',
    'PART_ASSEMBLY','RELEASE_DATE','RELEASED_BY','EINHEIT','VERSCHLEISSTEIL','VERSION','VORLAGETEIL',
    'VORZUGSTEIL','ZG_VERSION','ZUSCHNITTSBREITE','ZUSCHNITTSLAENGE','CLASSTYP','CREATE_DATE','ELID',
    'LAST_MODIFIED_BY','LAST_MODIFIED_DATE','BESITZER','PROJECT_ID','SFU','STATE','STATE_DATE',
    'UNIQUE_ID','ABMESSUNG','AEND_BEMERKUNG','APPROVED_AT','APPROVED_BY','BEHANDLUNG','BEZEICHNUNG3',
    'BEZEICHNUNG3_EN','BEZEICHNUNG4','BEZEICHNUNG4_EN','DESCRIPTION','DESCRIPTION2','DESCRIPTION2_EN',
    'DESCRIPTION_EN'
)
$script:PartsDateTime = @('DB_CREATE_DATE','RELEASE_DATE','CREATE_DATE','LAST_MODIFIED_DATE','STATE_DATE','APPROVED_AT')

# Reihenfolge der <top>-Parameter in Bom (Vorlage 2, ohne modellspezifische TS-AM-STL-ATTRIBUTE-*)
$script:BomTopParameter = @(
    'WERKSTOFF','ERSTELLER','BOM_CREATE_DATE','BOM_CREATE_DATE2','ID_NAME','DB-PREF_VERSION',
    'DB-PREF_UNIQUE_ID_STRING','DB-PREF_LASTUPDATE_DATE','DB-PREF_ELID','DB-PREF_CLASS_NAME',
    'DB-PREF_CLASS_TYPE','DB-PREF_CREATE_DATE','GEWICHT_GEWICHT','GEWICHT_EINHEIT',
    'SolidPower_bom_doc_attributes_read_STATE_STATE','SolidPower_bom_doc_attributes_read_STATE_CLASS-TYPE',
    'bom-indicator_BOM_INDICATOR','bom-indicator_CLASS-TYPE','bom-quantities__LINK_SPARES',
    'bom-quantities_CLASS-TYPE','bom-quantities__LINK_OVERWRITES','DB-GREF_PL_LOADMODE',
    'DB-GREF_INSEPARABLE','DB-GREF_FILETYPE','DB-GREF_LOAD_TYPE','DB-GREF_PL_ObjectType',
    'DB-GREF_PL_UNTOUCHABLE','DB-GREF_LOAD_GFX','DB-GREF_PL_BASETYPE','DB-GREF_PL_PARTIALFLAG',
    'SCHWEISSTOLERANZ_SCHWEISSTOLERANZ','SolidPower_bom_part_attributes_read_NAME_NAME',
    'SolidPower_bom_part_attributes_read_NAME_CLASS-TYPE','ALLGEMEINTOLERANZ_ALLGEMEINTOLERANZ',
    'VORLAGETEIL_VORLAGETEIL','SolidPower_bom_part_attributes_SCHWEISSTOLERANZ_SCHWEISSTOLERANZ',
    'SolidPower_bom_part_attributes_SCHWEISSTOLERANZ_CLASS-TYPE','SolidPower_bom_part_attributes_DIM3_DIM3',
    'SolidPower_bom_part_attributes_DIM3_CLASS-TYPE','DIM1_DIM1',
    'TS-SD-STL-ROUGH-MACHINED_WITH-CONTAINERS-IN-ASSEMBLIES','TS-SD-STL-ROUGH-MACHINED_ADD-DIAMETER-CHAR',
    'TS-SD-STL-ROUGH-MACHINED_WITH-CONTAINERS-IN-PARTS','TS-SD-STL-ROUGH-MACHINED_DIM',
    'TS-SD-STL-ROUGH-MACHINED_ADD-VALUE2','TS-SD-STL-ROUGH-MACHINED_ADD-VALUE',
    'TS-SD-STL-ROUGH-MACHINED_DIGITS','TS-SD-STL-ROUGH-MACHINED_UNITS',
    'TS-SD-STL-ROUGH-MACHINED_Z-DIR-LOCAL','TS-SD-STL-ROUGH-MACHINED_ADD-MITER-SQUARE',
    'TS-SD-STL-ROUGH-MACHINED_ADD-VALUE3','TS-SD-STL-ROUGH-MACHINED_X-DIR-LOCAL',
    'TS-SD-STL-ROUGH-MACHINED_TIME','DIM2_DIM2','SolidPower_bom_part_attributes_GEWICHT_GEWICHT',
    'SolidPower_bom_part_attributes_GEWICHT_CLASS-TYPE','TS-SD-STL-WEIGHT_TIME','TS-SD-STL-WEIGHT_DIGITS',
    'TS-SD-STL-WEIGHT_ACCURACY','TS-SD-STL-WEIGHT_UNITS','INDEX_INDEX','STATUS_STATUS',
    'BEMERKUNG_BEMERKUNG','KONSTRUKTEUR_KONSTRUKTEUR','ROHMATERIAL_ROHMATERIAL',
    'ATTR_TO_VALID_NAME_---------------_---------------','ZUSCHNITTSBREITE_ZUSCHNITTSBREITE',
    'ZUSCHNITTSLAENGE_ZUSCHNITTSLAENGE','HALBZEUG_HALBZEUG',
    'SolidPower_bom_part_attributes_VORZUGSTEIL_VORZUGSTEIL','SolidPower_bom_part_attributes_VORZUGSTEIL_CLASS-TYPE',
    'VORZUGSTEIL_VORZUGSTEIL','SolidPower_bom_part_attributes_ALLGEMEINTOLERANZ_ALLGEMEINTOLERANZ',
    'SolidPower_bom_part_attributes_ALLGEMEINTOLERANZ_CLASS-TYPE','SolidPower_bom_part_attributes_VORLAGETEIL_VORLAGETEIL',
    'SolidPower_bom_part_attributes_VORLAGETEIL_CLASS-TYPE','SolidPower_bom_part_attributes_VERSCHLEISSTEIL_VERSCHLEISSTEIL',
    'SolidPower_bom_part_attributes_VERSCHLEISSTEIL_CLASS-TYPE','VERSCHLEISSTEIL_VERSCHLEISSTEIL',
    'SolidPower_bom_part_attributes_ERSATZTEIL_ERSATZTEIL','SolidPower_bom_part_attributes_ERSATZTEIL_CLASS-TYPE',
    'ERSATZTEIL_ERSATZTEIL','NORM_NORM','ABMESSUNG_ABMESSUNG','HERSTELLERNUMMER_HERSTELLERNUMMER',
    'HERSTELLER_HERSTELLER','BEHANDLUNG_BEHANDLUNG','OBERFLAECHE_OBERFLAECHE','DB-DREF_VERSION',
    'DB-DREF_MODEL_ID','DB-DREF_ELID','DB-DREF_UNIQUE_ID_STRING','DB-DREF_LASTUPDATE_DATE',
    'DB-DREF_MODEL_ID_VERS','DB-DREF_CLASS_NAME','DB-DREF_NAME','DB-DREF_INSTANCE_NAME',
    'DB-DREF_CREATE_DATE','DB-DREF_CLASS_TYPE','SolidPower_bom_part_attributes_DIM2_DIM2',
    'SolidPower_bom_part_attributes_DIM2_CLASS-TYPE','SolidPower_bom_part_attributes_DIM1_DIM1',
    'SolidPower_bom_part_attributes_DIM1_CLASS-TYPE','DB-PUPD_DIM1','DB-PUPD_GEWICHT','DB-PUPD_DIM2',
    'DB-PUPD_DIM3','BENENNUNG4_BENENNUNG4','BENENNUNG3_BENENNUNG3','BENENNUNG2_EN_BENENNUNG2_EN',
    'BEZEICHNUNG2_BEZEICHNUNG2','SolidPower_bom_part_attributes_DESCRIPTION_EN_DESCRIPTION_EN',
    'SolidPower_bom_part_attributes_DESCRIPTION_EN_CLASS-TYPE','BENENNUNG_EN_BENENNUNG_EN',
    'SolidPower_bom_part_attributes_DESCRIPTION_DESCRIPTION','SolidPower_bom_part_attributes_DESCRIPTION_CLASS-TYPE',
    'BEZEICHNUNG_BEZEICHNUNG','VERSION_VERSION','ARTIKELNR_ARTIKELNR','WERKSTOFF_WERKSTOFF','DIM3_DIM3'
)

# Reihenfolge der <top>-Parameter in Bom_Ges (Vorlage 3)
$script:BomGesTopParameter = @(
    'WERKSTOFF','ERSTELLER','BOM_CREATE_DATE','BOM_CREATE_DATE2','ID_NAME','DB-PREF_VERSION',
    'DB-PREF_UNIQUE_ID_STRING','DB-PREF_LASTUPDATE_DATE','DB-PREF_ELID','DB-PREF_CLASS_NAME',
    'DB-PREF_CLASS_TYPE','DB-PREF_CREATE_DATE','aktuelle_ArtNr_aktuelle_ArtNr','DB-DREF_VERSION',
    'DB-DREF_MODEL_ID','DB-DREF_ELID','DB-DREF_UNIQUE_ID_STRING','DB-DREF_LASTUPDATE_DATE',
    'DB-DREF_MODEL_ID_VERS','DB-DREF_CLASS_NAME','DB-DREF_NAME','DB-DREF_INSTANCE_NAME',
    'DB-DREF_CREATE_DATE','DB-DREF_CLASS_TYPE','STATUS_STATUS','DIM2_DIM2','DIM1_DIM1',
    'BENENNUNG3_BENENNUNG3','SolidPower_bom_part_attributes_DIM3_CLASS-TYPE',
    'SolidPower_bom_part_attributes_DIM3_DIM3','DB-GREF_PL_LOADMODE','DB-GREF_INSEPARABLE',
    'DB-GREF_FILETYPE','DB-GREF_LOAD_TYPE','DB-GREF_PL_ObjectType','DB-GREF_PL_UNTOUCHABLE',
    'DB-GREF_LOAD_GFX','DB-GREF_PL_BASETYPE','DB-GREF_PL_PARTIALFLAG','DIM3_DIM3','INDEX_INDEX',
    'SolidPower_bom_doc_attributes_read_STATE_STATE','SolidPower_bom_doc_attributes_read_STATE_CLASS-TYPE',
    'bom-indicator_BOM_INDICATOR','bom-indicator_CLASS-TYPE','bom-quantities__LINK_SPARES',
    'bom-quantities_CLASS-TYPE','bom-quantities__LINK_OVERWRITES',
    'SolidPower_bom_part_attributes_read_NAME_CLASS-TYPE','SolidPower_bom_part_attributes_read_NAME_NAME',
    'KONSTRUKTEUR_KONSTRUKTEUR','ROHMATERIAL_ROHMATERIAL','ATTR_TO_VALID_NAME_---------------_---------------',
    'ZUSCHNITTSBREITE_ZUSCHNITTSBREITE','ZUSCHNITTSLAENGE_ZUSCHNITTSLAENGE','HALBZEUG_HALBZEUG',
    'SolidPower_bom_part_attributes_VORZUGSTEIL_VORZUGSTEIL','SolidPower_bom_part_attributes_VORZUGSTEIL_CLASS-TYPE',
    'VORZUGSTEIL_VORZUGSTEIL','SolidPower_bom_part_attributes_SCHWEISSTOLERANZ_SCHWEISSTOLERANZ',
    'SolidPower_bom_part_attributes_SCHWEISSTOLERANZ_CLASS-TYPE','SCHWEISSTOLERANZ_SCHWEISSTOLERANZ',
    'SolidPower_bom_part_attributes_ALLGEMEINTOLERANZ_CLASS-TYPE','SolidPower_bom_part_attributes_ALLGEMEINTOLERANZ_ALLGEMEINTOLERANZ',
    'ALLGEMEINTOLERANZ_ALLGEMEINTOLERANZ','SolidPower_bom_part_attributes_VERSCHLEISSTEIL_VERSCHLEISSTEIL',
    'SolidPower_bom_part_attributes_VERSCHLEISSTEIL_CLASS-TYPE','VERSCHLEISSTEIL_VERSCHLEISSTEIL',
    'SolidPower_bom_part_attributes_ERSATZTEIL_CLASS-TYPE','SolidPower_bom_part_attributes_ERSATZTEIL_ERSATZTEIL',
    'ERSATZTEIL_ERSATZTEIL','NORM_NORM','ABMESSUNG_ABMESSUNG','HERSTELLERNUMMER_HERSTELLERNUMMER',
    'HERSTELLER_HERSTELLER','BEHANDLUNG_BEHANDLUNG','OBERFLAECHE_OBERFLAECHE',
    'SolidPower_bom_part_attributes_GEWICHT_GEWICHT','SolidPower_bom_part_attributes_GEWICHT_CLASS-TYPE',
    'GEWICHT_GEWICHT','TS-SD-STL-WEIGHT_TIME','TS-SD-STL-WEIGHT_DIGITS','TS-SD-STL-WEIGHT_ACCURACY',
    'TS-SD-STL-WEIGHT_UNITS','SolidPower_bom_part_attributes_DIM1_CLASS-TYPE',
    'SolidPower_bom_part_attributes_DIM1_DIM1','BENENNUNG4_BENENNUNG4',
    'TS-SD-STL-ROUGH-MACHINED_WITH-CONTAINERS-IN-ASSEMBLIES','TS-SD-STL-ROUGH-MACHINED_ADD-DIAMETER-CHAR',
    'TS-SD-STL-ROUGH-MACHINED_WITH-CONTAINERS-IN-PARTS','TS-SD-STL-ROUGH-MACHINED_DIM',
    'TS-SD-STL-ROUGH-MACHINED_ADD-VALUE2','TS-SD-STL-ROUGH-MACHINED_ADD-VALUE',
    'TS-SD-STL-ROUGH-MACHINED_DIGITS','TS-SD-STL-ROUGH-MACHINED_UNITS',
    'TS-SD-STL-ROUGH-MACHINED_Z-DIR-LOCAL','TS-SD-STL-ROUGH-MACHINED_ADD-MITER-SQUARE',
    'TS-SD-STL-ROUGH-MACHINED_ADD-VALUE3','TS-SD-STL-ROUGH-MACHINED_X-DIR-LOCAL',
    'TS-SD-STL-ROUGH-MACHINED_TIME','BENENNUNG2_EN_BENENNUNG2_EN','BEZEICHNUNG2_BEZEICHNUNG2',
    'SolidPower_bom_part_attributes_DESCRIPTION_EN_DESCRIPTION_EN','SolidPower_bom_part_attributes_DESCRIPTION_EN_CLASS-TYPE',
    'BENENNUNG_EN_BENENNUNG_EN','SolidPower_bom_part_attributes_DESCRIPTION_CLASS-TYPE',
    'SolidPower_bom_part_attributes_DESCRIPTION_DESCRIPTION','BEZEICHNUNG_BEZEICHNUNG',
    'SolidPower_bom_part_attributes_VORLAGETEIL_VORLAGETEIL','SolidPower_bom_part_attributes_VORLAGETEIL_CLASS-TYPE',
    'VORLAGETEIL_VORLAGETEIL','VERSION_VERSION','ARTIKELNR_ARTIKELNR','WERKSTOFF_WERKSTOFF',
    'SolidPower_bom_part_attributes_DIM2_CLASS-TYPE','SolidPower_bom_part_attributes_DIM2_DIM2',
    'BEMERKUNG_BEMERKUNG'
)

# Reihenfolge der Parameter je <component> (identisch in Vorlage 2 und 3)
$script:KomponentenParameter = @(
    'ARTIKELNR','VERSION','VORLAGETEIL','BEZEICHNUNG','BENENNUNG_EN','BEZEICHNUNG2','BENENNUNG2_EN',
    'BENENNUNG3','BENENNUNG3_EN','BENENNUNG4','BENENNUNG4_EN','DIM1','DIM2','DIM3','WERKSTOFF',
    'GEWICHT','OBERFLAECHE','BEHANDLUNG','HERSTELLER','HERSTELLERNUMMER','ABMESSUNG','NORM',
    'ERSATZTEIL','VERSCHLEISSTEIL','ALLGEMEINTOLERANZ','SCHWEISSTOLERANZ','VORZUGSTEIL','HALBZEUG',
    'ZUSCHNITTSLAENGE','ZUSCHNITTSBREITE','FERTIGUNGSRELEVANT','---------------','ROHMATERIAL',
    'KONSTRUKTEUR','BEMERKUNG','STATUS','INDEX','TOTAL_DIMENSIONS','BEZEICHNUNG_OR_ID',
    'SYSTEM_MODEL_ID','BEZEICHNUNG2_OR_ID','TOTAL_MASS'
)

# ---------------------------------------------------------------------------
# Hilfsfunktionen
# ---------------------------------------------------------------------------
function ConvertTo-Text([object]$Wert) {
    if ($null -eq $Wert) { return '' }
    return ([string]$Wert).Trim()
}

function Format-Zahl([string]$Roh) {
    # Excel speichert Zahlen mit Gleitkomma-Rauschen (z.B. 7.0000000000000007E-2) -> sauber formatieren
    $d = 0.0
    if ([double]::TryParse($Roh, [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$d)) {
        return ([math]::Round($d, 6)).ToString('0.######', $script:Inv)
    }
    return $Roh
}

function ConvertTo-Zahl([string]$Text) {
    $d = 0.0
    $t = (ConvertTo-Text $Text) -replace ',', '.'
    if ([double]::TryParse($t, [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$d)) { return $d }
    return $null
}

function Get-NormalisiertesLabel([string]$Text) {
    return ((ConvertTo-Text $Text).ToLowerInvariant() -replace '[\s\.:]', '')
}

function ConvertTo-XmlText([string]$Text) {
    if ($null -eq $Text) { return '' }
    return [System.Security.SecurityElement]::Escape($Text)
}

function Get-SpaltenIndex([string]$Buchstaben) {
    $n = 0
    foreach ($c in $Buchstaben.ToUpperInvariant().ToCharArray()) { $n = $n * 26 + ([int]$c - 64) }
    return $n
}

# ---------------------------------------------------------------------------
# Excel (.xlsx) lesen - ohne installiertes Excel
# ---------------------------------------------------------------------------
function Get-Zelle($Zeile, $Spalte) {
    # Zellwert als Text; '' wenn Spalte nicht vorhanden oder Zelle leer
    if ($null -eq $Spalte -or $null -eq $Zeile) { return '' }
    return ConvertTo-Text $Zeile[$Spalte]
}

function Get-ZipXml($Zip, [string]$Name) {
    $e = $Zip.GetEntry($Name)
    if (-not $e) { return $null }
    $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
    try {
        $x = New-Object System.Xml.XmlDocument
        $x.LoadXml($sr.ReadToEnd())
        return $x
    } finally { $sr.Dispose() }
}

function Read-XlsxBlatt {
    <# Liefert Hashtable: Zeilennummer -> Hashtable(Spaltenindex -> Text) #>
    param([string]$Pfad, [string]$BlattName)

    $fs = [System.IO.File]::Open($Pfad, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
        } catch {
            throw "Die Datei ist keine gueltige Excel-Datei im .xlsx-Format (alte .xls-Dateien werden nicht unterstuetzt)."
        }

        $wb = Get-ZipXml $zip 'xl/workbook.xml'
        if (-not $wb) { throw "xl/workbook.xml fehlt - keine gueltige Excel-Datei." }
        $nsm = New-Object System.Xml.XmlNamespaceManager($wb.NameTable)
        $nsm.AddNamespace('s', $script:NS_MAIN)

        $ziel = Get-NormalisiertesLabel $BlattName
        $blatt = $null
        $namen = @()
        foreach ($sh in $wb.SelectNodes('//s:sheets/s:sheet', $nsm)) {
            $namen += $sh.GetAttribute('name')
            if ((Get-NormalisiertesLabel $sh.GetAttribute('name')) -eq $ziel) { $blatt = $sh }
        }
        if (-not $blatt) { throw "Blatt '$BlattName' nicht gefunden. Vorhandene Blaetter: $($namen -join ', ')" }
        $rid = $blatt.GetAttribute('id', $script:NS_REL)

        $rels = Get-ZipXml $zip 'xl/_rels/workbook.xml.rels'
        $rnsm = New-Object System.Xml.XmlNamespaceManager($rels.NameTable)
        $rnsm.AddNamespace('r', $script:NS_PREL)
        $rel = $rels.SelectSingleNode("//r:Relationship[@Id='$rid']", $rnsm)
        if (-not $rel) { throw "Verweis auf Blatt '$BlattName' fehlt in der Excel-Datei." }
        $target = $rel.GetAttribute('Target')
        if ($target.StartsWith('/')) { $target = $target.TrimStart('/') } else { $target = 'xl/' + $target }

        # Gemeinsame Zeichenketten
        $strings = New-Object System.Collections.Generic.List[string]
        $ss = Get-ZipXml $zip 'xl/sharedStrings.xml'
        if ($ss) {
            $snsm = New-Object System.Xml.XmlNamespaceManager($ss.NameTable)
            $snsm.AddNamespace('s', $script:NS_MAIN)
            foreach ($si in $ss.SelectNodes('//s:si', $snsm)) {
                $teile = foreach ($t in $si.SelectNodes('s:t | s:r/s:t', $snsm)) { $t.InnerText }
                $strings.Add(($teile -join ''))
            }
        }

        $sheet = Get-ZipXml $zip $target
        if (-not $sheet) { throw "Blattinhalt '$target' fehlt in der Excel-Datei." }
        $wnsm = New-Object System.Xml.XmlNamespaceManager($sheet.NameTable)
        $wnsm.AddNamespace('s', $script:NS_MAIN)

        $zeilen = @{}
        foreach ($row in $sheet.SelectNodes('//s:sheetData/s:row', $wnsm)) {
            $zellen = @{}
            foreach ($c in $row.SelectNodes('s:c', $wnsm)) {
                $typ = $c.GetAttribute('t')
                $wert = $null
                if ($typ -eq 'inlineStr') {
                    $wert = (@(foreach ($t in $c.SelectNodes('s:is/s:t | s:is/s:r/s:t', $wnsm)) { $t.InnerText }) -join '')
                } else {
                    $v = $c.SelectSingleNode('s:v', $wnsm)
                    if ($v) {
                        switch ($typ) {
                            's'     { $wert = $strings[[int]$v.InnerText] }
                            'str'   { $wert = $v.InnerText }
                            'b'     { $wert = $v.InnerText }
                            'e'     { $wert = '' }
                            default { $wert = Format-Zahl $v.InnerText }
                        }
                    }
                }
                $wert = ConvertTo-Text $wert
                if ($wert -ne '') {
                    $ref = $c.GetAttribute('r') -replace '\d', ''
                    $zellen[(Get-SpaltenIndex $ref)] = $wert
                }
            }
            if ($zellen.Count -gt 0) { $zeilen[[int]$row.GetAttribute('r')] = $zellen }
        }
        return $zeilen
    } finally {
        $fs.Dispose()
    }
}

# ---------------------------------------------------------------------------
# Fertigmass -> DIM1..3 / HERSTELLERNUMMER
# ---------------------------------------------------------------------------
function ConvertFrom-Fertigmass([string]$Text) {
    $erg = [ordered]@{ DIM1 = ''; DIM2 = ''; DIM3 = ''; Herstellernummer = ''; Abmessung = ''; Gesamt = '' }
    $t = ConvertTo-Text $Text
    if ($t -eq '') { return $erg }

    # "Art.Nr.: 174397" -> Herstellernummer
    if ($t -match '^(?i)art\.?\s*-?\s*nr\.?\s*:?\s*(.*)$') {
        $erg.Herstellernummer = $Matches[1].Trim()
        return $erg
    }

    $s = $t -replace '^(?i)l\s*=\s*', '' -replace '(?i)\s*lang$', ''
    $s = $s.Replace($script:CH_MAL, 'x').Replace('X', 'x').Replace('*', 'x')
    $toleranz = '^(?:[A-Za-z]{1,2}\d{1,2}|[' + $script:CH_PM + '+\-]\s*\d+(?:[.,]\d+)?(?:\s*/\s*[+\-]\s*\d+(?:[.,]\d+)?)?)$'

    $passung = '^[A-Za-z]{1,2}\d{1,2}$'   # ISO-Passung wie g6, h9, H7

    $teile = New-Object System.Collections.Generic.List[object]
    $ok = $true
    foreach ($teil in ($s -split 'x')) {
        $p = $teil.Trim()
        $durchmesser = $false
        if ($p.StartsWith($script:CH_DM) -or $p.StartsWith($script:CH_DM2)) {
            $durchmesser = $true; $p = $p.Substring(1).Trim()
        } elseif ($p -cmatch '^M\d') {
            # Gewinde M20 -> Durchmesser 20
            $durchmesser = $true; $p = $p.Substring(1)
        }
        if ($p -notmatch '^(\d+(?:[.,]\d+)?)') { $ok = $false; break }
        $zahl = $Matches[1] -replace ',', '.'
        $rest = $p.Substring($Matches[1].Length).Trim()
        if ($rest -ne '' -and $rest -notmatch $toleranz) { $ok = $false; break }   # z.B. "6002-2RSR"
        $teile.Add([pscustomobject]@{ Zahl = $zahl; Durchmesser = $durchmesser; Passung = ($rest -match $passung) })
    }

    if (-not $ok -or $teile.Count -eq 0) {
        # kein Mass (z.B. Lagerbezeichnung "6002-2RSR") -> Herstellernummer UND Abmessung
        $erg.Herstellernummer = $t
        $erg.Abmessung = $t
        return $erg
    }

    $werte = New-Object System.Collections.Generic.List[string]
    $mitPassung = @($teile | Where-Object { $_.Passung })
    if ($teile.Count -eq 2 -and -not ($teile | Where-Object { $_.Durchmesser }) -and $mitPassung.Count -eq 1) {
        # Rundteil ohne Durchmesser-Zeichen, erkennbar an der Passung: "25g6x175" -> 175 x 25 x 25
        $d = $mitPassung[0].Zahl
        $l = @($teile | Where-Object { -not $_.Passung })[0].Zahl
        $werte.Add($l); $werte.Add($d); $werte.Add($d)
    } else {
        foreach ($tp in $teile) {
            $werte.Add($tp.Zahl)
            if ($tp.Durchmesser) { $werte.Add($tp.Zahl) }  # Durchmesser 65 x 15 -> 65 x 65 x 15
        }
    }
    if ($werte.Count -ge 1) { $erg.DIM1 = $werte[0] }
    if ($werte.Count -ge 2) { $erg.DIM2 = $werte[1] }
    if ($werte.Count -ge 3) { $erg.DIM3 = $werte[2] }
    $erg.Gesamt = (@($werte | Select-Object -First 3) -join 'x')
    return $erg
}

# ---------------------------------------------------------------------------
# Stueckliste einlesen und Struktur aufbauen
# ---------------------------------------------------------------------------
function Read-Stueckliste {
    param([string]$ExcelPfad)

    $zeilen = Read-XlsxBlatt -Pfad $ExcelPfad -BlattName $script:OrdnerStueckliste
    $warnungen = New-Object System.Collections.Generic.List[string]

    # Kopfzeile der Tabelle suchen ("Teil Nr.")
    $kopfZeile = $null
    foreach ($r in ($zeilen.Keys | Sort-Object)) {
        foreach ($c in $zeilen[$r].Keys) {
            if ((Get-NormalisiertesLabel $zeilen[$r][$c]) -eq 'teilnr') { $kopfZeile = $r; break }
        }
        if ($kopfZeile) { break }
    }
    if (-not $kopfZeile) { throw "Tabellenkopf mit 'Teil Nr.' im Blatt Stueckliste nicht gefunden." }

    # Spalten zuordnen
    $sp = @{}
    foreach ($c in $zeilen[$kopfZeile].Keys) {
        $n = Get-NormalisiertesLabel $zeilen[$kopfZeile][$c]
        if     ($n -eq 'teilnr')               { $sp.TeilNr = $c }
        elseif ($n -eq 'ind')                  { $sp.Ind = $c }
        elseif ($n -eq 'menge')                { $sp.Menge = $c }
        elseif ($n -eq 'benennung1')           { $sp.Ben1 = $c }
        elseif ($n -eq 'benennung2')           { $sp.Ben2 = $c }
        elseif ($n -eq 'hersteller')           { $sp.Hersteller = $c }
        elseif ($n.StartsWith('fertigma'))     { $sp.Fertigmass = $c }
        elseif ($n -eq 'werkstoff')            { $sp.Werkstoff = $c }
        elseif ($n -eq 'norm')                 { $sp.Norm = $c }
        elseif ($n -like 'st*ckgewicht*')      { $sp.Gewicht = $c }
        elseif ($n -eq 'ofl')                  { $sp.OFL = $c }
    }
    foreach ($pflicht in 'TeilNr', 'Menge', 'Ben1') {
        if (-not $sp.ContainsKey($pflicht)) { throw "Pflichtspalte '$pflicht' im Tabellenkopf nicht gefunden." }
    }

    # Kopfdaten (Label -> Wert darunter bzw. rechts daneben)
    $kopf = @{}
    foreach ($r in ($zeilen.Keys | Where-Object { $_ -lt $kopfZeile })) {
        foreach ($c in $zeilen[$r].Keys) {
            $n = Get-NormalisiertesLabel $zeilen[$r][$c]
            $unten  = if ($zeilen.ContainsKey($r + 1)) { $zeilen[$r + 1][$c] } else { $null }
            $rechts = $zeilen[$r][$c + 1]
            switch ($n) {
                'projekt'               { $kopf.Projekt = ConvertTo-Text $unten }
                'baugruppe'             { $kopf.Hauptbaugruppe = ConvertTo-Text $unten }
                'baugruppenbezeichnung' { $kopf.Bezeichnung = ConvertTo-Text $unten }
                'baugruppegesamt'       { $kopf.Gewicht = ConvertTo-Text $rechts }
                'erstellername'         { $kopf.Ersteller = ConvertTo-Text $rechts }
                'index'                 { $kopf.Index = ConvertTo-Text $rechts }
            }
        }
    }
    if ($kopf.Projekt -notmatch '^\d{6}$') { throw "Projektnummer '$($kopf.Projekt)' ist nicht 6-stellig." }
    $hbg = ConvertTo-Text $kopf.Hauptbaugruppe
    if ($hbg -match '^\d{1,2}$') { $hbg = $hbg.PadLeft(2, '0') }
    if ($hbg -notmatch '^\d{2}$') { throw "Hauptbaugruppe '$($kopf.Hauptbaugruppe)' ist nicht 2-stellig." }
    $projekt = $kopf.Projekt

    # Positionen einlesen
    $positionen = New-Object System.Collections.Generic.List[object]
    $nachNr = @{}
    foreach ($r in ($zeilen.Keys | Where-Object { $_ -gt $kopfZeile } | Sort-Object)) {
        $z = $zeilen[$r]
        $nr = Get-Zelle $z $sp.TeilNr
        if ($nr -eq '') { continue }
        if ($nr -match '^(\d{6})$') { $eltern = $null }
        elseif ($nr -match '^(\d{6})-(\d{2})$') { $eltern = $Matches[1] }
        else { $warnungen.Add("Zeile ${r}: Teil Nr. '$nr' hat kein gueltiges Format und wird uebersprungen."); continue }
        if ($nachNr.ContainsKey($nr)) { $warnungen.Add("Zeile ${r}: Teil Nr. '$nr' doppelt - zweiter Eintrag wird uebersprungen."); continue }

        $mengeText = Get-Zelle $z $sp.Menge
        $menge = ConvertTo-Zahl $mengeText
        if ($null -eq $menge -or $menge -le 0) {
            $warnungen.Add("Zeile ${r}: Teil Nr. '$nr' hat keine gueltige Menge ('$mengeText') - es wird 1 verwendet.")
            $menge = 1.0
        }
        $mass = ConvertFrom-Fertigmass $(Get-Zelle $z $sp.Fertigmass)

        $pos = [pscustomobject]@{
            Zeile            = $r
            TeilNr           = $nr
            ElternNr         = $eltern
            ArtikelNr        = "$projekt-$nr"
            Ind              = Get-Zelle $z $sp.Ind
            Menge            = $menge
            Ben1             = Get-Zelle $z $sp.Ben1
            Ben2             = Get-Zelle $z $sp.Ben2
            Hersteller       = Get-Zelle $z $sp.Hersteller
            Herstellernummer = $mass.Herstellernummer
            Abmessung        = $mass.Abmessung
            DIM1             = $mass.DIM1
            DIM2             = $mass.DIM2
            DIM3             = $mass.DIM3
            Abmessungen      = $mass.Gesamt
            Werkstoff        = Get-Zelle $z $sp.Werkstoff
            Norm             = Get-Zelle $z $sp.Norm
            Gewicht          = Get-Zelle $z $sp.Gewicht
            OFL              = Get-Zelle $z $sp.OFL
            Vorlage          = ''
            IstBaugruppe     = $false
            Kinder           = New-Object System.Collections.Generic.List[object]
        }
        $positionen.Add($pos)
        $nachNr[$nr] = $pos
    }
    if ($positionen.Count -eq 0) { throw "Keine Positionen in der Stueckliste gefunden." }

    # Teile ihren Baugruppen zuordnen
    foreach ($p in $positionen) {
        if ($p.ElternNr) {
            if ($nachNr.ContainsKey($p.ElternNr)) { $nachNr[$p.ElternNr].Kinder.Add($p) }
            else { $warnungen.Add("Teil '$($p.TeilNr)': Baugruppe '$($p.ElternNr)' fehlt in der Liste - Teil erscheint in keiner Bom.") }
        }
    }

    # VORLAGETEIL bestimmen
    foreach ($p in $positionen) {
        if ($p.ElternNr) { $p.Vorlage = 'LT'; continue }
        $endung = [int]$p.TeilNr.Substring(3, 3)
        if ($endung -ge 501 -and $endung -le 699)     { $p.Vorlage = 'KT' }
        elseif ($endung -ge 701 -and $endung -le 999) { $p.Vorlage = 'NT' }
        elseif ($p.Kinder.Count -gt 1)                { $p.Vorlage = 'FBG'; $p.IstBaugruppe = $true }
        elseif ($p.Kinder.Count -eq 1)                { $p.Vorlage = 'EBG'; $p.IstBaugruppe = $true }
        else {
            $p.Vorlage = 'LT'
            $warnungen.Add("Position '$($p.TeilNr)' hat keine Teile darunter - wird als Einzelteil (LT) behandelt.")
        }
        if (($p.Vorlage -eq 'KT' -or $p.Vorlage -eq 'NT') -and $p.Kinder.Count -gt 0) {
            $warnungen.Add("Position '$($p.TeilNr)' ist $($p.Vorlage), hat aber Teile darunter - keine Bom erzeugt.")
        }
    }

    $haupt = [pscustomobject]@{
        TeilNr = $hbg; ElternNr = $null; ArtikelNr = "$projekt-$hbg"; Ind = ConvertTo-Text $kopf.Index
        Menge = 1.0; Ben1 = ConvertTo-Text $kopf.Bezeichnung; Ben2 = ''; Hersteller = ''; Herstellernummer = ''; Abmessung = ''
        DIM1 = ''; DIM2 = ''; DIM3 = ''; Abmessungen = ''; Werkstoff = ''; Norm = ''
        Gewicht = ConvertTo-Text $kopf.Gewicht; OFL = ''; Vorlage = 'MBG'; IstBaugruppe = $true
        Kinder = @($positionen | Where-Object { -not $_.ElternNr })
    }

    return [pscustomobject]@{
        Projekt        = $projekt
        Hauptbaugruppe = $haupt
        Ersteller      = ConvertTo-Text $kopf.Ersteller
        Positionen     = $positionen
        Warnungen      = $warnungen
    }
}

# ---------------------------------------------------------------------------
# XML erzeugen
# ---------------------------------------------------------------------------
function New-PartsXml($Pos) {
    $w = @{
        DIM1 = $Pos.DIM1; DIM2 = $Pos.DIM2; DIM3 = $Pos.DIM3
        ERSATZTEIL = 'N'; VERSCHLEISSTEIL = 'N'; VORZUGSTEIL = 'N'
        GEWICHT = $Pos.Gewicht; HERSTELLER = $Pos.Hersteller; HERSTELLERNUMMER = $Pos.Herstellernummer
        CLASSNAME = 'MASTERDATA'; CLASSTYP = '$PARTDESC'
        MATERIAL = $Pos.Werkstoff; NAME = $Pos.ArtikelNr; NORM = $Pos.Norm; OBERFLAECHE = $Pos.OFL
        PART_ASSEMBLY = $(if ($Pos.IstBaugruppe) { 'true' } else { 'false' })
        ZG_VERSION = $Pos.Ind; VORLAGETEIL = $Pos.Vorlage; ABMESSUNG = $Pos.Abmessung
        DESCRIPTION = $Pos.Ben1; DESCRIPTION2 = $Pos.Ben2
    }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" ?><element classname="Stammdaten" id="">')
    foreach ($a in $script:PartsAttribute) {
        $typ = if ($script:PartsDateTime -contains $a) { 'dateTime' } else { 'string' }
        [void]$sb.Append('<attribute name="').Append($a).Append('" datatype="').Append($typ).Append('">')
        [void]$sb.Append((ConvertTo-XmlText ([string]$w[$a]))).Append('</attribute>')
    }
    [void]$sb.Append('</element>')
    return $sb.ToString()
}

function Get-TopWerte($Pos, $Ctx) {
    return @{
        'WERKSTOFF'        = 'UNDEFINED'
        'ERSTELLER'        = $Ctx.Ersteller
        'BOM_CREATE_DATE'  = $Ctx.Datum.ToString('d.M.yyyy', $script:Inv)
        'BOM_CREATE_DATE2' = $Ctx.Datum.ToString('dd.MM.yy', $script:Inv)
        'ID_NAME'          = $Pos.ArtikelNr
        'aktuelle_ArtNr_aktuelle_ArtNr'                 = $Pos.ArtikelNr
        'ARTIKELNR_ARTIKELNR'                           = $Pos.ArtikelNr
        'SolidPower_bom_part_attributes_read_NAME_NAME' = $Pos.ArtikelNr
        'GEWICHT_GEWICHT'                                 = $Pos.Gewicht
        'SolidPower_bom_part_attributes_GEWICHT_GEWICHT'  = $Pos.Gewicht
        'GEWICHT_EINHEIT'                                 = 'KG'
        'VORLAGETEIL_VORLAGETEIL'                                 = $Pos.Vorlage
        'SolidPower_bom_part_attributes_VORLAGETEIL_VORLAGETEIL'  = $Pos.Vorlage
        'DIM1_DIM1' = $Pos.DIM1; 'SolidPower_bom_part_attributes_DIM1_DIM1' = $Pos.DIM1
        'DIM2_DIM2' = $Pos.DIM2; 'SolidPower_bom_part_attributes_DIM2_DIM2' = $Pos.DIM2
        'DIM3_DIM3' = $Pos.DIM3; 'SolidPower_bom_part_attributes_DIM3_DIM3' = $Pos.DIM3
        'INDEX_INDEX'     = $Pos.Ind
        'VORZUGSTEIL_VORZUGSTEIL'         = 'N'; 'SolidPower_bom_part_attributes_VORZUGSTEIL_VORZUGSTEIL'         = 'N'
        'VERSCHLEISSTEIL_VERSCHLEISSTEIL' = 'N'; 'SolidPower_bom_part_attributes_VERSCHLEISSTEIL_VERSCHLEISSTEIL' = 'N'
        'ERSATZTEIL_ERSATZTEIL'           = 'N'; 'SolidPower_bom_part_attributes_ERSATZTEIL_ERSATZTEIL'           = 'N'
        'NORM_NORM'                         = $Pos.Norm
        'HERSTELLERNUMMER_HERSTELLERNUMMER' = $Pos.Herstellernummer
        'ABMESSUNG_ABMESSUNG'               = $Pos.Abmessung
        'HERSTELLER_HERSTELLER'             = $Pos.Hersteller
        'OBERFLAECHE_OBERFLAECHE'           = $Pos.OFL
        'WERKSTOFF_WERKSTOFF'               = $Pos.Werkstoff
        'BEZEICHNUNG2_BEZEICHNUNG2'         = $Pos.Ben2
        'BEZEICHNUNG_BEZEICHNUNG'                                 = $Pos.Ben1
        'SolidPower_bom_part_attributes_DESCRIPTION_DESCRIPTION'  = $Pos.Ben1
    }
}

function Get-KomponentenWerte($Pos, [double]$Menge) {
    return @{
        ARTIKELNR = $Pos.ArtikelNr; INDEX = $Pos.Ind; VORLAGETEIL = $Pos.Vorlage
        BEZEICHNUNG = $Pos.Ben1; BEZEICHNUNG2 = $Pos.Ben2
        DIM1 = $Pos.DIM1; DIM2 = $Pos.DIM2; DIM3 = $Pos.DIM3
        WERKSTOFF = $Pos.Werkstoff; GEWICHT = $Pos.Gewicht; OBERFLAECHE = $Pos.OFL
        HERSTELLER = $Pos.Hersteller; HERSTELLERNUMMER = $Pos.Herstellernummer; ABMESSUNG = $Pos.Abmessung; NORM = $Pos.Norm
        ERSATZTEIL = 'N'; VERSCHLEISSTEIL = 'N'; VORZUGSTEIL = 'N'
        TOTAL_DIMENSIONS   = $Pos.Abmessungen
        BEZEICHNUNG_OR_ID  = $(if ($Pos.Ben1) { $Pos.Ben1 } else { $Pos.ArtikelNr })
        SYSTEM_MODEL_ID    = $Pos.ArtikelNr
        BEZEICHNUNG2_OR_ID = $(if ($Pos.Ben2) { $Pos.Ben2 } else { $Pos.ArtikelNr })
    }
}

function Add-Parameter($Sb, [string]$Name, [string]$Wert) {
    [void]$Sb.Append('<parameter name="').Append((ConvertTo-XmlText $Name)).Append('" owner="model" value="')
    [void]$Sb.Append((ConvertTo-XmlText $Wert)).Append('"/>')
}

function New-BomXml {
    param($Kopf, $Kinder, [string[]]$TopParameter, [string]$ZielPfad, $Ctx, [switch]$MengeJeBaugruppe)

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="ISO-8859-1"?>').Append("`r`n")
    [void]$sb.Append('<bom name="').Append((ConvertTo-XmlText $ZielPfad)).Append('" created="')
    [void]$sb.Append($Ctx.Datum.ToString('d.M.yyyy', $script:Inv)).Append('" created_by="')
    [void]$sb.Append((ConvertTo-XmlText $Ctx.Ersteller)).Append('"><top>')

    $tw = Get-TopWerte $Kopf $Ctx
    foreach ($n in $TopParameter) {
        if ($n.EndsWith('_CLASS-TYPE')) {
            $wert = if ($n.StartsWith('SolidPower_bom_part')) { 'PART' } else { 'DOC' }
        } else { $wert = [string]$tw[$n] }
        Add-Parameter $sb $n $wert
    }

    $pos = 0
    foreach ($k in $Kinder) {
        $pos++
        # Menge in der Excel ist Gesamtmenge -> in der Bom pro Baugruppe (geteilt durch Menge der Baugruppe)
        $menge = if ($MengeJeBaugruppe -and $Kopf.Menge -gt 0) { $k.Menge / $Kopf.Menge } else { $k.Menge }
        $mengeText = ([math]::Round($menge, 6)).ToString('0.######', $script:Inv)
        [void]$sb.Append('<component name="').Append((ConvertTo-XmlText $k.ArtikelNr)).Append('" qty="')
        [void]$sb.Append($mengeText).Append('" pos="').Append($pos).Append('">')
        $kw = Get-KomponentenWerte $k $menge
        foreach ($n in $script:KomponentenParameter) { Add-Parameter $sb $n ([string]$kw[$n]) }
        [void]$sb.Append('</component>')
    }
    [void]$sb.Append('</top></bom>').Append("`r`n")
    return $sb.ToString()
}

function Write-Datei([string]$Pfad, [string]$Inhalt, [System.Text.Encoding]$Kodierung) {
    [System.IO.File]::WriteAllText($Pfad, $Inhalt, $Kodierung)
}

# ---------------------------------------------------------------------------
# Hauptablauf: eine Excel verarbeiten
# ---------------------------------------------------------------------------
function Invoke-StuecklistenExport {
    <#
      Verarbeitet eine Excel. Erzeugt alles zuerst in einem Temp-Ordner; erst wenn alles
      geklappt hat, werden die alten Daten in Parts/Bom/Bom_Ges/Stueckliste geloescht,
      die neuen Dateien verschoben und die Excel nach Stueckliste\ verschoben.
      Bei einem Fehler bleibt der alte Stand unveraendert und es wird eine Exception geworfen.
    #>
    param([Parameter(Mandatory)] [string]$ExcelPfad, [Parameter(Mandatory)] [string]$Wurzel)

    $ErrorActionPreference = 'Stop'
    $Wurzel = (Resolve-Path -LiteralPath $Wurzel).ProviderPath
    $daten = Read-Stueckliste -ExcelPfad $ExcelPfad
    $ctx = [pscustomobject]@{
        Ersteller = $daten.Ersteller
        Datum     = Get-Date
    }

    $utf8   = New-Object System.Text.UTF8Encoding($false)
    $latin1 = [System.Text.Encoding]::GetEncoding(28591)

    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ('StuecklistenExport_' + [guid]::NewGuid().ToString('N'))
    $tParts = Join-Path $temp $script:OrdnerParts
    $tBom   = Join-Path $temp $script:OrdnerBom
    $tGes   = Join-Path $temp $script:OrdnerBomGes
    foreach ($o in $tParts, $tBom, $tGes) { [void](New-Item -ItemType Directory -Path $o -Force) }

    try {
        $anzahl = @{ Parts = 0; Bom = 0; Bom_Ges = 0 }

        # Parts: alle Positionen + Hauptbaugruppe
        $alle = New-Object System.Collections.Generic.List[object]
        $alle.Add($daten.Hauptbaugruppe)
        foreach ($p in $daten.Positionen) { $alle.Add($p) }
        foreach ($p in $alle) {
            Write-Datei (Join-Path $tParts "$($p.ArtikelNr).xml") (New-PartsXml $p) $utf8
            $anzahl.Parts++
        }

        # Bom: eine pro Baugruppe (FBG / EBG)
        foreach ($p in ($daten.Positionen | Where-Object { $_.IstBaugruppe })) {
            $datei = "$($p.ArtikelNr).xml"
            $ziel  = Join-Path (Join-Path $Wurzel $script:OrdnerBom) $datei
            $xml = New-BomXml -Kopf $p -Kinder $p.Kinder -TopParameter $script:BomTopParameter -ZielPfad $ziel -Ctx $ctx -MengeJeBaugruppe
            Write-Datei (Join-Path $tBom $datei) $xml $latin1
            $anzahl.Bom++
        }

        # Bom_Ges: Hauptbaugruppe mit allen 6-stelligen Positionen
        $h = $daten.Hauptbaugruppe
        $datei = "$($h.ArtikelNr).xml"
        $ziel  = Join-Path (Join-Path $Wurzel $script:OrdnerBomGes) $datei
        $xml = New-BomXml -Kopf $h -Kinder $h.Kinder -TopParameter $script:BomGesTopParameter -ZielPfad $ziel -Ctx $ctx
        Write-Datei (Join-Path $tGes $datei) $xml $latin1
        $anzahl.Bom_Ges++

        # Alles erzeugt -> alte Daten ersetzen
        $zStueck = Join-Path $Wurzel $script:OrdnerStueckliste
        foreach ($name in $script:OrdnerParts, $script:OrdnerBom, $script:OrdnerBomGes, $script:OrdnerStueckliste) {
            $o = Join-Path $Wurzel $name
            if (-not (Test-Path -LiteralPath $o)) { [void](New-Item -ItemType Directory -Path $o -Force) }
            Get-ChildItem -LiteralPath $o -Force | Where-Object { $_.Name -ne '.gitkeep' } | Remove-Item -Recurse -Force
        }
        foreach ($name in $script:OrdnerParts, $script:OrdnerBom, $script:OrdnerBomGes) {
            Get-ChildItem -LiteralPath (Join-Path $temp $name) -File |
                Move-Item -Destination (Join-Path $Wurzel $name) -Force
        }
        Move-Item -LiteralPath $ExcelPfad -Destination (Join-Path $zStueck ([System.IO.Path]::GetFileName($ExcelPfad))) -Force

        return [pscustomobject]@{
            Projekt        = $daten.Projekt
            Hauptbaugruppe = $h.ArtikelNr
            Parts          = $anzahl.Parts
            Bom            = $anzahl.Bom
            Bom_Ges        = $anzahl.Bom_Ges
            Warnungen      = $daten.Warnungen
        }
    } finally {
        if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

# ---------------------------------------------------------------------------
# Direkter Aufruf (nicht beim Dot-Sourcing)
# ---------------------------------------------------------------------------
if ($MyInvocation.InvocationName -ne '.' -and $ExcelPath) {
    $ErrorActionPreference = 'Stop'
    if (-not $Root) { $Root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }
    $e = Invoke-StuecklistenExport -ExcelPfad $ExcelPath -Wurzel $Root
    "Fertig: Projekt $($e.Projekt), Hauptbaugruppe $($e.Hauptbaugruppe) - Parts: $($e.Parts), Bom: $($e.Bom), Bom_Ges: $($e.Bom_Ges)"
    foreach ($w in $e.Warnungen) { "WARNUNG: $w" }
}
