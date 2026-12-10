# Stückliste → XML-Umwandler (ERP-Import)

Wandelt eine Stücklisten-Excel (Vorlage V4.5, Blatt **„Stückliste“**) automatisch in die XML-Dateien für den ERP-Import um.
Umgesetzt in reinem Windows PowerShell 5.1. Excel und Python müssen nicht installiert sein.

## Bedienung

1. Den Ordner `Stücklisten-XML-Export` an einen beliebigen Ort kopieren. Alle Pfade werden relativ ermittelt.
2. `Technik\Start.cmd` ausführen. Die Ordnerüberwachung läuft danach unsichtbar im Hintergrund.
3. Die Excel (z. B. `240059-11.xls`) **direkt** in den Ordner `Stücklisten-XML-Export` legen.
4. Nach wenigen Sekunden passiert Folgendes:
   - Die alten Daten in `Parts`, `Bom`, `Bom_Ges` und `Stückliste` werden gelöscht.
   - Die neuen XML-Dateien werden erzeugt.
   - Die Excel wird nach `Stückliste\` verschoben.
   - Bei einem Fehler wird die Excel nach `Fehler\` verschoben, zusammen mit einer `.log`-Datei. Die alten Daten bleiben dann unverändert.

| Technik\ | Funktion |
|---|---|
| `Start.cmd` | Überwachung starten |
| `Stopp.cmd` | Überwachung beenden |
| `Autostart.cmd` | Start bei der Windows-Anmeldung einrichten (Verknüpfung im Autostart-Ordner) und sofort starten |
| `Autostart-Stop.cmd` | Autostart wieder entfernen |
| `Clear.cmd` | Alle erzeugten Dateien aus `Parts`, `Bom` und `Bom_Ges` löschen. Die Excel in `Stückliste\` bleibt erhalten. |
| `Protokolle\` | Bei jedem Start der Überwachung eine neue Logdatei mit Datum und Uhrzeit als Name, z. B. `2026-12-10_21-25-03.log`. Stopp und Clear schreiben in die aktuelle Datei. |
| `Skripte\` | Die eigentliche Logik (`Export-Stueckliste.ps1`, `Watch-Ordner.ps1`) |

Manueller Einzelaufruf, ohne Überwachung:

```powershell
powershell -ExecutionPolicy Bypass -File "Technik\Skripte\Export-Stueckliste.ps1" -ExcelPath "C:\Pfad\240059-11.xls"
```

## Ordnerstruktur und Dateinamen

```
Stücklisten-XML-Export/
├─ Stückliste/  verarbeitete Excel (Name: Projekt-Hauptbaugruppe, z. B. 240059-11.xls)
├─ Parts/       eine XML pro Teil, auch Baugruppen und Hauptbaugruppe  (Vorlage 1, UTF-8)
├─ Bom/         eine Stückliste pro Baugruppe: Baugruppe + ihre Teile  (Vorlage 2, ISO-8859-1)
├─ Bom_Ges/     eine Stückliste pro Hauptbaugruppe + alle 6-stelligen Positionen (Vorlage 3, ISO-8859-1)
├─ Fehler/      Excel-Dateien, die nicht verarbeitet werden konnten, + .log
└─ Technik/
```

Die Nummern sind so aufgebaut: Projekt (6 Ziffern) – Bauteil (6 Ziffern) – Teile-Nr. (2 Ziffern), z. B. `240059-111009-04`.

- **ARTIKELNR** ist Projekt + Teilnummer, z. B. `240059-111001` oder `240059-111001-01`. Der Dateiname ist `ARTIKELNR.xml`.
- Die **Hauptbaugruppe** bekommt `240059-11`. Ihre Bezeichnung kommt aus „Baugruppenbezeichnung“, ihr Gewicht aus „Baugruppe gesamt“.

## Regeln

**VORLAGETEIL**

| Position | Wert |
|---|---|
| Hauptbaugruppe | `MBG` |
| Einzelteil (`xxxxxx-01`) | `LT` |
| 6-stellig, Endung 501–699 | `KT` (Kaufteil, keine Bom) |
| 6-stellig, Endung 701–999 | `NT` (Normteil, keine Bom) |
| Baugruppe mit mehreren Teilen | `FBG` |
| Baugruppe mit genau einem Teil | `EBG` |

**Mengen:** In der Excel steht die Gesamtmenge. In der Bom einer Baugruppe wird deshalb pro Baugruppe gerechnet: Menge des Teils ÷ Menge der Baugruppe.

**Fertigmaß → DIM1–3**

| Excel | DIM1 | DIM2 | DIM3 | Bemerkung |
|---|---|---|---|---|
| `123.7x89.5x75.1` | 123.7 | 89.5 | 75.1 | |
| `Ø65x15` | 65 | 65 | 15 | Durchmesser zählt doppelt |
| `Ø10h9x50` | 10 | 10 | 50 | Toleranzen entfallen |
| `M20x90` | 20 | 20 | 90 | Gewinde wie Durchmesser |
| `25g6x175` | 175 | 25 | 25 | Rundteil ohne Ø, erkannt an der Passung (g6, h9 …) |
| `75x25h11x14h11` | 75 | 25 | 14 | |
| `l=50.5` / `50 lang` | 50.5 / 50 | | | |
| `Art.Nr.: 174397` | | | | → `HERSTELLERNUMMER` = `174397` |
| `6002-2RSR` (kein Maß) | | | | → `HERSTELLERNUMMER` **und** `ABMESSUNG` |

**Zuordnung der Excel-Spalten**

| Excel-Spalte | XML-Feld |
|---|---|
| Benennung 1 | `BEZEICHNUNG` / `DESCRIPTION` |
| Benennung 2 | `BEZEICHNUNG2` / `DESCRIPTION2` |
| Hersteller | `HERSTELLER` |
| Werkstoff | `WERKSTOFF` / `MATERIAL` |
| Norm | `NORM` |
| Stückgewicht | `GEWICHT` |
| OFL | `OBERFLAECHE` |
| Ind. | `ZG_VERSION` (Parts) / `INDEX` (Bom, Bom_Ges) |
| Menge | `qty` |

**Feste Werte**
- `ERSATZTEIL`, `VERSCHLEISSTEIL` und `VORZUGSTEIL` sind immer `N`.
- `GEWICHT_EINHEIT` ist `KG`.
- `TOTAL_DIMENSIONS` ist `DIM1xDIM2xDIM3`.
- Ersteller ist der Erstellername aus der Excel.

Alle CAD- und Systemfelder (`ELID`, `DB-*`, `TS-SD-*`, Zeitstempel …) bleiben leer.

Positionen mit Auffälligkeiten erzeugen Hinweise. Das sind z. B. eine fehlende Menge oder ein Teil ohne zugehörige Baugruppe. Die Hinweise landen in der aktuellen Logdatei in `Technik\Protokolle\` und in `Stückliste\<Name>_Hinweise.txt`.
