#Requires -Version 5.1
<#
.SYNOPSIS
    Schnittstelle zwischen der Handy-App und dem Excel-Stundennachweis:
    holt Kommen/Gehen, Projekte, Name und Personalnummer von der App und
    traegt Arbeitsbeginn, Arbeitsende, Pause und Projektstunden ein.

.DESCRIPTION
    Bedient wird alles in der App. Das Fenster oben rechts zeigt nur an
    (Heute, Diese Woche, Projekte diese Woche, Person, Status).
    Die Windows-Aufgabenplanung ruft dieses Skript auf:
      - beim Anmelden und Entsperren   -> -Aktion Kommen
        Startet das Programm; ist heute noch kein KOMMEN erfasst, erscheint das Fenster.
      - beim Herunterfahren            -> -Aktion Herunterfahren
        Uebertraegt noch offene Tage in die Excel-Datei (erfasst keine Uhrzeit).
    Sperren (Windows-Taste + L) loest nichts aus.
    Alle Angaben landen zuerst in einer lokalen Datei und werden dann in die
    Excel-Datei uebertragen (klappt das nicht, beim naechsten Mal).

    Aendert man Zeiten in der Excel-Datei von Hand, merkt das Skript das und
    ueberschreibt diesen Tag nicht mehr.

.EXAMPLE
    .\Stundennachweis.ps1 -Aktion Beginn
    Startet das Programm und zeigt das Fenster.

.NOTES
    Gestartet wird ueber Stundennachweis.exe im selben Ordner. Beim ersten Start richtet sich
    das Programm selbst ein (Aufgaben fuer Anmelden/Entsperren und Herunterfahren, Startmenue).
    Alle Einstellungen liegen unter %LOCALAPPDATA%\Stundennachweis.
#>
[CmdletBinding()]
param(
    [ValidateSet('Kommen', 'Beginn', 'Herunterfahren', 'Sync', 'Hotspot', 'HotspotAus', 'Update', 'Einrichten', 'BluetoothHolen', 'BluetoothJetzt', 'BluetoothTest')]
    [string]$Aktion = 'Sync'
)

$ErrorActionPreference = 'Stop'
$SkriptPfad = $PSCommandPath
$Inv = [Globalization.CultureInfo]::InvariantCulture
$DeKultur = [Globalization.CultureInfo]::GetCultureInfo('de-DE')

$DatenOrdner = Join-Path $env:LOCALAPPDATA 'Stundennachweis'
New-Item -ItemType Directory -Force -Path $DatenOrdner | Out-Null
$StempelDatei = Join-Path $DatenOrdner 'stempel.csv'
$StatusDatei  = Join-Path $DatenOrdner 'uebertragen.json'
$LogDatei     = Join-Path $DatenOrdner 'protokoll.log'
$FensterDatei = Join-Path $DatenOrdner 'fenster.json'
$WocheDatei   = Join-Path $DatenOrdner 'woche.json'
$TageProjekteDatei = Join-Path $DatenOrdner 'projekte-je-tag.json'   # Projektverteilung je Tag (Zwischenspeicher)
$HandyDatei   = Join-Path $DatenOrdner 'handy.json'                   # vom Handy uebernommene Tage (haben Vorrang)
$HandyPort    = 8765
$HotspotDatei = Join-Path $DatenOrdner 'hotspot.json'
$BtStatusDatei = Join-Path $DatenOrdner 'bluetooth-status.json'   # letzte Bluetooth-Meldung (damit nicht alle 60 s dasselbe im Protokoll steht)
$BtKontaktDatei = Join-Path $DatenOrdner 'bluetooth-kontakt.json'
$BtErgebnisDatei = Join-Path $DatenOrdner 'bluetooth-ergebnis.json'
$ExcelStatusDatei = Join-Path $DatenOrdner 'excel-status.json'          # ob die Excel-Datei zuletzt beschreibbar war
$UpdateStatusDatei = Join-Path $DatenOrdner 'update-status.json'        # Ergebnis der letzten Update-Pruefung
$UpdateRepo = 'maxumeter/stundennachweis-updates'                      # oeffentlich, nur fertige Dateien - kein Token noetig
$BluetoothDienst = '7b3e9a10-2c4d-4f8a-9b1e-5a6c7d8e9f01'              # RFCOMM-Dienst-Kennung (gleich wie in der App)
$script:UpdateStand = 'main'   # Commit-Kennung des neuesten Stands (wird vor dem Laden ermittelt)
$Z_GESAMT = 32   # Zeile "Gesamtstunden" (Projekte + Urlaub/Feiertag/Krankheit ...)

# Zeilen im Tabellenblatt (siehe 2026_Stundennachweis.xlsx)
$Z_DATUM = 3; $Z_BEGINN = 4; $Z_ENDE = 5; $Z_PAUSE = 6
$Z_PROJEKT_VON = 8; $Z_PROJEKT_BIS = 24
$Z_ABWESEND_VON = 27; $Z_ABWESEND_BIS = 31   # Elternzeit, Krankheit, Urlaub, Feiertage, Kurzarbeit
$S_ERSTER_TAG = 3; $S_LETZTER_TAG = 33        # Spalten C..AG

# ---------------------------------------------------------------- Hilfsfunktionen

function Write-Protokoll([string]$Text) {
    $zeile = '{0}  [{1}] {2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $Aktion, $Text
    try { Add-Content -Path $LogDatei -Value $zeile -Encoding UTF8 } catch { }
    Write-Host $Text
}

function ConvertTo-Zeitspanne([string]$Text) {
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $t = $Text.Trim().Replace('.', ':').Replace(',', ':')
    if ($t -match '^(\d{1,2})(\d{2})$') { $t = $Matches[1] + ':' + $Matches[2] }   # 745 -> 7:45
    if ($t -notmatch '^(\d{1,2}):(\d{2})$' -or [int]$Matches[1] -gt 23 -or [int]$Matches[2] -gt 59) {
        throw "Ungueltige Uhrzeit '$Text' (erwartet z. B. 7:45)."
    }
    return New-Object TimeSpan ([int]$Matches[1]), ([int]$Matches[2]), 0
}

function Format-Zeit($Zeitspanne) {
    if ($null -eq $Zeitspanne) { return '' }
    return '{0}:{1:00}' -f [int][math]::Floor($Zeitspanne.TotalHours), $Zeitspanne.Minutes
}

function Get-Minutengenau([datetime]$Zeit) {
    return New-Object TimeSpan $Zeit.Hour, $Zeit.Minute, 0
}

function Get-Standardeinstellungen {
    return [ordered]@{
        ProjektstundenEintragen = $true
        Pause = '0:45'; PauseBisSechsStunden = '0:15'
        TageRueckwirkend = 14; FensterSekunden = 30; FensterBeimStart = $true
        WochenendeUeberspringen = $true; FeiertageUeberspringen = $true
        HotspotBeimStart = $true; ExcelWarnungNachMinuten = 60
        HotspotAusNachUebertragung = $true; HotspotAusVerzoegerungMinuten = 3
        Verbindung = 'BEIDES'
    }
}

function Get-Einstellungen {
    # Alle Einstellungen stehen in den Benutzerdaten (%LOCALAPPDATA%\Stundennachweis) und werden
    # im Fenster "Einstellungen" geaendert. Eine einstellungen.json im Programmordner braucht es nicht mehr.
    $standard = Get-Standardeinstellungen
    $fe = Get-FensterEinst

    # Einmalige Uebernahme aus einer alten einstellungen.json (aeltere Versionen)
    $alt = Join-Path $PSScriptRoot 'einstellungen.json'
    if (Test-Path -LiteralPath $alt) {
        try {
            $o = Get-Content -LiteralPath $alt -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($k in $standard.Keys) {
                if ($o.PSObject.Properties[$k] -and -not $fe.Optionen.ContainsKey($k)) { $fe.Optionen[$k] = $o.$k }
            }
            if ($o.Datei -and -not $fe.ExcelDatei) { $fe.ExcelDatei = [string]$o.Datei }
            if ($o.Projekt -and @($fe.Projekte).Count -eq 0) { $fe.Projekte = @([ordered]@{ Nummer = [string]$o.Projekt; Bezeichnung = ''; Anteil = '' }) }
            Save-FensterEinst $fe
            Write-Protokoll 'Einstellungen aus einstellungen.json uebernommen - die Datei wird nicht mehr gebraucht.'
        } catch { }
        try { Move-Item -LiteralPath $alt -Destination "$alt.alt" -Force } catch { }
    }

    $e = [pscustomobject]$standard
    foreach ($k in @($fe.Optionen.Keys)) {
        if ($standard.Contains($k)) { $e.$k = $fe.Optionen[$k] }
    }
    # fuer aeltere Programmteile
    $e | Add-Member -Force NoteProperty Datei ([string]$fe.ExcelDatei)
    $e | Add-Member -Force NoteProperty Projekt ''
    if (-not $e.TageRueckwirkend) { $e.TageRueckwirkend = 14 }
    return $e
}

function Get-DateiVorlage {
    # Im Fenster "Einstellungen" gewaehlte Datei (Benutzerdaten, bleibt bei Updates erhalten)
    $fe = Get-FensterEinst
    if ($fe.ExcelDatei) { return [string]$fe.ExcelDatei }
    return [string]$Einst.Datei
}

function Get-DateiFuerJahr([int]$Jahr) {
    return (Get-DateiVorlage).Replace('{Jahr}', [string]$Jahr)
}

# ---------------------------------------------------------------- Stempel

function Add-Stempel([string]$Art, [datetime]$Zeit = (Get-Date)) {
    $zeile = '{0};{1}' -f $Zeit.ToString('yyyy-MM-ddTHH:mm:ss', $Inv), $Art
    Add-Content -Path $StempelDatei -Value $zeile -Encoding UTF8
}

function Get-Stempel {
    if (-not (Test-Path -LiteralPath $StempelDatei)) { return @() }
    $liste = foreach ($zeile in (Get-Content -LiteralPath $StempelDatei -Encoding UTF8)) {
        $teile = $zeile -split ';'
        if ($teile.Count -lt 2) { continue }
        try {
            [pscustomobject]@{
                Zeit = [datetime]::ParseExact($teile[0].Trim(), 'yyyy-MM-ddTHH:mm:ss', $Inv)
                Art  = $teile[1].Trim()
            }
        } catch { }
    }
    return @($liste)
}

function Remove-AlteStempel {
    # Haelt die Stempeldatei klein: alles aelter als 90 Tage entfernen.
    if (-not (Test-Path -LiteralPath $StempelDatei)) { return }
    $grenze = (Get-Date).Date.AddDays(-90)
    $alle = Get-Stempel
    $behalten = @($alle | Where-Object { $_.Zeit -ge $grenze })
    if ($behalten.Count -lt $alle.Count) {
        $behalten | ForEach-Object { '{0};{1}' -f $_.Zeit.ToString('yyyy-MM-ddTHH:mm:ss', $Inv), $_.Art } |
            Set-Content -Path $StempelDatei -Encoding UTF8
    }
}

function Test-AutomatischerNeustart {
    # Ein Neustart durch Windows Update o. Ae. ist kein Feierabend.
    # Ereignis 1074: Eigenschaft 7 (Index 6) = Benutzer, der heruntergefahren hat.
    try {
        $ev = Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'User32'; Id = 1074; StartTime = (Get-Date).AddMinutes(-5) } -MaxEvents 1 -ErrorAction Stop
        $wer = [string]$ev.Properties[6].Value
        return ($wer -match '(^|\\)SYSTEM$' -or $wer -match 'TrustedInstaller')
    } catch {
        return $false
    }
}

function Get-HandyTage {
    # Vom Handy uebernommene Tage: @{ 'yyyy-MM-dd' = @{ Beginn='7:45'; Ende='16:30'; Projekte=@(...) } }
    # Wird zwischengespeichert und nur neu gelesen, wenn sich die Datei geaendert hat.
    $stand = $null
    if (Test-Path -LiteralPath $HandyDatei) { $stand = (Get-Item -LiteralPath $HandyDatei).LastWriteTimeUtc }
    if ($null -ne $script:HandyCache -and $script:HandyStand -eq $stand) { return $script:HandyCache }
    $h = @{}
    if ($stand) {
        try {
            $o = Get-Content -LiteralPath $HandyDatei -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($pp in $o.PSObject.Properties) {
                $v = $pp.Value
                $h[$pp.Name] = @{
                    Beginn   = [string]$v.Beginn
                    Ende     = [string]$v.Ende
                    Projekte = @($v.Projekte | Where-Object { $_ -and ([string]$_.Nummer).Trim() } | ForEach-Object {
                        [pscustomobject]@{ Nummer = ([string]$_.Nummer).Trim(); Bezeichnung = ([string]$_.Bezeichnung).Trim(); Anteil = ([string]$_.Anteil).Trim() } })
                }
            }
        } catch { }
    }
    $script:HandyCache = $h
    $script:HandyStand = $stand
    return $h
}

function Save-HandyTage($Tage) {
    $grenze = (Get-Date).Date.AddDays(-120).ToString('yyyy-MM-dd')
    $o = [ordered]@{}
    foreach ($k in ($Tage.Keys | Sort-Object)) {
        if ($k -lt $grenze) { continue }
        $o[$k] = [ordered]@{ Beginn = $Tage[$k].Beginn; Ende = $Tage[$k].Ende; Projekte = @($Tage[$k].Projekte) }
    }
    ($o | ConvertTo-Json -Depth 6) | Set-Content -LiteralPath $HandyDatei -Encoding UTF8
    $script:HandyCache = $null
}

function Get-TagesZeiten([datetime]$Tag, $Stempel) {
    $tagesStempel = @($Stempel | Where-Object { $_.Zeit.Date -eq $Tag.Date })
    $handy = (Get-HandyTage)[$Tag.ToString('yyyy-MM-dd')]
    if ($tagesStempel.Count -eq 0 -and -not $handy) { return $null }

    # Arbeitsbeginn = zuletzt im Fenster eingetippte Uhrzeit (spaetere Eingabe korrigiert eine fruehere)
    $beginnStempel = $tagesStempel | Where-Object { $_.Art -eq 'Beginn' } | Select-Object -Last 1
    $gehen = $tagesStempel | Where-Object { $_.Art -eq 'Gehen' } | Sort-Object Zeit | Select-Object -Last 1
    # Im Fenster korrigiertes Arbeitsende hat Vorrang vor dem Herunterfahren
    $endeStempel = $tagesStempel | Where-Object { $_.Art -eq 'Ende' } | Select-Object -Last 1
    if ($endeStempel) { $gehen = $endeStempel }

    $b = $null; $e = $null
    if ($beginnStempel) { $b = Get-Minutengenau $beginnStempel.Zeit }
    if ($gehen -and (-not $beginnStempel -or $gehen.Zeit -gt $beginnStempel.Zeit)) { $e = Get-Minutengenau $gehen.Zeit }

    # Zeiten vom Handy haben immer Vorrang
    $vomHandy = $false
    if ($handy) {
        try { if ($handy.Beginn) { $b = ConvertTo-Zeitspanne $handy.Beginn; $vomHandy = $true } } catch { }
        try { if ($handy.Ende) { $e = ConvertTo-Zeitspanne $handy.Ende; $vomHandy = $true } } catch { }
        if ($null -ne $b -and $null -ne $e -and $e -le $b) { $e = $null }
    }
    if ($null -eq $b -and $null -eq $e) { return $null }
    return [pscustomobject]@{ Tag = $Tag.Date; Beginn = $b; Ende = $e; Handy = $vomHandy }
}

# ---------------------------------------------------------------- Status (was wurde schon eingetragen?)

function Get-Status {
    $h = @{}
    if (Test-Path -LiteralPath $StatusDatei) {
        try {
            $o = Get-Content -LiteralPath $StatusDatei -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($p in $o.PSObject.Properties) { $h[$p.Name] = [string]$p.Value }
        } catch { }
    }
    return $h
}

function Save-Status($Status) {
    # Nur die letzten 120 Tage behalten
    $grenze = (Get-Date).Date.AddDays(-120).ToString('yyyy-MM-dd')
    $o = [ordered]@{}
    foreach ($k in ($Status.Keys | Sort-Object)) {
        if ($k -match '(\d{4}-\d{2}-\d{2})$' -and $Matches[1] -lt $grenze) { continue }
        $o[$k] = $Status[$k]
    }
    ($o | ConvertTo-Json) | Set-Content -LiteralPath $StatusDatei -Encoding UTF8
}

# ---------------------------------------------------------------- Excel

function Get-PfadFormen([string]$Pfad) {
    # Ein Pfad auf einem Netzlaufwerk hat zwei Schreibweisen: S:\... und \\server\freigabe\...
    $formen = @($Pfad)
    try {
        $wurzel = [System.IO.Path]::GetPathRoot($Pfad)
        if ($wurzel -match '^[A-Za-z]:\\$') {
            $lw = Get-PSDrive -Name $wurzel.Substring(0, 1) -PSProvider FileSystem -ErrorAction Stop
            if ($lw.DisplayRoot) { $formen += ($lw.DisplayRoot.TrimEnd('\') + '\' + $Pfad.Substring(3)) }
        }
    } catch { }
    return @($formen | ForEach-Object { $_.TrimEnd('\').ToLowerInvariant() })
}

function Test-GleicheDatei([string]$A, [string]$B) {
    $fa = Get-PfadFormen $A
    $fb = Get-PfadFormen $B
    foreach ($x in $fa) { if ($fb -contains $x) { return $true } }
    return $false
}

function Open-Mappe([string]$Pfad) {
    if ([string]::IsNullOrWhiteSpace($Pfad)) {
        throw 'Keine Excel-Datei eingestellt (Rechtsklick auf das Uhr-Symbol -> Einstellungen).'
    }
    if (-not (Test-Path -LiteralPath $Pfad)) {
        throw "Datei nicht gefunden: $Pfad  (Ist Laufwerk S: verbunden?)"
    }
    $name = Split-Path $Pfad -Leaf

    # Ist genau diese Datei schon in Excel geoeffnet? Dann direkt dort eintragen.
    # Wichtig: der vollstaendige Pfad muss passen - eine Kopie mit gleichem Namen
    # (z. B. aus "Downloads" oder einem Mail-Anhang) wird NICHT benutzt.
    $xl = $null
    try { $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { }
    if ($xl) {
        foreach ($wb in $xl.Workbooks) {
            if ($wb.Name -ine $name) { continue }
            if (Test-GleicheDatei $wb.FullName $Pfad) {
                if ($wb.ReadOnly) { throw 'Die Datei ist in Excel schreibgeschuetzt geoeffnet.' }
                return [pscustomobject]@{ Excel = $xl; Mappe = $wb; Eigen = $false }
            }
            Write-Protokoll ("Hinweis: In Excel ist eine andere Datei mit gleichem Namen offen ({0}). Sie wird nicht benutzt." -f $wb.FullName)
        }
    }

    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.ScreenUpdating = $false
    try {
        $wb = $xl.Workbooks.Open($Pfad, 0, $false)
    } catch {
        $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        throw
    }
    if ($wb.ReadOnly) {
        $wb.Close($false); $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        throw 'Die Datei ist gerade woanders geoeffnet (nur schreibgeschuetzt verfuegbar). Neuer Versuch beim naechsten Mal.'
    }
    return [pscustomobject]@{ Excel = $xl; Mappe = $wb; Eigen = $true }
}

function Close-Mappe($Sitzung, [bool]$Speichern) {
    if (-not $Sitzung) { return }
    try {
        if ($Speichern) { $Sitzung.Mappe.Save() }
    } finally {
        if ($Sitzung.Eigen) {
            try { $Sitzung.Mappe.Close($false) } catch { }
            try { $Sitzung.Excel.Quit() } catch { }
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Sitzung.Mappe) } catch { }
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Sitzung.Excel) } catch { }
            [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        }
    }
}

function Get-Blatt($Mappe, [datetime]$Tag) {
    $name = $DeKultur.DateTimeFormat.GetMonthName($Tag.Month)   # Januar, Februar, Maerz ...
    try { return $Mappe.Worksheets.Item($name) } catch { throw "Tabellenblatt '$name' nicht gefunden." }
}

function Find-Spalte($Blatt, [datetime]$Tag) {
    for ($c = $S_ERSTER_TAG; $c -le $S_LETZTER_TAG; $c++) {
        $v = $Blatt.Cells.Item($Z_DATUM, $c).Value2
        if ($v -is [double] -and $v -gt 30000 -and [datetime]::FromOADate($v).Date -eq $Tag.Date) { return $c }
    }
    throw ("Spalte fuer {0:dd.MM.yyyy} im Blatt '{1}' nicht gefunden." -f $Tag, $Blatt.Name)
}

function Get-Zellzeit($Blatt, [int]$Zeile, [int]$Spalte) {
    $v = $Blatt.Cells.Item($Zeile, $Spalte).Value2
    if ($v -is [double]) {
        $ts = [TimeSpan]::FromDays($v)
        return New-Object TimeSpan $ts.Days, $ts.Hours, ([int][math]::Round($ts.Minutes + $ts.Seconds / 60.0)), 0
    }
    return $null
}

function Test-ZelleLeer($Blatt, [int]$Zeile, [int]$Spalte) {
    $v = $Blatt.Cells.Item($Zeile, $Spalte).Value2
    return ($null -eq $v -or ([string]$v).Trim() -eq '')
}

function Get-Feiertage($Mappe) {
    $liste = @()
    try { $blatt = $Mappe.Worksheets.Item('Feiertage') } catch { return $liste }
    for ($r = 1; $r -le 60; $r++) {
        foreach ($c in 1, 3) {   # Spalte A: Feiertage, Spalte C: Brueckentage
            $v = $blatt.Cells.Item($r, $c).Value2
            if ($v -is [double] -and $v -gt 30000) { $liste += [datetime]::FromOADate($v).Date }
        }
    }
    return $liste
}

function Get-LetzteTagSpalte($Blatt) {
    # Letzte Spalte mit einem Datum in Zeile 3 (Monate haben 28-31 Tage; danach folgt "Ges.Std." mit Summenformel)
    $letzte = $S_ERSTER_TAG
    for ($c = $S_ERSTER_TAG; $c -le $S_LETZTER_TAG; $c++) {
        $v = $Blatt.Cells.Item($Z_DATUM, $c).Value2
        if ($v -is [double] -and $v -gt 30000) { $letzte = $c } else { break }
    }
    return $letzte
}

function Test-ProjektzeileLeer($Blatt, [int]$Zeile, [int]$LetzteSpalte) {
    # Nur die Tagesspalten zaehlen - die Summenformel "Ges.Std." gehoert nicht dazu
    $bereich = $Blatt.Range($Blatt.Cells.Item($Zeile, $S_ERSTER_TAG), $Blatt.Cells.Item($Zeile, $LetzteSpalte))
    return ($Blatt.Application.WorksheetFunction.CountA($bereich) -eq 0)
}

function Find-Projektzeile($Blatt, [string]$Nummer, [string]$Bezeichnung, [switch]$NichtAnlegen) {
    $letzteSpalte = Get-LetzteTagSpalte $Blatt
    $frei = $null
    for ($r = $Z_PROJEKT_VON; $r -le $Z_PROJEKT_BIS; $r++) {
        $a = ([string]$Blatt.Cells.Item($r, 1).Value2).Trim()
        $b = ([string]$Blatt.Cells.Item($r, 2).Value2).Trim()
        if ($a -ieq $Nummer) {
            # Bezeichnung in Spalte B aktuell halten
            if (-not $NichtAnlegen -and $Bezeichnung -and $b -ne $Bezeichnung) { $Blatt.Cells.Item($r, 2).Value2 = $Bezeichnung }
            return $r
        }
        if ($b -ieq $Nummer) {
            # Aeltere Schreibweise: Auftragsnummer steht rechts (Spalte B), links ist leer.
            # Richtig ist: Auftragsnummer links (Spalte A), Bezeichnung rechts (Spalte B).
            if (-not $NichtAnlegen -and $a -eq '') {
                $Blatt.Cells.Item($r, 1).NumberFormat = '@'
                $Blatt.Cells.Item($r, 1).Value2 = $Nummer
                if ($Bezeichnung) { $Blatt.Cells.Item($r, 2).Value2 = $Bezeichnung } else { $Blatt.Cells.Item($r, 2).Value2 = $null }
                Write-Protokoll ("Blatt {0}, Zeile {1}: Auftragsnummer {2} in die linke Spalte verschoben." -f $Blatt.Name, $r, $Nummer)
            }
            return $r
        }
        if (-not $frei -and $a -eq '' -and $b -eq '') {
            if (Test-ProjektzeileLeer $Blatt $r $letzteSpalte) { $frei = $r }
        }
    }
    if ($frei -and -not $NichtAnlegen) {
        $Blatt.Cells.Item($frei, 1).NumberFormat = '@'
        $Blatt.Cells.Item($frei, 1).Value2 = $Nummer
        if ($Bezeichnung) { $Blatt.Cells.Item($frei, 2).Value2 = $Bezeichnung }
        return $frei
    }
    return $null
}

function Get-StatusWert($Beginn, $Ende, $PauseZeit) {
    return '{0}|{1}|{2}' -f (Format-Zeit $Beginn), (Format-Zeit $Ende), (Format-Zeit $PauseZeit)
}

function Get-PauseFuer([TimeSpan]$Anwesenheit) {
    # Erst wenn 6 Stunden ueberschritten sind, gilt die lange Pause.
    if ($Anwesenheit.TotalHours -gt 6) { return ConvertTo-Zeitspanne $Einst.Pause }
    return ConvertTo-Zeitspanne $Einst.PauseBisSechsStunden
}

function ConvertTo-Anteil([string]$Text) {
    # Leer = Rest, "2:30" / "2,5" = Stunden, "40%" = Prozent der Arbeitszeit
    $t = ([string]$Text).Trim()
    if ($t -eq '') { return @{ Art = 'Rest'; Wert = 0.0 } }
    if ($t -match '^(\d+(?:[.,]\d+)?)\s*%$') { return @{ Art = 'Prozent'; Wert = [double]::Parse($Matches[1].Replace(',', '.'), $Inv) } }
    if ($t -match '^(\d{1,2}):(\d{2})$') { return @{ Art = 'Stunden'; Wert = [int]$Matches[1] + [int]$Matches[2] / 60.0 } }
    if ($t -match '^(\d+(?:[.,]\d+)?)\s*h?$') { return @{ Art = 'Stunden'; Wert = [double]::Parse($Matches[1].Replace(',', '.'), $Inv) } }
    throw "Ungueltiger Anteil '$Text' (z. B. 2:30, 2,5 oder 40%)."
}

function Clear-ProjekteAnHandy {
    # Das Handy hat die Projektliste beim Bestaetigen bekommen - die Excel-Projekte sind zugestellt.
    # Loescht man sie danach in der App, bleiben sie geloescht.
    $fe = Get-FensterEinst
    if (@($fe.ProjekteAnHandy).Count -gt 0) { $fe.ProjekteAnHandy = @(); Save-FensterEinst $fe }
}
function Get-WochenProjekte([datetime]$Heute, [double]$StundenHeute, $Stempel) {
    # Projektstunden von Montag bis heute: je Tag die gearbeitete Zeit (ohne Urlaub/Feiertag) auf die
    # Projekte des Tages verteilt - so, wie sie auch in die Excel-Datei gehen
    # (Projekte des Tages vom Handy, sonst der gemerkte Stand des Tages, sonst die aktuelle Liste).
    # Ergebnis: geordnet NUMMER -> @{ Nummer; Bezeichnung; Woche; Heute }
    $handyTage = Get-HandyTage
    $schnapp = Get-ProjektSchnappschuesse
    $buchbar = @(Get-BuchbareProjekte)
    $ergebnis = [ordered]@{}
    for ($t = (Get-Wochenanfang $Heute); $t -le $Heute; $t = $t.AddDays(1)) {
        $key = $t.ToString('yyyy-MM-dd')
        $h = 0.0
        if ($t -eq $Heute) { $h = $StundenHeute }
        else {
            $zt = Get-TagesZeiten $t $Stempel
            if ($zt -and $null -ne $zt.Beginn -and $null -ne $zt.Ende) {
                $anw = $zt.Ende - $zt.Beginn
                $h = [math]::Max(0.0, ($anw - (Get-PauseFuer $anw)).TotalHours)
            }
        }
        if ($h -le 0) { continue }
        $pl = @()
        if ($handyTage.ContainsKey($key) -and @($handyTage[$key].Projekte).Count -gt 0) { $pl = @($handyTage[$key].Projekte) }
        elseif ($schnapp.ContainsKey($key) -and @($schnapp[$key]).Count -gt 0) { $pl = @($schnapp[$key]) }
        else { $pl = $buchbar }
        if ($pl.Count -eq 0) { continue }
        $vt = @()
        try { $vt = @(Get-Verteilung ([math]::Round($h, 2)) $pl -Still) } catch { }
        foreach ($v in $vt) {
            $nk = ([string]$v.Nummer).Trim().ToUpper()
            if (-not $nk) { continue }
            if (-not $ergebnis.Contains($nk)) { $ergebnis[$nk] = @{ Nummer = ([string]$v.Nummer).Trim(); Bezeichnung = [string]$v.Bezeichnung; Woche = 0.0; Heute = 0.0 } }
            $ergebnis[$nk].Woche += [double]$v.Stunden
            if ($t -eq $Heute) { $ergebnis[$nk].Heute += [double]$v.Stunden }
            if (-not $ergebnis[$nk].Bezeichnung -and $v.Bezeichnung) { $ergebnis[$nk].Bezeichnung = [string]$v.Bezeichnung }
        }
    }
    return $ergebnis
}
function Get-BuchbareProjekte {
    # Projekte, auf die Stunden verteilt werden duerfen: ohne die Projekte aus der Excel-Datei,
    # die noch nicht beim Handy angekommen sind (ueber die Verteilung entscheidet das Handy).
    $offen = @((Get-FensterEinst).ProjekteAnHandy)
    return @(Get-Projekte | Where-Object { $offen -notcontains ([string]$_.Nummer).ToUpper() })
}
function Get-Verteilung([double]$Gesamt, $Projekte, [switch]$Still) {
    # Verteilt die Arbeitszeit auf die Projekte.
    #  - feste Stunden und Prozente zuerst
    #  - der Rest gleichmaessig auf die Projekte ohne Angabe
    #  - gibt es keins ohne Angabe, bekommt das letzte Projekt den Rest
    #  - sind die festen Anteile groesser als die Arbeitszeit, werden sie anteilig gekuerzt
    $liste = @()
    foreach ($pj in $Projekte) {
        try { $a = ConvertTo-Anteil $pj.Anteil } catch { if (-not $Still) { Write-Protokoll $_.Exception.Message }; $a = @{ Art = 'Rest'; Wert = 0.0 } }
        $soll = 0.0
        if ($a.Art -eq 'Stunden') { $soll = $a.Wert }
        if ($a.Art -eq 'Prozent') { $soll = $Gesamt * $a.Wert / 100.0 }
        $liste += [pscustomobject]@{ Nummer = $pj.Nummer; Bezeichnung = $pj.Bezeichnung; Rest = ($a.Art -eq 'Rest'); Stunden = $soll }
    }
    if ($liste.Count -eq 0) { return @() }

    $fest = 0.0; foreach ($x in $liste) { if (-not $x.Rest) { $fest += $x.Stunden } }
    if ($fest -gt $Gesamt -and $fest -gt 0) {
        $faktor = $Gesamt / $fest
        foreach ($x in $liste) { if (-not $x.Rest) { $x.Stunden = $x.Stunden * $faktor } }
        $fest = $Gesamt
    }
    $rest = @($liste | Where-Object { $_.Rest })
    if ($rest.Count -gt 0) { foreach ($x in $rest) { $x.Stunden = ($Gesamt - $fest) / $rest.Count } }
    else { $liste[-1].Stunden += ($Gesamt - $fest) }

    # Auf 2 Nachkommastellen runden, Rundungsdifferenz ausgleichen
    $summe = 0.0
    foreach ($x in $liste) { $x.Stunden = [math]::Round($x.Stunden, 2); $summe += $x.Stunden }
    $diff = [math]::Round([math]::Round($Gesamt, 2) - $summe, 2)
    if ($diff -ne 0) {
        $ziel = if ($rest.Count -gt 0) { $rest[-1] } else { $liste[-1] }
        $ziel.Stunden = [math]::Round($ziel.Stunden + $diff, 2)
    }
    return $liste
}

function Set-Tag($Blatt, [int]$Spalte, [datetime]$Tag, $B, $E, $P, $Projekte, $Status) {
    # Schreibt die Werte eines Tages. $B/$E/$P duerfen $null sein (= nicht aendern).
    if ($null -ne $B) { $Blatt.Cells.Item($Z_BEGINN, $Spalte).Value2 = $B.TotalDays }
    if ($null -ne $E) { $Blatt.Cells.Item($Z_ENDE, $Spalte).Value2 = $E.TotalDays }
    if ($null -ne $P) { $Blatt.Cells.Item($Z_PAUSE, $Spalte).Value2 = $P.TotalDays }

    $b2 = Get-Zellzeit $Blatt $Z_BEGINN $Spalte
    $e2 = Get-Zellzeit $Blatt $Z_ENDE $Spalte
    $p2 = Get-Zellzeit $Blatt $Z_PAUSE $Spalte

    # Stehen Beginn und Ende in der Datei, aber keine Pause (z. B. weil der Beginn
    # nicht ueber das Fenster kam), die Pause aus den Zeiten in der Datei berechnen.
    if ($null -eq $P -and $null -ne $b2 -and $null -ne $e2 -and $null -eq $p2 -and $e2 -gt $b2) {
        $p2 = Get-PauseFuer ($e2 - $b2)
        $Blatt.Cells.Item($Z_PAUSE, $Spalte).Value2 = $p2.TotalDays
    }
    if (@($Projekte).Count -eq 0 -or $null -eq $b2 -or $null -eq $e2) { return }

    $gesamt = [math]::Round(($e2 - $b2 - $(if ($p2) { $p2 } else { [TimeSpan]::Zero })).TotalHours, 2)
    if ($gesamt -le 0) { return }

    $key = 'proj-' + $Tag.ToString('yyyy-MM-dd')
    $text = $Tag.ToString('dd.MM.')

    # Zeilen, die das Skript an diesem Tag frueher schon beschrieben hat (z. B. vor einer Aenderung der Verteilung)
    $frueher = @{}
    if ($Status -and $Status[$key]) {
        foreach ($nr in ($Status[$key] -split ';')) {
            if (-not $nr) { continue }
            $z = Find-Projektzeile $Blatt $nr '' -NichtAnlegen
            if ($z) { $frueher[$z] = $true }
        }
    }

    # Von Hand auf andere Projekte gebucht? Dann die Projektstunden nicht anfassen.
    $nummern = @($Projekte | ForEach-Object { $_.Nummer })
    for ($r = $Z_PROJEKT_VON; $r -le $Z_PROJEKT_BIS; $r++) {
        if ($frueher[$r] -or (Test-ZelleLeer $Blatt $r $Spalte)) { continue }
        $a = ([string]$Blatt.Cells.Item($r, 1).Value2).Trim(); $bb = ([string]$Blatt.Cells.Item($r, 2).Value2).Trim()
        if (@($nummern | Where-Object { $_ -ieq $a -or $_ -ieq $bb }).Count -gt 0) { continue }   # eines der eigenen Projekte
        Write-Protokoll "${text}: Projektstunden nicht eingetragen, weil an diesem Tag schon von Hand auf andere Projekte gebucht wurde."
        return
    }

    $verteilung = Get-Verteilung $gesamt $Projekte
    $neu = @{}
    foreach ($v in $verteilung) {
        $z = Find-Projektzeile $Blatt $v.Nummer $v.Bezeichnung
        if (-not $z) { Write-Protokoll "Keine freie Projektzeile fuer $($v.Nummer) gefunden."; continue }
        if ($neu.ContainsKey($z)) { $neu[$z] += $v.Stunden } else { $neu[$z] = $v.Stunden }
    }
    # Alte Buchungen des Skripts entfernen, die nicht mehr zur Verteilung gehoeren
    foreach ($z in $frueher.Keys) { if (-not $neu.ContainsKey($z)) { $Blatt.Cells.Item($z, $Spalte).Value2 = $null } }
    foreach ($z in $neu.Keys) {
        if ($neu[$z] -gt 0) { $Blatt.Cells.Item($z, $Spalte).Value2 = [double][math]::Round($neu[$z], 2) }
        else { $Blatt.Cells.Item($z, $Spalte).Value2 = $null }
    }
    if ($Status) { $Status[$key] = ($verteilung | ForEach-Object { $_.Nummer }) -join ';' }
    Write-Protokoll ("${text}: Projektstunden " + (($verteilung | ForEach-Object { '{0} {1:0.00} h' -f $_.Nummer, $_.Stunden }) -join ', '))
}

function Get-ProjektSignatur($Projekte) {
    # Bezeichnung gehoert dazu - aendert sie sich, wird der Tag in der Excel-Datei aktualisiert
    return (@($Projekte) | ForEach-Object { '{0}={1}~{2}' -f $_.Nummer, $_.Anteil, $_.Bezeichnung }) -join ';'
}

function Get-Wochenanfang([datetime]$Tag) {
    return $Tag.Date.AddDays(-(([int]$Tag.DayOfWeek + 6) % 7))   # Montag
}

function Update-WochenCache($Mappe, [int]$Jahr) {
    # Merkt sich die Gesamtstunden (Zeile 32) der Tage dieser Woche, damit das Fenster
    # die Wochenstunden anzeigen kann, ohne Excel oeffnen zu muessen.
    $cache = @{}
    try {
        if (Test-Path -LiteralPath $WocheDatei) {
            $o = Get-Content -LiteralPath $WocheDatei -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($pp in $o.PSObject.Properties) { $cache[$pp.Name] = [double]$pp.Value }
        }
    } catch { }
    $heute = (Get-Date).Date
    $montag = Get-Wochenanfang $heute
    for ($tag = $montag; $tag -le $heute; $tag = $tag.AddDays(1)) {
        if ($tag.Year -ne $Jahr) { continue }
        try {
            $blatt = Get-Blatt $Mappe $tag
            $spalte = Find-Spalte $blatt $tag
            $v = $blatt.Cells.Item($Z_GESAMT, $spalte).Value2
            $cache[$tag.ToString('yyyy-MM-dd')] = $(if ($v -is [double]) { [math]::Round($v, 2) } else { 0.0 })
        } catch { }
    }
    # Nur diese und letzte Woche behalten
    $grenze = $montag.AddDays(-7).ToString('yyyy-MM-dd')
    $o = [ordered]@{}
    foreach ($k in ($cache.Keys | Sort-Object)) { if ($k -ge $grenze) { $o[$k] = $cache[$k] } }
    try { ($o | ConvertTo-Json) | Set-Content -LiteralPath $WocheDatei -Encoding UTF8 } catch { }
}

function Get-WochenCache {
    # Gemerkte Gesamtstunden je Tag (wie in der Excel-Datei): @{ 'yyyy-MM-dd' = 8.25 }
    $h = @{}
    try {
        if (Test-Path -LiteralPath $WocheDatei) {
            $o = Get-Content -LiteralPath $WocheDatei -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($pp in $o.PSObject.Properties) { $h[$pp.Name] = [double]$pp.Value }
        }
    } catch { }
    return $h
}

function Format-Stunden([double]$Stunden) {
    # 9,81 -> "9:48 h  (9,81)"
    return '{0} h  ({1})' -f (Format-Zeit ([TimeSpan]::FromHours($Stunden))), $Stunden.ToString('0.00', $DeKultur)
}

function Get-WochenstundenBisGestern {
    # Summe der gemerkten Gesamtstunden von Montag bis gestern
    $summe = 0.0
    try {
        if (-not (Test-Path -LiteralPath $WocheDatei)) { return 0.0 }
        $o = Get-Content -LiteralPath $WocheDatei -Raw -Encoding UTF8 | ConvertFrom-Json
        $heute = (Get-Date).Date
        $von = (Get-Wochenanfang $heute).ToString('yyyy-MM-dd')
        $bis = $heute.ToString('yyyy-MM-dd')
        foreach ($pp in $o.PSObject.Properties) {
            if ($pp.Name -ge $von -and $pp.Name -lt $bis) { $summe += [double]$pp.Value }
        }
    } catch { }
    return $summe
}

# ---------------------------------------------------------------- Ablaeufe

function Get-ProjektSchnappschuesse {
    $h = @{}
    try {
        if (Test-Path -LiteralPath $TageProjekteDatei) {
            $o = Get-Content -LiteralPath $TageProjekteDatei -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($pp in $o.PSObject.Properties) {
                $h[$pp.Name] = @($pp.Value | ForEach-Object { [pscustomobject]@{ Nummer = [string]$_.Nummer; Bezeichnung = [string]$_.Bezeichnung; Anteil = [string]$_.Anteil } })
            }
        }
    } catch { }
    return $h
}

function Save-ProjektSchnappschuss([datetime]$Tag) {
    # Merkt sich die Projektverteilung des Tages lokal. Ist die Excel-Datei nicht erreichbar,
    # wird der Tag spaeter mit genau dieser Verteilung nachgetragen - auch wenn die Projekte
    # im Fenster inzwischen geaendert wurden.
    $h = Get-ProjektSchnappschuesse
    $h[$Tag.ToString('yyyy-MM-dd')] = @(Get-BuchbareProjekte)
    $grenze = (Get-Date).Date.AddDays(-120).ToString('yyyy-MM-dd')
    $o = [ordered]@{}
    foreach ($k in ($h.Keys | Sort-Object)) { if ($k -ge $grenze) { $o[$k] = @($h[$k]) } }
    try { ($o | ConvertTo-Json -Depth 5) | Set-Content -LiteralPath $TageProjekteDatei -Encoding UTF8 } catch { }
}

function Get-SyncKandidaten($Stempel, $Status) {
    # Alle Tage, deren Zeiten noch nicht (oder nicht aktuell) in der Excel-Datei stehen.
    # Es wird weit zurueckgeschaut, damit nichts verloren geht, wenn die Datei laenger nicht erreichbar war.
    $heute = (Get-Date).Date
    $tageZurueck = [math]::Max([int]$Einst.TageRueckwirkend, 60)
    $schnapp = Get-ProjektSchnappschuesse
    $handyTage = Get-HandyTage
    $aktuell = @()
    if ($Einst.ProjektstundenEintragen) { $aktuell = @(Get-BuchbareProjekte) }
    $liste = @()
    for ($i = $tageZurueck; $i -ge 0; $i--) {
        $tag = $heute.AddDays(-$i)
        $key = $tag.ToString('yyyy-MM-dd')
        $vomHandy = $handyTage.ContainsKey($key)   # Handy gewinnt immer - auch gegen "manuell"
        if (-not $vomHandy -and ($Status[$key] -eq 'manuell' -or $Status[$key] -eq 'uebersprungen')) { continue }
        $soll = Get-TagesZeiten $tag $Stempel
        if (-not $soll) { continue }

        $projekte = $aktuell
        $hatSchnapp = $schnapp.ContainsKey($key)
        if ($Einst.ProjektstundenEintragen -and $hatSchnapp) { $projekte = @($schnapp[$key]) }
        if ($Einst.ProjektstundenEintragen -and $vomHandy -and @($handyTage[$key].Projekte).Count -gt 0) { $projekte = @($handyTage[$key].Projekte); $hatSchnapp = $true }
        $sig = Get-ProjektSignatur $projekte

        $p = $null
        if ($soll.Ende -and $soll.Beginn) { $p = Get-PauseFuer ($soll.Ende - $soll.Beginn) }
        $wert = Get-StatusWert $soll.Beginn $soll.Ende $p
        # Neu verteilen, wenn sich die Projekte dieses Tages geaendert haben
        $sigNeu = (($tag -eq $heute -or $hatSchnapp) -and $soll.Beginn -and $soll.Ende -and $Status['sig-' + $key] -ne $sig)
        if ($Status[$key] -ne $wert -or $sigNeu) {
            $liste += [pscustomobject]@{ Soll = $soll; Pause = $p; Wert = $wert; Key = $key; Projekte = $projekte; Sig = $sig; Handy = $vomHandy }
        }
    }
    return $liste
}

function Get-ExcelStatus {
    try {
        if (Test-Path -LiteralPath $ExcelStatusDatei) { return Get-Content -LiteralPath $ExcelStatusDatei -Raw -Encoding UTF8 | ConvertFrom-Json }
    } catch { }
    return $null
}

function Set-ExcelStatus([bool]$Ok, [string]$Grund) {
    # Merkt sich, ob die Excel-Datei beim letzten Zugriff beschreibbar war (fuer Statusleiste und Warnung)
    $jetzt = (Get-Date).ToString('s')
    $alt = Get-ExcelStatus
    if ($Ok) {
        if ($alt -and $alt.Status -ne 'ok') { Write-Protokoll 'Excel-Datei ist wieder beschreibbar.' }
        $neu = [ordered]@{ Status = 'ok'; Seit = $jetzt; Grund = ''; Geprueft = $jetzt }
    } else {
        $seit = $jetzt
        if ($alt -and $alt.Status -ne 'ok' -and $alt.Seit) { $seit = [string]$alt.Seit }
        $art = 'fehler'
        if ($Grund -match 'schreibgeschuetzt|woanders geoeffnet') { $art = 'gesperrt' }
        elseif ($Grund -match 'nicht gefunden|Laufwerk|Netzwerk|network') { $art = 'nicht erreichbar' }
        $neu = [ordered]@{ Status = $art; Seit = $seit; Grund = $Grund; Geprueft = $jetzt }
    }
    try { ($neu | ConvertTo-Json) | Set-Content -LiteralPath $ExcelStatusDatei -Encoding UTF8 } catch { }
}

function Test-ExcelGesperrt {
    $es = Get-ExcelStatus
    return [bool]($es -and $es.Status -ne 'ok')
}

function Get-OffeneTage([switch]$MitHeute) {
    # Tage, die wegen nicht erreichbarer/gesperrter Datei noch auf die Uebertragung warten.
    # Heute nur mit -MitHeute (sonst wuerde jeder frische Eintrag kurz als "offen" erscheinen).
    try {
        $heute = (Get-Date).Date
        return @(Get-SyncKandidaten (Get-Stempel) (Get-Status) | Where-Object {
            ($_.Soll.Tag -lt $heute -or ($MitHeute -and $_.Soll.Tag -eq $heute)) -and
            ($_.Handy -or -not ($Einst.WochenendeUeberspringen -and ($_.Soll.Tag.DayOfWeek -eq 'Saturday' -or $_.Soll.Tag.DayOfWeek -eq 'Sunday')))
        } | ForEach-Object { $_.Soll.Tag })
    } catch { return @() }
}

function Repair-LeereTage {
    # Einmalige Nachkontrolle (z. B. nachdem frueher versehentlich in eine Kopie der Datei
    # geschrieben wurde): Tage, die laut Status eingetragen sind, in der Datei aber leer,
    # werden zurueckgesetzt und danach neu geschrieben.
    $status = Get-Status
    if ($status['leer-pruefung'] -eq 'v1') { return }
    $heute = (Get-Date).Date
    $tage = @($status.Keys | Where-Object { $_ -match '^\d{4}-\d{2}-\d{2}$' -and $status[$_] -notin 'manuell', 'uebersprungen' } |
        ForEach-Object { [datetime]::ParseExact($_, 'yyyy-MM-dd', $Inv) } | Where-Object { $_ -ge $heute.AddDays(-60) })
    foreach ($gruppe in ($tage | Group-Object Year)) {
        $sitzung = $null
        try {
            $sitzung = Open-Mappe (Get-DateiFuerJahr ([int]$gruppe.Name))
            foreach ($tag in $gruppe.Group) {
                try { $blatt = Get-Blatt $sitzung.Mappe $tag; $spalte = Find-Spalte $blatt $tag } catch { continue }
                $ist = Get-StatusWert (Get-Zellzeit $blatt $Z_BEGINN $spalte) (Get-Zellzeit $blatt $Z_ENDE $spalte) (Get-Zellzeit $blatt $Z_PAUSE $spalte)
                if ($ist -ne '||') { continue }
                $key = $tag.ToString('yyyy-MM-dd')
                foreach ($k in @($key, "ist-$key", "sig-$key", "proj-$key")) { [void]$status.Remove($k) }
                Write-Protokoll ("{0}: fehlte in der Datei - wird neu eingetragen." -f $tag.ToString('ddd dd.MM.', $DeKultur))
            }
            # Kopfdaten und Auftragsspalten ebenfalls neu pruefen
            foreach ($k in @($status.Keys | Where-Object { $_ -like 'kopf-*' -or $_ -like 'auftragsspalten-*' })) { [void]$status.Remove($k) }
        } catch {
            Write-Protokoll "Nachkontrolle nicht moeglich: $($_.Exception.Message)"
            Set-ExcelStatus $false $_.Exception.Message
            return   # spaeter erneut versuchen
        } finally {
            try { Close-Mappe $sitzung $false } catch { }
        }
    }
    $status['leer-pruefung'] = 'v1'
    Save-Status $status
}

function Invoke-Sync {
    Repair-LeereTage
    $stempel = Get-Stempel
    $status = Get-Status
    $heute = (Get-Date).Date

    $alleKandidaten = @(Get-SyncKandidaten $stempel $status)
    $nachgetragen = @()
    # Aktuelles Jahr immer pruefen, damit geaenderte Personalnummer/Name auch ohne neue Zeiten ankommen.
    $jahre = @($alleKandidaten | ForEach-Object { $_.Soll.Tag.Year }) + $heute.Year | Sort-Object -Unique
    foreach ($jahr in $jahre) {
        $gruppe = [pscustomobject]@{ Name = [string]$jahr }
        $pfad = Get-DateiFuerJahr $jahr
        $sitzung = $null
        $geaendert = $false
        $zugriffFehler = $null
        try {
            # Nur Excel oeffnen, wenn es etwas zu tun gibt.
            $kandidaten = @($alleKandidaten | Where-Object { $_.Soll.Tag.Year -eq $jahr })
            $fe = Get-FensterEinst
            $kopfWert = '{0}|{1}|v2' -f $fe.Personalnummer, $fe.Name   # v2: Personalnummer als Text (fuehrende Nullen)
            $kopfKey = 'kopf-' + $gruppe.Name
            $kopfNeu = ($kopfWert -ne '||v2' -and $status[$kopfKey] -ne $kopfWert)
            $reparaturKey = 'auftragsspalten-' + $gruppe.Name
            $reparaturNoetig = ($status[$reparaturKey] -ne 'v2')   # v2: Projektzeilen in 30-Tage-Monaten
            $importKey = 'excel-projekte-' + $heute.ToString('yyyy-MM')
            # Einmal pro Monat: Projekte aus dem Blatt des aktuellen Monats uebernehmen (nur im Blatt des laufenden Jahres).
            $importNoetig = ($gruppe.Name -eq [string]$heute.Year) -and ($status[$importKey] -ne 'v3')
            if ($kandidaten.Count -eq 0 -and -not $kopfNeu -and -not $reparaturNoetig -and -not $importNoetig) { continue }

            $sitzung = Open-Mappe $pfad
            if ($reparaturNoetig) {
                if (Repair-Auftragsspalten $sitzung.Mappe) { $geaendert = $true }
                $status[$reparaturKey] = 'v2'
            }
            if ($importNoetig) {
                [void](Import-ExcelProjekte $sitzung.Mappe)   # schreibt nur in die Benutzerdaten, nicht in die Excel-Datei
                $status[$importKey] = 'v3'
            }
            if ($kopfNeu) {
                if (Set-Kopfdaten $sitzung.Mappe $fe.Personalnummer $fe.Name) { $geaendert = $true }
                $status[$kopfKey] = $kopfWert
            }
            $feiertage = @()
            if ($Einst.FeiertageUeberspringen) { $feiertage = Get-Feiertage $sitzung.Mappe }

            foreach ($k in $kandidaten) {
                $tag = $k.Soll.Tag
                $text = $tag.ToString('ddd dd.MM.', $DeKultur)

                if (-not $k.Handy -and $Einst.WochenendeUeberspringen -and ($tag.DayOfWeek -eq 'Saturday' -or $tag.DayOfWeek -eq 'Sunday')) {
                    $status[$k.Key] = 'uebersprungen'; Write-Protokoll "${text}: Wochenende - nichts eingetragen."; continue
                }
                if (-not $k.Handy -and $feiertage -contains $tag) {
                    $status[$k.Key] = 'uebersprungen'; Write-Protokoll "${text}: Feiertag/Brueckentag - nichts eingetragen."; continue
                }

                $blatt = Get-Blatt $sitzung.Mappe $tag
                $spalte = Find-Spalte $blatt $tag

                $abwesend = $false
                for ($r = $Z_ABWESEND_VON; $r -le $Z_ABWESEND_BIS; $r++) {
                    if (-not (Test-ZelleLeer $blatt $r $spalte)) { $abwesend = $true }
                }
                if ($abwesend -and $k.Handy) {
                    Write-Protokoll "${text}: Achtung - an diesem Tag steht Urlaub/Krankheit o. Ae. in der Datei. Zeiten vom Handy werden trotzdem eingetragen."
                } elseif ($abwesend) {
                    $status[$k.Key] = 'uebersprungen'; Write-Protokoll "${text}: Urlaub/Krankheit o. Ae. eingetragen - nichts geaendert."; continue
                }

                # Von Hand geaendert? Dann Finger weg.
                $ist = Get-StatusWert (Get-Zellzeit $blatt $Z_BEGINN $spalte) (Get-Zellzeit $blatt $Z_ENDE $spalte) (Get-Zellzeit $blatt $Z_PAUSE $spalte)
                $zuletzt = $status[$k.Key]
                if ($status['ist-' + $k.Key]) { $zuletzt = $status['ist-' + $k.Key] }   # was zuletzt wirklich in der Datei stand
                $leer = '||'
                if (-not $k.Handy -and (($zuletzt -and $ist -ne $zuletzt) -or (-not $zuletzt -and $ist -ne $leer))) {
                    $status[$k.Key] = 'manuell'
                    Write-Protokoll "${text}: In der Datei steht schon etwas ($ist), das nicht vom Skript stammt - bleibt unveraendert."
                    continue
                }

                Set-Tag $blatt $spalte $tag $k.Soll.Beginn $k.Soll.Ende $k.Pause $k.Projekte $status
                $status[$k.Key] = $k.Wert
                $status['ist-' + $k.Key] = Get-StatusWert (Get-Zellzeit $blatt $Z_BEGINN $spalte) (Get-Zellzeit $blatt $Z_ENDE $spalte) (Get-Zellzeit $blatt $Z_PAUSE $spalte)
                if ($k.Soll.Beginn -and $k.Soll.Ende) { $status['sig-' + $k.Key] = $k.Sig }
                if ($tag -lt $heute) { $nachgetragen += $text }
                if ($k.Handy) { Write-Protokoll "${text}: Zeiten vom Handy eingetragen." }
                $geaendert = $true
                Write-Protokoll ("{0}: eingetragen  Beginn {1}  Ende {2}  Pause {3}" -f $text, (Format-Zeit $k.Soll.Beginn), (Format-Zeit $k.Soll.Ende), (Format-Zeit $k.Pause))
            }
            # Reparatur: Tage, die das Skript frueher eingetragen hat, bei denen aber die Pause
            # oder die Projektstunden fehlen (z. B. weil in 30-Tage-Monaten keine Projektzeile gefunden wurde)
            $schnapp = Get-ProjektSchnappschuesse
            $handyR = Get-HandyTage
            foreach ($rkey in @($status.Keys)) {
                if ($rkey -notmatch '^\d{4}-\d{2}-\d{2}$') { continue }
                if ($status[$rkey] -eq 'manuell' -or $status[$rkey] -eq 'uebersprungen') { continue }
                $rtag = [datetime]::ParseExact($rkey, 'yyyy-MM-dd', $Inv)
                if ($rtag.Year -ne $jahr -or $rtag -lt $heute.AddDays(-60)) { continue }
                try { $rblatt = Get-Blatt $sitzung.Mappe $rtag; $rspalte = Find-Spalte $rblatt $rtag } catch { continue }
                if ($null -eq (Get-Zellzeit $rblatt $Z_BEGINN $rspalte) -or $null -eq (Get-Zellzeit $rblatt $Z_ENDE $rspalte)) { continue }
                $pauseFehlt = ($null -eq (Get-Zellzeit $rblatt $Z_PAUSE $rspalte))
                $projektFehlt = $false
                if ($Einst.ProjektstundenEintragen) {
                    $projektFehlt = $true
                    for ($pr = $Z_PROJEKT_VON; $pr -le $Z_PROJEKT_BIS; $pr++) { if (-not (Test-ZelleLeer $rblatt $pr $rspalte)) { $projektFehlt = $false; break } }
                }
                if (-not $pauseFehlt -and -not $projektFehlt) { continue }
                $rproj = @()
                if ($Einst.ProjektstundenEintragen) {
                    if ($handyR.ContainsKey($rkey) -and @($handyR[$rkey].Projekte).Count -gt 0) { $rproj = @($handyR[$rkey].Projekte) }
                    elseif ($schnapp.ContainsKey($rkey)) { $rproj = @($schnapp[$rkey]) }
                    else { $rproj = @(Get-Projekte) }
                }
                Set-Tag $rblatt $rspalte $rtag $null $null $null $rproj $status
                $status['ist-' + $rkey] = Get-StatusWert (Get-Zellzeit $rblatt $Z_BEGINN $rspalte) (Get-Zellzeit $rblatt $Z_ENDE $rspalte) (Get-Zellzeit $rblatt $Z_PAUSE $rspalte)
                $geaendert = $true
                Write-Protokoll ("{0}: fehlende {1} nachgetragen." -f $rtag.ToString('ddd dd.MM.', $DeKultur), $(if ($pauseFehlt -and $projektFehlt) { 'Pause und Projektstunden' } elseif ($pauseFehlt) { 'Pause' } else { 'Projektstunden' }))
            }

            Update-WochenCache $sitzung.Mappe $jahr
        } catch {
            $zugriffFehler = $_.Exception.Message
            $anzahl = @($kandidaten).Count
            if ($anzahl -gt 0) {
                Write-Protokoll ("Excel-Datei nicht verfuegbar ({0}). {1} Tag(e) bleiben lokal gespeichert und werden beim naechsten Mal uebertragen." -f $_.Exception.Message, $anzahl)
            } else {
                Write-Protokoll "FEHLER: $($_.Exception.Message)"
            }
            $nachgetragen = @()
        } finally {
            try { Close-Mappe $sitzung $geaendert } catch { Write-Protokoll "FEHLER beim Speichern: $($_.Exception.Message)"; $zugriffFehler = "Speichern fehlgeschlagen: $($_.Exception.Message)"; $status = Get-Status; $geaendert = $false; $nachgetragen = @() }
            if ($zugriffFehler) { Set-ExcelStatus $false $zugriffFehler }
            elseif ($sitzung) { Set-ExcelStatus $true '' }
        }
    }
    Save-Status $status
    if ($nachgetragen.Count -gt 0) { Write-Protokoll ('Nachgetragen: ' + ($nachgetragen -join ', ')) }
}

function Test-BeginnErfasst([datetime]$Tag) {
    $h = (Get-HandyTage)[$Tag.ToString('yyyy-MM-dd')]
    if ($h -and $h.Beginn) { return $true }
    return [bool](Get-Stempel | Where-Object { $_.Art -eq 'Beginn' -and $_.Zeit.Date -eq $Tag.Date } | Select-Object -First 1)
}

# ---------------------------------------------------------------- Handy (Abholen im WLAN / Hotspot)

function Import-HandyDaten($Antwort) {
    # Uebernimmt die Tage aus der App. Das Handy hat immer Vorrang vor den Zeiten am PC.
    $tage = Get-HandyTage
    $neu = @()
    foreach ($t in @($Antwort.tage)) {
        $datum = [string]$t.datum
        if ($datum -notmatch '^\d{4}-\d{2}-\d{2}$') { continue }
        $tage[$datum] = @{
            Beginn   = ([string]$t.beginn).Trim()
            Ende     = ([string]$t.ende).Trim()
            Projekte = @($t.projekte | Where-Object { $_ -and ([string]$_.nummer).Trim() } | ForEach-Object {
                [pscustomobject]@{ Nummer = ([string]$_.nummer).Trim(); Bezeichnung = ([string]$_.bezeichnung).Trim(); Anteil = ([string]$_.anteil).Trim() } })
        }
        $neu += $datum
    }
    if ($neu.Count -gt 0) {
        Save-HandyTage $tage
        Write-Protokoll ('Vom Handy uebernommen: ' + ($neu -join ', '))
    }

    # Projektliste der App (mit Bezeichnung) in die Projekttabelle am PC uebernehmen (Handy hat Vorrang)
    if ($Antwort.PSObject.Properties['projekte']) {
        $liste = @($Antwort.projekte | Where-Object { $_ -and ([string]$_.nummer).Trim() } | ForEach-Object {
            [ordered]@{ Nummer = ([string]$_.nummer).Trim(); Bezeichnung = ([string]$_.bezeichnung).Trim(); Anteil = ([string]$_.anteil).Trim() } })
        $fe = Get-FensterEinst
        # Projekte aus der Excel-Datei, die das Handy noch nicht kennt, nicht verwerfen - sie gehen
        # beim Bestaetigen ans Handy. Sobald das Handy sie selbst meldet, sind sie "zugestellt".
        $amHandy = @{}
        foreach ($p in $liste) { $amHandy[([string]$p.Nummer).ToUpper()] = $true }
        $offen = @()
        foreach ($key in @($fe.ProjekteAnHandy)) {
            if ($amHandy.ContainsKey($key)) { continue }
            $pcP = @($fe.Projekte | Where-Object { ([string]$_.Nummer).ToUpper() -eq $key } | Select-Object -First 1)
            if ($pcP.Count -eq 0) { continue }
            $liste += [ordered]@{ Nummer = [string]$pcP[0].Nummer; Bezeichnung = [string]$pcP[0].Bezeichnung; Anteil = [string]$pcP[0].Anteil }
            $offen += $key
        }
        # Am PC bekannte Projekte, die das Handy nicht mehr hat (und die nicht gerade unterwegs sind),
        # wurden in der App geloescht: merken, damit der Excel-Import sie nicht wieder hinzufuegt.
        $entfernt = New-Object System.Collections.Generic.List[string]
        foreach ($k in @($fe.ProjekteEntfernt)) { if (-not $amHandy.ContainsKey($k) -and -not $entfernt.Contains($k)) { $entfernt.Add($k) } }
        foreach ($p in @($fe.Projekte)) {
            $k = ([string]$p.Nummer).ToUpper()
            if ($k -and -not $amHandy.ContainsKey($k) -and $offen -notcontains $k -and -not $entfernt.Contains($k)) { $entfernt.Add($k) }
        }
        while ($entfernt.Count -gt 300) { $entfernt.RemoveAt(0) }
        $merkGeaendert = (@($fe.ProjekteAnHandy).Count -ne $offen.Count) -or ((@($fe.ProjekteEntfernt) -join ',') -ne ($entfernt -join ','))
        if ($merkGeaendert) { $fe.ProjekteAnHandy = $offen; $fe.ProjekteEntfernt = @($entfernt); Save-FensterEinst $fe }
        if ($liste.Count -gt 0) {
            $alt = Get-ProjektSignatur @($fe.Projekte | ForEach-Object { [pscustomobject]$_ })
            $neuSig = Get-ProjektSignatur @($liste | ForEach-Object { [pscustomobject]$_ })
            if ($alt -ne $neuSig) {
                $fe.Projekte = $liste
                Save-FensterEinst $fe
                Save-ProjektSchnappschuss (Get-Date).Date
                Write-Protokoll ('Projekte vom Handy uebernommen: ' + (($liste | ForEach-Object { if ($_.Bezeichnung) { "$($_.Nummer) ($($_.Bezeichnung))" } else { $_.Nummer } }) -join ', '))
            }
        }
    }

    # Name und Personalnummer aus den Einstellungen der App (Handy hat Vorrang)
    if ($Antwort.person) {
        $name = ([string]$Antwort.person.name).Trim()
        $pnr = ([string]$Antwort.person.personalnummer).Trim()
        $fe = Get-FensterEinst
        $geaendert = $false
        if ($name -and $name -ne $fe.Name) { $fe.Name = $name; $geaendert = $true }
        if ($pnr -and $pnr -ne $fe.Personalnummer) { $fe.Personalnummer = $pnr; $geaendert = $true }
        if ($geaendert) {
            Save-FensterEinst $fe
            Write-Protokoll "Name/Personalnummer vom Handy uebernommen: $($fe.Name) / $($fe.Personalnummer)"
        }
    }
    return $neu
}

function Invoke-HandyAnfrage([string]$Ip, [string]$Pfad) {
    $anfrage = [System.Net.HttpWebRequest]::Create(('http://{0}:{1}{2}' -f $Ip, $HandyPort, $Pfad))
    $anfrage.Proxy = $null
    $anfrage.Timeout = 6000
    $anfrage.ReadWriteTimeout = 6000
    try {
        $antwort = $anfrage.GetResponse()
        $leser = New-Object System.IO.StreamReader($antwort.GetResponseStream(), [System.Text.Encoding]::UTF8)
        $text = $leser.ReadToEnd()
        $antwort.Close()
        return $text
    } catch [System.Net.WebException] {
        $r = $_.Exception.Response
        if ($r -and [int]$r.StatusCode -eq 403) { throw 'CODE' }
        throw
    }
}

function Get-HandyKandidaten([string[]]$Zusatz, [switch]$GanzesHotspotNetz) {
    # Adressen, unter denen das Handy sein kann - ohne das Firmennetz abzusuchen:
    #  - zuletzt benutzte / eingetippte Adresse
    #  - Gateways (Handy-Hotspot: das Handy ist das Gateway)
    #  - Geraete im Netz des Windows-Hotspots (192.168.137.x)
    $kandidaten = New-Object System.Collections.Generic.List[string]
    foreach ($z in $Zusatz) { if ($z -and $z.Trim()) { $kandidaten.Add($z.Trim()) } }
    $hotspotAn = $false
    foreach ($ni in [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
        if ($ni.OperationalStatus -ne [System.Net.NetworkInformation.OperationalStatus]::Up) { continue }
        $ipp = $ni.GetIPProperties()
        foreach ($gw in $ipp.GatewayAddresses) {
            if ($gw.Address.AddressFamily -eq 'InterNetwork' -and $gw.Address.ToString() -ne '0.0.0.0') { $kandidaten.Add($gw.Address.ToString()) }
        }
        foreach ($ua in $ipp.UnicastAddresses) {
            if ($ua.Address.AddressFamily -eq 'InterNetwork' -and $ua.Address.ToString().StartsWith('192.168.137.')) { $hotspotAn = $true }
        }
    }
    if ($hotspotAn) {
        if ($GanzesHotspotNetz) {
            for ($n = 2; $n -le 254; $n++) { $kandidaten.Add("192.168.137.$n") }
        } else {
            # Nur die Geraete, die Windows im Hotspot-Netz gerade kennt (schnell und leise)
            try {
                Get-NetNeighbor -AddressFamily IPv4 -ErrorAction Stop |
                    Where-Object { $_.IPAddress -like '192.168.137.*' -and $_.IPAddress -ne '192.168.137.1' -and $_.IPAddress -ne '192.168.137.255' -and $_.State -ne 'Unreachable' } |
                    ForEach-Object { $kandidaten.Add($_.IPAddress) }
            } catch {
                for ($n = 2; $n -le 254; $n++) { $kandidaten.Add("192.168.137.$n") }
            }
        }
    }
    return @($kandidaten | Select-Object -Unique)
}

function Start-Verbindungsversuche([string[]]$Adressen) {
    $versuche = @()
    foreach ($ip in $Adressen) {
        $c = New-Object System.Net.Sockets.TcpClient
        try { $versuche += [pscustomobject]@{ Ip = $ip; Client = $c; Task = $c.ConnectAsync($ip, $HandyPort) } } catch { $c.Close() }
    }
    return $versuche
}

function Get-ErfolgreicherVersuch($Versuche) {
    foreach ($v in $Versuche) {
        if ($v.Task.Status -eq [System.Threading.Tasks.TaskStatus]::RanToCompletion -and $v.Client.Connected) { return $v.Ip }
    }
    return $null
}

function Stop-Verbindungsversuche($Versuche) {
    foreach ($v in $Versuche) { try { $v.Client.Close() } catch { } }
}

function Invoke-HandyAbholung([string]$Ip, [string]$Code) {
    # Holt die Daten vom Handy, uebernimmt sie und bestaetigt dem Handy den Empfang.
    # Liefert die neu uebernommenen Tage. Wirft 'CODE', wenn der Code nicht stimmt.
    $json = Invoke-HandyAnfrage $Ip ('/daten?code=' + $Code)
    $antwort = $json | ConvertFrom-Json
    $neu = @(Import-HandyDaten $antwort)
    # Immer bestaetigen - dann zeigt auch die App "abgeglichen". Die Projektliste des PC wird mitgeschickt,
    # damit schon in der Excel-Datei vorhandene Auftragsnummern auch in der App ankommen.
    $pfadBest = '/bestaetigen?code=' + $Code + '&tage=' + ($neu -join ',') + '&projekte=' + [uri]::EscapeDataString((Get-ProjekteJson))
    [void](Invoke-HandyAnfrage $Ip $pfadBest)
    Clear-ProjekteAnHandy
    $fe = Get-FensterEinst; $fe.HandyCode = $Code; $fe.HandyIp = $Ip; Save-FensterEinst $fe
    return $neu
}

function Format-HandyTage($Daten) {
    $zeilen = foreach ($d in $Daten) {
        $t = (Get-HandyTage)[$d]
        $dd = [datetime]::ParseExact($d, 'yyyy-MM-dd', $Inv)
        '{0} {1}-{2}' -f $dd.ToString('ddd dd.MM.', $DeKultur), $(if ($t.Beginn) { $t.Beginn } else { '?' }), $(if ($t.Ende) { $t.Ende } else { '?' })
    }
    return ($zeilen -join ', ')
}

function Find-HandyAdresse([string[]]$Zusatz) {
    # Fuer die Suche von Hand: gruendlicher (ganzes Hotspot-Netz), wartet bis zu 2,5 Sekunden.
    $versuche = Start-Verbindungsversuche (Get-HandyKandidaten $Zusatz -GanzesHotspotNetz)
    $gefunden = $null
    $bis = (Get-Date).AddMilliseconds(2500)
    while (-not $gefunden -and (Get-Date) -lt $bis) {
        $gefunden = Get-ErfolgreicherVersuch $versuche
        if (-not $gefunden) { Start-Sleep -Milliseconds 100; [System.Windows.Forms.Application]::DoEvents() }
    }
    Stop-Verbindungsversuche $versuche
    return $gefunden
}

function Invoke-WinRtWarten($Operation, [Type]$Ergebnis) {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $asTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
    $task = $asTask.MakeGenericMethod($Ergebnis).Invoke($null, @($Operation))
    [void]$task.Wait(20000)
    return $task.Result
}

function Wait-WinRtAktion($Aktion) {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $asTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
    $task = $asTask.Invoke($null, @($Aktion))
    [void]$task.Wait(20000)
}

function Get-Verbindung {
    # 'WLAN', 'BT' oder 'BEIDES'
    if ($Einst.PSObject.Properties['Verbindung'] -and $Einst.Verbindung) { return [string]$Einst.Verbindung }
    # Uebernahme aus aelterer Einstellung
    if ($Einst.PSObject.Properties['BluetoothUebertragung'] -and $Einst.BluetoothUebertragung -eq $false) { return 'WLAN' }
    return 'BEIDES'
}

function Test-WlanUebertragung { return (Get-Verbindung) -ne 'BT' }
function Test-BluetoothUebertragung { return (Get-Verbindung) -ne 'WLAN' }

function Get-InnersterFehler($Fehler) {
    # Windows verpackt Bluetooth-Fehler mehrfach ("One or more errors occurred.") - die eigentliche Ursache steckt innen.
    $e = $Fehler
    if ($e -is [System.Management.Automation.ErrorRecord]) { $e = $e.Exception }
    while ($e -and $e.InnerException) { $e = $e.InnerException }
    if (-not $e) { return 'unbekannter Fehler' }
    $txt = ([string]$e.Message).Trim() -replace '\s+', ' '
    try { $txt += (' (0x{0:X8})' -f [int]$e.HResult) } catch { }
    return $txt
}

function Invoke-BtWarten($Operation, [Type]$Ergebnis, [int]$Ms = 15000) {
    # Wie Invoke-WinRtWarten, aber streng: Zeitueberschreitung und Fehler werden als Fehler gemeldet.
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    if (-not $script:AsTaskOp) {
        $alle = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
        $script:AsTaskOp = $alle | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
        $script:AsTaskAkt = $alle | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
    }
    if ($Ergebnis) { $task = $script:AsTaskOp.MakeGenericMethod($Ergebnis).Invoke($null, @($Operation)) }
    else { $task = $script:AsTaskAkt.Invoke($null, @($Operation)) }
    if (-not $task.Wait($Ms)) { throw ('Zeitueberschreitung nach {0} s' -f [int]($Ms / 1000)) }
    if ($Ergebnis) { return $task.Result }
}

function Connect-BtSocket($Service) {
    # Baut die RFCOMM-Verbindung zum Handy auf. Erst normal, dann mit Verschluesselung ohne
    # Anmeldung (manche Handys/PCs verlangen das bei "unsicheren" Diensten).
    try { [void](Invoke-BtWarten ($Service.RequestAccessAsync()) ([Windows.Devices.Enumeration.DeviceAccessStatus]) 10000) } catch { }
    $fehler = New-Object System.Collections.Generic.List[string]
    foreach ($stufe in 1, 2) {
        $sock = New-Object Windows.Networking.Sockets.StreamSocket
        try {
            if ($stufe -eq 1) { $op = $sock.ConnectAsync($Service.ConnectionHostName, $Service.ConnectionServiceName) }
            else { $op = $sock.ConnectAsync($Service.ConnectionHostName, $Service.ConnectionServiceName, [Windows.Networking.Sockets.SocketProtectionLevel]::BluetoothEncryptionAllowNullAuthentication) }
            Invoke-BtWarten $op $null 15000
            return $sock
        } catch {
            $fehler.Add(('Versuch {0}: {1}' -f $stufe, (Get-InnersterFehler $_)))
            try { $sock.Dispose() } catch { }
        }
    }
    throw ('Verbindung zum Handy fehlgeschlagen - ' + ($fehler -join ' / '))
}

$BtKanalCode = @'
using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
namespace Stundennachweis {
    // SOCKADDR_BTH (gepackt, 30 Byte): Familie(2) Adresse(8) Dienst-GUID(16) Kanal(4).
    // Kanal 0 = Windows sucht den Kanal selbst ueber die Dienst-GUID (SDP).
    public class BtEndPunkt : EndPoint {
        private ulong adresse; private Guid dienst;
        public BtEndPunkt(ulong adresse, Guid dienst) { this.adresse = adresse; this.dienst = dienst; }
        public override AddressFamily AddressFamily { get { return (AddressFamily)32; } }
        public override SocketAddress Serialize() {
            SocketAddress sa = new SocketAddress((AddressFamily)32, 30);
            byte[] a = BitConverter.GetBytes(adresse);
            for (int i = 0; i < 8; i++) sa[2 + i] = a[i];
            byte[] g = dienst.ToByteArray();
            for (int i = 0; i < 16; i++) sa[10 + i] = g[i];
            return sa;
        }
        public override EndPoint Create(SocketAddress sa) { return this; }
    }
    public static class BtKanal {
        public static string Anfrage(ulong adresse, Guid dienst, string befehl, int zeitMs) {
            using (Socket s = new Socket((AddressFamily)32, SocketType.Stream, (ProtocolType)3)) {
                s.ReceiveTimeout = zeitMs; s.SendTimeout = zeitMs;
                IAsyncResult r = s.BeginConnect(new BtEndPunkt(adresse, dienst), null, null);
                if (!r.AsyncWaitHandle.WaitOne(zeitMs)) { s.Close(); throw new TimeoutException("Zeitueberschreitung beim Verbinden"); }
                s.EndConnect(r);
                s.Send(Encoding.UTF8.GetBytes(befehl + "\n"));
                MemoryStream ms = new MemoryStream();
                byte[] puffer = new byte[4096];
                while (true) {
                    int n = s.Receive(puffer);
                    if (n <= 0) break;
                    int nl = Array.IndexOf(puffer, (byte)10, 0, n);
                    if (nl >= 0) { ms.Write(puffer, 0, nl); break; }
                    ms.Write(puffer, 0, n);
                }
                return Encoding.UTF8.GetString(ms.ToArray()).Trim();
            }
        }
    }
}
'@

function Get-BtAdresse($Service) {
    # Bluetooth-Adresse des Handys als Zahl (z. B. 54:DD:4F:0B:FF:D3)
    try { $a = [uint64]$Service.Device.BluetoothAddress; if ($a -gt 0) { return $a } } catch { }
    $h = ([string]$Service.ConnectionHostName) -replace '[^0-9A-Fa-f]', ''
    if ($h.Length -eq 12) { return [Convert]::ToUInt64($h, 16) }
    throw 'Bluetooth-Adresse des Handys unbekannt'
}

function Invoke-BtAnfrage($Service, [string]$Befehl) {
    # Oeffnet eine frische RFCOMM-Verbindung, sendet eine Befehlszeile und liest die Antwortzeile.
    # (Das Handy beantwortet pro Verbindung genau eine Zeile und schliesst dann.)
    # Weg A: direkter Windows-Bluetooth-Socket (kleines C#-Stueck) - zuverlaessig.
    # Weg B (nur falls A nicht geht): Windows-Runtime-Socket mit .NET-Streams.
    $fehlerA = ''
    try {
        if (-not ('Stundennachweis.BtKanal' -as [type])) { Add-Type -TypeDefinition $BtKanalCode -Language CSharp }
        $antwort = [Stundennachweis.BtKanal]::Anfrage((Get-BtAdresse $Service), [guid]$BluetoothDienst, $Befehl, 20000)
        if (-not $antwort) { throw 'Das Handy hat nicht geantwortet (App im Vordergrund?)' }
        $script:BtWeg = 'Windows-Socket'
        return $antwort
    } catch {
        $fehlerA = Get-InnersterFehler $_
    }
    try {
        $sock = Connect-BtSocket $Service
        try {
            $aus = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForWrite($sock.OutputStream)
            $raus = [System.Text.Encoding]::UTF8.GetBytes($Befehl + "`n")
            $aus.Write($raus, 0, $raus.Length); $aus.Flush()
            $ein = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($sock.InputStream)
            $ms = New-Object System.IO.MemoryStream
            $puffer = New-Object byte[] 4096
            $bis = (Get-Date).AddSeconds(20)
            while ((Get-Date) -lt $bis) {
                $t = $ein.ReadAsync($puffer, 0, $puffer.Length)
                if (-not $t.Wait(20000)) { throw 'Zeitueberschreitung beim Lesen' }
                $n = $t.Result
                if ($n -le 0) { break }
                $nl = [Array]::IndexOf($puffer, [byte]10, 0, $n)
                if ($nl -ge 0) { $ms.Write($puffer, 0, $nl); break }
                $ms.Write($puffer, 0, $n)
            }
            $antwort = [System.Text.Encoding]::UTF8.GetString($ms.ToArray()).Trim()
            if (-not $antwort) { throw 'Das Handy hat nicht geantwortet (App im Vordergrund?)' }
            $script:BtWeg = 'WinRT-Socket'
            return $antwort
        } finally {
            try { $sock.Dispose() } catch { }
        }
    } catch {
        throw ('Weg A: ' + $fehlerA + ' / Weg B: ' + (Get-InnersterFehler $_))
    }
}

function Write-BtStatus([string]$Text) {
    # Schreibt Bluetooth-Meldungen gedrosselt ins Protokoll - nicht alle 60 Sekunden dieselbe Zeile.
    $letzte = ''
    try { if (Test-Path -LiteralPath $BtStatusDatei) { $letzte = (Get-Content -LiteralPath $BtStatusDatei -Raw -Encoding UTF8).Trim() } } catch { }
    if ($letzte -ne $Text) {
        Write-Protokoll ('Bluetooth: ' + $Text)
        try { $Text | Set-Content -LiteralPath $BtStatusDatei -Encoding UTF8 } catch { }
    }
}

function Set-BtKontakt([int]$Tage) {
    # Letzter erfolgreicher Bluetooth-Abgleich (fuer die Statusleiste im Fenster, das in einem anderen Prozess laeuft)
    $alt = Get-BtKontakt
    $o = [ordered]@{ Zeit = (Get-Date).ToString('s'); Uebernommen = ''; UebernommenTage = 0 }
    if ($alt) { $o.Uebernommen = [string]$alt.Uebernommen; $o.UebernommenTage = [int]$alt.UebernommenTage }
    if ($Tage -gt 0) { $o.Uebernommen = (Get-Date).ToString('s'); $o.UebernommenTage = $Tage }
    try { ($o | ConvertTo-Json) | Set-Content -LiteralPath $BtKontaktDatei -Encoding UTF8 } catch { }
}

function Set-BtErgebnis([string]$Ergebnis, [string]$Text, $Tage) {
    # Ergebnis jeder Bluetooth-Abholung - das Fenster "Vom Handy uebernehmen" wartet darauf.
    $o = [ordered]@{ Zeit = (Get-Date).ToString('s'); Ergebnis = $Ergebnis; Text = $Text; Tage = @($Tage) }
    try { ($o | ConvertTo-Json) | Set-Content -LiteralPath $BtErgebnisDatei -Encoding UTF8 } catch { }
}

function Get-BtErgebnis {
    try { if (Test-Path -LiteralPath $BtErgebnisDatei) { return Get-Content -LiteralPath $BtErgebnisDatei -Raw -Encoding UTF8 | ConvertFrom-Json } } catch { }
    return $null
}

function Get-BtKontakt {
    try { if (Test-Path -LiteralPath $BtKontaktDatei) { return Get-Content -LiteralPath $BtKontaktDatei -Raw -Encoding UTF8 | ConvertFrom-Json } } catch { }
    return $null
}

function Get-BtStatusText {
    # Letzte Bluetooth-Meldung (fuer den Hinweis in der Statusleiste)
    try { if (Test-Path -LiteralPath $BtStatusDatei) { return (Get-Content -LiteralPath $BtStatusDatei -Raw -Encoding UTF8).Trim() } } catch { }
    return 'noch kein Versuch'
}

function Import-BtTypen {
    $null = [Windows.Devices.Bluetooth.Rfcomm.RfcommDeviceService, Windows.Devices.Bluetooth, ContentType = WindowsRuntime]
    $null = [Windows.Devices.Bluetooth.BluetoothDevice, Windows.Devices.Bluetooth, ContentType = WindowsRuntime]
    $null = [Windows.Devices.Bluetooth.BluetoothAdapter, Windows.Devices.Bluetooth, ContentType = WindowsRuntime]
    $null = [Windows.Devices.Enumeration.DeviceInformation, Windows.Devices.Enumeration, ContentType = WindowsRuntime]
    $null = [Windows.Networking.Sockets.StreamSocket, Windows.Networking.Sockets, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.DataWriter, Windows.Storage.Streams, ContentType = WindowsRuntime]
}

function Get-BtDienste($Bericht) {
    # Findet den App-Dienst auf gekoppelten Handys. Zwei Wege, weil Windows den Dienst eines
    # gerade gestarteten Handy-Servers oft noch nicht kennt:
    #   1) direkter Dienst-Selektor (schnell, aber nur wenn Windows den Dienst schon kennt)
    #   2) alle gekoppelten Geraete durchgehen und den Dienst frisch per SDP abfragen (zuverlaessig)
    # $Bericht (optional, Liste): nimmt fuer "Bluetooth testen" jeden Schritt auf.
    $sid = [Windows.Devices.Bluetooth.Rfcomm.RfcommServiceId]::FromUuid([guid]$BluetoothDienst)
    $dienste = New-Object System.Collections.Generic.List[object]
    $notiz = { param($t) if ($null -ne $Bericht) { $Bericht.Add($t) } }
    try {
        $sel = [Windows.Devices.Bluetooth.Rfcomm.RfcommDeviceService]::GetDeviceSelector($sid)
        $geraete = Invoke-BtWarten ([Windows.Devices.Enumeration.DeviceInformation]::FindAllAsync($sel)) ([Windows.Devices.Enumeration.DeviceInformationCollection])
        & $notiz ('Weg 1 (bekannte Dienste): {0} Eintrag/Eintraege' -f @($geraete).Count)
        foreach ($g in $geraete) {
            try {
                $svc = Invoke-BtWarten ([Windows.Devices.Bluetooth.Rfcomm.RfcommDeviceService]::FromIdAsync($g.Id)) ([Windows.Devices.Bluetooth.Rfcomm.RfcommDeviceService])
                if ($svc) { $dienste.Add($svc); & $notiz ('  - ' + $g.Name + ': Dienst geoeffnet') }
                else { & $notiz ('  - ' + $g.Name + ': Windows gibt keinen Zugriff (leer)') }
            } catch { & $notiz ('  - ' + $g.Name + ': ' + (Get-InnersterFehler $_)) }
        }
    } catch { & $notiz ('Weg 1 Fehler: ' + (Get-InnersterFehler $_)) }
    if ($dienste.Count -gt 0) { return $dienste }

    # Weg 2: jedes gekoppelte Bluetooth-Geraet nach dem Dienst fragen (ungecacht = frische SDP-Abfrage).
    $letzterFehler = ''
    try {
        $selP = [Windows.Devices.Bluetooth.BluetoothDevice]::GetDeviceSelectorFromPairingState($true)
        $paare = Invoke-BtWarten ([Windows.Devices.Enumeration.DeviceInformation]::FindAllAsync($selP)) ([Windows.Devices.Enumeration.DeviceInformationCollection])
        & $notiz ('Weg 2 (gekoppelte Geraete): {0}' -f @($paare).Count)
        foreach ($g in $paare) {
            try {
                $dev = Invoke-BtWarten ([Windows.Devices.Bluetooth.BluetoothDevice]::FromIdAsync($g.Id)) ([Windows.Devices.Bluetooth.BluetoothDevice])
                if (-not $dev) { & $notiz ('  - ' + $g.Name + ': kein Zugriff auf das Geraet'); continue }
                $res = Invoke-BtWarten ($dev.GetRfcommServicesForIdAsync($sid, [Windows.Devices.Bluetooth.BluetoothCacheMode]::Uncached)) ([Windows.Devices.Bluetooth.Rfcomm.RfcommDeviceServicesResult]) 20000
                $anz = 0
                if ($res -and $res.Services) { foreach ($svc in $res.Services) { if ($svc) { $dienste.Add($svc); $anz++ } } }
                $err = if ($res) { [string]$res.Error } else { 'keine Antwort' }
                & $notiz ('  - {0} ({1}): App-Dienst {2}x gefunden, Ergebnis: {3}' -f $g.Name, $dev.ConnectionStatus, $anz, $err)
                if ($anz -eq 0 -and $err -and $err -ne 'Success') { $letzterFehler = $g.Name + ': ' + $err }
            } catch {
                & $notiz ('  - ' + $g.Name + ': ' + (Get-InnersterFehler $_))
                $letzterFehler = $g.Name + ': ' + (Get-InnersterFehler $_)
            }
        }
    } catch { & $notiz ('Weg 2 Fehler: ' + (Get-InnersterFehler $_)) }
    $script:BtSuchFehler = $letzterFehler
    return $dienste
}

function Invoke-BluetoothHolen([int]$WartenMs = 0) {
    # Holt die Daten vom gekoppelten Handy per Bluetooth (RFCOMM). Laeuft als eigener Hintergrundprozess.
    # Automatisch (alle 60 s): $WartenMs = 0 - laeuft schon eine Abfrage, wird nichts getan.
    # Von Hand ("Uebernehmen"): wartet auf eine laufende Abfrage und schreibt immer ein Ergebnis.
    $code = (Get-FensterEinst).HandyCode
    if ($code -notmatch '^\d{6}$') {
        $t = 'Code fehlt: In der App steht der 6-stellige Code - am PC unter "Vom Handy uebernehmen" eintragen.'
        Write-BtStatus $t; Set-BtErgebnis 'fehler' $t @()
        return
    }
    $m = New-Object System.Threading.Mutex($false, 'Local\StundennachweisBluetooth')
    $hat = $false
    try { $hat = $m.WaitOne($WartenMs) } catch [System.Threading.AbandonedMutexException] { $hat = $true }
    if (-not $hat) {
        if ($WartenMs -gt 0) { Set-BtErgebnis 'fehler' 'Eine andere Bluetooth-Abfrage laeuft noch - bitte gleich noch einmal versuchen.' @() }
        return
    }
    try {
        Import-BtTypen
        # Ist Bluetooth am PC ueberhaupt da und eingeschaltet? (echte Stoerung, nicht "App zu")
        $ad = $null
        try { $ad = Invoke-BtWarten ([Windows.Devices.Bluetooth.BluetoothAdapter]::GetDefaultAsync()) ([Windows.Devices.Bluetooth.BluetoothAdapter]) 10000 } catch { }
        if (-not $ad) {
            Write-BtStatus 'Kein Bluetooth am PC gefunden.'; Set-BtErgebnis 'fehler' 'Kein Bluetooth am PC gefunden.' @()
            return
        }
        try {
            $null = [Windows.Devices.Radios.Radio, Windows.System.Devices, ContentType = WindowsRuntime]
            $funk = Invoke-BtWarten ($ad.GetRadioAsync()) ([Windows.Devices.Radios.Radio]) 10000
            if ($funk -and [string]$funk.State -ne 'On') {
                Write-BtStatus 'Bluetooth am PC ist ausgeschaltet.'; Set-BtErgebnis 'fehler' 'Bluetooth am PC ist ausgeschaltet.' @()
                return
            }
        } catch { }
        $dienste = @(Get-BtDienste)
        if ($dienste.Count -eq 0) {
            $grund = if ($script:BtSuchFehler) { ' (' + $script:BtSuchFehler + ')' } else { '' }
            Write-BtStatus ('App nicht erreichbar - die App ist auf dem Handy nicht geoeffnet oder Bluetooth am Handy ist aus' + $grund + '.')
            Set-BtErgebnis 'nichtgefunden' ('Kein gekoppeltes Handy mit offener App gefunden' + $grund + '.') @()
            return
        }
        $letzterFehler = ''
        foreach ($svc in $dienste) {
            try {
                $antwort = Invoke-BtAnfrage $svc ('DATEN ' + $code)
                if (-not $antwort) { continue }
                $daten = $antwort | ConvertFrom-Json
                if ($daten.PSObject.Properties['fehler']) {
                    Write-BtStatus 'Code passt nicht zur App. Den 6-stelligen Code aus der App unter "Vom Handy uebernehmen" neu eintragen.'
                    Set-BtErgebnis 'code' 'Der Code passt nicht zur App.' @()
                    return
                }
                $neu = @(Import-HandyDaten $daten)
                $tageTeil = if ($neu.Count -gt 0) { $neu -join ',' } else { '-' }
                $projTeil = '-'
                try {
                    $pj = Get-ProjekteJson
                    if ($pj -and $pj -ne '[]') { $projTeil = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($pj)) }
                } catch { }
                [void](Invoke-BtAnfrage $svc ('BESTAETIGEN ' + $code + ' ' + $tageTeil + ' ' + $projTeil))
                Clear-ProjekteAnHandy
                Write-BtStatus 'verbunden - Abgleich laeuft automatisch.'
                Set-BtKontakt $neu.Count
                Set-BtErgebnis 'ok' '' $neu
                if ($neu.Count -gt 0) {
                    Write-Protokoll ('Per Bluetooth uebernommen: ' + ($neu -join ', '))
                    Start-Hintergrundsync
                }
                return   # ein Geraet hat geantwortet - fertig
            } catch {
                $letzterFehler = Get-InnersterFehler $_
            }
        }
        Write-BtStatus ('App nicht erreichbar - das Handy ist bekannt, aber die App antwortet nicht (nicht geoeffnet?). ' + $letzterFehler)
        Set-BtErgebnis 'fehler' ('Handy gefunden, aber keine Verbindung: ' + $letzterFehler) @()
    } catch {
        $t = Get-InnersterFehler $_
        Write-BtStatus ('Fehler: ' + $t); Set-BtErgebnis 'fehler' $t @()
    } finally {
        if ($hat) { $m.ReleaseMutex() }
        $m.Dispose()
    }
}

function Invoke-BluetoothTest {
    # "Bluetooth testen": geht jeden Schritt einzeln durch und zeigt, wo es haengt.
    # Ergebnis landet in bluetooth-test.txt und wird im Editor geoeffnet (zum Kopieren/Weiterschicken).
    $b = New-Object System.Collections.Generic.List[string]
    $b.Add('Bluetooth-Test ' + (Get-Date).ToString('dd.MM.yyyy HH:mm:ss'))
    $b.Add('PC-Programm Version ' + (Get-LokaleVersion) + ', Windows ' + [Environment]::OSVersion.Version)
    $verb = Get-Verbindung
    $b.Add('Einstellung Verbindung: ' + $(switch ($verb) { 'WLAN' { 'Nur WLAN  <-- Bluetooth ist AUS (Einstellungen am PC)' } 'BT' { 'Nur Bluetooth' } default { 'WLAN und Bluetooth' } }))
    $code = (Get-FensterEinst).HandyCode
    if ($code -match '^\d{6}$') { $b.Add('Code fuer das Handy: gespeichert') }
    else { $b.Add('Code fuer das Handy: FEHLT  <-- "Vom Handy uebernehmen" - Code aus der App eintragen - "Code speichern"') }
    $b.Add('Letzte automatische Meldung: ' + (Get-BtStatusText))
    $b.Add('')
    $m = New-Object System.Threading.Mutex($false, 'Local\StundennachweisBluetooth')
    $hat = $false
    try { $hat = $m.WaitOne(40000) } catch [System.Threading.AbandonedMutexException] { $hat = $true }
    try {
        Import-BtTypen
        try {
            $ad = Invoke-BtWarten ([Windows.Devices.Bluetooth.BluetoothAdapter]::GetDefaultAsync()) ([Windows.Devices.Bluetooth.BluetoothAdapter])
            if ($ad) { $b.Add(('Bluetooth am PC: vorhanden (klassisch: {0})' -f $ad.IsClassicSupported)) } else { $b.Add('Bluetooth am PC: NICHT gefunden') }
        } catch { $b.Add('Bluetooth am PC: ' + (Get-InnersterFehler $_)) }
        $dienste = @(Get-BtDienste $b)
        $b.Add('')
        if ($dienste.Count -eq 0) {
            $b.Add('ERGEBNIS: Der App-Dienst wurde auf keinem gekoppelten Geraet gefunden.')
            $b.Add('Pruefen: App auf dem Handy im Vordergrund offen? Bluetooth am Handy an? Handy in der Liste oben?')
        }
        $i = 0
        foreach ($svc in $dienste) {
            $i++
            $name = '?'
            try { $name = $svc.Device.Name } catch { }
            $b.Add(('Dienst {0} auf "{1}" - Adresse {2} / {3}' -f $i, $name, $svc.ConnectionHostName, $svc.ConnectionServiceName))
            try {
                $z = Invoke-BtWarten ($svc.RequestAccessAsync()) ([Windows.Devices.Enumeration.DeviceAccessStatus]) 10000
                $b.Add('  Zugriff erlaubt: ' + $z)
            } catch { $b.Add('  Zugriff: ' + (Get-InnersterFehler $_)) }
            try {
                $antwort = Invoke-BtAnfrage $svc 'HALLO'
                $b.Add('  HALLO -> ' + $antwort + '   (ueber ' + $script:BtWeg + ')')
                if ($code -match '^\d{6}$') {
                    $d = Invoke-BtAnfrage $svc ('DATEN ' + $code)
                    if ($d -match '"fehler"') { $b.Add('  Code -> passt NICHT zur App') }
                    else { $b.Add(('  Daten abrufen -> OK ({0} Zeichen)' -f $d.Length)); $b.Add('ERGEBNIS: Bluetooth funktioniert.') }
                }
            } catch { $b.Add('  Verbindung -> ' + (Get-InnersterFehler $_)) }
        }
    } catch {
        $b.Add('FEHLER: ' + (Get-InnersterFehler $_))
    } finally {
        if ($hat) { $m.ReleaseMutex() }
        $m.Dispose()
    }
    $datei = Join-Path $DatenOrdner 'bluetooth-test.txt'
    try { $b | Set-Content -LiteralPath $datei -Encoding UTF8 } catch { }
    Write-Protokoll ('Bluetooth-Test: ' + ($b -join ' | '))
    try { Start-Process -FilePath 'notepad.exe' -ArgumentList "`"$datei`"" } catch { }
}

function Get-HotspotManager {
    $null = [Windows.Networking.Connectivity.NetworkInformation, Windows.Networking.Connectivity, ContentType = WindowsRuntime]
    $null = [Windows.Networking.NetworkOperators.NetworkOperatorTetheringManager, Windows.Networking.NetworkOperators, ContentType = WindowsRuntime]
    $profil = [Windows.Networking.Connectivity.NetworkInformation]::GetInternetConnectionProfile()
    if (-not $profil) {
        # Ausweg: irgendein verbundenes Profil mit Netzwerkadapter (z. B. kurz nach dem Anmelden)
        try {
            foreach ($pr in [Windows.Networking.Connectivity.NetworkInformation]::GetConnectionProfiles()) {
                if ($pr -and $pr.NetworkAdapter -and $pr.GetNetworkConnectivityLevel() -ne [Windows.Networking.Connectivity.NetworkConnectivityLevel]::None) { $profil = $pr; break }
            }
        } catch { }
    }
    if (-not $profil) { throw 'Noch keine Netzwerkverbindung. Der Windows-Hotspot braucht eine bestehende Verbindung (LAN oder WLAN) - neuer Versuch folgt.' }
    return [Windows.Networking.NetworkOperators.NetworkOperatorTetheringManager]::CreateFromConnectionProfile($profil)
}

function Start-PcHotspot {
    # Schaltet den "Mobilen Hotspot" von Windows ein und liefert WLAN-Name und Passwort.
    $tm = Get-HotspotManager
    if ($tm.TetheringOperationalState -ne [Windows.Networking.NetworkOperators.TetheringOperationalState]::On) {
        $r = Invoke-WinRtWarten ($tm.StartTetheringAsync()) ([Windows.Networking.NetworkOperators.NetworkOperatorTetheringOperationResult])
        if ($null -eq $r -or $r.Status -ne [Windows.Networking.NetworkOperators.TetheringOperationStatus]::Success) {
            $grund = if ($r) { "$($r.Status) $($r.AdditionalErrorMessage)" } else { 'keine Antwort' }
            throw "Windows hat den Hotspot nicht eingeschaltet ($grund)."
        }
        $script:HotspotVonUns = $true
    }
    $cfg = $tm.GetCurrentAccessPointConfiguration()
    return [pscustomobject]@{ Ssid = $cfg.Ssid; Passwort = $cfg.Passphrase }
}

function Get-HotspotManagerAktiv {
    # Findet den Tethering-Manager, dessen Hotspot gerade an ist - ohne GetInternetConnectionProfile,
    # das $null sein kann, wenn das Handy die einzige Verbindung ist / der PC gerade kein eigenes Internet hat.
    $null = [Windows.Networking.Connectivity.NetworkInformation, Windows.Networking.Connectivity, ContentType = WindowsRuntime]
    $null = [Windows.Networking.NetworkOperators.NetworkOperatorTetheringManager, Windows.Networking.NetworkOperators, ContentType = WindowsRuntime]
    $typ = [Windows.Networking.NetworkOperators.NetworkOperatorTetheringManager]
    $an = [Windows.Networking.NetworkOperators.TetheringOperationalState]::On
    try {
        foreach ($pr in [Windows.Networking.Connectivity.NetworkInformation]::GetConnectionProfiles()) {
            try { $tm = $typ::CreateFromConnectionProfile($pr); if ($tm -and $tm.TetheringOperationalState -eq $an) { return $tm } } catch { }
        }
    } catch { }
    return $null
}

function Stop-PcHotspot {
    $tm = Get-HotspotManagerAktiv
    if (-not $tm) { try { $tm = Get-HotspotManager } catch { } }   # Ausweg ueber die Internetverbindung
    if ($tm -and $tm.TetheringOperationalState -eq [Windows.Networking.NetworkOperators.TetheringOperationalState]::On) {
        $r = Invoke-WinRtWarten ($tm.StopTetheringAsync()) ([Windows.Networking.NetworkOperators.NetworkOperatorTetheringOperationResult])
        if ($r -and $r.Status -ne [Windows.Networking.NetworkOperators.TetheringOperationStatus]::Success) {
            throw "Windows hat den Hotspot nicht ausgeschaltet ($($r.Status) $($r.AdditionalErrorMessage))."
        }
    }
    $script:HotspotVonUns = $false
}

function Get-FensterEinst {
    # Gemerkte Angaben aus dem Fenster: Haken, Personalnummer, Name
    $e = @{ AutomatischSchliessen = $false; Personalnummer = ''; Name = ''; Projekte = @(); DetailsOffen = $false; HandyCode = ''; HandyIp = ''; ExcelDatei = ''; AutoUpdate = $true; Optionen = @{}; ProjekteAnHandy = @(); ProjekteEntfernt = @() }
    try {
        if (Test-Path -LiteralPath $FensterDatei) {
            $o = Get-Content -LiteralPath $FensterDatei -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($null -ne $o.AutomatischSchliessen) { $e.AutomatischSchliessen = [bool]$o.AutomatischSchliessen }
            if ($o.Personalnummer) { $e.Personalnummer = ([string]$o.Personalnummer).Trim() }
            if ($o.Name) { $e.Name = ([string]$o.Name).Trim() }
            if ($null -ne $o.DetailsOffen) { $e.DetailsOffen = [bool]$o.DetailsOffen }
            if ($o.HandyCode) { $e.HandyCode = [string]$o.HandyCode }
            if ($o.HandyIp) { $e.HandyIp = [string]$o.HandyIp }
            if ($o.ExcelDatei) { $e.ExcelDatei = [string]$o.ExcelDatei }
            if ($null -ne $o.AutoUpdate) { $e.AutoUpdate = [bool]$o.AutoUpdate }
            if ($o.Optionen) { foreach ($pp in $o.Optionen.PSObject.Properties) { $e.Optionen[$pp.Name] = $pp.Value } }
            if ($o.PSObject.Properties['ProjekteEntfernt']) { $e.ProjekteEntfernt = @($o.ProjekteEntfernt | Where-Object { $_ } | ForEach-Object { ([string]$_).Trim().ToUpper() }) }
            if ($o.PSObject.Properties['ProjekteAnHandy']) { $e.ProjekteAnHandy = @($o.ProjekteAnHandy | Where-Object { $_ } | ForEach-Object { ([string]$_).Trim().ToUpper() }) }
            if ($o.PSObject.Properties['Projekte']) {
                $e.Projekte = @($o.Projekte | Where-Object { $_ -and ([string]$_.Nummer).Trim() } | ForEach-Object {
                    [ordered]@{ Nummer = ([string]$_.Nummer).Trim(); Bezeichnung = ([string]$_.Bezeichnung).Trim(); Anteil = ([string]$_.Anteil).Trim() } })
            } elseif ($o.Projekt) {
                # Aeltere Version: nur ein Projekt
                $e.Projekte = @([ordered]@{ Nummer = ([string]$o.Projekt).Trim(); Bezeichnung = ([string]$o.Bezeichnung).Trim(); Anteil = '' })
            }
        }
    } catch { }
    return $e
}

function Get-Projekte {
    # Projekte aus dem Fenster (Benutzerdaten)
    $liste = @((Get-FensterEinst).Projekte | ForEach-Object { [pscustomobject]$_ })
    if ($liste.Count -eq 0 -and $Einst.Projekt) {
        $liste = @([pscustomobject]@{ Nummer = [string]$Einst.Projekt; Bezeichnung = ''; Anteil = '' })
    }
    return $liste
}

function Save-FensterEinst($E) {
    try { ($E | ConvertTo-Json -Depth 5) | Set-Content -LiteralPath $FensterDatei -Encoding UTF8 } catch { }
}

function Get-ProjekteJson {
    # Projektliste des PC als kompaktes JSON-Array (Schluessel wie in der App: nummer/bezeichnung/anteil).
    # Wird beim Bestaetigen ans Handy mitgeschickt, damit Projekte aus der Excel-Datei auch in der App landen.
    $liste = @(Get-Projekte | Where-Object { ([string]$_.Nummer).Trim() } | ForEach-Object {
        [ordered]@{ nummer = ([string]$_.Nummer).Trim(); bezeichnung = ([string]$_.Bezeichnung).Trim(); anteil = ([string]$_.Anteil).Trim() } })
    if ($liste.Count -eq 0) { return '[]' }
    $json = ($liste | ConvertTo-Json -Depth 3 -Compress)
    if ($json -notmatch '^\s*\[') { $json = "[$json]" }   # PowerShell 5.1 klammert ein einzelnes Objekt nicht als Array
    return $json
}

function Repair-Auftragsspalten($Mappe) {
    # Einmalige Korrektur: In aelteren Monaten steht die Auftragsnummer rechts (Spalte B)
    # und links (Spalte A) ist leer. Nummer nach links, Bezeichnung (falls bekannt) nach rechts.
    $bezeichnungen = @{}
    foreach ($pj in @(Get-Projekte)) { if ($pj.Bezeichnung) { $bezeichnungen[$pj.Nummer.ToUpper()] = $pj.Bezeichnung } }
    $geaendert = $false
    for ($m = 1; $m -le 12; $m++) {
        try { $blatt = $Mappe.Worksheets.Item($DeKultur.DateTimeFormat.GetMonthName($m)) } catch { continue }
        for ($r = $Z_PROJEKT_VON; $r -le $Z_PROJEKT_BIS; $r++) {
            $a = ([string]$blatt.Cells.Item($r, 1).Value2).Trim()
            $b = ([string]$blatt.Cells.Item($r, 2).Value2).Trim()
            if ($a -ne '' -or $b -notmatch '^[A-Za-z]{2}\d{6,}$') { continue }
            $blatt.Cells.Item($r, 1).NumberFormat = '@'
            $blatt.Cells.Item($r, 1).Value2 = $b
            $bez = $bezeichnungen[$b.ToUpper()]
            if ($bez) { $blatt.Cells.Item($r, 2).Value2 = $bez } else { $blatt.Cells.Item($r, 2).Value2 = $null }
            Write-Protokoll ("Blatt {0}, Zeile {1}: Auftragsnummer {2} in die linke Spalte verschoben." -f $blatt.Name, $r, $b)
            $geaendert = $true
        }
    }
    return $geaendert
}

function Get-ExcelProjekte($Mappe) {
    # Liest vorhandene Auftragsnummern + Bezeichnungen - nur aus dem Blatt des aktuellen Monats (Projektzeilen, Spalte A/B).
    $gefunden = [ordered]@{}   # Schluessel: Nummer in Grossbuchstaben
    try { $blatt = Get-Blatt $Mappe (Get-Date) } catch { return @() }
    for ($r = $Z_PROJEKT_VON; $r -le $Z_PROJEKT_BIS; $r++) {
        $a = ([string]$blatt.Cells.Item($r, 1).Value2).Trim()
        $b = ([string]$blatt.Cells.Item($r, 2).Value2).Trim()
        $nummer = ''; $bez = ''
        if ($a -ne '') { $nummer = $a; $bez = $b }
        elseif ($b -match '^[A-Za-z]{2}\d{6,}$') { $nummer = $b; $bez = '' }   # aeltere Schreibweise: Nummer rechts in Spalte B
        else { continue }
        $key = $nummer.ToUpper()
        if (-not $gefunden.Contains($key)) {
            $gefunden[$key] = [pscustomobject]@{ Nummer = $nummer; Bezeichnung = $bez }
        } elseif (-not $gefunden[$key].Bezeichnung -and $bez) {
            $gefunden[$key].Bezeichnung = $bez
        }
    }
    return @($gefunden.Values)
}

function Import-ExcelProjekte($Mappe) {
    # Uebernimmt Projekte, die schon in der Excel-Datei stehen, ins Programm (und damit auch in die App).
    # Fuegt nur neue Auftragsnummern hinzu; vorhandene bleiben unveraendert (Anteile gehen nicht verloren).
    $excel = @(Get-ExcelProjekte $Mappe)
    if ($excel.Count -eq 0) { return $false }
    $fe = Get-FensterEinst
    $liste = @($fe.Projekte | ForEach-Object { [ordered]@{ Nummer = $_.Nummer; Bezeichnung = $_.Bezeichnung; Anteil = $_.Anteil } })
    $vorhanden = @{}
    foreach ($p in $liste) { $vorhanden[([string]$p.Nummer).ToUpper()] = $p }
    $neu = @()
    $geaendert = $false
    $entfernt = @($fe.ProjekteEntfernt)
    foreach ($e in $excel) {
        $key = $e.Nummer.ToUpper()
        if ($entfernt -contains $key) { continue }   # in der App bewusst geloescht - nicht wieder aus Excel holen
        if ($vorhanden.ContainsKey($key)) {
            if (-not $vorhanden[$key].Bezeichnung -and $e.Bezeichnung) { $vorhanden[$key].Bezeichnung = $e.Bezeichnung; $geaendert = $true }
            continue
        }
        $p = [ordered]@{ Nummer = $e.Nummer; Bezeichnung = $e.Bezeichnung; Anteil = '' }   # Anteil leer = Rest
        $liste += $p
        if (@($fe.ProjekteAnHandy) -notcontains $key) { $fe.ProjekteAnHandy = @($fe.ProjekteAnHandy) + $key }
        $vorhanden[$key] = $p
        $neu += $(if ($e.Bezeichnung) { "$($e.Nummer) ($($e.Bezeichnung))" } else { $e.Nummer })
        $geaendert = $true
    }
    if ($geaendert) {
        $fe.Projekte = $liste
        Save-FensterEinst $fe
        if ($neu.Count -gt 0) { Write-Protokoll ('Projekte aus der Excel-Datei uebernommen: ' + ($neu -join ', ')) }
    }
    return $geaendert
}

function Set-Kopfdaten($Mappe, [string]$Personalnummer, [string]$Name) {
    # Personalnummer steht in E1, der Name in J1 jedes Monatsblatts.
    # Zellen mit Formel (z. B. =Oktober!J1) bleiben unangetastet - die holen sich den Wert selbst.
    $geaendert = $false
    $geschrieben = @()
    for ($m = 1; $m -le 12; $m++) {
        try { $blatt = $Mappe.Worksheets.Item($DeKultur.DateTimeFormat.GetMonthName($m)) } catch { continue }
        foreach ($paar in @(@('E1', $Personalnummer), @('J1', $Name))) {
            $wert = $paar[1]
            if ([string]::IsNullOrWhiteSpace($wert)) { continue }
            $zelle = $blatt.Range($paar[0])
            if ($zelle.HasFormula) { continue }
            if (([string]$zelle.Value2).Trim() -eq $wert) { continue }
            if ($wert -match '^[1-9]\d{0,14}$') { $zelle.Value2 = [double]$wert }
            else { $zelle.NumberFormat = '@'; $zelle.Value2 = $wert }   # Text, damit z. B. "00101" nicht zu 101 wird
            $geschrieben += ('{0}!{1}' -f $blatt.Name, $paar[0])
            $geaendert = $true
        }
    }
    if ($geaendert) { Write-Protokoll ("Personalnummer '{0}' / Name '{1}' eingetragen in: {2}" -f $Personalnummer, $Name, ($geschrieben -join ', ')) }
    return $geaendert
}

# ---------------------------------------------------------------- Update aus GitHub


function Get-LokaleVersion {
    try { return [int]((Get-Content -LiteralPath (Join-Path $PSScriptRoot 'version.json') -Raw -Encoding UTF8 | ConvertFrom-Json).version) } catch { return 0 }
}

function Get-UpdateStatus {
    try { if (Test-Path -LiteralPath $UpdateStatusDatei) { return Get-Content -LiteralPath $UpdateStatusDatei -Raw -Encoding UTF8 | ConvertFrom-Json } } catch { }
    return $null
}

function Set-UpdateStatus([string]$Stand, [string]$Text, [int]$Version) {
    $o = [ordered]@{ Stand = $Stand; Text = $Text; Version = $Version; Zeit = (Get-Date).ToString('s'); Gemeldet = $false }
    try { ($o | ConvertTo-Json) | Set-Content -LiteralPath $UpdateStatusDatei -Encoding UTF8 } catch { }
}

function Get-UpdateStand([int]$TimeoutMs = 8000) {
    # Kennung (Commit) des neuesten Stands im Update-Repository. Dateien dieses Stands werden von GitHub
    # nie veraltet ausgeliefert - ueber "main" kaeme bis zu 5 Minuten lang noch die alte Version.
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $req = [System.Net.HttpWebRequest]::Create("https://api.github.com/repos/$UpdateRepo/commits/main")
        $req.UserAgent = 'Stundennachweis-PC'
        $req.Accept = 'application/vnd.github.sha'
        $req.Timeout = $TimeoutMs
        $req.ReadWriteTimeout = $TimeoutMs
        if ($req.Proxy) { $req.Proxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials }
        $antwort = $req.GetResponse()
        $leser = New-Object System.IO.StreamReader($antwort.GetResponseStream())
        $sha = $leser.ReadToEnd().Trim()
        $antwort.Close()
        if ($sha -match '^[0-9a-f]{40}$') { return $sha }
    } catch {
        Write-Protokoll "Update: neuester Stand nicht ermittelbar ($($_.Exception.Message)) - nehme 'main'."
    }
    return 'main'
}

function Get-UpdateDatei([string]$Pfad, [int]$TimeoutMs = 30000) {
    # Laedt eine Datei aus dem oeffentlichen Update-Repository (Ordner pc/)
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $teile = @($Pfad -split '/' | ForEach-Object { [Uri]::EscapeDataString($_) })
    $url = 'https://raw.githubusercontent.com/{0}/{1}/pc/{2}' -f $UpdateRepo, $script:UpdateStand, ($teile -join '/')
    $req = [System.Net.HttpWebRequest]::Create($url)
    $req.UserAgent = 'Stundennachweis-PC'
    $req.Timeout = $TimeoutMs
    $req.ReadWriteTimeout = $TimeoutMs
    $req.CachePolicy = New-Object System.Net.Cache.HttpRequestCachePolicy([System.Net.Cache.HttpRequestCacheLevel]::NoCacheNoStore)
    if ($req.Proxy) { $req.Proxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials }
    try {
        $antwort = $req.GetResponse()
    } catch [System.Net.WebException] {
        $r = $_.Exception.Response
        if ($r -and [int]$r.StatusCode -eq 404) { throw "Im Update-Repository nicht gefunden: pc/$Pfad" }
        throw
    }
    $ms = New-Object System.IO.MemoryStream
    $antwort.GetResponseStream().CopyTo($ms)
    $antwort.Close()
    return , $ms.ToArray()
}

function Get-Sha256([byte[]]$Daten) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { return (($sha.ComputeHash($Daten) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $sha.Dispose() }
}

function Remove-UpdateReste([string[]]$SollDateien) {
    # Frueherer Fehler: bei langen Benutzernamen landeten Update-Dateien unter verstuemmelten, kurzen Namen
    # (z. B. "en.cmd", "n.json") im Programmordner. Diese Reste entfernen - nur kurze Namen, die nicht zum Programm gehoeren.
    $bekannt = @($SollDateien | ForEach-Object { $_.ToLowerInvariant() })
    foreach ($f in (Get-ChildItem -LiteralPath $PSScriptRoot -File -ErrorAction SilentlyContinue)) {
        $n = $f.Name.ToLowerInvariant()
        if ($bekannt -contains $n -or $n.EndsWith('.alt') -or $n -eq 'einstellungen.json') { continue }
        if ($n.Length -le 8 -and $n -match '\.(json|cmd|ps1|md|exe|cs|ico)$') {
            try { Remove-Item -LiteralPath $f.FullName -Force; Write-Protokoll "Update: Rest einer alten Aktualisierung entfernt ($($f.Name))." } catch { }
        }
    }
}

function Invoke-Update([switch]$OhneNeustart) {
    # Prueft auf eine neue Version des PC-Programms und spielt sie ein.
    # Liefert $true, wenn ein Update eingespielt wurde. Ohne -OhneNeustart wird die laufende App danach neu gestartet.
    $lokal = Get-LokaleVersion
    try {
        # kurze Wartezeit, damit der Programmstart ohne Netz nicht lange haengt
        $script:UpdateStand = Get-UpdateStand
        $remote = [int](([System.Text.Encoding]::UTF8.GetString((Get-UpdateDatei 'version.json' 8000)) | ConvertFrom-Json).version)
    } catch {
        Set-UpdateStatus 'fehler' $_.Exception.Message $lokal
        Write-Protokoll "Update-Pruefung: $($_.Exception.Message)"
        return $false
    }
    if ($remote -le $lokal) { Set-UpdateStatus 'aktuell' "Version $lokal ist aktuell (neueste: $remote)." $lokal; return $false }

    Write-Protokoll "Update: neue Version $remote gefunden (installiert: $lokal). Lade ..."
    $temp = Join-Path $env:TEMP ('Stundennachweis-Update-' + [guid]::NewGuid().ToString('N'))
    try {
        # 1. Alles in einen Zwischenordner laden und pruefen (SHA-256) - erst dann wird ersetzt
        $liste = [System.Text.Encoding]::UTF8.GetString((Get-UpdateDatei 'dateien.json')) | ConvertFrom-Json
        foreach ($eintrag in @($liste.dateien)) {
            $pfad = [string]$eintrag.pfad
            if ($pfad -match '\.\.' -or $pfad.StartsWith('/')) { throw "Ungueltiger Pfad in dateien.json: $pfad" }
            $daten = Get-UpdateDatei $pfad
            if ((Get-Sha256 $daten) -ne ([string]$eintrag.sha256).ToLowerInvariant()) { throw "Pruefsumme passt nicht: $pfad" }
            $ziel = Join-Path $temp $pfad.Replace('/', '\')
            New-Item -ItemType Directory -Force -Path (Split-Path $ziel -Parent) | Out-Null
            [System.IO.File]::WriteAllBytes($ziel, $daten)
        }
        # 2. Dateien ersetzen - anhand der Liste aus dateien.json (nicht ueber den Pfad des
        #    Zwischenordners: der kann bei langen Benutzernamen in Kurzschreibweise MAXIMI~1 stehen).
        #    Laufende Dateien (z. B. die EXE) werden umbenannt und dann ersetzt.
        $sollDateien = @()
        foreach ($eintrag in @($liste.dateien)) {
            $rel = ([string]$eintrag.pfad).Replace('/', '\')
            $sollDateien += $rel
            $quelle = Join-Path $temp $rel
            $ziel = Join-Path $PSScriptRoot $rel
            New-Item -ItemType Directory -Force -Path (Split-Path $ziel -Parent) | Out-Null
            try {
                Copy-Item -LiteralPath $quelle -Destination $ziel -Force -ErrorAction Stop
            } catch {
                $alt = "$ziel.alt"
                Remove-Item -LiteralPath $alt -Force -ErrorAction SilentlyContinue
                Move-Item -LiteralPath $ziel -Destination $alt -Force -ErrorAction Stop
                Copy-Item -LiteralPath $quelle -Destination $ziel -Force -ErrorAction Stop
            }
        }
        Remove-UpdateReste $sollDateien
        Get-ChildItem -LiteralPath $PSScriptRoot -File | Unblock-File -ErrorAction SilentlyContinue
        # Kontrolle: Ist jetzt wirklich die neue Version da? Sonst KEIN Neustart (verhindert Endlosschleifen)
        $jetzt = Get-LokaleVersion
        if ($jetzt -ne $remote) { throw "Update unvollstaendig - nach dem Einspielen ist Version $jetzt da statt $remote." }
    } catch {
        Set-UpdateStatus 'fehler' "Update fehlgeschlagen: $($_.Exception.Message)" $lokal
        Write-Protokoll "Update fehlgeschlagen: $($_.Exception.Message)"
        return $false
    } finally {
        Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
    }
    Set-UpdateStatus 'installiert' "Auf Version $remote aktualisiert." $remote
    Write-Protokoll "Update auf Version $remote eingespielt."
    if ($OhneNeustart) { return $true }

    # 3. Laufende App beenden lassen und neu starten
    $appMutex = New-Object System.Threading.Mutex($false, 'Local\StundennachweisApp')
    $appLief = $true
    try { if ($appMutex.WaitOne(0)) { $appLief = $false; $appMutex.ReleaseMutex() } } catch [System.Threading.AbandonedMutexException] { $appLief = $false; $appMutex.ReleaseMutex() }
    if ($appLief) {
        $ev = New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::AutoReset, 'Local\StundennachweisNeustart')
        [void]$ev.Set()
        $frei = $false
        try { $frei = $appMutex.WaitOne(60000) } catch [System.Threading.AbandonedMutexException] { $frei = $true }
        if ($frei) { $appMutex.ReleaseMutex() }
        Start-Sleep -Seconds 1
        $exe = Join-Path $PSScriptRoot 'Stundennachweis.exe'
        # Nach dem Update das Fenster zeigen, damit sichtbar ist, dass das Programm wieder laeuft
        if (Test-Path -LiteralPath $exe) {
            Write-Protokoll 'Update: starte die neue Version.'
            Start-Process -FilePath $exe -ArgumentList 'Beginn' -WorkingDirectory $PSScriptRoot
        } else {
            Write-Protokoll "Update: Stundennachweis.exe nicht gefunden in $PSScriptRoot - bitte von Hand starten."
        }
    }
    return $true
}

# ---------------------------------------------------------------- Einrichtung (frueher Installieren.cmd)

$AufgabeKommen = 'Stundennachweis - Kommen'
$AufgabeHerunterfahren = 'Stundennachweis - Herunterfahren'
$Startmenue = Join-Path ([Environment]::GetFolderPath('Programs')) 'Stundennachweis.lnk'
# Dateien aelterer Versionen, die nicht mehr gebraucht werden
$AlteDateien = @('Anzeigen.cmd', 'Pruefen.cmd', 'Installieren.cmd', 'Installieren.ps1', 'Deinstallieren.cmd', 'Deinstallieren.ps1',
                 'LIESMICH.md', 'einstellungen.json.alt', 'quelle\Erstellen.cmd', 'quelle\Starter.cs', 'quelle\Stundennachweis.ico')

function Test-Einrichtung {
    # Sind Aufgaben und Startmenue-Verknuepfung da und zeigen sie auf diesen Programmordner?
    $exe = Join-Path $PSScriptRoot 'Stundennachweis.exe'
    foreach ($name in $AufgabeKommen, $AufgabeHerunterfahren) {
        $t = Get-ScheduledTask -TaskName $name -ErrorAction SilentlyContinue
        if (-not $t -or -not (Test-GleicheDatei ([string]$t.Actions[0].Execute) $exe)) { return $false }
    }
    if (-not (Test-Path -LiteralPath $Startmenue)) { return $false }
    try {
        $lnk = (New-Object -ComObject WScript.Shell).CreateShortcut($Startmenue)
        if (-not (Test-GleicheDatei $lnk.TargetPath $exe)) { return $false }
    } catch { return $false }
    return $true
}

function Invoke-Einrichtung {
    # Richtet das Programm selbst ein: Aufgaben fuer Anmelden/Entsperren und Herunterfahren,
    # Verknuepfung im Startmenue, Freigabe der Dateien. Laeuft bei jedem Start im Hintergrund
    # und tut nur etwas, wenn etwas fehlt (z. B. erster Start oder Ordner verschoben).
    foreach ($a in $AlteDateien) {
        $p = Join-Path $PSScriptRoot $a
        if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue }
    }
    $q = Join-Path $PSScriptRoot 'quelle'
    if ((Test-Path -LiteralPath $q) -and -not (Get-ChildItem -LiteralPath $q -Force -ErrorAction SilentlyContinue)) { Remove-Item -LiteralPath $q -Force -ErrorAction SilentlyContinue }
    try { Unregister-ScheduledTask -TaskName 'Stundennachweis - Gehen' -Confirm:$false -ErrorAction Stop } catch { }

    if (Test-Einrichtung) { return }

    Get-ChildItem -LiteralPath $PSScriptRoot -File | Unblock-File -ErrorAction SilentlyContinue
    $exe = Join-Path $PSScriptRoot 'Stundennachweis.exe'
    $benutzer = "$env:USERDOMAIN\$env:USERNAME"
    $ns = 'Root/Microsoft/Windows/TaskScheduler'
    try {
        $principal = New-ScheduledTaskPrincipal -UserId $benutzer -LogonType Interactive -RunLevel Limited
        # Kommen: beim Anmelden und Entsperren; ohne Zeitbegrenzung, weitere Starts melden sich nur kurz
        $entsperren = New-CimInstance -CimClass (Get-CimClass -Namespace $ns -ClassName MSFT_TaskSessionStateChangeTrigger) -ClientOnly
        $entsperren.StateChange = 8
        $entsperren.UserId = $benutzer
        $entsperren.Enabled = $true
        Register-ScheduledTask -TaskName $AufgabeKommen -Force `
            -Description 'Startet den Stundennachweis (Schnittstelle zwischen Handy-App und Excel-Datei) beim Anmelden/Entsperren.' `
            -Trigger @((New-ScheduledTaskTrigger -AtLogOn -User $benutzer), $entsperren) `
            -Action (New-ScheduledTaskAction -Execute $exe -Argument 'Kommen' -WorkingDirectory $PSScriptRoot) `
            -Principal $principal `
            -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances Parallel) | Out-Null
        # Herunterfahren: Ereignis 1074 (User32)
        $runter = New-CimInstance -CimClass (Get-CimClass -Namespace $ns -ClassName MSFT_TaskEventTrigger) -ClientOnly
        $runter.Subscription = '<QueryList><Query Id="0" Path="System"><Select Path="System">*[System[Provider[@Name=''User32''] and EventID=1074]]</Select></Query></QueryList>'
        $runter.Enabled = $true
        Register-ScheduledTask -TaskName $AufgabeHerunterfahren -Force `
            -Description 'Uebertraegt beim Herunterfahren noch offene Tage in die Excel-Datei.' `
            -Trigger @($runter) `
            -Action (New-ScheduledTaskAction -Execute $exe -Argument 'Herunterfahren' -WorkingDirectory $PSScriptRoot) `
            -Principal $principal `
            -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 3) -MultipleInstances Parallel) | Out-Null
    } catch {
        Write-Protokoll "Einrichtung: Aufgaben konnten nicht angelegt werden ($($_.Exception.Message))."
    }
    try {
        $lnk = (New-Object -ComObject WScript.Shell).CreateShortcut($Startmenue)
        $lnk.TargetPath = $exe
        $lnk.WorkingDirectory = $PSScriptRoot
        $lnk.Description = 'Stundennachweis - Fenster oeffnen'
        $lnk.Save()
    } catch {
        Write-Protokoll "Einrichtung: Verknuepfung im Startmenue nicht angelegt ($($_.Exception.Message))."
    }
    Write-Protokoll "Eingerichtet: Aufgaben fuer Anmelden/Entsperren und Herunterfahren, Startmenue-Verknuepfung ($PSScriptRoot)."
}

function Invoke-Deinstallation {
    # Entfernt Aufgaben und Startmenue-Verknuepfung. Die Excel-Datei bleibt unveraendert,
    # die Benutzerdaten unter %LOCALAPPDATA%\Stundennachweis bleiben erhalten.
    foreach ($name in $AufgabeKommen, $AufgabeHerunterfahren, 'Stundennachweis - Gehen') {
        try { Unregister-ScheduledTask -TaskName $name -Confirm:$false -ErrorAction Stop } catch { }
    }
    if (Test-Path -LiteralPath $Startmenue) { Remove-Item -LiteralPath $Startmenue -Force -ErrorAction SilentlyContinue }
    Write-Protokoll 'Deinstalliert: Aufgaben und Startmenue-Verknuepfung entfernt.'
}

# ---------------------------------------------------------------- Anleitung (eigenes Fenster)

$AnleitungHtml = @'
<!DOCTYPE html>
<html><head><meta charset="utf-8"><meta http-equiv="X-UA-Compatible" content="IE=edge">
<style>
body { font-family: "Segoe UI", Arial, sans-serif; font-size: 10.5pt; color: #222; margin: 18px 22px; line-height: 1.45; }
h1 { font-size: 17pt; color: #216fbf; margin: 0 0 4px 0; }
h2 { font-size: 13pt; color: #216fbf; margin: 22px 0 6px 0; border-bottom: 1px solid #d6e4f2; padding-bottom: 3px; }
h3 { font-size: 11pt; margin: 14px 0 4px 0; }
p { margin: 6px 0; }
ul, ol { margin: 4px 0 6px 0; padding-left: 22px; }
li { margin: 2px 0; }
table { border-collapse: collapse; margin: 6px 0 10px 0; width: 100%; }
th, td { border: 1px solid #cfd8e3; padding: 4px 7px; text-align: left; vertical-align: top; }
th { background: #eef4fa; }
.box { background: #f3f8fd; border-left: 4px solid #216fbf; padding: 6px 10px; margin: 8px 0; }
.warn { background: #fff6e8; border-left: 4px solid #e65100; padding: 6px 10px; margin: 8px 0; }
.k { font-weight: 600; }
.inh a { color: #216fbf; text-decoration: none; }
</style></head><body>
<h1>Stundennachweis &ndash; Anleitung</h1>
<p>So arbeiten das PC-Programm und die Handy-App zusammen, damit deine Arbeitszeiten ohne Abtippen im Excel-Stundennachweis landen.</p>

<div class="inh"><p>
<a href="#ueberblick">1. &Uuml;berblick</a> &middot; <a href="#pc">2. Einrichten am PC</a> &middot; <a href="#app">3. Einrichten der App</a> &middot;
<a href="#buero">4. Ein Tag im B&uuml;ro</a> &middot; <a href="#unterwegs">5. Ein Tag unterwegs</a> &middot; <a href="#uebertragung">6. &Uuml;bertragung Handy &rarr; PC</a> &middot;
<a href="#projekte">7. Projekte</a> &middot; <a href="#excel">8. Was in Excel landet</a> &middot; <a href="#korrektur">9. Korrigieren</a> &middot;
<a href="#status">10. Statusleiste</a> &middot; <a href="#updates">11. Updates</a> &middot; <a href="#probleme">12. Probleme</a>
</p></div>

<h2 id="ueberblick">1. &Uuml;berblick</h2>
<table>
<tr><th></th><th>PC-Programm</th><th>Handy-App</th></tr>
<tr><td class="k">Wof&uuml;r</td><td>Tage am B&uuml;ro-PC und das Eintragen in die Excel-Datei</td><td>Tage ohne PC: Baustelle, Kunde, Au&szlig;endienst</td></tr>
<tr><td class="k">Beginn</td><td>&ndash; (zeigt nur an)</td><td>Knopf <b>KOMMEN</b></td></tr>
<tr><td class="k">Ende</td><td>&ndash; (zeigt nur an)</td><td>Knopf <b>GEHEN</b></td></tr>
<tr><td class="k">Excel</td><td>tr&auml;gt alles ein (auch die Handy-Zeiten)</td><td>schickt die Zeiten an den PC</td></tr>
</table>
<div class="box"><b>Grundregel:</b> Das Handy hat immer Vorrang. Gibt es f&uuml;r einen Tag Zeiten vom Handy, gelten diese &ndash; auch wenn der PC etwas anderes erfasst hat.</div>

<h2 id="pc">2. Einrichten am PC (einmalig) &ndash; mit dem Einrichtungsassistenten</h2>
<ol>
<li>Die drei Dateien <b>Stundennachweis.exe</b>, <b>Stundennachweis.ps1</b> und <b>version.json</b> in einen festen Ordner legen, z.&nbsp;B. <i>Dokumente\Stundennachweis</i>.</li>
<li><b>Stundennachweis.exe</b> doppelklicken. Das Programm richtet sich selbst ein (Start beim Anmelden/Entsperren, &Uuml;bertragung beim Herunterfahren, Eintrag im Startmen&uuml;) und &ouml;ffnet beim ersten Mal den <b>Einrichtungsassistenten</b>.</li>
<li>Der Assistent f&uuml;hrt in 8 Schritten durch alles: <b>Willkommen</b> &rarr; <b>Excel-Datei</b> ausw&auml;hlen und pr&uuml;fen &rarr; <b>App aufs Handy</b> (QR-Code mit der Handy-Kamera scannen) &rarr; <b>Verbindung</b> w&auml;hlen (Bluetooth, WLAN/Hotspot oder beides) &rarr; <b>Code</b> aus der App eintragen und <b>Verbindung testen</b> &rarr; <b>Daten aus der App</b> kontrollieren (Name, Personalnummer, Projekte) &rarr; <b>Optionen</b> &rarr; <b>Fertig</b>.</li>
<li>Den Assistenten kannst du jederzeit wieder &ouml;ffnen: Rechtsklick auf das Uhr-Symbol &rarr; <b>Einrichtungsassistent &hellip;</b>. Einzelne Einstellungen &auml;nderst du wie bisher unter <b>Einstellungen &hellip;</b>.</li>
<li>Name, Personalnummer und Projekte tr&auml;gst du nur in der <b>App</b> ein &ndash; der PC &uuml;bernimmt sie beim Abgleich.</li>
</ol>
<p>Das Programm l&auml;uft danach unsichtbar im Hintergrund. Das <b>Uhr-Symbol</b> unten rechts neben der Uhrzeit (evtl. hinter dem Pfeil <b>^</b>) &ouml;ffnet das Fenster; ein Rechtsklick darauf zeigt das Men&uuml;.</p>

<h2 id="app">3. Einrichten der App (einmalig) &ndash; mit dem Einrichtungsassistenten</h2>
<div class="box"><b>Tipp:</b> Am besten PC-Assistent und App-Assistent gleichzeitig durchgehen &ndash; die Schritte passen zueinander.</div>
<ol>
<li>Die App installieren: im PC-Assistenten den <b>QR-Code</b> mit der Handy-Kamera scannen (oder die Datei <b>Stundennachweis.apk</b> anders aufs Handy bringen) und antippen. Android einmal erlauben, Apps aus dieser Quelle zu installieren.</li>
<li>Beim ersten Start &ouml;ffnet sich der <b>Einrichtungsassistent der App</b> mit 6 Schritten: <b>Willkommen</b> &rarr; <b>Name und Personalnummer</b> &rarr; <b>Verbindung</b> (Bluetooth erlauben und einschalten, Handy mit dem PC koppeln oder WLAN w&auml;hlen) &rarr; <b>Code f&uuml;r den PC</b> (diesen Code tippst du im PC-Assistenten ein; die App zeigt gr&uuml;n &bdquo;Mit dem PC verbunden&ldquo;, sobald es geklappt hat) &rarr; <b>Projekte</b> anlegen bzw. die aus Excel &uuml;bernommenen pr&uuml;fen &rarr; <b>Fertig</b> (mit Knopf &bdquo;Sicherung speichern&ldquo;).</li>
<li>W&auml;hrend der Einrichtung die App <b>offen lassen</b> &ndash; nur dann kann der PC sie erreichen.</li>
<li>Den Assistenten kannst du jederzeit wieder &ouml;ffnen: Zahnrad unten links &rarr; <b>Einrichtungsassistent &hellip;</b>.</li>
</ol>

<h2 id="buero">4. Ein Tag im B&uuml;ro</h2>
<ol>
<li><b>Kommen/Gehen</b> werden &uuml;ber die App erfasst und automatisch an den PC &uuml;bertragen. Der PC tr&auml;gt alles in die Excel-Datei ein.</li>
<li>Das PC-Fenster ist eine reine <b>Anzeige</b> mit vier Bereichen: <b>Heute</b> (Kommen, Gehen, angewendete Pause, Arbeitszeit), <b>Diese Woche</b> (jeder Tag mit Stunden und Summe), <b>Projekte diese Woche</b> (Stunden je Projekt heute und von Montag bis heute, darunter grau die &uuml;brigen Projekte aus App und Excel-Monatsblatt) und <b>Person</b> (Name, Personalnummer). Unten zeigt die Statusleiste Hotspot, Excel-Datei und Handy.</li>
<li>Korrigieren geht nur in der App (unter &bdquo;Erfasste Tage&ldquo;).</li>
<li>Der PC erfasst <b>keine</b> Uhrzeiten (auch nicht beim Herunterfahren). Vergessenes GEHEN in der App unter &bdquo;Erfasste Tage&ldquo; nachtragen.</li>
</ol>

<h2 id="unterwegs">5. Ein Tag unterwegs (mit der App)</h2>
<ol>
<li>Bei Arbeitsbeginn <b>KOMMEN</b> tippen &ndash; danach ist nur noch GEHEN aktiv.</li>
<li>Arbeitest du an mehreren Projekten, tippe beim jeweiligen Projekt auf <b>aktiv</b> (gr&uuml;n). Ab diesem Moment z&auml;hlt die Zeit f&uuml;r dieses Projekt.</li>
<li>Bei Arbeitsende <b>GEHEN</b> tippen. Wieder da? Einfach erneut KOMMEN &ndash; der Beginn bleibt, das Ende wird gel&ouml;scht.</li>
<li>Die Zeiten bleiben auf dem Handy, bis sie beim n&auml;chsten Kontakt mit dem PC &uuml;bertragen werden (siehe 6).</li>
</ol>

<h2 id="uebertragung">6. &Uuml;bertragung Handy &rarr; PC</h2>
<p>Die &Uuml;bertragung l&auml;uft <b>automatisch</b>. Voraussetzungen:</p>
<ul>
<li>Die App ist <b>ge&ouml;ffnet</b> (im Vordergrund) &ndash; <b>oder</b> du hast in den letzten 1,5 Stunden <b>KOMMEN</b> getippt.</li>
<li>Das Handy ist im WLAN des PCs: am einfachsten im <b>Hotspot des PCs</b> &ndash; den schaltet das Programm beim Start selbst ein. WLAN-Name und Passwort siehst du, wenn du mit der Maus &uuml;ber &bdquo;Hotspot an&ldquo; in der Statusleiste f&auml;hrst. Alternativ: gleiches WLAN oder Hotspot des Handys.</li>
<li>PC und App sind einmal gekoppelt (Code, siehe 3).</li>
</ul>
<p><b>Per Bluetooth:</b> Zus&auml;tzlich kann das Handy die Daten per Bluetooth an den PC geben. Handy und PC daf&uuml;r einmal koppeln (am PC: Einstellungen &rarr; Bluetooth &rarr; Ger&auml;t hinzuf&uuml;gen); der PC holt die Daten dann automatisch ab, solange die App offen ist. <b>Wichtig:</b> In den Bluetooth-Einstellungen des Handys <b>nicht</b> auf den PC tippen &ndash; die Meldung &bdquo;Verbindung kann nicht hergestellt werden&ldquo; ist dort normal, denn der PC verbindet sich selbst. Ob alles bereit ist, zeigt die App unter &bdquo;&Uuml;bertragung / Status&ldquo; in der Zeile &bdquo;Bluetooth&ldquo;. Der PC braucht einmal den 6-stelligen Code (per WLAN oder unter &bdquo;Vom Handy &uuml;bernehmen&ldquo; &rarr; &bdquo;Code speichern&ldquo;). Ein- und ausschalten l&auml;sst sich das am PC unter &bdquo;Einstellungen&ldquo; (&bdquo;Auch per Bluetooth &uuml;bertragen&ldquo;). Klappt es nicht: Rechtsklick auf das Uhr-Symbol &rarr; <b>Bluetooth testen &hellip;</b> (App dabei offen lassen) &ndash; das Ergebnis zeigt genau, an welchem Schritt es h&auml;ngt.</p>
<div class="box"><b>Nach KOMMEN auch im Hintergrund:</b> Nach KOMMEN wartet die App bis zu <b>1,5 Stunden</b> im Hintergrund auf den PC &ndash; per WLAN und Bluetooth, auch bei ausgeschaltetem Bildschirm. Solange steht oben in der Benachrichtigungsleiste &bdquo;Wartet auf den PC&ldquo;. Sobald der PC die Kommen-Zeit abgeholt hat, endet das von selbst; mit &bdquo;Beenden&ldquo; in der Benachrichtigung auch vorher. Nur KOMMEN l&ouml;st das aus &ndash; GEHEN und &Auml;nderungen an einem Tag werden beim n&auml;chsten &Ouml;ffnen der App (oder beim n&auml;chsten KOMMEN) &uuml;bertragen.</div>
<p>Der PC schaut alle 15 Sekunden nach. Danach siehst du in der App &bdquo;Alles beim PC&ldquo;, am PC den Hinweis &bdquo;Vom Handy &uuml;bernommen&ldquo;. &Uuml;bertragen werden Zeiten, Projektverteilung, Projektliste, Name und Personalnummer.</p>

<h2 id="projekte">7. Projekte und Stunden</h2>
<table>
<tr><th>So</th><th>Bedeutung</th></tr>
<tr><td><b>aktiv</b>-Knopf (App)</td><td>Die Zeit z&auml;hlt f&uuml;r das gr&uuml;ne Projekt, bis du ein anderes antippst. Diese Zeiten gelten dann f&uuml;r den Tag.</td></tr>
<tr><td>Anteil <b>2:30</b> oder <b>2,5</b></td><td>feste Stunden</td></tr>
<tr><td>Anteil <b>40%</b></td><td>Anteil der Arbeitszeit</td></tr>
<tr><td>Anteil <b>leer</b></td><td>der Rest (mehrere leere teilen ihn gleichm&auml;&szlig;ig)</td></tr>
</table>
<p>Es wird immer die ganze Arbeitszeit gebucht; die Pause wird vorher abgezogen.</p>
<p>Stehen im Blatt des laufenden Monats schon Auftragsnummern mit Bezeichnung, &uuml;bernimmt das Programm sie beim ersten Start von selbst in die Projektliste &ndash; und beim n&auml;chsten Abgleich auch in die App. Du musst sie also nicht noch einmal eintippen.</p>

<h2 id="excel">8. Was in der Excel-Datei landet</h2>
<table>
<tr><th>Wo</th><th>Was</th></tr>
<tr><td>Zeile 4 / 5</td><td>Arbeitsbeginn / Arbeitsende (Spalte des Tages)</td></tr>
<tr><td>Zeile 6</td><td>Pause: 0:15, &uuml;ber 6 Stunden Anwesenheit 0:45 (in den Einstellungen &auml;nderbar)</td></tr>
<tr><td>ab Zeile 8, Spalte A / B</td><td>Auftragsnummer / Bezeichnung, daneben die Stunden des Tages</td></tr>
<tr><td>E1 / J1</td><td>Personalnummer / Name</td></tr>
</table>
<ul>
<li>Wochenenden, Feier- und Br&uuml;ckentage sowie Tage mit Urlaub/Krankheit bleiben unber&uuml;hrt (Tage vom Handy werden trotzdem eingetragen).</li>
<li>Ist die Datei gesperrt oder nicht erreichbar, bleibt alles gespeichert und wird automatisch nachgetragen.</li>
<li>Im neuen Jahr nimmt das Programm von selbst die Datei des neuen Jahres (Haken &bdquo;Jahreszahl anpassen&ldquo;).</li>
</ul>

<h2 id="korrektur">9. Korrigieren</h2>
<ul>
<li><b>Arbeitsbeginn heute:</b> in der App korrigieren (KOMMEN erneut oder unter &bdquo;Erfasste Tage&ldquo;).</li>
<li><b>Arbeitsende gestern:</b> in der App unter &bdquo;Erfasste Tage&ldquo; korrigieren.</li>
<li><b>Andere Tage:</b> in der App unter &bdquo;Erfasste Tage&ldquo; antippen und &auml;ndern &ndash; oder direkt in der Excel-Datei.</li>
<li>Was du in Excel von Hand &auml;nderst, &uuml;berschreibt das Programm nicht (au&szlig;er es kommen sp&auml;ter Zeiten vom Handy f&uuml;r diesen Tag).</li>
</ul>

<h2 id="status">10. Statusleiste unten im Fenster</h2>
<table>
<tr><th>Anzeige</th><th>Bedeutung</th></tr>
<tr><td>Hotspot an seit 07:46 &ndash; 1 Ger&auml;t</td><td>PC-Hotspot l&auml;uft; Maus dar&uuml;ber zeigt WLAN-Name und Passwort</td></tr>
<tr><td>Excel: ok / gesperrt / keine Datei gew&auml;hlt</td><td>Zustand der Excel-Datei beim letzten Zugriff</td></tr>
<tr><td>Handy: verbunden / zuletzt 08:12</td><td>Kontakt zur App</td></tr>
</table>

<h2 id="updates">11. Updates</h2>
<p>PC-Programm und App aktualisieren sich selbst. Der PC beim Start ohne R&uuml;ckfrage; die App fragt &bdquo;Update verf&uuml;gbar&ldquo;, danach best&auml;tigst du im Android-Installer. Deine Daten bleiben jeweils erhalten.</p>

<h2 id="probleme">12. Wenn etwas nicht klappt</h2>
<table>
<tr><th>Problem</th><th>L&ouml;sung</th></tr>
<tr><td>Fenster erscheint nicht</td><td>Uhr-Symbol neben der Uhr anklicken (evtl. hinter <b>^</b>), oder Stundennachweis im Startmen&uuml;.</td></tr>
<tr><td>Handy wird nicht gefunden</td><td>App &ouml;ffnen, Handy im Hotspot des PCs? Code richtig (Statusleiste &bdquo;Code passt nicht&ldquo;)? Notfalls unter &bdquo;Vom Handy &uuml;bernehmen&ldquo; die Adresse aus der App eintragen.</td></tr>
<tr><td>Excel: gesperrt</td><td>Jemand hat die Datei offen &ndash; das Programm tr&auml;gt nach, sobald sie frei ist.</td></tr>
<tr><td>Arbeitsende fehlt</td><td>In der App wurde kein GEHEN getippt &ndash; in der App unter &bdquo;Erfasste Tage&ldquo; nachtragen.</td></tr>
<tr><td>Etwas ist unklar</td><td>Rechtsklick auf das Uhr-Symbol &rarr; <b>Protokoll anzeigen</b>. Dort steht, was das Programm gemacht hat.</td></tr>
</table>
<div class="warn">Zum Feierabend in der App <b>GEHEN</b> tippen &ndash; der PC erfasst selbst keine Zeiten.</div>
</body></html>
'@

# ---------------------------------------------------------------- Einrichtungsassistent (Hilfsfunktionen)

function Txt([string]$s) {
    # Umlaute als Platzhalter, damit diese Datei reines ASCII bleibt (Windows PowerShell 5.1 liest sie sonst falsch)
    $ersatz = @(
        @('{ae}', 0x00E4), @('{oe}', 0x00F6), @('{ue}', 0x00FC), @('{Ae}', 0x00C4), @('{Oe}', 0x00D6), @('{Ue}', 0x00DC),
        @('{ss}', 0x00DF), @('{-}', 0x2013), @('{.}', 0x2026), @('{->}', 0x2192), @('{*}', 0x2022), @('{ok}', 0x2714))
    foreach ($e in $ersatz) { $s = $s.Replace([string]$e[0], [string][char][int]$e[1]) }
    return $s
}

$AppDownload = 'https://raw.githubusercontent.com/maxumeter/stundennachweis-updates/main/app/Stundennachweis.apk'

$QrCodeQuelle = @'
using System;
using System.Collections.Generic;
using System.Text;
namespace Stundennachweis {
    // QR-Code (Byte-Modus, Fehlerkorrektur M, Version 1-10) - nach dem Verfahren der ISO 18004.
    public static class QrCode {
        static readonly int[] EccJeBlock = { -1, 10, 16, 26, 18, 24, 16, 18, 22, 22, 26 };
        static readonly int[] Bloecke = { -1, 1, 1, 1, 2, 2, 4, 4, 4, 5, 5 };

        public static bool[,] Erzeuge(string text) {
            byte[] daten = Encoding.UTF8.GetBytes(text);
            int ver = 1;
            for (; ver <= 10; ver++) {
                int laengeBits = ver <= 9 ? 8 : 16;
                if (4 + laengeBits + daten.Length * 8 <= DatenCodewoerter(ver) * 8) break;
            }
            if (ver > 10) throw new ArgumentException("Text zu lang fuer den QR-Code");
            List<bool> bits = new List<bool>();
            Haenge(bits, 4, 4);
            Haenge(bits, daten.Length, ver <= 9 ? 8 : 16);
            foreach (byte b in daten) Haenge(bits, b, 8);
            int kapazitaet = DatenCodewoerter(ver) * 8;
            Haenge(bits, 0, Math.Min(4, kapazitaet - bits.Count));
            Haenge(bits, 0, (8 - bits.Count % 8) % 8);
            for (int pad = 0xEC; bits.Count < kapazitaet; pad ^= 0xEC ^ 0x11) Haenge(bits, pad, 8);
            byte[] cw = new byte[bits.Count / 8];
            for (int i = 0; i < bits.Count; i++) if (bits[i]) cw[i >> 3] |= (byte)(1 << (7 - (i & 7)));
            byte[] alle = EccUndVerschraenken(cw, ver);

            int groesse = ver * 4 + 17;
            bool[,] m = new bool[groesse, groesse];     // [y, x]
            bool[,] fn = new bool[groesse, groesse];
            Funktionsmuster(m, fn, ver, groesse);
            Codewoerter(m, fn, alle, groesse);
            int besteMaske = 0; long bester = long.MaxValue;
            for (int maske = 0; maske < 8; maske++) {
                Maske(m, fn, maske, groesse);
                Formatbits(m, fn, maske, groesse);
                long p = Strafe(m, groesse);
                if (p < bester) { bester = p; besteMaske = maske; }
                Maske(m, fn, maske, groesse);   // zuruecknehmen (XOR)
            }
            Maske(m, fn, besteMaske, groesse);
            Formatbits(m, fn, besteMaske, groesse);
            return m;
        }

        static void Haenge(List<bool> bits, int wert, int anzahl) {
            for (int i = anzahl - 1; i >= 0; i--) bits.Add(((wert >> i) & 1) != 0);
        }

        static int RohModule(int ver) {
            int r = (16 * ver + 128) * ver + 64;
            if (ver >= 2) {
                int n = ver / 7 + 2;
                r -= (25 * n - 10) * n - 55;
                if (ver >= 7) r -= 36;
            }
            return r;
        }

        static int DatenCodewoerter(int ver) { return RohModule(ver) / 8 - EccJeBlock[ver] * Bloecke[ver]; }

        static byte[] EccUndVerschraenken(byte[] daten, int ver) {
            int nBloecke = Bloecke[ver], eccLen = EccJeBlock[ver];
            int roh = RohModule(ver) / 8;
            int kurze = nBloecke - roh % nBloecke;
            int kurzLen = roh / nBloecke;
            byte[] teiler = RsTeiler(eccLen);
            List<byte[]> bloecke = new List<byte[]>();
            for (int i = 0, k = 0; i < nBloecke; i++) {
                int len = kurzLen - eccLen + (i < kurze ? 0 : 1);
                byte[] dat = new byte[len];
                Array.Copy(daten, k, dat, 0, len);
                k += len;
                byte[] ecc = RsRest(dat, teiler);
                byte[] block = new byte[kurzLen + 1];
                Array.Copy(dat, 0, block, 0, len);
                Array.Copy(ecc, 0, block, block.Length - eccLen, eccLen);
                bloecke.Add(block);
            }
            List<byte> erg = new List<byte>();
            for (int i = 0; i < bloecke[0].Length; i++)
                for (int j = 0; j < bloecke.Count; j++)
                    if (i != kurzLen - eccLen || j >= kurze) erg.Add(bloecke[j][i]);
            return erg.ToArray();
        }

        static int Mal(int x, int y) {
            int z = 0;
            for (int i = 7; i >= 0; i--) {
                z = (z << 1) ^ ((z >> 7) * 0x11D);
                z ^= ((y >> i) & 1) * x;
            }
            return z;
        }

        static byte[] RsTeiler(int grad) {
            byte[] r = new byte[grad];
            r[grad - 1] = 1;
            int wurzel = 1;
            for (int i = 0; i < grad; i++) {
                for (int j = 0; j < r.Length; j++) {
                    r[j] = (byte)Mal(r[j], wurzel);
                    if (j + 1 < r.Length) r[j] ^= r[j + 1];
                }
                wurzel = Mal(wurzel, 2);
            }
            return r;
        }

        static byte[] RsRest(byte[] daten, byte[] teiler) {
            byte[] r = new byte[teiler.Length];
            foreach (byte b in daten) {
                int f = b ^ r[0];
                Array.Copy(r, 1, r, 0, r.Length - 1);
                r[r.Length - 1] = 0;
                for (int i = 0; i < r.Length; i++) r[i] ^= (byte)Mal(teiler[i], f);
            }
            return r;
        }

        static void Setze(bool[,] m, bool[,] fn, int x, int y, bool dunkel) { m[y, x] = dunkel; fn[y, x] = true; }

        static void Funktionsmuster(bool[,] m, bool[,] fn, int ver, int g) {
            for (int i = 0; i < g; i++) { Setze(m, fn, 6, i, i % 2 == 0); Setze(m, fn, i, 6, i % 2 == 0); }
            int[][] finder = { new[] { 3, 3 }, new[] { g - 4, 3 }, new[] { 3, g - 4 } };
            foreach (int[] p in finder)
                for (int dy = -4; dy <= 4; dy++)
                    for (int dx = -4; dx <= 4; dx++) {
                        int d = Math.Max(Math.Abs(dx), Math.Abs(dy));
                        int xx = p[0] + dx, yy = p[1] + dy;
                        if (xx >= 0 && xx < g && yy >= 0 && yy < g) Setze(m, fn, xx, yy, d != 2 && d != 4);
                    }
            int[] pos = Ausrichtung(ver, g);
            int n = pos.Length;
            for (int i = 0; i < n; i++)
                for (int j = 0; j < n; j++) {
                    if ((i == 0 && j == 0) || (i == 0 && j == n - 1) || (i == n - 1 && j == 0)) continue;
                    for (int dy = -2; dy <= 2; dy++)
                        for (int dx = -2; dx <= 2; dx++)
                            Setze(m, fn, pos[i] + dx, pos[j] + dy, Math.Max(Math.Abs(dx), Math.Abs(dy)) != 1);
                }
            Formatbits(m, fn, 0, g);
            if (ver >= 7) {
                int rest = ver;
                for (int i = 0; i < 12; i++) rest = (rest << 1) ^ ((rest >> 11) * 0x1F25);
                int bits = ver << 12 | rest;
                for (int i = 0; i < 18; i++) {
                    bool b = ((bits >> i) & 1) != 0;
                    int a = g - 11 + i % 3, c = i / 3;
                    Setze(m, fn, a, c, b);
                    Setze(m, fn, c, a, b);
                }
            }
        }

        static int[] Ausrichtung(int ver, int g) {
            if (ver == 1) return new int[0];
            int n = ver / 7 + 2;
            int schritt = (ver * 8 + n * 3 + 5) / (n * 4 - 4) * 2;
            int[] r = new int[n];
            r[0] = 6;
            for (int i = n - 1, p = g - 7; i >= 1; i--, p -= schritt) r[i] = p;
            return r;
        }

        static void Formatbits(bool[,] m, bool[,] fn, int maske, int g) {
            int daten = 0 << 3 | maske;   // Fehlerkorrektur M = 00
            int rest = daten;
            for (int i = 0; i < 10; i++) rest = (rest << 1) ^ ((rest >> 9) * 0x537);
            int bits = (daten << 10 | rest) ^ 0x5412;
            for (int i = 0; i <= 5; i++) Setze(m, fn, 8, i, Bit(bits, i));
            Setze(m, fn, 8, 7, Bit(bits, 6));
            Setze(m, fn, 8, 8, Bit(bits, 7));
            Setze(m, fn, 7, 8, Bit(bits, 8));
            for (int i = 9; i < 15; i++) Setze(m, fn, 14 - i, 8, Bit(bits, i));
            for (int i = 0; i < 8; i++) Setze(m, fn, g - 1 - i, 8, Bit(bits, i));
            for (int i = 8; i < 15; i++) Setze(m, fn, 8, g - 15 + i, Bit(bits, i));
            Setze(m, fn, 8, g - 8, true);
        }

        static bool Bit(int x, int i) { return ((x >> i) & 1) != 0; }

        static void Codewoerter(bool[,] m, bool[,] fn, byte[] daten, int g) {
            int i = 0;
            for (int rechts = g - 1; rechts >= 1; rechts -= 2) {
                if (rechts == 6) rechts = 5;
                for (int v = 0; v < g; v++)
                    for (int j = 0; j < 2; j++) {
                        int x = rechts - j;
                        bool hoch = ((rechts + 1) & 2) == 0;
                        int y = hoch ? g - 1 - v : v;
                        if (!fn[y, x] && i < daten.Length * 8) {
                            m[y, x] = Bit(daten[i >> 3], 7 - (i & 7));
                            i++;
                        }
                    }
            }
        }

        static void Maske(bool[,] m, bool[,] fn, int maske, int g) {
            for (int y = 0; y < g; y++)
                for (int x = 0; x < g; x++) {
                    bool inv;
                    switch (maske) {
                        case 0: inv = (x + y) % 2 == 0; break;
                        case 1: inv = y % 2 == 0; break;
                        case 2: inv = x % 3 == 0; break;
                        case 3: inv = (x + y) % 3 == 0; break;
                        case 4: inv = (x / 3 + y / 2) % 2 == 0; break;
                        case 5: inv = x * y % 2 + x * y % 3 == 0; break;
                        case 6: inv = (x * y % 2 + x * y % 3) % 2 == 0; break;
                        default: inv = ((x + y) % 2 + x * y % 3) % 2 == 0; break;
                    }
                    if (inv && !fn[y, x]) m[y, x] = !m[y, x];
                }
        }

        // Bewertung nach den vier Regeln der Norm (vereinfachte Regel 3)
        static long Strafe(bool[,] m, int g) {
            long p = 0;
            for (int richtung = 0; richtung < 2; richtung++)
                for (int a = 0; a < g; a++) {
                    int lauf = 1;
                    for (int b = 1; b < g; b++) {
                        bool c = richtung == 0 ? m[a, b] : m[b, a];
                        bool vor = richtung == 0 ? m[a, b - 1] : m[b - 1, a];
                        if (c == vor) { lauf++; if (lauf == 5) p += 3; else if (lauf > 5) p++; }
                        else lauf = 1;
                    }
                    for (int b = 0; b + 7 <= g; b++) {
                        bool[] s = new bool[7];
                        for (int k = 0; k < 7; k++) s[k] = richtung == 0 ? m[a, b + k] : m[b + k, a];
                        if (s[0] && !s[1] && s[2] && s[3] && s[4] && !s[5] && s[6]) {
                            bool linksHell = true, rechtsHell = true;
                            for (int k = 1; k <= 4; k++) {
                                int l = b - k, r = b + 6 + k;
                                if (l >= 0 && (richtung == 0 ? m[a, l] : m[l, a])) linksHell = false;
                                if (r < g && (richtung == 0 ? m[a, r] : m[r, a])) rechtsHell = false;
                            }
                            if (linksHell || rechtsHell) p += 40;
                        }
                    }
                }
            for (int y = 0; y + 1 < g; y++)
                for (int x = 0; x + 1 < g; x++) {
                    bool c = m[y, x];
                    if (c == m[y, x + 1] && c == m[y + 1, x] && c == m[y + 1, x + 1]) p += 3;
                }
            int dunkel = 0;
            foreach (bool c in m) if (c) dunkel++;
            int gesamt = g * g;
            int k2 = (Math.Abs(dunkel * 20 - gesamt * 10) + gesamt - 1) / gesamt - 1;
            p += Math.Max(0, k2) * 10;
            return p;
        }
    }
}
'@

function New-QrBild([string]$Text, [int]$Kante = 220) {
    # QR-Code als Bild (schwarz auf weiss, mit Ruhezone) - z. B. fuer den Download-Link der App
    if (-not ('Stundennachweis.QrCode' -as [type])) { Add-Type -TypeDefinition $QrCodeQuelle -Language CSharp }
    $m = [Stundennachweis.QrCode]::Erzeuge($Text)
    $g = $m.GetLength(0)
    $module = $g + 8
    $s = [math]::Max(1, [math]::Floor($Kante / $module))
    $bild = New-Object System.Drawing.Bitmap(($module * $s), ($module * $s))
    $gr = [System.Drawing.Graphics]::FromImage($bild)
    $gr.Clear([System.Drawing.Color]::White)
    for ($y = 0; $y -lt $g; $y++) {
        for ($x = 0; $x -lt $g; $x++) {
            if ($m[$y, $x]) { $gr.FillRectangle([System.Drawing.Brushes]::Black, (($x + 4) * $s), (($y + 4) * $s), $s, $s) }
        }
    }
    $gr.Dispose()
    return $bild
}

function Get-GekoppelteGeraete {
    # Namen der mit Windows gekoppelten Bluetooth-Geraete (fuer den Assistenten)
    try {
        Import-BtTypen
        $sel = [Windows.Devices.Bluetooth.BluetoothDevice]::GetDeviceSelectorFromPairingState($true)
        $liste = Invoke-BtWarten ([Windows.Devices.Enumeration.DeviceInformation]::FindAllAsync($sel)) ([Windows.Devices.Enumeration.DeviceInformationCollection]) 10000
        return @($liste | ForEach-Object { [string]$_.Name } | Where-Object { $_ })
    } catch {
        return $null   # unbekannt (z. B. kein Bluetooth am PC)
    }
}

function Test-EinrichtungFertig {
    $fe = Get-FensterEinst
    return [bool]($fe.Optionen.ContainsKey('EinrichtungFertig') -and $fe.Optionen['EinrichtungFertig'])
}

function Show-Anleitung {
    # Eigenes Fenster mit der Anleitung (PC-Programm und Handy-App). Nur ein Fenster gleichzeitig.
    if ($script:Anleitung -and -not $script:Anleitung.IsDisposed) {
        $script:Anleitung.WindowState = 'Normal'
        $script:Anleitung.Show()
        $script:Anleitung.Activate()
        return
    }
    $af = New-Object System.Windows.Forms.Form
    $af.Text = 'Stundennachweis - Anleitung'
    $af.StartPosition = 'CenterScreen'
    $af.Size = New-Object System.Drawing.Size(820, 760)
    $af.MinimumSize = New-Object System.Drawing.Size(500, 400)
    if ($script:Symbol) { $af.Icon = $script:Symbol }
    $wb = New-Object System.Windows.Forms.WebBrowser
    $wb.Dock = 'Fill'
    $wb.ScriptErrorsSuppressed = $true
    $wb.IsWebBrowserContextMenuEnabled = $false
    $wb.AllowWebBrowserDrop = $false
    $wb.WebBrowserShortcutsEnabled = $true
    # Sprungmarken im Inhaltsverzeichnis: scrollen statt neu laden
    $wb.Add_Navigating({
        $u = $_.Url
        if ($u -and $u.Fragment) {
            $_.Cancel = $true
            try { $this.Document.GetElementById($u.Fragment.TrimStart('#')).ScrollIntoView($true) } catch { }
        }
    })
    $af.Controls.Add($wb)
    $wb.DocumentText = $AnleitungHtml
    $script:Anleitung = $af
    $af.Show()
    $af.Activate()
}

function Start-Hintergrund([string]$Was) {
    # Startet eine Aktion in einem eigenen, unsichtbaren Prozess, damit das Fenster nicht haengt.
    try {
        $ps = Join-Path $PSHOME 'powershell.exe'
        $argumente = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -Aktion {1}' -f $SkriptPfad, $Was
        Start-Process -FilePath $ps -ArgumentList $argumente -WindowStyle Hidden | Out-Null
    } catch {
        Write-Protokoll "FEHLER beim Starten ($Was): $($_.Exception.Message)"
    }
}

function Start-Hintergrundsync { Start-Hintergrund 'Sync' }

function Test-FensterBeimStart {
    # Standard: an. Ist es aus, geht das Fenster beim Anmelden/Entsperren nicht auf - nur ueber das Uhr-Symbol.
    if ($Einst.PSObject.Properties['FensterBeimStart']) { return [bool]$Einst.FensterBeimStart }
    return $true
}

function Test-HotspotBeimStart {
    # Standard: an. Abschalten im Fenster "Einstellungen"
    return -not ($Einst.PSObject.Properties['HotspotBeimStart'] -and $Einst.HotspotBeimStart -eq $false)
}

function Test-HotspotAusNachUebertragung {
    # Standard: an. Hotspot nach einer Uebertragung vom Handy mit Verzoegerung ausschalten.
    if ($Einst.PSObject.Properties['HotspotAusNachUebertragung']) { return [bool]$Einst.HotspotAusNachUebertragung }
    return $true
}

function Get-HotspotAusVerzoegerung {
    $m = 3
    if ($Einst.HotspotAusVerzoegerungMinuten -and [int]$Einst.HotspotAusVerzoegerungMinuten -gt 0) { $m = [int]$Einst.HotspotAusVerzoegerungMinuten }
    return $m
}

function Register-HotspotAus {
    # Nach einer Uebertragung vom Handy: Hotspot nach der Verzoegerung ausschalten.
    if (-not (Test-HotspotBeimStart) -or -not (Test-HotspotAusNachUebertragung)) { return }
    if ($script:HotspotErledigt) { return }
    $script:HotspotAusUm = (Get-Date).AddMinutes((Get-HotspotAusVerzoegerung))
}

function Invoke-HotspotStart {
    # Schaltet den PC-Hotspot ein (falls aus) und haelt ihn an.
    try {
        $alt = Get-HotspotInfo
        $hs = Start-PcHotspot
        # Windows schaltet den Hotspot sonst nach einigen Minuten ohne verbundenes Geraet ab
        try { [Windows.Networking.NetworkOperators.NetworkOperatorTetheringManager]::DisableNoConnectionsTimeout() } catch { }
        # "Seit" = Zeitpunkt, an dem der Hotspot eingeschaltet wurde (fuer die Statusleiste)
        $seit = (Get-Date).ToString('s')
        if (-not $script:HotspotVonUns -and $alt -and $alt.Status -eq 'an' -and $alt.Seit) { $seit = [string]$alt.Seit }
        ([ordered]@{ Status = 'an'; Ssid = $hs.Ssid; Passwort = $hs.Passwort; Seit = $seit; Geprueft = (Get-Date).ToString('s') } | ConvertTo-Json) |
            Set-Content -LiteralPath $HotspotDatei -Encoding UTF8
        if ($script:HotspotVonUns) { Write-Protokoll "PC-Hotspot eingeschaltet (WLAN-Name: $($hs.Ssid))." }
    } catch {
        Write-Protokoll "PC-Hotspot konnte nicht eingeschaltet werden: $($_.Exception.Message)"
        ([ordered]@{ Status = 'fehler'; Ssid = ''; Passwort = ''; Fehler = $_.Exception.Message; Geprueft = (Get-Date).ToString('s') } | ConvertTo-Json) |
            Set-Content -LiteralPath $HotspotDatei -Encoding UTF8
    }
}

function Get-HotspotInfo {
    try {
        if (Test-Path -LiteralPath $HotspotDatei) { return Get-Content -LiteralPath $HotspotDatei -Raw -Encoding UTF8 | ConvertFrom-Json }
    } catch { }
    return $null
}

function Start-App([string]$Modus) {
    # Laeuft den ganzen Tag im Hintergrund (Symbol im Infobereich neben der Uhr).
    # $Modus 'Pruefen': Fenster nur zeigen, wenn heute noch kein Arbeitsbeginn erfasst ist.
    # $Modus 'Zeigen' : Fenster immer zeigen.
    $evZeigen  = New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::AutoReset, 'Local\StundennachweisZeigen')
    $evPruefen = New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::AutoReset, 'Local\StundennachweisPruefen')
    $evNeustart = New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::AutoReset, 'Local\StundennachweisNeustart')
    $appMutex = New-Object System.Threading.Mutex($false, 'Local\StundennachweisApp')
    $hat = $false
    try { $hat = $appMutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $hat = $true }
    if (-not $hat) {
        # Laeuft schon - der laufenden App Bescheid geben und beenden.
        if ($Modus -eq 'Zeigen') { [void]$evZeigen.Set() } else { [void]$evPruefen.Set() }
        return
    }

    # Zuerst nach einem Update schauen. Muss aktualisiert werden, passiert NUR das:
    # kein Hotspot, keine Excel-Uebertragung, kein Fenster - danach startet die neue Version.
    $feU = Get-FensterEinst
    # Sicherung gegen Neustart-Schleifen: kurz nach einem Update(-Versuch) nicht gleich wieder aktualisieren
    $usLetzt = Get-UpdateStatus
    $kurzZuvor = $false
    if ($usLetzt -and $usLetzt.Stand -in 'installiert', 'fehler') {
        try { $kurzZuvor = (((Get-Date) - [datetime]::Parse([string]$usLetzt.Zeit)).TotalMinutes -lt 3) } catch { }
    }
    if ($feU.AutoUpdate -and -not $kurzZuvor) {
        $aktualisiert = $false
        try { $aktualisiert = [bool](Invoke-Update -OhneNeustart) } catch { Write-Protokoll "Update beim Start: $($_.Exception.Message)" }
        if ($aktualisiert) {
            $appMutex.ReleaseMutex()
            $appMutex.Dispose()
            $exe = Join-Path $PSScriptRoot 'Stundennachweis.exe'
            Write-Protokoll 'Update: starte die neue Version.'
            if (Test-Path -LiteralPath $exe) { Start-Process -FilePath $exe -ArgumentList 'Beginn' -WorkingDirectory $PSScriptRoot }
            return
        }
    }

    try {
        Write-Protokoll ("Programm gestartet (Version {0})." -f (Get-LokaleVersion))
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        [System.Windows.Forms.Application]::EnableVisualStyles()
        Remove-AlteStempel
        Start-Hintergrundsync   # liegengebliebene Tage nachtragen
        # PC-Hotspot fuer den Datenaustausch mit der Handy-App oeffnen
        $script:LetzterHotspot = Get-Date
        $script:LetzteBt = [datetime]::MinValue
        $script:HotspotAusUm = $null          # Zeitpunkt, zu dem der Hotspot nach einer Uebertragung aus soll
        $script:HotspotErledigt = $false      # heute bereits nach Uebertragung ausgeschaltet
        $script:HotspotTag = (Get-Date).Date
        $script:HotspotSeitStart = Get-Date       # fuer haeufige Wiederholung in den ersten Minuten
        if ((Test-WlanUebertragung) -and (Test-HotspotBeimStart)) { Start-Hintergrund 'Hotspot' }
        # Reste eines Updates aufraeumen und nach einer neuen Version schauen
        Get-ChildItem -LiteralPath $PSScriptRoot -Recurse -Filter '*.alt' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
        Remove-UpdateReste @()   # verstuemmelte Dateien frueherer Updates (alle echten Programmdateien haben laengere Namen)
        Start-Hintergrund 'Einrichten'   # Aufgaben/Startmenue pruefen und bei Bedarf anlegen, alte Dateien aufraeumen
        # (Update wurde schon vor dem Start geprueft)

        $exe = Join-Path $PSScriptRoot 'Stundennachweis.exe'
        $symbol = [System.Drawing.SystemIcons]::Information
        if (Test-Path -LiteralPath $exe) { try { $symbol = [System.Drawing.Icon]::ExtractAssociatedIcon($exe) } catch { } }

        $script:Symbol = $symbol
        $tray = New-Object System.Windows.Forms.NotifyIcon
        $tray.Icon = $symbol
        $tray.Text = 'Stundennachweis'

        $script:Tag = (Get-Date).Date
        $script:ExcelGewarnt = $null
        $script:AppStart = Get-Date
        $script:UpdateAnzeigeBis = $null
        $script:Beenden = $false
        $script:HinweisGezeigt = $false

        # ================= Hauptfenster: nur Anzeige
        # Bedient wird alles in der Handy-App. Das Fenster zeigt nur, was ankommt und in die Excel-Datei geht.
        $f = New-Object System.Windows.Forms.Form
        $feTitel = Get-FensterEinst
        $f.Text = $(if ($feTitel.Name) { 'Stundennachweis - ' + $feTitel.Name } else { 'Stundennachweis' })
        $f.FormBorderStyle = 'FixedSingle'
        $f.MaximizeBox = $false; $f.MinimizeBox = $true   # minimieren erlaubt
        $f.TopMost = $true
        $f.ShowInTaskbar = $true
        $f.StartPosition = 'Manual'
        $f.Font = New-Object System.Drawing.Font('Segoe UI', 10)
        $f.BackColor = [System.Drawing.SystemColors]::Window
        $tip = New-Object System.Windows.Forms.ToolTip

        # Einheitliches Raster fuer alle Abschnitte
        $RAND = 16; $WERT_X = 140; $BREITE = 428
        $HOEHE_OHNE_HINWEIS = 588; $HOEHE_MIT_HINWEIS = 628
        $script:Fenstergroesse = New-Object System.Drawing.Size(460, $HOEHE_OHNE_HINWEIS)
        $f.ClientSize = $script:Fenstergroesse
        $farbeTitel  = [System.Drawing.Color]::FromArgb(0, 84, 147)
        $farbeLinie  = [System.Drawing.Color]::FromArgb(200, 214, 229)
        $farbeText   = [System.Drawing.SystemColors]::ControlText
        $farbeGrau   = [System.Drawing.SystemColors]::GrayText
        $farbeOrange = [System.Drawing.Color]::DarkOrange
        $schriftTitel = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
        $schriftFett  = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
        $elemente = New-Object System.Collections.Generic.List[System.Windows.Forms.Control]

        function New-Abschnitt([string]$Text, [int]$Y) {
            # Ueberschrift in Blau mit duenner Linie darunter
            $t = New-Object System.Windows.Forms.Label
            $t.Text = $Text
            $t.Font = $schriftTitel
            $t.ForeColor = $farbeTitel
            $t.Location = New-Object System.Drawing.Point($RAND, $Y)
            $t.Size = New-Object System.Drawing.Size($BREITE, 18)
            $linie = New-Object System.Windows.Forms.Panel
            $linie.BackColor = $farbeLinie
            $linie.Location = New-Object System.Drawing.Point($RAND, ($Y + 19))
            $linie.Size = New-Object System.Drawing.Size($BREITE, 1)
            [void]$elemente.Add($t); [void]$elemente.Add($linie)
            return $t
        }
        function New-Zeile([string]$Text, [int]$Y) {
            # Beschriftung links (grau), Wert rechts daneben - gibt das Wert-Feld zurueck
            $l = New-Object System.Windows.Forms.Label
            $l.Text = $Text
            $l.ForeColor = $farbeGrau
            $l.Location = New-Object System.Drawing.Point($RAND, $Y)
            $l.Size = New-Object System.Drawing.Size(($WERT_X - $RAND), 20)
            $w = New-Object System.Windows.Forms.Label
            $w.Location = New-Object System.Drawing.Point($WERT_X, $Y)
            $w.Size = New-Object System.Drawing.Size(($BREITE - $WERT_X + $RAND), 20)
            $w.AutoEllipsis = $true
            [void]$elemente.Add($l); [void]$elemente.Add($w)
            return $w
        }
        function New-Liste([int]$Y, [int]$Hoehe, $Spalten) {
            # Tabelle nur zum Ansehen (keine Eingabe)
            $lv = New-Object System.Windows.Forms.ListView
            $lv.View = 'Details'
            $lv.FullRowSelect = $true
            $lv.MultiSelect = $false
            $lv.HideSelection = $true
            $lv.HeaderStyle = 'Nonclickable'
            $lv.BorderStyle = 'FixedSingle'
            $lv.TabStop = $false
            $lv.Location = New-Object System.Drawing.Point($RAND, $Y)
            $lv.Size = New-Object System.Drawing.Size($BREITE, $Hoehe)
            foreach ($s in $Spalten) {
                $c = $lv.Columns.Add([string]$s[0], [int]$s[1])
                if ($s.Count -gt 2) { $c.TextAlign = [System.Windows.Forms.HorizontalAlignment]($s[2]) }
            }
            $lv.Add_SelectedIndexChanged({ if ($this.SelectedItems.Count -gt 0) { $this.SelectedItems[0].Selected = $false } })
            [void]$elemente.Add($lv)
            return $lv
        }
        $strich = [string][char]0x2013

        # ---- 1. Heute
        $tHeute = New-Abschnitt 'HEUTE' 14
        $vKommen = New-Zeile 'Kommen' 40
        $vGehen  = New-Zeile 'Gehen' 62
        $vPause  = New-Zeile 'Pause' 84
        $tip.SetToolTip($vPause, 'Angewendete Pause: bis 6 Stunden Anwesenheit 0:15, darueber 0:45 (in den Einstellungen aenderbar)')
        $vArbeit = New-Zeile 'Arbeitszeit' 106
        $vArbeit.Font = $schriftFett
        $tip.SetToolTip($vArbeit, 'Arbeitszeit heute bis jetzt (bzw. bis Gehen), Pause bereits abgezogen')

        # ---- 2. Diese Woche
        [void](New-Abschnitt 'DIESE WOCHE' 140)
        $lvWoche = New-Liste 166 132 @(@('Tag', 126), @('Kommen', 90, 'Right'), @('Gehen', 90, 'Right'), @('Stunden', 100, 'Right'))
        $vSumme = New-Zeile 'Summe Woche' 304
        $vSumme.Font = $schriftFett
        $tip.SetToolTip($vSumme, 'Vergangene Tage wie in der Excel-Datei (Gesamtstunden), heute bis jetzt mit Pause')

        # ---- 3. Projekte diese Woche
        [void](New-Abschnitt 'PROJEKTE DIESE WOCHE' 338)
        $lvProjekte = New-Liste 364 110 @(@('Auftragsnr.', 110), @('Bezeichnung', 150), @('Heute', 66, 'Right'), @('Woche', 80, 'Right'))

        # ---- 4. Person
        [void](New-Abschnitt 'PERSON  (wird in der App eingetragen)' 488)
        $vName = New-Zeile 'Name' 514
        $vPnr  = New-Zeile 'Personalnr.' 536

        # Alles neu anzeigen (Zeiten, Woche, Projekte, Person) - wird alle 15 s und nach jeder Uebernahme aufgerufen
        $aktualisiere = {
            $heute = (Get-Date).Date
            $script:Tag = $heute
            $stempel = Get-Stempel
            $feA = Get-FensterEinst
            $f.Text = $(if ($feA.Name) { 'Stundennachweis - ' + $feA.Name } else { 'Stundennachweis' })

            # --- Heute
            $tHeute.Text = 'HEUTE  ' + $strich + '  ' + $heute.ToString('dddd, dd.MM.yyyy', $DeKultur)
            $z = Get-TagesZeiten $heute $stempel
            $quelle = $(if ($z -and $z.Handy) { '   (Handy)' } else { '' })
            $std = 0.0
            $pauseZeit = $null
            if ($z -and $null -ne $z.Beginn) {
                $vKommen.Text = (Format-Zeit $z.Beginn) + $quelle
                $vKommen.ForeColor = $farbeText
                $bis = $(if ($null -ne $z.Ende) { $z.Ende } else { Get-Minutengenau (Get-Date) })
                $anw = $bis - $z.Beginn
                if ($anw.TotalMinutes -gt 0) {
                    $pauseZeit = Get-PauseFuer $anw
                    $arb = $anw - $pauseZeit
                    if ($arb.TotalMinutes -gt 0) { $std = $arb.TotalHours }
                }
            } else {
                $vKommen.Text = 'noch nicht erfasst ' + $strich + ' in der App KOMMEN tippen'
                $vKommen.ForeColor = $farbeOrange
            }
            if ($z -and $null -ne $z.Ende) {
                $vGehen.Text = (Format-Zeit $z.Ende) + $quelle; $vGehen.ForeColor = $farbeText
            } elseif ($z -and $null -ne $z.Beginn) {
                $vGehen.Text = 'noch bei der Arbeit'; $vGehen.ForeColor = $farbeGrau
            } else {
                $vGehen.Text = $strich; $vGehen.ForeColor = $farbeGrau
            }
            # Angewendete Pause (0:15 bis 6 h Anwesenheit, darueber 0:45)
            if ($null -ne $pauseZeit) {
                $vPause.Text = (Format-Zeit $pauseZeit) + ' h'
                if ($null -eq $z.Ende -and $anw.TotalHours -le 6) {
                    $vPause.Text += '   (ab 6 h Anwesenheit ' + (Format-Zeit (ConvertTo-Zeitspanne $Einst.Pause)) + ' h)'
                }
                $vPause.ForeColor = $farbeText
            } else {
                $vPause.Text = $strich; $vPause.ForeColor = $farbeGrau
            }
            $vArbeit.Text = Format-Stunden $std

            # --- Diese Woche (Montag bis heute)
            $cache = Get-WochenCache
            $summe = 0.0
            $lvWoche.BeginUpdate()
            $lvWoche.Items.Clear()
            for ($t = (Get-Wochenanfang $heute); $t -le $heute; $t = $t.AddDays(1)) {
                $key = $t.ToString('yyyy-MM-dd')
                $zt = $(if ($t -eq $heute) { $z } else { Get-TagesZeiten $t $stempel })
                $h = 0.0
                if ($t -eq $heute) { $h = $std }
                elseif ($cache.ContainsKey($key) -and $cache[$key] -gt 0) { $h = $cache[$key] }   # so steht es in der Excel-Datei
                elseif ($zt -and $null -ne $zt.Beginn -and $null -ne $zt.Ende) {
                    $anwT = $zt.Ende - $zt.Beginn
                    $h = [math]::Max(0.0, ($anwT - (Get-PauseFuer $anwT)).TotalHours)
                }
                $wochenende = ($t.DayOfWeek -eq 'Saturday' -or $t.DayOfWeek -eq 'Sunday')
                if ($wochenende -and -not $zt -and $h -le 0) { continue }   # leeres Wochenende nicht anzeigen
                $it = New-Object System.Windows.Forms.ListViewItem($t.ToString('ddd dd.MM.', $DeKultur))
                [void]$it.SubItems.Add($(if ($zt -and $null -ne $zt.Beginn) { Format-Zeit $zt.Beginn } else { $strich }))
                [void]$it.SubItems.Add($(if ($zt -and $null -ne $zt.Ende) { Format-Zeit $zt.Ende } elseif ($t -eq $heute -and $zt -and $null -ne $zt.Beginn) { 'l' + [char]0x00E4 + 'uft' } else { $strich }))
                [void]$it.SubItems.Add($(if ($h -gt 0) { (Format-Zeit ([TimeSpan]::FromHours($h))) + ' h' } else { $strich }))
                if ($t -eq $heute) { $it.Font = $schriftFett }
                [void]$lvWoche.Items.Add($it)
                $summe += $h
            }
            $lvWoche.EndUpdate()
            $vSumme.Text = Format-Stunden $summe

            # --- Projekte dieser Woche (Stunden je Projekt Montag bis heute, dazu der Anteil von heute)
            $projWoche = Get-WochenProjekte $heute $std $stempel
            $lvProjekte.BeginUpdate()
            $lvProjekte.Items.Clear()
            $alleProjekte = @(Get-Projekte)
            $fmtStd = { param($x) if ($x -gt 0.004) { ([double]$x).ToString('0.00', $DeKultur) + ' h' } else { $strich } }
            $gezeigt = @{}
            $summeP = 0.0; $summeH = 0.0
            foreach ($nk in @($projWoche.Keys)) {
                $pw = $projWoche[$nk]
                if ($pw.Woche -le 0.004) { continue }
                $bez = $pw.Bezeichnung
                if (-not $bez) { $bez = [string](@($alleProjekte | Where-Object { ([string]$_.Nummer).ToUpper() -eq $nk } | Select-Object -First 1).Bezeichnung) }
                $it = New-Object System.Windows.Forms.ListViewItem($pw.Nummer)
                [void]$it.SubItems.Add($bez)
                [void]$it.SubItems.Add((& $fmtStd $pw.Heute))
                [void]$it.SubItems.Add((& $fmtStd $pw.Woche))
                [void]$lvProjekte.Items.Add($it)
                $gezeigt[$nk] = $true
                $summeP += $pw.Woche; $summeH += $pw.Heute
            }
            if ($gezeigt.Count -gt 1) {
                $it = New-Object System.Windows.Forms.ListViewItem('Summe')
                [void]$it.SubItems.Add('')
                [void]$it.SubItems.Add((& $fmtStd $summeH))
                [void]$it.SubItems.Add((& $fmtStd $summeP))
                $it.Font = $schriftFett
                [void]$lvProjekte.Items.Add($it)
            }
            # Weitere Projekte aus App und Excel-Datei (aktueller Monat) ohne Stunden in dieser Woche - grau
            $anHandy = @((Get-FensterEinst).ProjekteAnHandy)
            foreach ($p in $alleProjekte) {
                $key = ([string]$p.Nummer).ToUpper()
                if (-not $key -or $gezeigt.ContainsKey($key)) { continue }
                $it = New-Object System.Windows.Forms.ListViewItem([string]$p.Nummer)
                $bez = [string]$p.Bezeichnung
                if ($anHandy -contains $key) { $bez = $(if ($bez) { $bez + ' ' } else { '' }) + '(aus Excel)' }
                [void]$it.SubItems.Add($bez)
                [void]$it.SubItems.Add($strich)
                [void]$it.SubItems.Add($strich)
                $it.ForeColor = $farbeGrau
                [void]$lvProjekte.Items.Add($it)
                $gezeigt[$key] = $true
            }
            if ($gezeigt.Count -eq 0) {
                $it = New-Object System.Windows.Forms.ListViewItem('Keine Projekte ' + $strich + ' in der App anlegen oder im Monatsblatt der Excel-Datei eintragen.')
                $it.ForeColor = $farbeGrau
                [void]$lvProjekte.Items.Add($it)
            }
            $lvProjekte.EndUpdate()

            # --- Person
            foreach ($paar in @(@($vName, $feA.Name), @($vPnr, $feA.Personalnummer))) {
                if ($paar[1]) { $paar[0].Text = [string]$paar[1]; $paar[0].ForeColor = $farbeText }
                else { $paar[0].Text = $strich + ' in der App unter Einstellungen eintragen'; $paar[0].ForeColor = $farbeOrange }
            }

            # --- Hinweis am Uhr-Symbol (Windows erlaubt hoechstens 63 Zeichen)
            $hinweis = 'Stundennachweis - Heute {0} h, Woche {1} h' -f (Format-Zeit ([TimeSpan]::FromHours($std))), (Format-Zeit ([TimeSpan]::FromHours($summe)))
            if ($hinweis.Length -gt 63) { $hinweis = $hinweis.Substring(0, 63) }
            $tray.Text = $hinweis
        }

        $uhr = New-Object System.Windows.Forms.Timer
        $uhr.Interval = 15000
        $uhr.Add_Tick({
            & $aktualisiere
            & $pruefeOffen
            & $zeigeStatus
            # Ergebnis einer Update-Suche im Einstellungsfenster anzeigen
            if ($ef.Visible -and $script:UpdateAnzeigeBis -and (Get-Date) -lt $script:UpdateAnzeigeBis) { & $zeigeVersion }
            # Warnung, wenn die Excel-Datei laenger nicht beschreibbar ist (danach alle 2 Stunden erneut)
            $esW = Get-ExcelStatus
            # Nur warnen, wenn der Fehler seit dem Programmstart erneut aufgetreten ist (nicht wegen eines alten Stands von gestern)
            if ($esW -and $esW.Status -ne 'ok' -and $esW.Seit -and [datetime]::Parse([string]$esW.Geprueft) -ge $script:AppStart) {
                $grenzeMin = 60
                if ($Einst.PSObject.Properties['ExcelWarnungNachMinuten'] -and [int]$Einst.ExcelWarnungNachMinuten -gt 0) { $grenzeMin = [int]$Einst.ExcelWarnungNachMinuten }
                $seitW = [datetime]::Parse([string]$esW.Seit)
                if (((Get-Date) - $seitW).TotalMinutes -ge $grenzeMin -and ($null -eq $script:ExcelGewarnt -or ((Get-Date) - $script:ExcelGewarnt).TotalMinutes -ge 120)) {
                    $script:ExcelGewarnt = Get-Date
                    $tray.ShowBalloonTip(10000, 'Stundennachweis - Excel-Datei',
                        ("Die Excel-Datei ist seit {0} nicht beschreibbar ({1}).`r`nDeine Zeiten sind gespeichert und werden nachgetragen." -f $seitW.ToString('HH:mm'), $esW.Grund), 'Warning')
                    Write-Protokoll ("Warnung: Excel-Datei seit {0} nicht beschreibbar." -f $seitW.ToString('HH:mm'))
                }
            } else {
                $script:ExcelGewarnt = $null
            }
            # Neuer Tag: Hotspot wieder zulassen
            if ((Get-Date).Date -ne $script:HotspotTag) {
                $script:HotspotTag = (Get-Date).Date
                $script:HotspotErledigt = $false
                $script:HotspotAusUm = $null
                if ((Test-WlanUebertragung) -and (Test-HotspotBeimStart)) { $script:LetzterHotspot = Get-Date; Start-Hintergrund 'Hotspot' }
            }
            # Nach einer Uebertragung vom Handy: Hotspot mit Verzoegerung ausschalten
            if ($script:HotspotAusUm -and (Get-Date) -ge $script:HotspotAusUm) {
                $script:HotspotAusUm = $null
                $script:HotspotErledigt = $true
                Start-Hintergrund 'HotspotAus'
                Write-Protokoll 'Hotspot nach der Uebertragung vom Handy ausgeschaltet.'
            }
            # Hotspot einschalten/anhalten (nicht, wenn bewusst aus)
            if ((Test-WlanUebertragung) -and (Test-HotspotBeimStart) -and -not $script:HotspotErledigt -and $null -eq $script:HotspotAusUm) {
                $hsStatus = Get-HotspotInfo
                $istAn = ($hsStatus -and $hsStatus.Status -eq 'an')
                # Ist der Hotspot noch nicht an (z. B. Netzwerk nach dem Anmelden noch nicht bereit):
                # in den ersten 5 Minuten alle 30 s erneut versuchen, danach wie ueblich alle 10 Minuten.
                $wartezeit = if ($istAn) { 10 } elseif (((Get-Date) - $script:HotspotSeitStart).TotalMinutes -lt 5) { 0.5 } else { 10 }
                if (((Get-Date) - $script:LetzterHotspot).TotalMinutes -ge $wartezeit) {
                    $script:LetzterHotspot = Get-Date
                    Start-Hintergrund 'Hotspot'
                }
            }
            # Alle 60 Sekunden zusaetzlich per Bluetooth beim gekoppelten Handy nachsehen
            if ((Test-BluetoothUebertragung) -and ((Get-Date) - $script:LetzteBt).TotalSeconds -ge 60) {
                $script:LetzteBt = Get-Date
                Start-Hintergrund 'BluetoothHolen'
            }
        })

        $sekunden = 30
        if ($Einst.FensterSekunden) { $sekunden = [int]$Einst.FensterSekunden }

        # Automatisch schliessen (Einstellung): Countdown, der bei jedem Klick ins Fenster stoppt
        $script:Rest = $sekunden
        $timer = New-Object System.Windows.Forms.Timer
        $timer.Interval = 1000
        $timer.Add_Tick({
            $script:Rest--
            if ($script:Rest -le 0) { $timer.Stop(); & $verstecken }
        })
        $stoppen = { $timer.Stop() }

        $f.Icon = $symbol
        # ---- Hinweis, wenn Tage noch auf die Uebertragung in die Excel-Datei warten (nur bei Bedarf sichtbar)
        $lblOffen = New-Object System.Windows.Forms.Label
        $lblOffen.Location = New-Object System.Drawing.Point($RAND, 562)
        $lblOffen.Size = New-Object System.Drawing.Size($BREITE, 36)
        $lblOffen.ForeColor = $farbeOrange
        $lblOffen.Font = New-Object System.Drawing.Font('Segoe UI', 9)
        $lblOffen.Visible = $false
        $tip.SetToolTip($lblOffen, 'Die Excel-Datei war nicht erreichbar. Die Zeiten sind lokal gespeichert und werden automatisch nachgetragen, sobald die Datei wieder verfuegbar ist.')
        $script:HinweisDa = $false
        $passeGroesse = {
            $h = $(if ($script:HinweisDa) { $HOEHE_MIT_HINWEIS } else { $HOEHE_OHNE_HINWEIS })
            if ($script:Fenstergroesse.Height -ne $h) {
                $script:Fenstergroesse = New-Object System.Drawing.Size(460, $h)
                $f.ClientSize = $script:Fenstergroesse
            }
        }

        $script:OffenVorher = @()
        $script:LetzterVersuch = Get-Date
        $pruefeOffen = {
            $offen = @(Get-OffeneTage -MitHeute:(Test-ExcelGesperrt))
            if ($offen.Count -gt 0) {
                $lblOffen.Text = ([char]0x26A0 + ' Noch nicht in Excel: ' + (($offen | ForEach-Object { $_.ToString('ddd dd.MM.', $DeKultur) }) -join ', ') + ' ' + $strich + ' wird automatisch nachgetragen.')
                # Alle 30 Minuten einen neuen Versuch starten
                if (((Get-Date) - $script:LetzterVersuch).TotalMinutes -ge 30) { $script:LetzterVersuch = Get-Date; Start-Hintergrundsync }
            } else {
                $lblOffen.Text = ''
                if ($script:OffenVorher.Count -gt 0) {
                    $tray.ShowBalloonTip(5000, 'Stundennachweis',
                        ('In die Excel-Datei nachgetragen: ' + (($script:OffenVorher | ForEach-Object { $_.ToString('ddd dd.MM.', $DeKultur) }) -join ', ')), 'Info')
                }
            }
            $script:HinweisDa = ($offen.Count -gt 0)
            $lblOffen.Visible = $script:HinweisDa
            & $passeGroesse
            $script:OffenVorher = $offen
        }
        # ---------------- Statusleiste unten im Fenster
        $statusLeiste = New-Object System.Windows.Forms.StatusStrip
        $statusLeiste.SizingGrip = $false
        $statusLeiste.Font = New-Object System.Drawing.Font('Segoe UI', 9)
        $statusLeiste.ShowItemToolTips = $true
        $sbVersion = New-Object System.Windows.Forms.ToolStripStatusLabel
        $sbVersion.TextAlign = 'MiddleLeft'
        $sbVersion.ForeColor = [System.Drawing.SystemColors]::GrayText
        $sbTrenner0 = New-Object System.Windows.Forms.ToolStripStatusLabel
        $sbTrenner0.Text = '|'
        $sbTrenner0.ForeColor = [System.Drawing.SystemColors]::GrayText
        $sbHotspot = New-Object System.Windows.Forms.ToolStripStatusLabel
        $sbHotspot.TextAlign = 'MiddleLeft'
        $sbTrenner = New-Object System.Windows.Forms.ToolStripStatusLabel
        $sbTrenner.Text = '|'
        $sbTrenner.ForeColor = [System.Drawing.SystemColors]::GrayText
        $sbHandy = New-Object System.Windows.Forms.ToolStripStatusLabel
        $sbHandy.Spring = $true
        $sbHandy.TextAlign = 'MiddleLeft'
        [void]$statusLeiste.Items.Add($sbVersion)
        [void]$statusLeiste.Items.Add($sbTrenner0)
        [void]$statusLeiste.Items.Add($sbHotspot)
        $sbExcel = New-Object System.Windows.Forms.ToolStripStatusLabel
        $sbTrenner2 = New-Object System.Windows.Forms.ToolStripStatusLabel
        $sbTrenner2.Text = '|'
        $sbTrenner2.ForeColor = [System.Drawing.SystemColors]::GrayText
        [void]$statusLeiste.Items.Add($sbTrenner)
        [void]$statusLeiste.Items.Add($sbExcel)
        [void]$statusLeiste.Items.Add($sbTrenner2)
        [void]$statusLeiste.Items.Add($sbHandy)

        $script:PcStart = $null
        try { $script:PcStart = (Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).LastBootUpTime } catch { }
        $script:HandyKontakt = $null
        $script:HandyUebernommen = $null
        $script:LaufendeVersion = Get-LokaleVersion

        $zeigeStatus = {
            $gruen = [System.Drawing.Color]::DarkGreen
            $grau = [System.Drawing.SystemColors]::GrayText
            $start = if ($script:PcStart) { ('PC gestartet um ' + $script:PcStart.ToString('HH:mm')) } else { '' }

            # --- Version (ganz links)
            $verDatei = Get-LokaleVersion
            if ($verDatei -gt $script:LaufendeVersion) {
                $sbVersion.Text = ('Version {0} (neu: {1})' -f $script:LaufendeVersion, $verDatei)
                $sbVersion.ForeColor = [System.Drawing.Color]::DarkOrange
                $sbVersion.ToolTipText = ('Version {0} ist installiert und wird beim n' + [char]0x00E4 + 'chsten Start des Programms aktiv.') -f $verDatei
            } else {
                $sbVersion.Text = 'Version ' + $script:LaufendeVersion
                $sbVersion.ForeColor = $grau
                $us = Get-UpdateStatus
                $sbVersion.ToolTipText = 'PC-Programm Version ' + $script:LaufendeVersion + $(if ($us -and $us.Text) { "`r`n" + $us.Text } else { '' })
            }

            # --- Verbindung: WLAN/Hotspot und/oder Bluetooth
            $btKontakt = $null
            $btK = Get-BtKontakt
            if ($btK -and $btK.Zeit) { try { $btKontakt = [datetime]::Parse([string]$btK.Zeit) } catch { } }
            $btText = ''; $btFarbe = $grau
            $btStatus = Get-BtStatusText
            $btTipp = 'Bluetooth: ' + $btStatus
            if (Test-BluetoothUebertragung) {
                $orange = [System.Drawing.Color]::DarkOrange
                $rot = [System.Drawing.Color]::DarkRed
                if ($btKontakt -and ((Get-Date) - $btKontakt).TotalSeconds -lt 150) { $btText = 'Bluetooth: ok'; $btFarbe = $gruen }
                elseif ($btStatus -like 'Code fehlt*') { $btText = 'Bluetooth: Code fehlt'; $btFarbe = $orange }
                elseif ($btStatus -like 'Code passt nicht*' -or $btStatus -like 'Der Code passt nicht*') { $btText = 'Bluetooth: Code falsch'; $btFarbe = $rot }
                elseif ($btStatus -like 'Bluetooth am PC ist aus*') { $btText = 'Bluetooth: am PC aus'; $btFarbe = $orange }
                elseif ($btStatus -like 'Kein Bluetooth am PC*') { $btText = 'Bluetooth: fehlt am PC'; $btFarbe = $rot }
                elseif ($btStatus -like 'Fehler:*') { $btText = 'Bluetooth: St' + [char]0x00F6 + 'rung'; $btFarbe = $orange }
                else {
                    # "App nicht erreichbar" ist der Normalfall, solange die App auf dem Handy zu ist
                    $btText = 'Bluetooth: bereit'
                    $btTipp = 'Bluetooth ist bereit. Abgeglichen wird, sobald die App auf dem Handy offen ist.' +
                        $(if ($btKontakt) { "`r`nLetzter Abgleich: " + $btKontakt.ToString('dd.MM. HH:mm') } else { '' })
                }
            }
            if (-not (Test-WlanUebertragung)) {
                $sbHotspot.Text = $btText
                $sbHotspot.ForeColor = $btFarbe
                $sbHotspot.ToolTipText = $btTipp + "`r`n" + 'WLAN/Hotspot ist aus (Einstellungen: "Nur Bluetooth").' + $(if ($start) { "`r`n" + $start } else { '' })
            } else {
                $info = Get-HotspotInfo
                $an = $null; $geraete = $null
                try {
                    $tmS = Get-HotspotManager
                    $an = ($tmS.TetheringOperationalState -eq [Windows.Networking.NetworkOperators.TetheringOperationalState]::On)
                    $geraete = [int]$tmS.ClientCount
                } catch { }
                if ($an -eq $true -or ($null -eq $an -and $info -and $info.Status -eq 'an')) {
                    $seit = ''
                    if ($info -and $info.Seit) { try { $seit = ' seit ' + ([datetime]::Parse([string]$info.Seit)).ToString('HH:mm') } catch { } }
                    $g = ''
                    if ($null -ne $geraete) { $g = $(if ($geraete -eq 1) { ' - 1 Ger' + [char]0x00E4 + 't' } else { " - $geraete Ger" + [char]0x00E4 + 'te' }) }
                    $sbHotspot.Text = "Hotspot an$seit$g"
                    $sbHotspot.ForeColor = $gruen
                    $sbHotspot.ToolTipText = ("WLAN-Name: {0}`r`nPasswort: {1}`r`n{2}" -f $info.Ssid, $info.Passwort, $start)
                } elseif (-not (Test-HotspotBeimStart)) {
                    $sbHotspot.Text = 'Hotspot aus'
                    $sbHotspot.ForeColor = $grau
                    $sbHotspot.ToolTipText = ('Automatischer Hotspot ist in den Einstellungen abgeschaltet.' + "`r`n" + $start)
                } elseif ($info -and $info.Status -eq 'fehler') {
                    $naechster = $script:LetzterHotspot.AddMinutes(10).ToString('HH:mm')
                    $sbHotspot.Text = "Hotspot aus (Versuch $naechster)"
                    $sbHotspot.ForeColor = [System.Drawing.Color]::DarkRed
                    $sbHotspot.ToolTipText = ("Fehler: {0}`r`n{1}" -f $info.Fehler, $start)
                } else {
                    $sbHotspot.Text = 'Hotspot startet ...'
                    $sbHotspot.ForeColor = [System.Drawing.Color]::DarkOrange
                    $sbHotspot.ToolTipText = $start
                }
                if ($btText) { $sbHotspot.ToolTipText += "`r`n" + $btTipp }
            }

            # --- Excel-Datei
            $es = Get-ExcelStatus
            if (-not (Get-DateiVorlage)) {
                $sbExcel.Text = 'Excel: keine Datei gew' + [char]0x00E4 + 'hlt'
                $sbExcel.ForeColor = [System.Drawing.Color]::DarkRed
                $sbExcel.ToolTipText = 'Rechtsklick auf das Uhr-Symbol -> Einstellungen -> Excel-Datei ausw' + [char]0x00E4 + 'hlen.'
            } elseif (-not $es) {
                $sbExcel.Text = 'Excel: -'
                $sbExcel.ForeColor = $grau
                $sbExcel.ToolTipText = 'Noch nicht in die Excel-Datei geschrieben.'
            } elseif ($es.Status -eq 'ok') {
                $sbExcel.Text = 'Excel: ok'
                $sbExcel.ForeColor = $gruen
                $sbExcel.ToolTipText = ('Zuletzt erfolgreich geschrieben: ' + ([datetime]::Parse([string]$es.Geprueft)).ToString('dd.MM. HH:mm') + "`r`n" + (Get-DateiFuerJahr (Get-Date).Year))
            } else {
                $seitE = ''
                try { $seitE = ' seit ' + ([datetime]::Parse([string]$es.Seit)).ToString('HH:mm') } catch { }
                $sbExcel.Text = "Excel: $($es.Status)$seitE"
                $sbExcel.ForeColor = [System.Drawing.Color]::DarkRed
                $sbExcel.ToolTipText = ("Grund: {0}`r`nDeine Zeiten sind gespeichert und werden nachgetragen.`r`nLetzter Versuch: {1}" -f $es.Grund, ([datetime]::Parse([string]$es.Geprueft)).ToString('HH:mm'))
            }

            # --- Handy: letzter Kontakt ueber WLAN (dieser Prozess) oder Bluetooth (Hintergrundprozess)
            $kontakt = $script:HandyKontakt; $weg = 'WLAN'
            if ($btKontakt -and (-not $kontakt -or $btKontakt -gt $kontakt)) { $kontakt = $btKontakt; $weg = 'Bluetooth' }
            $uebernommen = $script:HandyUebernommen
            if ($btK -and $btK.Uebernommen) {
                try {
                    $btU = [datetime]::Parse([string]$btK.Uebernommen)
                    if ($btU.Date -eq (Get-Date).Date -and (-not $uebernommen -or $weg -eq 'Bluetooth')) {
                        $uebernommen = ('{0} Tag(e) ' + [char]0x00FC + 'bernommen {1}') -f [int]$btK.UebernommenTage, $btU.ToString('HH:mm')
                    }
                } catch { }
            }
            $feS = Get-FensterEinst
            if ($feS.HandyCode -notmatch '^\d{6}$') {
                $sbHandy.Text = 'Handy: nicht gekoppelt'
                $sbHandy.ForeColor = $grau
            } elseif ($script:AutoCodeFalsch) {
                $sbHandy.Text = 'Handy: Code passt nicht'
                $sbHandy.ForeColor = [System.Drawing.Color]::DarkRed
            } elseif (-not $kontakt) {
                $sbHandy.Text = 'Handy: noch kein Abgleich'
                $sbHandy.ForeColor = $grau
            } else {
                $grenze = if ($weg -eq 'Bluetooth') { 150 } else { 45 }
                $tag = if ($kontakt.Date -eq (Get-Date).Date) { $kontakt.ToString('HH:mm') } else { $kontakt.ToString('dd.MM. HH:mm') }
                if (((Get-Date) - $kontakt).TotalSeconds -lt $grenze) {
                    $sbHandy.Text = "Handy: abgeglichen $tag"
                    $sbHandy.ForeColor = $gruen
                } else {
                    $sbHandy.Text = "Handy: zuletzt $tag"
                    $sbHandy.ForeColor = $grau
                }
            }
            $sbHandy.ToolTipText = 'Die Zeiten werden automatisch abgeholt, solange die App auf dem Handy offen ist.' +
                $(if ($kontakt) { "`r`nLetzter Abgleich: " + $kontakt.ToString('dd.MM. HH:mm') + ' per ' + $weg } else { '' }) +
                $(if ($uebernommen) { "`r`nZuletzt: " + $uebernommen } else { '' }) +
                $(if (Test-BluetoothUebertragung) { "`r`n" + $btTipp } else { '' })
        }

        $f.Controls.AddRange($elemente.ToArray())
        $f.Controls.Add($lblOffen)
        $f.Controls.Add($statusLeiste)
        # Klick ins Fenster haelt das automatische Schliessen an
        foreach ($c in @($f) + $elemente.ToArray()) { $c.Add_MouseDown({ & $stoppen }) }

        $brauchtBeginn = {
            $h = (Get-Date).Date
            $wochenende = ($h.DayOfWeek -eq 'Saturday' -or $h.DayOfWeek -eq 'Sunday')
            (-not (Test-BeginnErfasst $h)) -and -not ($Einst.WochenendeUeberspringen -and $wochenende)
        }
        $zeigen = {
            & $aktualisiere
            & $pruefeOffen
            # Reihenfolge wichtig: erst anzeigen, dann aus dem minimierten Zustand holen,
            # dann Groesse und Position setzen - sonst bleibt nur die kleine Titelleiste uebrig.
            $f.Show()
            if ($f.WindowState -ne [System.Windows.Forms.FormWindowState]::Normal) { $f.WindowState = [System.Windows.Forms.FormWindowState]::Normal }
            $f.ClientSize = $script:Fenstergroesse
            $bereich = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
            $f.Location = New-Object System.Drawing.Point(($bereich.Right - $f.Width - 12), ($bereich.Top + 12))
            $f.BringToFront()
            $f.Activate()
            if ((Get-FensterEinst).AutomatischSchliessen) { $script:Rest = $sekunden; $timer.Start() }
        }
        $verstecken = {
            & $stoppen
            $f.Hide()
            if (-not $script:HinweisGezeigt) {
                $script:HinweisGezeigt = $true
                $tray.ShowBalloonTip(4000, 'Stundennachweis',
                    ('L' + [char]0x00E4 + 'uft im Hintergrund weiter. Klick auf das Symbol ' + [char]0x00F6 + 'ffnet das Fenster wieder.'), 'Info')
            }
        }

        # Minimieren und X schicken das Fenster in den Hintergrund (Infobereich)
        $f.Add_Resize({
            if ($f.WindowState -eq [System.Windows.Forms.FormWindowState]::Minimized) {
                & $verstecken
                # Fuer das naechste Oeffnen gleich wieder auf normale Groesse stellen
                $f.WindowState = [System.Windows.Forms.FormWindowState]::Normal
            }
        })
        $f.Add_FormClosing({
            if ($_.CloseReason -eq 'UserClosing' -and -not $script:Beenden) { $_.Cancel = $true; & $verstecken }
        })
        # ---------------- Fenster "Vom Handy uebernehmen"
        $ue = [char]0x00FC; $oe = [char]0x00F6; $ae = [char]0x00E4
        $hf = New-Object System.Windows.Forms.Form
        $hf.Text = "Vom Handy ${ue}bernehmen"
        $hf.FormBorderStyle = 'FixedDialog'
        $hf.MaximizeBox = $false; $hf.MinimizeBox = $true
        $hf.StartPosition = 'CenterScreen'
        $hf.Font = New-Object System.Drawing.Font('Segoe UI', 10)
        $hf.ClientSize = New-Object System.Drawing.Size(470, 416)
        $hf.Icon = $symbol
        $hf.TopMost = $true

        $hInfo = New-Object System.Windows.Forms.Label
        $hInfo.Location = New-Object System.Drawing.Point(12, 10)
        $hInfo.Size = New-Object System.Drawing.Size(446, 62)
        $grossUe = [char]0x00DC
        $hInfo.Text = "Die ${grossUe}bertragung l${ae}uft automatisch, sobald die App auf dem Handy offen ist " +
                      "und das Handy mit dem Hotspot des PCs (oder demselben WLAN) verbunden ist.`r`n" +
                      "Nur beim ersten Mal: Code aus der App eintragen und `"${grossUe}bernehmen`" klicken."

        $hHotspotTitel = New-Object System.Windows.Forms.Label
        $hHotspotTitel.Text = 'Hotspot am PC:'
        $hHotspotTitel.Location = New-Object System.Drawing.Point(12, 84)
        $hHotspotTitel.AutoSize = $true
        $hAn = New-Object System.Windows.Forms.Button
        $hAn.Text = 'Einschalten'
        $hAn.Location = New-Object System.Drawing.Point(120, 79)
        $hAn.Size = New-Object System.Drawing.Size(100, 30)
        $hAus = New-Object System.Windows.Forms.Button
        $hAus.Text = 'Ausschalten'
        $hAus.Location = New-Object System.Drawing.Point(226, 79)
        $hAus.Size = New-Object System.Drawing.Size(100, 30)
        $hEinst = New-Object System.Windows.Forms.Button
        $hEinst.Text = 'Einstellungen'
        $hEinst.Location = New-Object System.Drawing.Point(332, 79)
        $hEinst.Size = New-Object System.Drawing.Size(126, 30)
        $hHotspot = New-Object System.Windows.Forms.Label
        $hHotspot.Location = New-Object System.Drawing.Point(12, 116)
        $hHotspot.Size = New-Object System.Drawing.Size(446, 44)
        $hHotspot.ForeColor = [System.Drawing.SystemColors]::GrayText

        $hCodeL = New-Object System.Windows.Forms.Label
        $hCodeL.Text = 'Code aus der App:'
        $hCodeL.Location = New-Object System.Drawing.Point(12, 171)
        $hCodeL.AutoSize = $true
        $hCode = New-Object System.Windows.Forms.TextBox
        $hCode.Location = New-Object System.Drawing.Point(180, 168)
        $hCode.Width = 100
        $hCode.MaxLength = 6
        $hCodeSpeichern = New-Object System.Windows.Forms.Button
        $hCodeSpeichern.Text = 'Code speichern'
        $hCodeSpeichern.Location = New-Object System.Drawing.Point(290, 166)
        $hCodeSpeichern.Size = New-Object System.Drawing.Size(130, 26)
        $hCodeSpeichern.Add_Click({
            $c = $hCode.Text.Trim()
            if ($c -notmatch '^\d{6}$') {
                $hStatus.ForeColor = [System.Drawing.Color]::DarkRed
                $hStatus.Text = 'Bitte den 6-stelligen Code aus der App eintragen.'
                $hCode.Focus(); return
            }
            $feC = Get-FensterEinst; $feC.HandyCode = $c; Save-FensterEinst $feC
            $script:AutoCodeFalsch = $false
            $hStatus.ForeColor = [System.Drawing.Color]::DarkGreen
            $hStatus.Text = 'Code gespeichert. Die ' + [char]0x00DC + 'bertragung (WLAN oder Bluetooth) l' + [char]0x00E4 + 'uft automatisch, sobald die App offen ist.'
        })
        $hIpL = New-Object System.Windows.Forms.Label
        $hIpL.Text = 'Adresse (nur falls n' + $oe + 'tig):'
        $hIpL.Location = New-Object System.Drawing.Point(12, 205)
        $hIpL.AutoSize = $true
        $hIp = New-Object System.Windows.Forms.TextBox
        $hIp.Location = New-Object System.Drawing.Point(180, 202)
        $hIp.Width = 140
        $tip.SetToolTip($hIp, 'Die Adresse steht in der App unter Uebertragen. Meist findet der PC das Handy auch ohne.')

        $hHol = New-Object System.Windows.Forms.Button
        $hHol.Text = ([char]0x00DC + 'bernehmen')
        $hHol.Location = New-Object System.Drawing.Point(12, 240)
        $hHol.Size = New-Object System.Drawing.Size(140, 34)
        $hHol.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
        $hZu = New-Object System.Windows.Forms.Button
        $hZu.Text = 'Schlie' + [char]0x00DF + 'en'
        $hZu.Location = New-Object System.Drawing.Point(358, 240)
        $hZu.Size = New-Object System.Drawing.Size(100, 34)
        $hHotspotAus = New-Object System.Windows.Forms.CheckBox
        $hHotspotAus.Text = 'Hotspot danach ausschalten'
        $hHotspotAus.Location = New-Object System.Drawing.Point(160, 247)
        $hHotspotAus.AutoSize = $true
        $hHotspotAus.Checked = $true
        $hHotspotAus.Visible = $false

        $hStatus = New-Object System.Windows.Forms.Label
        $hStatus.Location = New-Object System.Drawing.Point(12, 286)
        $hStatus.Size = New-Object System.Drawing.Size(446, 120)

        $hBtTest = New-Object System.Windows.Forms.Button
        $hBtTest.Text = 'Bluetooth testen ...'
        $hBtTest.Location = New-Object System.Drawing.Point(120, 79)
        $hBtTest.Size = New-Object System.Drawing.Size(206, 30)
        $hBtTest.Visible = $false

        $hf.Controls.AddRange(@($hInfo, $hHotspotTitel, $hAn, $hAus, $hBtTest, $hEinst, $hHotspot, $hCodeL, $hCode, $hCodeSpeichern, $hIpL, $hIp, $hHol, $hZu, $hHotspotAus, $hStatus))
        # Ausgangslage merken: Der Hinweistext oben aendert sich je nach Verbindung (WLAN/Bluetooth),
        # alles darunter wird dann passend verschoben.
        foreach ($c in $hf.Controls) { $c.Tag = $c.Top }
        $hInfoBasis = $hInfo.Height
        $hHoeheBasis = $hf.ClientSize.Height
        $hLayout = {
            $noetig = $hInfo.GetPreferredSize((New-Object System.Drawing.Size($hInfo.Width, 0))).Height + 6
            $versch = $noetig - $hInfoBasis
            $hInfo.Height = $noetig
            foreach ($c in $hf.Controls) { if ($c -ne $hInfo) { $c.Top = [int]$c.Tag + $versch } }
            $hf.ClientSize = New-Object System.Drawing.Size($hf.ClientSize.Width, ($hHoeheBasis + $versch))
        }
        & $hLayout
        $hf.AcceptButton = $hHol

        # Fensterinhalt passend zur eingestellten Verbindung (Nur WLAN / Nur Bluetooth / beides)
        $hModus = {
            $verbH = Get-Verbindung
            $gUe = [char]0x00DC
            $nurErst = "`r`nNur beim ersten Mal: Code aus der App eintragen und `"${gUe}bernehmen`" klicken."
            if ($verbH -eq 'BT') {
                $hInfo.Text = "Die ${gUe}bertragung l${ae}uft automatisch per Bluetooth, sobald die App auf dem Handy offen ist " +
                              "(Handy und PC einmal in Windows gekoppelt)." + $nurErst
                $hHotspotTitel.Text = 'Bluetooth:'
                $hAn.Visible = $false; $hAus.Visible = $false; $hHotspotAus.Visible = $false
                $hBtTest.Visible = $true
                $hIpL.Visible = $false; $hIp.Visible = $false
                $btK = Get-BtKontakt
                $kText = ''
                if ($btK -and $btK.Zeit) { try { $kText = 'Zuletzt abgeglichen: ' + ([datetime]::Parse([string]$btK.Zeit)).ToString('dd.MM. HH:mm') } catch { } }
                $st = Get-BtStatusText
                if ($st -like 'verbunden*' -and $kText) {
                    $hHotspot.ForeColor = [System.Drawing.Color]::DarkGreen
                    $hHotspot.Text = 'Bluetooth ist bereit. ' + $kText
                } else {
                    $hHotspot.ForeColor = [System.Drawing.SystemColors]::GrayText
                    $hHotspot.Text = $(if ($kText) { $kText + "`r`n" } else { '' }) + 'Letzte Meldung: ' + $st
                }
            } else {
                $wie = if ($verbH -eq 'WLAN') { 'mit dem Hotspot des PCs (oder demselben WLAN) verbunden ist' } else { 'mit dem Hotspot des PCs (oder demselben WLAN) verbunden ist - oder per Bluetooth' }
                $hInfo.Text = "Die ${gUe}bertragung l${ae}uft automatisch, sobald die App auf dem Handy offen ist und das Handy $wie." + $nurErst
                $hHotspotTitel.Text = 'Hotspot am PC:'
                $hAn.Visible = $true; $hAus.Visible = $true
                $hBtTest.Visible = $false
                $hIpL.Visible = $true; $hIp.Visible = $true
            }
            & $hLayout
        }

        # Abholung per Bluetooth laeuft im Hintergrund - der Timer wartet auf das Ergebnis
        $hBtTimer = New-Object System.Windows.Forms.Timer
        $hBtTimer.Interval = 1000
        $hStarteBt = {
            param([string]$Vorher)
            $script:HBtStart = Get-Date
            Start-Hintergrund 'BluetoothJetzt'
            $script:HBtVorher = $Vorher
            $hStatus.ForeColor = [System.Drawing.SystemColors]::ControlText
            $hStatus.Text = $Vorher + 'Verbinde per Bluetooth mit dem Handy ...'
            $hHol.Enabled = $false
            $hBtTimer.Start()
        }
        $hBtTimer.Add_Tick({
            $sek = [int]((Get-Date) - $script:HBtStart).TotalSeconds
            $erg = Get-BtErgebnis
            $neuErg = $false
            if ($erg -and $erg.Zeit) { try { $neuErg = ([datetime]::Parse([string]$erg.Zeit) -ge $script:HBtStart.AddSeconds(-1)) } catch { } }
            if (-not $neuErg) {
                if ($sek -lt 100) { $hStatus.Text = $script:HBtVorher + "Verbinde per Bluetooth mit dem Handy ... ($sek s)"; return }
                $hBtTimer.Stop(); $hHol.Enabled = $true
                $hStatus.ForeColor = [System.Drawing.Color]::DarkRed
                $hStatus.Text = "Keine Antwort per Bluetooth.`r`n- Ist die App auf dem Handy offen (im Vordergrund)?`r`n- Details: Button `"Bluetooth testen ...`""
                return
            }
            $hBtTimer.Stop(); $hHol.Enabled = $true
            $tageB = @($erg.Tage | Where-Object { $_ })
            switch ([string]$erg.Ergebnis) {
                'ok' {
                    $script:AutoCodeFalsch = $false
                    $script:HandyKontakt = Get-Date
                    & $aktualisiere
                    & $zeigeStatus
                    $hStatus.ForeColor = [System.Drawing.Color]::DarkGreen
                    if ($tageB.Count -eq 0) {
                        $hStatus.Text = 'Fertig (Bluetooth) - auf dem Handy waren keine neuen Tage.'
                    } else {
                        $script:HandyUebernommen = ('{0} Tag(e) ' + [char]0x00FC + 'bernommen {1}') -f $tageB.Count, (Get-Date).ToString('HH:mm')
                        $hStatus.Text = ("Fertig (Bluetooth) - " + $tageB.Count + " Tag(e) ${ue}bernommen:`r`n" + (Format-HandyTage $tageB)) + "`r`nSie werden jetzt in die Excel-Datei eingetragen." + "`r`nAb jetzt passiert das automatisch, sobald die App offen ist."
                    }
                    & $hModus
                }
                'code' {
                    $hStatus.ForeColor = [System.Drawing.Color]::DarkRed
                    $hStatus.Text = 'Der Code stimmt nicht. Bitte den Code aus der App pr' + [char]0x00FC + 'fen.'
                }
                'nichtgefunden' {
                    $hStatus.ForeColor = [System.Drawing.Color]::DarkRed
                    $hStatus.Text = "Handy per Bluetooth nicht gefunden.`r`n- Ist die App auf dem Handy offen (im Vordergrund)?`r`n- Ist Bluetooth am Handy an und das Handy mit dem PC gekoppelt?`r`n- Details: Button `"Bluetooth testen ...`""
                }
                default {
                    $hStatus.ForeColor = [System.Drawing.Color]::DarkRed
                    $hStatus.Text = "Per Bluetooth hat es nicht geklappt:`r`n" + [string]$erg.Text + "`r`nIst die App auf dem Handy offen (im Vordergrund)?"
                }
            }
        })
        $hBtTest.Add_Click({
            Start-Hintergrund 'BluetoothTest'
            $hStatus.ForeColor = [System.Drawing.SystemColors]::ControlText
            $hStatus.Text = 'Bluetooth-Test l' + [char]0x00E4 + 'uft (bis zu 1 Minute). App auf dem Handy offen lassen - das Ergebnis ' + [char]0x00F6 + 'ffnet sich im Editor.'
        })

        $hAn.Add_Click({
            $hHotspot.ForeColor = [System.Drawing.SystemColors]::GrayText
            $hHotspot.Text = 'Schalte den Hotspot ein ...'
            [System.Windows.Forms.Application]::DoEvents()
            try {
                $hs = Start-PcHotspot
                $hHotspot.ForeColor = [System.Drawing.Color]::DarkGreen
                $hHotspot.Text = "Hotspot ist an.  WLAN-Name: $($hs.Ssid)`r`nPasswort: $($hs.Passwort)   - mit dem Handy verbinden."
                $hHotspotAus.Visible = [bool]$script:HotspotVonUns
                Write-Protokoll "PC-Hotspot eingeschaltet ($($hs.Ssid))."
            } catch {
                $hHotspot.ForeColor = [System.Drawing.Color]::DarkRed
                $hHotspot.Text = "Hat nicht geklappt: $($_.Exception.Message)`r`nTipp: Mit 'Einstellungen' den mobilen Hotspot von Hand einschalten."
                Write-Protokoll "PC-Hotspot: $($_.Exception.Message)"
            }
        })
        $hAus.Add_Click({
            try { Stop-PcHotspot; $hHotspot.ForeColor = [System.Drawing.SystemColors]::GrayText; $hHotspot.Text = 'Hotspot ist aus.'; $hHotspotAus.Visible = $false }
            catch { $hHotspot.ForeColor = [System.Drawing.Color]::DarkRed; $hHotspot.Text = "Ausschalten hat nicht geklappt: $($_.Exception.Message)" }
        })
        $hEinst.Add_Click({
            $ziel = if ((Get-Verbindung) -eq 'BT') { 'ms-settings:bluetooth' } else { 'ms-settings:network-mobilehotspot' }
            try { Start-Process $ziel } catch { }
        })

        $hHol.Add_Click({
            $code = $hCode.Text.Trim()
            if ($code -notmatch '^\d{6}$') {
                $hStatus.ForeColor = [System.Drawing.Color]::DarkRed
                $hStatus.Text = 'Bitte den 6-stelligen Code aus der App eintragen (steht unter "' + [char]0x00DC + 'bertragen").'
                $hCode.Focus(); return
            }
            # Code merken - die Bluetooth-Abholung im Hintergrund liest ihn aus den Einstellungen
            $feH = Get-FensterEinst
            if ($feH.HandyCode -ne $code) { $feH.HandyCode = $code; Save-FensterEinst $feH }
            $verbH = Get-Verbindung
            if ($verbH -eq 'BT') { & $hStarteBt ''; return }
            $hStatus.ForeColor = [System.Drawing.SystemColors]::ControlText
            $hStatus.Text = 'Suche das Handy im WLAN ...'
            $hHol.Enabled = $false
            [System.Windows.Forms.Application]::DoEvents()
            try {
                $ip = Find-HandyAdresse @($hIp.Text, $feH.HandyIp)
                if (-not $ip -and $verbH -ne 'WLAN') {
                    # WLAN und Bluetooth eingestellt: im WLAN nicht gefunden - jetzt per Bluetooth
                    & $hStarteBt ("Im WLAN nicht gefunden.`r`n")
                    return
                }
                if (-not $ip) {
                    $hStatus.ForeColor = [System.Drawing.Color]::DarkRed
                    $hStatus.Text = "Handy im WLAN nicht gefunden.`r`n- Ist die App auf dem Handy offen?`r`n- Sind Handy und PC im selben Netz / Hotspot?`r`n- Notfalls die Adresse aus der App oben eintragen."
                    return
                }
                $hStatus.Text = "Handy gefunden ($ip). Hole die Daten ..."
                [System.Windows.Forms.Application]::DoEvents()
                try { $neu = @(Invoke-HandyAbholung $ip $code); $script:HandyKontakt = Get-Date; if ($neu.Count -gt 0) { $script:HandyUebernommen = ('{0} Tag(e) ' + [char]0x00FC + 'bernommen {1}') -f $neu.Count, (Get-Date).ToString('HH:mm') } }
                catch {
                    if ("$($_.Exception.Message)" -eq 'CODE' -or "$_" -eq 'CODE') {
                        $hStatus.ForeColor = [System.Drawing.Color]::DarkRed
                        $hStatus.Text = 'Der Code stimmt nicht. Bitte den Code aus der App pruefen.'
                        return
                    }
                    throw
                }
                $script:AutoCodeFalsch = $false
                & $aktualisiere   # Zeiten, Projekte, Name/Personalnummer vom Handy im Hauptfenster anzeigen
                $hStatus.ForeColor = [System.Drawing.Color]::DarkGreen
                if ($neu.Count -eq 0) {
                    $hStatus.Text = 'Fertig - auf dem Handy waren keine neuen Tage.'
                } else {
                    $hStatus.Text = ("Fertig - " + $neu.Count + " Tag(e) ${ue}bernommen:`r`n" + (Format-HandyTage $neu)) + "`r`nSie werden jetzt in die Excel-Datei eingetragen (sonst sp${ae}ter automatisch)." + "`r`nAb jetzt passiert das automatisch, sobald die App offen ist."
                    Start-Hintergrundsync
                    Register-HotspotAus
                    $script:LetzterVersuch = Get-Date
                    & $aktualisiere
                }
                if ($hHotspotAus.Visible -and $hHotspotAus.Checked -and $script:HotspotVonUns) {
                    try { Stop-PcHotspot; $hHotspot.Text = 'Hotspot wieder ausgeschaltet.'; $hHotspotAus.Visible = $false } catch { }
                }
            } catch {
                $hStatus.ForeColor = [System.Drawing.Color]::DarkRed
                $hStatus.Text = "Fehler: $($_.Exception.Message)"
                Write-Protokoll "Handy-Uebernahme: $($_.Exception.Message)"
            } finally {
                if (-not $hBtTimer.Enabled) { $hHol.Enabled = $true }
            }
        })
        $hZu.Add_Click({ $hf.Hide() })
        $hf.Add_FormClosing({
            if ($_.CloseReason -eq 'UserClosing' -and -not $script:Beenden) { $_.Cancel = $true; $hf.Hide() }
        })
        $zeigeHandy = {
            $feH = Get-FensterEinst
            if (-not $hCode.Text) { $hCode.Text = $feH.HandyCode }
            if (-not $hBtTimer.Enabled) { $hStatus.Text = '' }
            & $hModus
            $hsInfo = Get-HotspotInfo
            if ((Get-Verbindung) -ne 'BT' -and $hsInfo -and $hsInfo.Ssid -and $hsInfo.Status -ne 'fehler') {
                $hHotspot.ForeColor = [System.Drawing.Color]::DarkGreen
                $hHotspot.Text = "Hotspot ist an.  WLAN-Name: $($hsInfo.Ssid)`r`nPasswort: $($hsInfo.Passwort)   - mit dem Handy verbinden."
            }
            $hf.Show(); $hf.WindowState = 'Normal'; $hf.BringToFront(); $hf.Activate()
            if (-not $hCode.Text) { $hCode.Focus() } else { $hHol.Focus() }
        }

        # ---------------- Fenster "Einstellungen"
        $ef = New-Object System.Windows.Forms.Form
        $ef.Text = 'Einstellungen'
        $ef.FormBorderStyle = 'FixedDialog'
        $ef.MaximizeBox = $false; $ef.MinimizeBox = $false
        $ef.StartPosition = 'CenterScreen'
        $ef.Font = New-Object System.Drawing.Font('Segoe UI', 10)
        $ef.ClientSize = New-Object System.Drawing.Size(560, 610)
        $ef.Icon = $symbol
        $ef.TopMost = $true

        $eTitel = New-Object System.Windows.Forms.Label
        $eTitel.Text = 'Excel-Datei (Stundennachweis), mit der das Programm arbeitet:'
        $eTitel.Location = New-Object System.Drawing.Point(12, 14)
        $eTitel.AutoSize = $true
        $ePfad = New-Object System.Windows.Forms.TextBox
        $ePfad.Location = New-Object System.Drawing.Point(12, 40)
        $ePfad.Width = 420
        $eSuchen = New-Object System.Windows.Forms.Button
        $eSuchen.Text = 'Durchsuchen ...'
        $eSuchen.Location = New-Object System.Drawing.Point(440, 38)
        $eSuchen.Size = New-Object System.Drawing.Size(108, 30)
        $eJahr = New-Object System.Windows.Forms.CheckBox
        $eJahr.Text = 'Jahreszahl im Pfad automatisch anpassen (im neuen Jahr die neue Datei)'
        $eJahr.Location = New-Object System.Drawing.Point(12, 76)
        $eJahr.AutoSize = $true
        # Mehrzeiliges, nur-lesbares Feld mit Bildlaufleiste - laenger Text wird nicht abgeschnitten
        $eErgebnis = New-Object System.Windows.Forms.TextBox
        $eErgebnis.Location = New-Object System.Drawing.Point(12, 108)
        $eErgebnis.Size = New-Object System.Drawing.Size(536, 82)
        $eErgebnis.Multiline = $true
        $eErgebnis.ReadOnly = $true
        $eErgebnis.WordWrap = $true
        $eErgebnis.ScrollBars = 'Vertical'
        $eErgebnis.BorderStyle = 'None'
        $eErgebnis.BackColor = [System.Drawing.SystemColors]::Control
        $eErgebnis.TabStop = $false
        $ePruefen = New-Object System.Windows.Forms.Button
        $ePruefen.Text = 'Pr' + [char]0x00FC + 'fen'
        $ePruefen.Location = New-Object System.Drawing.Point(12, 194)
        $ePruefen.Size = New-Object System.Drawing.Size(100, 32)
        $eSpeichern = New-Object System.Windows.Forms.Button
        $eSpeichern.Text = 'Speichern'
        $eSpeichern.Location = New-Object System.Drawing.Point(342, 566)
        $eSpeichern.Size = New-Object System.Drawing.Size(100, 32)
        $eSpeichern.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
        $eAbbrechen = New-Object System.Windows.Forms.Button
        $eAbbrechen.Text = 'Abbrechen'
        $eAbbrechen.Location = New-Object System.Drawing.Point(448, 566)
        $eAbbrechen.Size = New-Object System.Drawing.Size(100, 32)
        # Update aus GitHub
        $eLinie = New-Object System.Windows.Forms.Label
        $eLinie.BorderStyle = 'Fixed3D'
        $eLinie.Location = New-Object System.Drawing.Point(12, 490)
        $eLinie.Size = New-Object System.Drawing.Size(536, 2)
        $eAuto = New-Object System.Windows.Forms.CheckBox
        $eAuto.Text = 'Beim Start automatisch aktualisieren'
        $eAuto.Location = New-Object System.Drawing.Point(12, 502)
        $eAuto.AutoSize = $true
        $eUpdate = New-Object System.Windows.Forms.Button
        $eUpdate.Text = 'Jetzt nach Update suchen'
        $eUpdate.Location = New-Object System.Drawing.Point(12, 566)
        $eUpdate.Size = New-Object System.Drawing.Size(190, 32)
        $eVersion = New-Object System.Windows.Forms.Label
        $eVersion.Location = New-Object System.Drawing.Point(12, 532)
        $eVersion.Size = New-Object System.Drawing.Size(536, 22)
        $eVersion.ForeColor = [System.Drawing.SystemColors]::GrayText
        $zeigeVersion = {
            $us = Get-UpdateStatus
            $t = 'Installierte Version: ' + (Get-LokaleVersion)
            if ($us) { $t += '  -  ' + $us.Text + ' (' + ([datetime]::Parse([string]$us.Zeit)).ToString('dd.MM. HH:mm') + ')' }
            $eVersion.Text = $t
        }
        $speichereUpdateEinst = {
            $e3 = Get-FensterEinst
            $e3.AutoUpdate = $eAuto.Checked
            Save-FensterEinst $e3
        }
        $eUpdate.Add_Click({
            & $speichereUpdateEinst
            $eVersion.Text = 'Suche nach Update ... (bei einer neuen Version startet das Programm danach neu)'
            Start-Hintergrund 'Update'
            $script:UpdateAnzeigeBis = (Get-Date).AddSeconds(60)
        })
        # Weitere Einstellungen (frueher in einstellungen.json)
        $eLinie2 = New-Object System.Windows.Forms.Label
        $eLinie2.BorderStyle = 'Fixed3D'
        $eLinie2.Location = New-Object System.Drawing.Point(12, 236)
        $eLinie2.Size = New-Object System.Drawing.Size(536, 2)
        function New-EinstLabel([string]$Text, [int]$X, [int]$Y) {
            $l = New-Object System.Windows.Forms.Label
            $l.Text = $Text; $l.Location = New-Object System.Drawing.Point($X, ($Y + 3)); $l.AutoSize = $true
            return $l
        }
        function New-EinstFeld([int]$X, [int]$Y, [int]$Breite) {
            $t = New-Object System.Windows.Forms.TextBox
            $t.Location = New-Object System.Drawing.Point($X, $Y); $t.Width = $Breite; $t.TextAlign = 'Center'
            return $t
        }
        function New-EinstHaken([string]$Text, [int]$X, [int]$Y) {
            $c = New-Object System.Windows.Forms.CheckBox
            $c.Text = $Text; $c.Location = New-Object System.Drawing.Point($X, $Y); $c.AutoSize = $true
            return $c
        }
        $oLPause   = New-EinstLabel ('Pause ' + [char]0x00FC + 'ber 6 Std.:') 12 248
        $oPause    = New-EinstFeld 150 248 60
        $oLPause6  = New-EinstLabel 'bis 6 Std.:' 290 248
        $oPause6   = New-EinstFeld 380 248 60
        $oProjekt  = New-EinstHaken 'Projektstunden eintragen' 12 282
        $oHotspot  = New-EinstHaken 'Hotspot beim Start einschalten' 290 282
        $oWoche    = New-EinstHaken ('Wochenenden ' + [char]0x00FC + 'berspringen') 12 308
        $oFeier    = New-EinstHaken ('Feier-/Br' + [char]0x00FC + 'ckentage ' + [char]0x00FC + 'berspringen') 290 308
        $oLWarn    = New-EinstLabel 'Warnung bei gesperrter Excel-Datei nach' 12 338
        $oWarn     = New-EinstFeld 300 338 50
        $oLWarn2   = New-EinstLabel 'Minuten' 356 338
        $oAutoZu   = New-EinstHaken ('Fenster automatisch schlie' + [char]0x00DF + 'en nach') 12 368
        $oSek      = New-EinstFeld 300 368 50
        $oLSek2    = New-EinstLabel 'Sekunden' 356 368
        $oHotAus   = New-EinstHaken ('Hotspot nach ' + [char]0x00DC + 'bertragung ausschalten') 12 398
        $oFensterStart = New-EinstHaken 'Fenster beim Anmelden anzeigen' 300 398
        $oLHotMin  = New-EinstLabel ('Verz' + [char]0x00F6 + 'gerung') 12 428
        $oHotMin   = New-EinstFeld 300 428 50
        $oLHotMin2 = New-EinstLabel 'Minuten' 356 428
        $oLVerb    = New-EinstLabel 'Verbindung zum Handy:' 12 460
        $oVerb     = New-Object System.Windows.Forms.ComboBox
        $oVerb.DropDownStyle = 'DropDownList'
        $oVerb.Location = New-Object System.Drawing.Point(190, 457)
        $oVerb.Width = 230
        [void]$oVerb.Items.AddRange(@('Nur WLAN', 'Nur Bluetooth', 'WLAN und Bluetooth'))
        $optionen = @($eLinie2, $oLPause, $oPause, $oLPause6, $oPause6, $oProjekt, $oHotspot, $oWoche, $oFeier, $oLWarn, $oWarn, $oLWarn2, $oAutoZu, $oSek, $oLSek2, $oHotAus, $oFensterStart, $oLHotMin, $oHotMin, $oLHotMin2, $oLVerb, $oVerb)

        $ladeOptionen = {
            $o = Get-Einstellungen
            $oPause.Text = [string]$o.Pause; $oPause6.Text = [string]$o.PauseBisSechsStunden
            $oProjekt.Checked = [bool]$o.ProjektstundenEintragen; $oHotspot.Checked = [bool]$o.HotspotBeimStart
            $oWoche.Checked = [bool]$o.WochenendeUeberspringen; $oFeier.Checked = [bool]$o.FeiertageUeberspringen
            $oWarn.Text = [string]$o.ExcelWarnungNachMinuten; $oSek.Text = [string]$o.FensterSekunden
            $oAutoZu.Checked = [bool](Get-FensterEinst).AutomatischSchliessen
            $oFensterStart.Checked = [bool]$o.FensterBeimStart
            $oHotAus.Checked = [bool]$o.HotspotAusNachUebertragung; $oHotMin.Text = [string]$o.HotspotAusVerzoegerungMinuten
            $v = if ($o.PSObject.Properties['Verbindung'] -and $o.Verbindung) { [string]$o.Verbindung } else { 'BEIDES' }
            $oVerb.SelectedIndex = @{ 'WLAN' = 0; 'BT' = 1; 'BEIDES' = 2 }[$v]
            if ($oVerb.SelectedIndex -lt 0) { $oVerb.SelectedIndex = 2 }
            foreach ($t in $oPause, $oPause6, $oWarn, $oSek, $oHotMin) { $t.BackColor = [System.Drawing.SystemColors]::Window }
        }
        # Liefert $true, wenn alles gueltig war und gespeichert wurde
        $speichereOptionen = {
            $ok = $true
            foreach ($t in $oPause, $oPause6) {
                try { [void](ConvertTo-Zeitspanne $t.Text); $t.BackColor = [System.Drawing.SystemColors]::Window } catch { $t.BackColor = [System.Drawing.Color]::MistyRose; $ok = $false }
            }
            foreach ($t in $oWarn, $oSek, $oHotMin) {
                if ($t.Text.Trim() -match '^\d{1,4}$' -and [int]$t.Text.Trim() -gt 0) { $t.BackColor = [System.Drawing.SystemColors]::Window } else { $t.BackColor = [System.Drawing.Color]::MistyRose; $ok = $false }
            }
            if (-not $ok) { return $false }
            $e4 = Get-FensterEinst
            $e4.Optionen['Pause'] = Format-Zeit (ConvertTo-Zeitspanne $oPause.Text)
            $e4.Optionen['PauseBisSechsStunden'] = Format-Zeit (ConvertTo-Zeitspanne $oPause6.Text)
            $e4.Optionen['ProjektstundenEintragen'] = $oProjekt.Checked
            $e4.Optionen['HotspotBeimStart'] = $oHotspot.Checked
            $e4.Optionen['WochenendeUeberspringen'] = $oWoche.Checked
            $e4.Optionen['FeiertageUeberspringen'] = $oFeier.Checked
            $e4.Optionen['ExcelWarnungNachMinuten'] = [int]$oWarn.Text.Trim()
            $e4.Optionen['FensterSekunden'] = [int]$oSek.Text.Trim()
            $e4.Optionen['FensterBeimStart'] = $oFensterStart.Checked
            $e4.AutomatischSchliessen = $oAutoZu.Checked
            $e4.Optionen['HotspotAusNachUebertragung'] = $oHotAus.Checked
            $e4.Optionen['HotspotAusVerzoegerungMinuten'] = [int]$oHotMin.Text.Trim()
            $e4.Optionen['Verbindung'] = @('WLAN', 'BT', 'BEIDES')[[math]::Max(0, $oVerb.SelectedIndex)]
            Save-FensterEinst $e4
            $script:Einst = Get-Einstellungen
            return $true
        }

        $eDeinst = New-Object System.Windows.Forms.Button
        $eDeinst.Text = 'Deinstallieren ...'
        $eDeinst.Location = New-Object System.Drawing.Point(420, 498)
        $eDeinst.Size = New-Object System.Drawing.Size(128, 28)
        $eDeinst.Add_Click({
            $antwort = [System.Windows.Forms.MessageBox]::Show($ef,
                ("Soll der Stundennachweis von diesem PC entfernt werden?`r`n`r`n" +
                 "Entfernt werden die automatischen Starts (Anmelden/Entsperren, Herunterfahren) und die Verkn" + [char]0x00FC + "pfung im Startmen" + [char]0x00FC + ".`r`n" +
                 "Die Excel-Datei bleibt unver" + [char]0x00E4 + "ndert. Deine Einstellungen und Zeiten bleiben unter %LOCALAPPDATA%\Stundennachweis erhalten.`r`n" +
                 "Den Programmordner kannst du danach l" + [char]0x00F6 + "schen."),
                'Deinstallieren', [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
            if ($antwort -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            Invoke-Deinstallation
            if (Test-HotspotBeimStart) { Start-Hintergrund 'HotspotAus' }
            $script:Beenden = $true
            $tray.Visible = $false
            [System.Windows.Forms.Application]::Exit()
        })
        $eAnleitung = New-Object System.Windows.Forms.Button
        $eAnleitung.Text = 'Anleitung ...'
        $eAnleitung.Location = New-Object System.Drawing.Point(120, 194)
        $eAnleitung.Size = New-Object System.Drawing.Size(110, 32)
        $eAnleitung.Add_Click({ Show-Anleitung })
        $ef.Controls.AddRange(@($eTitel, $ePfad, $eSuchen, $eJahr, $eErgebnis, $ePruefen, $eSpeichern, $eAbbrechen, $eLinie, $eAuto, $eUpdate, $eVersion, $eDeinst, $eAnleitung) + $optionen)
        $ef.AcceptButton = $eSpeichern
        $ef.CancelButton = $eAbbrechen

        # Aus dem gewaehlten Pfad die Vorlage mit {Jahr} machen (z. B. ...\2026\2026_Stundennachweis... -> ...\{Jahr}\{Jahr}_...)
        $alsVorlage = {
            $pf = $ePfad.Text.Trim().Trim('"')
            if ($eJahr.Checked -and $pf -match '(20\d{2})') {
                # Bevorzugt das aktuelle Jahr ersetzen, sonst die erste Jahreszahl im Pfad
                $jahrImPfad = $Matches[1]
                if ($pf.Contains([string](Get-Date).Year)) { $jahrImPfad = [string](Get-Date).Year }
                return $pf.Replace($jahrImPfad, '{Jahr}')
            }
            return $pf
        }
        $zeigePfadInfo = {
            $vorlage = & $alsVorlage
            if (-not $vorlage) { $eErgebnis.Text = 'Bitte eine Excel-Datei ausw' + [char]0x00E4 + 'hlen.'; $eErgebnis.ForeColor = [System.Drawing.Color]::DarkRed; return }
            $jahrJetzt = (Get-Date).Year
            $aufgeloest = $vorlage.Replace('{Jahr}', [string]$jahrJetzt)
            $da = Test-Path -LiteralPath $aufgeloest
            $txt = "F" + [char]0x00FC + "r $jahrJetzt wird benutzt:`r`n$aufgeloest`r`n"
            $txt += $(if ($da) { 'Datei gefunden.' } else { 'Datei NICHT gefunden (Laufwerk verbunden? Pfad richtig?).' })
            if ($vorlage -like '*{Jahr}*') { $txt += "`r`nIm n" + [char]0x00E4 + "chsten Jahr: " + $vorlage.Replace('{Jahr}', [string]($jahrJetzt + 1)) }
            $eErgebnis.Text = $txt
            $eErgebnis.ForeColor = $(if ($da) { [System.Drawing.Color]::DarkGreen } else { [System.Drawing.Color]::DarkRed })
        }
        $ePfad.Add_TextChanged({ & $zeigePfadInfo })
        $eJahr.Add_CheckedChanged({ & $zeigePfadInfo })
        $eSuchen.Add_Click({
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Title = 'Stundennachweis ausw' + [char]0x00E4 + 'hlen'
            $dlg.Filter = 'Excel-Dateien (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|Alle Dateien (*.*)|*.*'
            $aktuell = $ePfad.Text.Trim().Trim('"')
            try { if ($aktuell -and (Test-Path -LiteralPath (Split-Path $aktuell -Parent))) { $dlg.InitialDirectory = Split-Path $aktuell -Parent; $dlg.FileName = Split-Path $aktuell -Leaf } } catch { }
            $ef.TopMost = $false
            if ($dlg.ShowDialog($ef) -eq [System.Windows.Forms.DialogResult]::OK) {
                $ePfad.Text = $dlg.FileName
                $eJahr.Checked = ($dlg.FileName -match '20\d{2}')
            }
            $ef.TopMost = $true
        })
        $ePruefen.Add_Click({
            $aufgeloest = (& $alsVorlage).Replace('{Jahr}', [string](Get-Date).Year)
            $eErgebnis.ForeColor = [System.Drawing.SystemColors]::ControlText
            $eErgebnis.Text = 'Pr' + [char]0x00FC + 'fe die Datei ...'
            [System.Windows.Forms.Application]::DoEvents()
            $pSitzung = $null
            try {
                $pSitzung = Open-Mappe $aufgeloest
                $heuteP = (Get-Date).Date
                $pBlatt = Get-Blatt $pSitzung.Mappe $heuteP
                [void](Find-Spalte $pBlatt $heuteP)
                $zeilen = @("Passt: Blatt '$($pBlatt.Name)', Spalte f" + [char]0x00FC + "r heute gefunden.")
                $zeilen += ('Personalnr. (E1): ' + [string]$pBlatt.Range('E1').Text + '   Name (J1): ' + [string]$pBlatt.Range('J1').Text)
                $pj = @()
                for ($r = $Z_PROJEKT_VON; $r -le $Z_PROJEKT_BIS; $r++) {
                    $a = ([string]$pBlatt.Cells.Item($r, 1).Value2).Trim(); $b = ([string]$pBlatt.Cells.Item($r, 2).Value2).Trim()
                    if ($a -or $b) { $pj += ('A{0}: {1} {2}' -f $r, $a, $(if ($b) { "($b)" } else { '' })) }
                }
                $zeilen += $(if ($pj.Count -gt 0) { 'Projekte: ' + ($pj -join ', ') } else { 'Projekte: noch keine Projektzeilen' })
                $eErgebnis.ForeColor = [System.Drawing.Color]::DarkGreen
                $eErgebnis.Text = $zeilen -join "`r`n"
            } catch {
                $eErgebnis.ForeColor = [System.Drawing.Color]::DarkRed
                $eErgebnis.Text = "Passt nicht: $($_.Exception.Message)"
            } finally {
                try { Close-Mappe $pSitzung $false } catch { }
            }
        })
        $eSpeichern.Add_Click({
            $vorlage = & $alsVorlage
            if (-not $vorlage) { & $zeigePfadInfo; return }
            if (-not (& $speichereOptionen)) { return }   # ungueltige Eingabe ist rot markiert
            $e2 = Get-FensterEinst
            $e2.ExcelDatei = $vorlage
            Save-FensterEinst $e2
            & $speichereUpdateEinst
            Write-Protokoll "Excel-Datei eingestellt: $vorlage"
            $ef.Hide()
            Start-Hintergrundsync
            $script:LetzterVersuch = Get-Date
            & $pruefeOffen
        })
        $eAbbrechen.Add_Click({ $ef.Hide() })
        $ef.Add_FormClosing({ if ($_.CloseReason -eq 'UserClosing' -and -not $script:Beenden) { $_.Cancel = $true; $ef.Hide() } })
        $zeigeEinstellungen = {
            $vorlageJetzt = Get-DateiVorlage
            $eJahr.Checked = ($vorlageJetzt -like '*{Jahr}*')
            $ePfad.Text = $vorlageJetzt.Replace('{Jahr}', [string](Get-Date).Year)
            & $zeigePfadInfo
            $feE = Get-FensterEinst
            $eAuto.Checked = [bool]$feE.AutoUpdate
            & $ladeOptionen
            & $zeigeVersion
            $ef.Show(); $ef.BringToFront(); $ef.Activate()
        }

        # ---------------- Einrichtungsassistent (Erstinbetriebnahme, Schritt fuer Schritt mit der App)
        $wzForm = New-Object System.Windows.Forms.Form
        $wzForm.Text = 'Stundennachweis - Einrichtungsassistent'
        $wzForm.FormBorderStyle = 'FixedDialog'
        $wzForm.MaximizeBox = $false; $wzForm.MinimizeBox = $true
        $wzForm.StartPosition = 'CenterScreen'
        $wzForm.Font = New-Object System.Drawing.Font('Segoe UI', 10)
        $wzForm.ClientSize = New-Object System.Drawing.Size(660, 540)
        $wzForm.Icon = $symbol
        $wzForm.BackColor = [System.Drawing.Color]::White

        $wzTitel = New-Object System.Windows.Forms.Label
        $wzTitel.Location = New-Object System.Drawing.Point(20, 14)
        $wzTitel.Size = New-Object System.Drawing.Size(470, 30)
        $wzTitel.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
        $wzTitel.ForeColor = [System.Drawing.Color]::FromArgb(0, 84, 147)
        $wzSchritt = New-Object System.Windows.Forms.Label
        $wzSchritt.Location = New-Object System.Drawing.Point(490, 20)
        $wzSchritt.Size = New-Object System.Drawing.Size(150, 22)
        $wzSchritt.TextAlign = 'MiddleRight'
        $wzSchritt.ForeColor = [System.Drawing.SystemColors]::GrayText
        $wzLinie = New-Object System.Windows.Forms.Label
        $wzLinie.BorderStyle = 'Fixed3D'
        $wzLinie.Location = New-Object System.Drawing.Point(20, 50)
        $wzLinie.Size = New-Object System.Drawing.Size(620, 2)
        $wzUnten = New-Object System.Windows.Forms.Panel
        $wzUnten.Location = New-Object System.Drawing.Point(0, 484)
        $wzUnten.Size = New-Object System.Drawing.Size(660, 56)
        $wzUnten.BackColor = [System.Drawing.SystemColors]::Control
        $wzZurueck = New-Object System.Windows.Forms.Button
        $wzZurueck.Text = Txt '< Zur{ue}ck'
        $wzZurueck.Location = New-Object System.Drawing.Point(318, 12)
        $wzZurueck.Size = New-Object System.Drawing.Size(100, 32)
        $wzWeiter = New-Object System.Windows.Forms.Button
        $wzWeiter.Text = 'Weiter >'
        $wzWeiter.Location = New-Object System.Drawing.Point(424, 12)
        $wzWeiter.Size = New-Object System.Drawing.Size(110, 32)
        $wzWeiter.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
        $wzAbbrechen = New-Object System.Windows.Forms.Button
        $wzAbbrechen.Text = 'Abbrechen'
        $wzAbbrechen.Location = New-Object System.Drawing.Point(540, 12)
        $wzAbbrechen.Size = New-Object System.Drawing.Size(100, 32)
        $wzUnten.Controls.AddRange(@($wzZurueck, $wzWeiter, $wzAbbrechen))
        $wzForm.Controls.AddRange(@($wzTitel, $wzSchritt, $wzLinie, $wzUnten))
        $wzForm.AcceptButton = $wzWeiter

        # Bausteine fuer die Seiten
        function New-WzSeite {
            $p = New-Object System.Windows.Forms.Panel
            $p.Location = New-Object System.Drawing.Point(20, 62)
            $p.Size = New-Object System.Drawing.Size(620, 414)
            $p.Visible = $false
            $wzForm.Controls.Add($p)
            return $p
        }
        function New-WzText($Seite, [string]$Text, [int]$Y, [int]$Hoehe = 0, [int]$X = 0, [int]$Breite = 620) {
            $l = New-Object System.Windows.Forms.Label
            $l.Text = Txt $Text
            $l.Location = New-Object System.Drawing.Point($X, $Y)
            if ($Hoehe -gt 0) { $l.Size = New-Object System.Drawing.Size($Breite, $Hoehe) }
            else { $l.MaximumSize = New-Object System.Drawing.Size($Breite, 0); $l.AutoSize = $true }
            $Seite.Controls.Add($l)
            return $l
        }
        function New-WzKnopf($Seite, [string]$Text, [int]$X, [int]$Y, [int]$Breite = 200) {
            $b = New-Object System.Windows.Forms.Button
            $b.Text = Txt $Text
            $b.Location = New-Object System.Drawing.Point($X, $Y)
            $b.Size = New-Object System.Drawing.Size($Breite, 32)
            $b.BackColor = [System.Drawing.SystemColors]::Control
            $Seite.Controls.Add($b)
            return $b
        }
        $wzGruen = [System.Drawing.Color]::DarkGreen
        $wzRot = [System.Drawing.Color]::DarkRed
        $wzGrau = [System.Drawing.SystemColors]::GrayText

        # --- Seite 1: Willkommen
        $wzS1 = New-WzSeite
        [void](New-WzText $wzS1 ('Dieser Assistent richtet das PC-Programm und die Handy-App gemeinsam ein. ' +
            'Er f{ue}hrt dich in wenigen Schritten durch alles N{oe}tige:') 6)
        [void](New-WzText $wzS1 ("{*}  die Excel-Datei (dein Stundennachweis) ausw{ae}hlen`r`n" +
            "{*}  die App aufs Handy holen`r`n" +
            "{*}  Handy und PC verbinden (Bluetooth oder WLAN)`r`n" +
            "{*}  den Code aus der App eintragen und die Verbindung testen`r`n" +
            "{*}  Name, Personalnummer und Projekte aus der App {ue}bernehmen`r`n" +
            "{*}  ein paar Einstellungen") 62 150 16 600)
        [void](New-WzText $wzS1 ('Nimm dazu dein Android-Handy zur Hand. In der App l{ae}uft ein passender Assistent ' +
            '{-} beide gehen Schritt f{ue}r Schritt zusammen vor. Du kannst jederzeit zur{ue}ck oder abbrechen und ' +
            'den Assistenten sp{ae}ter wieder starten (Rechtsklick auf das Uhr-Symbol {->} Einrichtungsassistent).') 226)

        # --- Seite 2: Excel-Datei
        $wzS2 = New-WzSeite
        [void](New-WzText $wzS2 'In welche Excel-Datei sollen die Zeiten eingetragen werden? W{ae}hle deinen Stundennachweis aus (gern auch auf einem Netzlaufwerk).' 6)
        $wzPfad = New-Object System.Windows.Forms.TextBox
        $wzPfad.Location = New-Object System.Drawing.Point(0, 62)
        $wzPfad.Width = 480
        $wzS2.Controls.Add($wzPfad)
        $wzSuchen = New-WzKnopf $wzS2 'Durchsuchen {.}' 490 59 130
        $wzJahr = New-Object System.Windows.Forms.CheckBox
        $wzJahr.Text = Txt 'Jedes Jahr eigene Datei (Jahreszahl im Pfad wird automatisch angepasst)'
        $wzJahr.Location = New-Object System.Drawing.Point(0, 96)
        $wzJahr.AutoSize = $true
        $wzS2.Controls.Add($wzJahr)
        $wzPruefen = New-WzKnopf $wzS2 'Datei pr{ue}fen' 0 130 160
        $wzExcelInfo = New-WzText $wzS2 '' 172 230
        $wzVorlage = {
            $pf = $wzPfad.Text.Trim().Trim('"')
            if ($wzJahr.Checked -and $pf -match '(20\d{2})') {
                $jahrImPfad = $Matches[1]
                if ($pf.Contains([string](Get-Date).Year)) { $jahrImPfad = [string](Get-Date).Year }
                return $pf.Replace($jahrImPfad, '{Jahr}')
            }
            return $pf
        }
        $wzZeigePfad = {
            $v = & $wzVorlage
            if (-not $v) { $wzExcelInfo.ForeColor = $wzGrau; $wzExcelInfo.Text = Txt 'Noch keine Datei ausgew{ae}hlt.'; return }
            $aufg = $v.Replace('{Jahr}', [string](Get-Date).Year)
            if (Test-Path -LiteralPath $aufg) { $wzExcelInfo.ForeColor = $wzGruen; $wzExcelInfo.Text = (Txt "Datei gefunden:`r`n") + $aufg + (Txt "`r`n`r`nMit `"Datei pr{ue}fen`" kannst du nachsehen, ob Monatsblatt und Spalte f{ue}r heute gefunden werden.") }
            else { $wzExcelInfo.ForeColor = $wzRot; $wzExcelInfo.Text = "Datei NICHT gefunden:`r`n" + $aufg + "`r`n(Netzlaufwerk verbunden? Pfad richtig?)" }
        }
        $wzPfad.Add_TextChanged({ & $wzZeigePfad })
        $wzJahr.Add_CheckedChanged({ & $wzZeigePfad })
        $wzSuchen.Add_Click({
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Title = Txt 'Stundennachweis ausw{ae}hlen'
            $dlg.Filter = 'Excel-Dateien (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|Alle Dateien (*.*)|*.*'
            $akt = $wzPfad.Text.Trim().Trim('"')
            try { if ($akt -and (Test-Path -LiteralPath (Split-Path $akt -Parent))) { $dlg.InitialDirectory = Split-Path $akt -Parent } } catch { }
            if ($dlg.ShowDialog($wzForm) -eq [System.Windows.Forms.DialogResult]::OK) {
                $wzPfad.Text = $dlg.FileName
                $wzJahr.Checked = ($dlg.FileName -match '20\d{2}')
            }
        })
        $wzPruefen.Add_Click({
            $aufg = (& $wzVorlage).Replace('{Jahr}', [string](Get-Date).Year)
            if (-not $aufg) { & $wzZeigePfad; return }
            $wzExcelInfo.ForeColor = [System.Drawing.SystemColors]::ControlText
            $wzExcelInfo.Text = Txt 'Pr{ue}fe die Datei {.}'
            $wzForm.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
            [System.Windows.Forms.Application]::DoEvents()
            $sitz = $null
            try {
                $sitz = Open-Mappe $aufg
                $hP = (Get-Date).Date
                $bl = Get-Blatt $sitz.Mappe $hP
                [void](Find-Spalte $bl $hP)
                $pj = @()
                for ($r = $Z_PROJEKT_VON; $r -le $Z_PROJEKT_BIS; $r++) {
                    $a = ([string]$bl.Cells.Item($r, 1).Value2).Trim(); $b = ([string]$bl.Cells.Item($r, 2).Value2).Trim()
                    if ($a) { $pj += $(if ($b) { "$a ($b)" } else { $a }) }
                }
                $wzExcelInfo.ForeColor = $wzGruen
                $wzExcelInfo.Text = (Txt "{ok} Passt: Blatt '") + $bl.Name + (Txt "', Spalte f{ue}r heute gefunden.`r`n") +
                    'Personalnr. (E1): ' + [string]$bl.Range('E1').Text + '   Name (J1): ' + [string]$bl.Range('J1').Text + "`r`n" +
                    $(if ($pj.Count -gt 0) { (Txt 'Projekte in diesem Monat (gehen sp{ae}ter in die App): ') + ($pj -join ', ') } else { 'Noch keine Projekte im Monatsblatt.' })
            } catch {
                $wzExcelInfo.ForeColor = $wzRot
                $wzExcelInfo.Text = 'Passt nicht: ' + $_.Exception.Message
            } finally {
                try { Close-Mappe $sitz $false } catch { }
                $wzForm.Cursor = [System.Windows.Forms.Cursors]::Default
            }
        })

        # --- Seite 3: App aufs Handy
        $wzS3 = New-WzSeite
        $wzQr = New-Object System.Windows.Forms.PictureBox
        $wzQr.Location = New-Object System.Drawing.Point(0, 6)
        $wzQr.Size = New-Object System.Drawing.Size(230, 230)
        $wzQr.SizeMode = 'CenterImage'
        $wzS3.Controls.Add($wzQr)
        [void](New-WzText $wzS3 ("1.  Mit der Kamera des Handys diesen QR-Code scannen und den Link {oe}ffnen {-} die App wird heruntergeladen.`r`n`r`n" +
            "2.  Die heruntergeladene Datei antippen und installieren. Fragt Android nach {Ue}Unbekannte Apps installieren{Ue}, das f{ue}r den Browser erlauben.`r`n`r`n" +
            "3.  Die App {oe}ffnen. Beim ersten Start beginnt dort der Einrichtungsassistent. Name und Personalnummer eintragen und dann hier weitermachen.").Replace('{Ue}', '"') 6 0 250 370)
        [void](New-WzText $wzS3 'App schon installiert? Dann in der App: Zahnrad (unten links) {->} Einrichtungsassistent.' 250)
        $wzLink = New-Object System.Windows.Forms.TextBox
        $wzLink.ReadOnly = $true
        $wzLink.Text = $AppDownload
        $wzLink.Location = New-Object System.Drawing.Point(0, 300)
        $wzLink.Width = 490
        $wzS3.Controls.Add($wzLink)
        $wzKopieren = New-WzKnopf $wzS3 'Link kopieren' 500 297 120
        $wzKopieren.Add_Click({ try { [System.Windows.Forms.Clipboard]::SetText($AppDownload) } catch { } })
        [void](New-WzText $wzS3 'Kein QR-Scanner? Den Link auch per E-Mail oder Messenger ans Handy schicken.' 334)

        # --- Seite 4: Verbindung
        $wzS4 = New-WzSeite
        [void](New-WzText $wzS4 'Wie soll das Handy die Zeiten an den PC geben?' 6)
        $wzRbBt = New-Object System.Windows.Forms.RadioButton
        $wzRbBt.Text = Txt 'Bluetooth (empfohlen {-} kein WLAN n{oe}tig, Handy und PC werden einmal gekoppelt)'
        $wzRbBt.Location = New-Object System.Drawing.Point(0, 32); $wzRbBt.AutoSize = $true
        $wzRbWlan = New-Object System.Windows.Forms.RadioButton
        $wzRbWlan.Text = 'WLAN (Hotspot dieses PCs oder dasselbe WLAN)'
        $wzRbWlan.Location = New-Object System.Drawing.Point(0, 56); $wzRbWlan.AutoSize = $true
        $wzRbBeide = New-Object System.Windows.Forms.RadioButton
        $wzRbBeide.Text = 'Beides (erst WLAN, sonst Bluetooth)'
        $wzRbBeide.Location = New-Object System.Drawing.Point(0, 80); $wzRbBeide.AutoSize = $true
        $wzS4.Controls.AddRange(@($wzRbBt, $wzRbWlan, $wzRbBeide))
        $wzBtBox = New-Object System.Windows.Forms.GroupBox
        $wzBtBox.Text = 'Bluetooth koppeln (nur einmal)'
        $wzBtBox.Location = New-Object System.Drawing.Point(0, 112)
        $wzBtBox.Size = New-Object System.Drawing.Size(620, 186)
        $wzS4.Controls.Add($wzBtBox)
        [void](New-WzText $wzBtBox ("1.  In der App im Assistenten Bluetooth einschalten (und die Berechtigung erlauben).`r`n" +
            "2.  Hier {Ue}Bluetooth-Einstellungen {oe}ffnen{Ue} {->} {Ue}Ger{ae}t hinzuf{ue}gen{Ue} {->} {Ue}Bluetooth{Ue} {->} dein Handy ausw{ae}hlen.`r`n" +
            "3.  Auf PC und Handy den angezeigten Kopplungscode best{ae}tigen.").Replace('{Ue}', '"') 24 76 10 600)
        $wzBtEinst = New-WzKnopf $wzBtBox 'Bluetooth-Einstellungen {oe}ffnen' 10 104 230
        $wzBtPruefen = New-WzKnopf $wzBtBox 'Gekoppelte Ger{ae}te pr{ue}fen' 250 104 210
        $wzBtListe = New-WzText $wzBtBox '' 144 36 10 600
        $wzWlanBox = New-Object System.Windows.Forms.GroupBox
        $wzWlanBox.Text = 'WLAN'
        $wzWlanBox.Location = New-Object System.Drawing.Point(0, 306)
        $wzWlanBox.Size = New-Object System.Drawing.Size(620, 104)
        $wzS4.Controls.Add($wzWlanBox)
        [void](New-WzText $wzWlanBox 'Das Handy muss im selben WLAN sein {-} am einfachsten im Hotspot dieses PCs:' 24 22 10 600)
        $wzHotspot = New-WzKnopf $wzWlanBox 'Hotspot einschalten' 10 48 180
        $wzHotspotInfo = New-WzText $wzWlanBox '' 46 52 200 410
        $wzVerbAnzeige = {
            $wzBtBox.Enabled = -not $wzRbWlan.Checked
            $wzWlanBox.Enabled = -not $wzRbBt.Checked
        }
        foreach ($rb in $wzRbBt, $wzRbWlan, $wzRbBeide) { $rb.Add_CheckedChanged({ & $wzVerbAnzeige }) }
        $wzBtEinst.Add_Click({ try { Start-Process 'ms-settings:bluetooth' } catch { } })
        $wzBtPruefen.Add_Click({
            $wzForm.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
            $namen = Get-GekoppelteGeraete
            $wzForm.Cursor = [System.Windows.Forms.Cursors]::Default
            if ($null -eq $namen) { $wzBtListe.ForeColor = $wzRot; $wzBtListe.Text = Txt 'Bluetooth am PC nicht gefunden oder ausgeschaltet.' }
            elseif ($namen.Count -eq 0) { $wzBtListe.ForeColor = $wzRot; $wzBtListe.Text = Txt 'Noch kein Ger{ae}t gekoppelt.' }
            else { $wzBtListe.ForeColor = $wzGruen; $wzBtListe.Text = (Txt '{ok} Gekoppelt: ') + ($namen -join ', ') }
        })
        $wzHotspot.Add_Click({
            $wzHotspotInfo.ForeColor = $wzGrau
            $wzHotspotInfo.Text = Txt 'Schalte den Hotspot ein {.}'
            [System.Windows.Forms.Application]::DoEvents()
            try {
                $hs = Start-PcHotspot
                $wzHotspotInfo.ForeColor = $wzGruen
                $wzHotspotInfo.Text = "WLAN-Name: $($hs.Ssid)`r`nPasswort: $($hs.Passwort)"
            } catch {
                $wzHotspotInfo.ForeColor = $wzRot
                $wzHotspotInfo.Text = (Txt 'Hat nicht geklappt: ') + $_.Exception.Message
            }
        })

        # --- Seite 5: Code und Verbindungstest
        $wzS5 = New-WzSeite
        [void](New-WzText $wzS5 ('Im App-Assistenten steht jetzt der 6-stellige Code f{ue}r den PC. Trage ihn hier ein und klicke auf ' +
            '"Verbindung testen". Die App muss dabei auf dem Handy ge{oe}ffnet bleiben.') 6)
        [void](New-WzText $wzS5 'Code aus der App:' 70 0 0 160)
        $wzCode = New-Object System.Windows.Forms.TextBox
        $wzCode.Location = New-Object System.Drawing.Point(160, 64)
        $wzCode.Width = 140
        $wzCode.MaxLength = 6
        $wzCode.Font = New-Object System.Drawing.Font('Segoe UI', 16, [System.Drawing.FontStyle]::Bold)
        $wzCode.TextAlign = 'Center'
        $wzS5.Controls.Add($wzCode)
        $wzTesten = New-WzKnopf $wzS5 'Verbindung testen' 320 66 200
        $wzTesten.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
        $wzTestInfo = New-WzText $wzS5 '' 120 200

        # gemeinsamer Verbindungstest (Seite 5 und 6): WLAN direkt, Bluetooth im Hintergrund mit Timer
        $script:WzVerbunden = $false
        $script:WzZiel = $null
        $wzBtTimer = New-Object System.Windows.Forms.Timer
        $wzBtTimer.Interval = 1000
        $wzErfolg = {
            param([string]$Weg, $Tage)
            $script:WzVerbunden = $true
            $script:AutoCodeFalsch = $false
            $script:HandyKontakt = Get-Date
            if (@($Tage).Count -gt 0) { Start-Hintergrundsync }
            & $aktualisiere
            & $zeigeStatus
            $feW = Get-FensterEinst
            $script:WzZiel.ForeColor = $wzGruen
            $script:WzZiel.Text = ((Txt "{ok} Verbunden ({0}). Die App und der PC tauschen ab jetzt automatisch Daten aus.`r`n`r`n") -f $Weg) +
                'Aus der App angekommen:' + "`r`n" +
                '   Name: ' + $(if ($feW.Name) { $feW.Name } else { Txt '{-} noch leer {-}' }) + "`r`n" +
                '   Personalnummer: ' + $(if ($feW.Personalnummer) { $feW.Personalnummer } else { Txt '{-} noch leer {-}' }) + "`r`n" +
                '   Projekte: ' + @($feW.Projekte).Count + $(if (@($Tage).Count -gt 0) { "`r`n   Tage: " + @($Tage).Count } else { '' })
            $wzTesten.Enabled = $true
            $wzErneut.Enabled = $true
            & $wzSeite6Laden
        }
        $wzFehler = {
            param([string]$Text)
            $script:WzZiel.ForeColor = $wzRot
            $script:WzZiel.Text = $Text
            $wzTesten.Enabled = $true
            $wzErneut.Enabled = $true
        }
        $wzStarteBt = {
            param([string]$Vorher)
            $script:WzBtStart = Get-Date
            $script:WzBtVorher = $Vorher
            Start-Hintergrund 'BluetoothJetzt'
            $script:WzZiel.ForeColor = [System.Drawing.SystemColors]::ControlText
            $script:WzZiel.Text = $Vorher + (Txt 'Verbinde per Bluetooth mit dem Handy {.}')
            $wzBtTimer.Start()
        }
        $wzBtTimer.Add_Tick({
            $sek = [int]((Get-Date) - $script:WzBtStart).TotalSeconds
            $erg = Get-BtErgebnis
            $neuErg = $false
            if ($erg -and $erg.Zeit) { try { $neuErg = ([datetime]::Parse([string]$erg.Zeit) -ge $script:WzBtStart.AddSeconds(-1)) } catch { } }
            if (-not $neuErg) {
                if ($sek -lt 100) { $script:WzZiel.Text = $script:WzBtVorher + (Txt "Verbinde per Bluetooth mit dem Handy {.} ($sek s)"); return }
                $wzBtTimer.Stop()
                & $wzFehler (Txt "Keine Antwort per Bluetooth.`r`n{*} Ist die App auf dem Handy offen (im Vordergrund)?`r`n{*} Sind Handy und PC gekoppelt (Schritt zur{ue}ck)?")
                return
            }
            $wzBtTimer.Stop()
            switch ([string]$erg.Ergebnis) {
                'ok' { & $wzErfolg 'Bluetooth' @($erg.Tage | Where-Object { $_ }) }
                'code' { & $wzFehler (Txt 'Der Code stimmt nicht. Bitte den Code aus der App genau abschreiben.') }
                'nichtgefunden' { & $wzFehler (Txt "Das Handy wurde per Bluetooth nicht gefunden.`r`n{*} Ist die App auf dem Handy offen (im Vordergrund)?`r`n{*} Ist Bluetooth am Handy an?`r`n{*} Sind Handy und PC gekoppelt? (Schritt zur{ue}ck {->} Gekoppelte Ger{ae}te pr{ue}fen)") }
                default { & $wzFehler ((Txt "Per Bluetooth hat es nicht geklappt:`r`n") + [string]$erg.Text + (Txt "`r`nIst die App auf dem Handy offen?")) }
            }
        })
        $wzVerbindungTesten = {
            param($Ziel)
            $script:WzZiel = $Ziel
            $code = (Get-FensterEinst).HandyCode
            if ($wzCode.Text.Trim() -match '^\d{6}$') { $code = $wzCode.Text.Trim() }
            if ($code -notmatch '^\d{6}$') {
                & $wzFehler (Txt 'Bitte den 6-stelligen Code aus der App eintragen.')
                return
            }
            $feT = Get-FensterEinst
            if ($feT.HandyCode -ne $code) { $feT.HandyCode = $code; Save-FensterEinst $feT }
            $wzTesten.Enabled = $false
            $wzErneut.Enabled = $false
            $verbT = Get-Verbindung
            if ($verbT -eq 'BT') { & $wzStarteBt ''; return }
            $Ziel.ForeColor = [System.Drawing.SystemColors]::ControlText
            $Ziel.Text = Txt 'Suche das Handy im WLAN {.}'
            [System.Windows.Forms.Application]::DoEvents()
            try {
                $ip = Find-HandyAdresse @($feT.HandyIp)
                if (-not $ip) {
                    if ($verbT -eq 'BEIDES') { & $wzStarteBt (Txt "Im WLAN nicht gefunden.`r`n"); return }
                    & $wzFehler (Txt "Das Handy wurde im WLAN nicht gefunden.`r`n{*} Ist die App auf dem Handy offen?`r`n{*} Ist das Handy im Hotspot des PCs bzw. im selben WLAN?")
                    return
                }
                $neuT = @(Invoke-HandyAbholung $ip $code)
                & $wzErfolg 'WLAN' $neuT
            } catch {
                if ("$($_.Exception.Message)" -eq 'CODE' -or "$_" -eq 'CODE') { & $wzFehler (Txt 'Der Code stimmt nicht. Bitte den Code aus der App genau abschreiben.') }
                else { & $wzFehler ((Txt 'Fehler: ') + $_.Exception.Message) }
            }
        }
        $wzTesten.Add_Click({ & $wzVerbindungTesten $wzTestInfo })

        # --- Seite 6: Daten aus der App
        $wzS6 = New-WzSeite
        [void](New-WzText $wzS6 ('Diese Angaben kommen aus der App und werden von hier in die Excel-Datei eingetragen. ' +
            '{Ae}ndern kannst du sie nur in der App {-} danach auf "Erneut abgleichen" klicken.') 6)
        $wzName = New-WzText $wzS6 '' 62 22
        $wzPnr = New-WzText $wzS6 '' 86 22
        [void](New-WzText $wzS6 'Projekte:' 116 22)
        $wzProj = New-Object System.Windows.Forms.ListBox
        $wzProj.Location = New-Object System.Drawing.Point(0, 140)
        $wzProj.Size = New-Object System.Drawing.Size(620, 130)
        $wzProj.IntegralHeight = $false
        $wzS6.Controls.Add($wzProj)
        $wzErneut = New-WzKnopf $wzS6 'Erneut abgleichen' 0 280 180
        $wzErneutInfo = New-WzText $wzS6 '' 318 92
        $wzErneut.Add_Click({ & $wzVerbindungTesten $wzErneutInfo })
        $wzSeite6Laden = {
            $feL = Get-FensterEinst
            if ($feL.Name) { $wzName.ForeColor = [System.Drawing.SystemColors]::ControlText; $wzName.Text = 'Name:  ' + $feL.Name }
            else { $wzName.ForeColor = $wzRot; $wzName.Text = Txt 'Name:  {-} fehlt: in der App eintragen' }
            if ($feL.Personalnummer) { $wzPnr.ForeColor = [System.Drawing.SystemColors]::ControlText; $wzPnr.Text = 'Personalnummer:  ' + $feL.Personalnummer }
            else { $wzPnr.ForeColor = $wzRot; $wzPnr.Text = Txt 'Personalnummer:  {-} fehlt: in der App eintragen' }
            $wzProj.Items.Clear()
            $offenL = @($feL.ProjekteAnHandy)
            foreach ($p in @($feL.Projekte)) {
                $z = [string]$p.Nummer + $(if ($p.Bezeichnung) { '   ' + $p.Bezeichnung } else { '' })
                if ($offenL -contains ([string]$p.Nummer).ToUpper()) { $z += Txt '   (aus Excel {-} geht beim n{ae}chsten Abgleich in die App)' }
                [void]$wzProj.Items.Add($z)
            }
            if ($wzProj.Items.Count -eq 0) { [void]$wzProj.Items.Add((Txt 'Noch keine Projekte {-} in der App anlegen oder im Monatsblatt der Excel-Datei eintragen.')) }
        }

        # --- Seite 7: Einstellungen
        $wzS7 = New-WzSeite
        [void](New-WzText $wzS7 'Zum Schluss ein paar Einstellungen (alles l{ae}sst sich sp{ae}ter unter "Einstellungen" {ae}ndern):' 6)
        function New-WzHaken($Seite, [string]$Text, [int]$Y) {
            $c = New-Object System.Windows.Forms.CheckBox
            $c.Text = Txt $Text
            $c.Location = New-Object System.Drawing.Point(0, $Y)
            $c.AutoSize = $true
            $Seite.Controls.Add($c)
            return $c
        }
        $wzOptFenster = New-WzHaken $wzS7 'Fenster beim Anmelden anzeigen, solange heute noch kein KOMMEN erfasst ist' 44
        $wzOptZu = New-WzHaken $wzS7 'Fenster automatisch schlie{ss}en (nach 30 Sekunden)' 74
        $wzOptProjekt = New-WzHaken $wzS7 'Projektstunden in die Excel-Datei eintragen' 104
        $wzOptUpdate = New-WzHaken $wzS7 'Updates des PC-Programms automatisch installieren' 134
        [void](New-WzText $wzS7 ('Pause: bis 6 Stunden Anwesenheit 0:15, dar{ue}ber 0:45 {-} wird automatisch abgezogen. ' +
            'Wochenenden und Feiertage werden {ue}bersprungen.') 176)

        # --- Seite 8: Fertig
        $wzS8 = New-WzSeite
        $wzZusammen = New-WzText $wzS8 '' 6 330

        $wzSeiten = @($wzS1, $wzS2, $wzS3, $wzS4, $wzS5, $wzS6, $wzS7, $wzS8)
        $wzTitelListe = @('Willkommen', 'Excel-Datei', 'App aufs Handy', 'Handy und PC verbinden', 'Code eintragen und testen', 'Angaben aus der App', 'Einstellungen', 'Fertig')

        $wzZeige = {
            param([int]$i)
            $script:WzSeite = $i
            for ($k = 0; $k -lt $wzSeiten.Count; $k++) { $wzSeiten[$k].Visible = ($k -eq $i) }
            $wzTitel.Text = Txt $wzTitelListe[$i]
            $wzSchritt.Text = 'Schritt {0} von {1}' -f ($i + 1), $wzSeiten.Count
            $wzZurueck.Enabled = ($i -gt 0)
            $wzWeiter.Text = $(if ($i -eq $wzSeiten.Count - 1) { 'Fertig' } else { 'Weiter >' })
            $wzForm.AcceptButton = $(if ($i -eq 4) { $wzTesten } else { $wzWeiter })
            switch ($i) {
                2 { if (-not $wzQr.Image) { try { $wzQr.Image = New-QrBild $AppDownload 230 } catch { } } }
                3 {
                    & $wzVerbAnzeige
                    if (-not $wzBtListe.Text) { $wzBtPruefen.PerformClick() }
                }
                4 { if (-not $wzCode.Text) { $wzCode.Text = (Get-FensterEinst).HandyCode }; $wzCode.Focus() }
                5 { & $wzSeite6Laden }
                7 {
                    $feZ = Get-FensterEinst
                    $vb = @{ 'WLAN' = 'WLAN'; 'BT' = 'Bluetooth'; 'BEIDES' = 'WLAN und Bluetooth' }[(Get-Verbindung)]
                    $wzZusammen.Text = Txt ("Geschafft! So ist alles eingerichtet:`r`n`r`n" +
                        "{*}  Excel-Datei: " + (Get-DateiVorlage) + "`r`n" +
                        "{*}  Verbindung zum Handy: " + $vb + $(if ($script:WzVerbunden) { ' {-} getestet {ok}' } else { ' {-} noch nicht getestet' }) + "`r`n" +
                        "{*}  Name / Personalnr.: " + $(if ($feZ.Name) { $feZ.Name } else { '?' }) + ' / ' + $(if ($feZ.Personalnummer) { $feZ.Personalnummer } else { '?' }) + "`r`n" +
                        "{*}  Projekte: " + @($feZ.Projekte).Count + "`r`n`r`n" +
                        "So geht es weiter: Morgens in der App KOMMEN, abends GEHEN antippen. Ist die App offen, holt der PC die Zeiten " +
                        "automatisch ab und tr{ae}gt sie in die Excel-Datei ein. Das Uhr-Symbol unten rechts neben der Uhr zeigt dir jederzeit den Stand.`r`n`r`n" +
                        "Tipp: In der App unter Zahnrad {->} Sicherung einmal {Ue}Sicherung speichern{Ue} antippen.").Replace('{Ue}', '"')
                }
            }
        }

        # Beim Weitergehen speichern bzw. pruefen
        $wzWeiter.Add_Click({
            $i = $script:WzSeite
            if ($i -eq 1) {
                $v = & $wzVorlage
                if (-not $v) {
                    [void][System.Windows.Forms.MessageBox]::Show($wzForm, (Txt 'Bitte die Excel-Datei ausw{ae}hlen.'), 'Excel-Datei', 'OK', 'Information')
                    return
                }
                if (-not (Test-Path -LiteralPath $v.Replace('{Jahr}', [string](Get-Date).Year))) {
                    $a = [System.Windows.Forms.MessageBox]::Show($wzForm, (Txt "Die Datei wurde nicht gefunden. Trotzdem so speichern?`r`n(Z. B. wenn das Netzlaufwerk gerade nicht verbunden ist.)"), 'Excel-Datei', 'YesNo', 'Question')
                    if ($a -ne [System.Windows.Forms.DialogResult]::Yes) { return }
                }
                $feS = Get-FensterEinst; $feS.ExcelDatei = $v; Save-FensterEinst $feS
                Write-Protokoll "Einrichtungsassistent: Excel-Datei $v"
            }
            if ($i -eq 3) {
                $feS = Get-FensterEinst
                $feS.Optionen['Verbindung'] = $(if ($wzRbBt.Checked) { 'BT' } elseif ($wzRbWlan.Checked) { 'WLAN' } else { 'BEIDES' })
                Save-FensterEinst $feS
                $script:Einst = Get-Einstellungen
            }
            if ($i -eq 4 -and -not $script:WzVerbunden) {
                $a = [System.Windows.Forms.MessageBox]::Show($wzForm, (Txt "Die Verbindung wurde noch nicht erfolgreich getestet.`r`nTrotzdem weiter? (Testen kannst du sp{ae}ter auch unter {Ue}Vom Handy {ue}bernehmen{Ue}.)").Replace('{Ue}', '"'), 'Verbindung', 'YesNo', 'Question')
                if ($a -ne [System.Windows.Forms.DialogResult]::Yes) { return }
                if ($wzCode.Text.Trim() -match '^\d{6}$') { $feS = Get-FensterEinst; $feS.HandyCode = $wzCode.Text.Trim(); Save-FensterEinst $feS }
            }
            if ($i -eq 6) {
                $feS = Get-FensterEinst
                $feS.Optionen['FensterBeimStart'] = $wzOptFenster.Checked
                $feS.Optionen['ProjektstundenEintragen'] = $wzOptProjekt.Checked
                $feS.AutomatischSchliessen = $wzOptZu.Checked
                $feS.AutoUpdate = $wzOptUpdate.Checked
                Save-FensterEinst $feS
                $script:Einst = Get-Einstellungen
            }
            if ($i -eq $wzSeiten.Count - 1) {
                $feS = Get-FensterEinst
                $feS.Optionen['EinrichtungFertig'] = $true
                Save-FensterEinst $feS
                Write-Protokoll 'Einrichtungsassistent abgeschlossen.'
                $wzBtTimer.Stop()
                $wzForm.Hide()
                Start-Hintergrundsync
                $script:LetzterVersuch = Get-Date
                & $aktualisiere
                & $zeigeStatus
                & $zeigen
                return
            }
            & $wzZeige ($i + 1)
        })
        $wzZurueck.Add_Click({ if ($script:WzSeite -gt 0) { & $wzZeige ($script:WzSeite - 1) } })
        $wzAbbrechen.Add_Click({ $wzForm.Close() })
        $wzForm.Add_FormClosing({
            if ($script:Beenden) { return }
            if ($_.CloseReason -eq 'UserClosing') {
                $_.Cancel = $true
                $a = [System.Windows.Forms.MessageBox]::Show($wzForm, (Txt "Einrichtung abbrechen?`r`nBisher Eingegebenes bleibt gespeichert. Den Assistenten kannst du jederzeit wieder starten: Rechtsklick auf das Uhr-Symbol {->} Einrichtungsassistent."), 'Einrichtungsassistent', 'YesNo', 'Question')
                if ($a -eq [System.Windows.Forms.DialogResult]::Yes) { $wzBtTimer.Stop(); $wzForm.Hide() }
            }
        })

        $zeigeAssistent = {
            # Felder mit dem aktuellen Stand fuellen
            $vorl = Get-DateiVorlage
            $wzJahr.Checked = ($vorl -like '*{Jahr}*')
            $wzPfad.Text = $vorl.Replace('{Jahr}', [string](Get-Date).Year)
            & $wzZeigePfad
            switch (Get-Verbindung) { 'WLAN' { $wzRbWlan.Checked = $true } 'BEIDES' { $wzRbBeide.Checked = $true } default { $wzRbBt.Checked = $true } }
            $o = Get-Einstellungen
            $feA = Get-FensterEinst
            $wzOptFenster.Checked = [bool]$o.FensterBeimStart
            $wzOptProjekt.Checked = [bool]$o.ProjektstundenEintragen
            $wzOptZu.Checked = [bool]$feA.AutomatischSchliessen
            $wzOptUpdate.Checked = [bool]$feA.AutoUpdate
            $wzCode.Text = $feA.HandyCode
            $script:WzVerbunden = $false
            $wzTestInfo.Text = ''; $wzErneutInfo.Text = ''
            & $wzZeige 0
            $wzForm.Show(); $wzForm.WindowState = 'Normal'; $wzForm.BringToFront(); $wzForm.Activate()
        }

        # Menue am Symbol
        $menu = New-Object System.Windows.Forms.ContextMenuStrip
        [void]$menu.Items.Add(([char]0x00D6 + 'ffnen'), $null, { & $zeigen })
        [void]$menu.Items.Add(('Vom Handy ' + [char]0x00FC + 'bernehmen ...'), $null, { & $zeigeHandy })
        [void]$menu.Items.Add('Einstellungen ...', $null, { & $zeigeEinstellungen })
        [void]$menu.Items.Add('Einrichtungsassistent ...', $null, { & $zeigeAssistent })
        [void]$menu.Items.Add('Anleitung ...', $null, { Show-Anleitung })
        [void]$menu.Items.Add('Bluetooth testen ...', $null, {
            Start-Hintergrund 'BluetoothTest'
            $tray.ShowBalloonTip(6000, 'Stundennachweis', ('Bluetooth-Test l' + [char]0x00E4 + 'uft (bis zu 1 Minute). App auf dem Handy offen lassen - das Ergebnis ' + [char]0x00F6 + 'ffnet sich im Editor.'), 'Info')
        })
        [void]$menu.Items.Add(('Excel-Datei ' + [char]0x00F6 + 'ffnen'), $null, {
            try { Start-Process -FilePath (Get-DateiFuerJahr (Get-Date).Year) } catch { Write-Protokoll "FEHLER: $($_.Exception.Message)" }
        })
        [void]$menu.Items.Add('Protokoll anzeigen', $null, { try { Start-Process -FilePath 'notepad.exe' -ArgumentList "`"$LogDatei`"" } catch { } })
        [void]$menu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
        [void]$menu.Items.Add('Beenden', $null, {
            $script:Beenden = $true
            if (Test-HotspotBeimStart) { Start-Hintergrund 'HotspotAus' }
            $tray.Visible = $false
            [System.Windows.Forms.Application]::Exit()
        })
        $tray.ContextMenuStrip = $menu
        # Einfach- oder Doppelklick (linke Maustaste) auf das Symbol holt das Fenster zurueck
        $tray.Add_MouseClick({ if ($_.Button -eq [System.Windows.Forms.MouseButtons]::Left) { & $zeigen } })
        $tray.Add_MouseDoubleClick({ if ($_.Button -eq [System.Windows.Forms.MouseButtons]::Left) { & $zeigen } })
        $tray.Add_BalloonTipClicked({ & $zeigen })
        $tray.Visible = $true

        # ---------------- Automatische Uebernahme vom Handy
        # Alle 15 Sekunden kurz nach dem Handy schauen (nur bekannte Adressen, kein Netz-Scan).
        # Ist die App offen und im selben Netz, werden neue Tage ohne Klick uebernommen.
        $script:AutoSuche = $null
        $script:LetzteAutoSuche = [datetime]::MinValue
        $script:AutoLaeuft = $false
        $script:AutoCodeFalsch = $false
        $autoTimer = New-Object System.Windows.Forms.Timer
        $autoTimer.Interval = 1000
        $autoTimer.Add_Tick({
            if ($script:AutoLaeuft) { return }
            $script:AutoLaeuft = $true
            try {
                if (-not (Test-WlanUebertragung)) {
                    if ($script:AutoSuche) { Stop-Verbindungsversuche $script:AutoSuche.Versuche; $script:AutoSuche = $null }
                    return
                }
                if ($null -eq $script:AutoSuche) {
                    if (((Get-Date) - $script:LetzteAutoSuche).TotalSeconds -lt 15) { return }
                    $script:LetzteAutoSuche = Get-Date
                    $feA = Get-FensterEinst
                    if ($feA.HandyCode -notmatch '^\d{6}$' -or $script:AutoCodeFalsch) { return }   # erst einmal von Hand koppeln
                    $script:AutoSuche = [pscustomobject]@{
                        Start = Get-Date; Code = $feA.HandyCode
                        Versuche = @(Start-Verbindungsversuche (Get-HandyKandidaten @($feA.HandyIp)))
                    }
                    return
                }
                $treffer = Get-ErfolgreicherVersuch $script:AutoSuche.Versuche
                if (-not $treffer -and ((Get-Date) - $script:AutoSuche.Start).TotalSeconds -lt 2.5) { return }
                $suche = $script:AutoSuche
                $script:AutoSuche = $null
                Stop-Verbindungsversuche $suche.Versuche
                if (-not $treffer) { return }

                try { $neu = @(Invoke-HandyAbholung $treffer $suche.Code) }
                catch {
                    if ("$($_.Exception.Message)" -eq 'CODE' -or "$_" -eq 'CODE') {
                        $script:AutoCodeFalsch = $true
                        & $zeigeStatus
                        Write-Protokoll 'Automatische Uebernahme: Der Code passt nicht zur App. Bitte unter "Vom Handy uebernehmen" den Code neu eintragen.'
                        return
                    }
                    throw
                }
                $script:HandyKontakt = Get-Date
                if ($neu.Count -gt 0) { $script:HandyUebernommen = ('{0} Tag(e) ' + [char]0x00FC + 'bernommen {1}') -f $neu.Count, (Get-Date).ToString('HH:mm') }
                & $aktualisiere
                if ($neu.Count -gt 0) {
                    $tray.ShowBalloonTip(5000, 'Stundennachweis', ('Vom Handy ' + [char]0x00FC + 'bernommen: ' + (Format-HandyTage $neu)), 'Info')
                    Start-Hintergrundsync
                    Register-HotspotAus
                    $script:LetzterVersuch = Get-Date
                    & $aktualisiere
                }
            } catch {
                Write-Protokoll "Automatische Uebernahme vom Handy: $($_.Exception.Message)"
            } finally {
                $script:AutoLaeuft = $false
                if ($null -eq $script:AutoSuche) { try { & $zeigeStatus } catch { } }
            }
        })
        $autoTimer.Start()

        # Nachrichten von weiteren Starts (Entsperren, Doppelklick auf die EXE)
        $post = New-Object System.Windows.Forms.Timer
        $post.Interval = 500
        $post.Add_Tick({
            if ($evZeigen.WaitOne(0)) { & $zeigen }
            if ($evNeustart.WaitOne(0)) {
                # Update eingespielt: beenden, das Update startet die neue Version
                $script:Beenden = $true
                    $tray.Visible = $false
                [System.Windows.Forms.Application]::Exit()
            }
            if ($evPruefen.WaitOne(0) -and (& $brauchtBeginn) -and (Test-FensterBeimStart)) { & $zeigen }
        })
        $post.Start()

        & $aktualisiere
        & $pruefeOffen
        & $zeigeStatus
        $uhr.Start()
        # Nach einem Update kurz Bescheid geben
        $usStart = Get-UpdateStatus
        if ($usStart -and $usStart.Stand -eq 'installiert' -and -not $usStart.Gemeldet) {
            $tray.ShowBalloonTip(6000, 'Stundennachweis', [string]$usStart.Text, 'Info')
            $usStart.Gemeldet = $true
            try { ($usStart | ConvertTo-Json) | Set-Content -LiteralPath $UpdateStatusDatei -Encoding UTF8 } catch { }
        }
        # Erstinbetriebnahme: Excel-Datei oder Handy-Code fehlen noch -> Einrichtungsassistent
        $ersteinrichtung = (-not (Test-EinrichtungFertig)) -and ((-not (Get-DateiVorlage)) -or ((Get-FensterEinst).HandyCode -notmatch '^\d{6}$'))
        if ($ersteinrichtung) {
            Write-Protokoll 'Einrichtung noch nicht abgeschlossen - starte den Einrichtungsassistenten.'
            & $zeigeAssistent
        } elseif ($Modus -eq 'Zeigen' -or ((& $brauchtBeginn) -and (Test-FensterBeimStart))) { & $zeigen }
        # Noch keine Excel-Datei gewaehlt? Dann gleich die Einstellungen oeffnen.
        if (-not $ersteinrichtung -and -not (Get-DateiVorlage)) {
            Write-Protokoll 'Keine Excel-Datei eingestellt - oeffne die Einstellungen.'
            & $zeigeEinstellungen
            $eErgebnis.ForeColor = [System.Drawing.Color]::DarkRed
            $eErgebnis.Text = 'Bitte zuerst die Excel-Datei (Stundennachweis) ausw' + [char]0x00E4 + 'hlen und speichern.'
        }

        [System.Windows.Forms.Application]::Run()

        $post.Stop(); $uhr.Stop(); $timer.Stop(); $autoTimer.Stop()
        $tray.Visible = $false
        $tray.Dispose()
        $f.Dispose()
    } finally {
        $appMutex.ReleaseMutex()
        $appMutex.Dispose()
        $evZeigen.Dispose(); $evPruefen.Dispose()
    }
}

# ---------------------------------------------------------------- Start

$mutex = New-Object System.Threading.Mutex($false, 'Local\Stundennachweis')
$hatMutex = $false
try {
    # Beim Herunterfahren wird KEINE Uhrzeit mehr erfasst - Kommen/Gehen kommen nur noch aus der App.
    # Es werden nur noch offene Tage in die Excel-Datei uebertragen (siehe unten).
    $Einst = Get-Einstellungen
    # Die App laeuft den ganzen Tag - ausserhalb der Sperre fuer die Excel-Uebertragung.
    if ($Aktion -eq 'Kommen') { Start-App 'Pruefen'; return }
    if ($Aktion -eq 'Beginn') { Start-App 'Zeigen'; return }
    if ($Aktion -eq 'Hotspot') { Invoke-HotspotStart; return }
    if ($Aktion -eq 'Update') { [void](Invoke-Update); return }
    if ($Aktion -eq 'BluetoothHolen') { Invoke-BluetoothHolen; return }
    if ($Aktion -eq 'BluetoothTest') { Invoke-BluetoothTest; return }
    if ($Aktion -eq 'BluetoothJetzt') { Invoke-BluetoothHolen 45000; return }
    if ($Aktion -eq 'Einrichten') { Invoke-Einrichtung; return }
    if ($Aktion -eq 'HotspotAus') {
        try { Stop-PcHotspot; Remove-Item -LiteralPath $HotspotDatei -ErrorAction SilentlyContinue; Write-Protokoll 'PC-Hotspot ausgeschaltet.' }
        catch { Write-Protokoll "PC-Hotspot ausschalten fehlgeschlagen: $($_.Exception.Message)" }
        return
    }

    try { $hatMutex = $mutex.WaitOne([TimeSpan]::FromMinutes(5)) } catch [System.Threading.AbandonedMutexException] { $hatMutex = $true }
    if (-not $hatMutex) { Write-Protokoll 'Ein anderer Lauf ist noch aktiv - abgebrochen.'; return }

    switch ($Aktion) {
        'Herunterfahren' { Invoke-Sync }
        'Sync'           { Invoke-Sync }
    }
} catch {
    Write-Protokoll "FEHLER: $($_.Exception.Message)"
    exit 1
} finally {
    if ($hatMutex) { $mutex.ReleaseMutex() }
    $mutex.Dispose()
}
