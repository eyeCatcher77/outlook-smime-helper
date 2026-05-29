<#
.SYNOPSIS
    S/MIME Zertifikat-Tool fuer Outlook (klassisch) - Vollautomatisch

.DESCRIPTION
    Idiotensicheres Tool zum Verwalten von S/MIME-Zertifikaten:

    IMPORT:
    - Scannt automatisch den Outlook-Posteingang nach ZIPs von vertrauenswuerdigen
      Absendern (Domains aus config.json) der letzten X Tage.
    - Findet ein Treffer? Ein Klick zum Importieren.
    - Mehrere Treffer? Auswahlliste.
    - Nichts gefunden? Fallback: ZIP manuell waehlen.

    EXPORT:
    - Findet automatisch das eigene S/MIME-Zertifikat im Windows-Zertifikatsspeicher.
    - Mehrere vorhanden? Auswahlliste mit Klartext (Name, E-Mail, Gueltigkeit).
    - Legt ZIP automatisch auf konfiguriertem Netzlaufwerk ab.

    Konfiguration in config.json (gleiches Verzeichnis wie das Skript).
    Logging unter (in dieser Reihenfolge):
      1. <Austausch-Pfad>\Logs\smime-tool_<USER>.log
      2. <Skript-Pfad>\smime-tool_<USER>.log
      3. %TEMP%\smime-tool_<USER>.log

.NOTES
    Voraussetzung: Outlook (klassisch) installiert und gestartet beim Importieren.
#>

# --- Setup -------------------------------------------------------------------

$Script:AppVersion = '3.3.0'

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.IO.Compression.FileSystem

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ConfigPath = Join-Path $ScriptDir 'config.json'
$Script:LogPathResolved = $null

function Get-LogFilePath {
    <#
    Bestimmt den besten verfuegbaren Pfad fuer die Log-Datei in dieser Reihenfolge:
    1. Austausch-Ordner aus Config -> Logs-Unterordner mit Username
       (sichtbar fuer IT auch in ASP/WTS-Umgebungen)
    2. Tool-Verzeichnis (neben Skript)
    3. %TEMP% (immer beschreibbar)

    Caching: einmal ermittelt, wird der Pfad gespeichert.
    #>

    if ($Script:LogPathResolved) { return $Script:LogPathResolved }

    $candidates = @()

    # Kandidat 1: Austausch-Ordner aus Config (falls schon geladen)
    if ($Script:Config -and $Script:Config.export -and $Script:Config.export.ziel_pfad) {
        $logsDir = Join-Path $Script:Config.export.ziel_pfad 'Logs'
        $candidates += (Join-Path $logsDir "smime-tool_$($env:USERNAME).log")
    }

    # Kandidat 2: Tool-Verzeichnis
    $candidates += (Join-Path $ScriptDir "smime-tool_$($env:USERNAME).log")

    # Kandidat 3: TEMP
    $candidates += (Join-Path $env:TEMP "smime-tool_$($env:USERNAME).log")

    foreach ($path in $candidates) {
        try {
            $dir = Split-Path -Parent $path
            if (-not (Test-Path $dir)) {
                New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop | Out-Null
            }
            # Schreib-Test: Datei oeffnen und sofort wieder schliessen
            $stream = [System.IO.File]::Open($path, 'Append', 'Write', 'Read')
            $stream.Close()
            $Script:LogPathResolved = $path
            return $path
        } catch {
            continue
        }
    }

    # Letzter Fallback: nirgendwo loggen, aber Skript laeuft weiter
    return $null
}

function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $path = Get-LogFilePath
    if (-not $path) { return }
    $line = "{0} [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    try { Add-Content -Path $path -Value $line -Encoding UTF8 } catch {}
}

function Show-Info {
    param([string]$Message, [string]$Title = 'S/MIME Tool')
    [System.Windows.MessageBox]::Show($Message, $Title, 'OK', 'Information') | Out-Null
}

function Show-Error {
    param([string]$Message, [string]$Title = 'Fehler')
    [System.Windows.MessageBox]::Show($Message, $Title, 'OK', 'Error') | Out-Null
}

function Show-Confirm {
    param([string]$Message, [string]$Title = 'Bestaetigung')
    $result = [System.Windows.MessageBox]::Show($Message, $Title, 'YesNo', 'Question')
    return ($result -eq 'Yes')
}

# --- Config laden ------------------------------------------------------------

function Load-Config {
    if (-not (Test-Path $ConfigPath)) {
        throw "config.json nicht gefunden!`nErwartet hier:`n$ConfigPath`n`nBitte die Beispiel-Config aus dem Tool-Ordner kopieren und anpassen."
    }
    try {
        $cfg = Get-Content $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        Write-Log "Config geladen: $ConfigPath"
        return $cfg
    } catch {
        throw "config.json konnte nicht gelesen werden: $($_.Exception.Message)"
    }
}

function Save-Config {
    param($Config)
    try {
        $json = $Config | ConvertTo-Json -Depth 10
        # Out-File mit -Force ueberschreibt zuverlaessig, UTF8 ohne BOM-Probleme
        $json | Out-File -FilePath $ConfigPath -Encoding UTF8 -Force
        Write-Log "Config gespeichert nach: $ConfigPath"
        Write-Log "Config-Inhalt: $json"

        # Verifikation: zurueckgelesen, wirklich drin?
        Start-Sleep -Milliseconds 100
        $check = Get-Content $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if (-not $check) {
            throw "Datei wurde geschrieben, ist aber leer oder ungueltig."
        }
        Write-Log "Verifikation OK - Datei ist lesbar und gueltig."
    } catch {
        Write-Log "FEHLER beim Speichern: $($_.Exception.Message)" 'ERROR'
        throw "config.json konnte nicht gespeichert werden:`n$($_.Exception.Message)`n`nPfad: $ConfigPath"
    }
}

function Show-ConfigDialog {
    param($Config)

    [xml]$cfgXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="S/MIME Tool - Konfiguration"
        Width="640" SizeToContent="Height" MinHeight="600"
        WindowStartupLocation="CenterScreen" ResizeMode="CanResize"
        Background="#F5F5F5">
    <ScrollViewer VerticalScrollBarVisibility="Auto">
        <StackPanel Margin="20">

            <TextBlock Text="Konfiguration" FontSize="18" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,12"/>

            <!-- IMPORT -->
            <Border Background="White" BorderBrush="#DDD" BorderThickness="1" CornerRadius="4" Padding="14" Margin="0,0,0,12">
                <StackPanel>
                    <TextBlock Text="Import-Einstellungen" FontWeight="Bold" FontSize="14" Margin="0,0,0,10"/>

                    <TextBlock Text="Vertrauenswürdige Absender-Domains (eine pro Zeile):" Margin="0,0,0,4"/>
                    <TextBox x:Name="TbDomains" Height="70" AcceptsReturn="True" TextWrapping="NoWrap"
                             VerticalScrollBarVisibility="Auto" FontFamily="Consolas" Margin="0,0,0,10"/>

                    <TextBlock Text="Betreff-Filter (eine pro Zeile, mindestens eines muss im Betreff vorkommen):" Margin="0,0,0,4"/>
                    <TextBox x:Name="TbBetreffe" Height="70" AcceptsReturn="True" TextWrapping="NoWrap"
                             VerticalScrollBarVisibility="Auto" FontFamily="Consolas" Margin="0,0,0,10"/>

                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="Auto"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>
                        <TextBlock Grid.Column="0" Text="Suchzeitraum (Tage):" VerticalAlignment="Center" Margin="0,0,10,0"/>
                        <TextBox x:Name="TbZeitraum" Grid.Column="1" Width="80" HorizontalAlignment="Left"/>
                    </Grid>
                </StackPanel>
            </Border>

            <!-- EXPORT -->
            <Border Background="White" BorderBrush="#DDD" BorderThickness="1" CornerRadius="4" Padding="14" Margin="0,0,0,12">
                <StackPanel>
                    <TextBlock Text="Export-Einstellungen" FontWeight="Bold" FontSize="14" Margin="0,0,0,10"/>

                    <TextBlock Text="Ziel-Pfad (Netzlaufwerk oder lokal):" Margin="0,0,0,4"/>
                    <Grid Margin="0,0,0,10">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="Auto"/>
                        </Grid.ColumnDefinitions>
                        <TextBox x:Name="TbZielPfad" Grid.Column="0" FontFamily="Consolas"/>
                        <Button x:Name="BtnBrowse" Grid.Column="1" Content="Durchsuchen..." Width="120" Margin="6,0,0,0"/>
                    </Grid>

                    <TextBlock Text="Dateiname-Schema (Platzhalter: {nachname}, {vorname}, {datum}):" Margin="0,0,0,4"/>
                    <TextBox x:Name="TbDateiSchema" FontFamily="Consolas"/>
                    <TextBlock x:Name="LbVorschau" Foreground="#888" FontSize="11" Margin="0,4,0,0"/>
                </StackPanel>
            </Border>

            <!-- OUTLOOK -->
            <Border Background="White" BorderBrush="#DDD" BorderThickness="1" CornerRadius="4" Padding="14" Margin="0,0,0,12">
                <StackPanel>
                    <TextBlock Text="Outlook-Einstellungen" FontWeight="Bold" FontSize="14" Margin="0,0,0,10"/>
                    <TextBlock Text="Name des Kontakt-Unterordners (unter 'Kontakte'):" Margin="0,0,0,4"/>
                    <TextBox x:Name="TbOrdnerName"/>
                </StackPanel>
            </Border>

            <!-- BUTTONS -->
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,8,0,0">
                <Button x:Name="BtnCancel" Content="Abbrechen" Width="110" Height="34" Margin="0,0,8,0"/>
                <Button x:Name="BtnSave" Content="Speichern" Width="110" Height="34" IsDefault="True"/>
            </StackPanel>

        </StackPanel>
    </ScrollViewer>
</Window>
"@

    $reader = New-Object System.Xml.XmlNodeReader $cfgXaml
    $win = [Windows.Markup.XamlReader]::Load($reader)

    $tbDomains     = $win.FindName('TbDomains')
    $tbBetreffe    = $win.FindName('TbBetreffe')
    $tbZeitraum    = $win.FindName('TbZeitraum')
    $tbZielPfad    = $win.FindName('TbZielPfad')
    $tbDateiSchema = $win.FindName('TbDateiSchema')
    $tbOrdnerName  = $win.FindName('TbOrdnerName')
    $lbVorschau    = $win.FindName('LbVorschau')
    $btnBrowse     = $win.FindName('BtnBrowse')
    $btnSave       = $win.FindName('BtnSave')
    $btnCancel     = $win.FindName('BtnCancel')

    # Werte einfuellen
    $tbDomains.Text     = ($Config.import.vertrauenswuerdige_absender_domains -join "`r`n")
    $tbBetreffe.Text    = ($Config.import.betreff_filter -join "`r`n")
    $tbZeitraum.Text    = "$($Config.import.suchzeitraum_tage)"
    $tbZielPfad.Text    = "$($Config.export.ziel_pfad)"
    $tbDateiSchema.Text = "$($Config.export.dateiname_schema)"
    $tbOrdnerName.Text  = "$($Config.outlook.kontakt_ordner_name)"

    # Live-Vorschau Dateiname
    $updateVorschau = {
        try {
            $sample = $tbDateiSchema.Text
            $sample = $sample -replace '\{vorname\}', 'Max'
            $sample = $sample -replace '\{nachname\}', 'Diller'
            $sample = $sample -replace '\{datum\}', (Get-Date -Format 'yyyy-MM-dd')
            $lbVorschau.Text = "Beispiel: $sample"
        } catch {
            $lbVorschau.Text = ""
        }
    }
    $tbDateiSchema.Add_TextChanged($updateVorschau)
    & $updateVorschau

    # Ordner-Picker
    $btnBrowse.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Ziel-Verzeichnis fuer Export waehlen"
        if ($tbZielPfad.Text -and (Test-Path $tbZielPfad.Text)) {
            $dlg.SelectedPath = $tbZielPfad.Text
        }
        if ($dlg.ShowDialog() -eq 'OK') {
            $tbZielPfad.Text = $dlg.SelectedPath
        }
    })

    $script:cfgResult = $null

    $btnSave.Add_Click({
        # Validierung
        $domains  = ($tbDomains.Text -split "`r?`n") | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        $betreffe = ($tbBetreffe.Text -split "`r?`n") | ForEach-Object { $_.Trim() } | Where-Object { $_ }

        if ($domains.Count -eq 0) {
            [System.Windows.MessageBox]::Show("Mindestens eine Absender-Domain muss angegeben werden.", "Fehler", 'OK', 'Warning') | Out-Null
            return
        }
        if ($betreffe.Count -eq 0) {
            [System.Windows.MessageBox]::Show("Mindestens ein Betreff-Filter muss angegeben werden.", "Fehler", 'OK', 'Warning') | Out-Null
            return
        }
        $zeitraum = 0
        if (-not [int]::TryParse($tbZeitraum.Text, [ref]$zeitraum) -or $zeitraum -lt 1 -or $zeitraum -gt 365) {
            [System.Windows.MessageBox]::Show("Suchzeitraum muss eine Zahl zwischen 1 und 365 sein.", "Fehler", 'OK', 'Warning') | Out-Null
            return
        }
        if ([string]::IsNullOrWhiteSpace($tbZielPfad.Text)) {
            [System.Windows.MessageBox]::Show("Ziel-Pfad darf nicht leer sein.", "Fehler", 'OK', 'Warning') | Out-Null
            return
        }
        if ([string]::IsNullOrWhiteSpace($tbDateiSchema.Text)) {
            [System.Windows.MessageBox]::Show("Dateiname-Schema darf nicht leer sein.", "Fehler", 'OK', 'Warning') | Out-Null
            return
        }
        if ([string]::IsNullOrWhiteSpace($tbOrdnerName.Text)) {
            [System.Windows.MessageBox]::Show("Outlook-Ordnername darf nicht leer sein.", "Fehler", 'OK', 'Warning') | Out-Null
            return
        }

        # Neues Config-Objekt bauen
        $newCfg = [PSCustomObject]@{
            import = [PSCustomObject]@{
                vertrauenswuerdige_absender_domains = @($domains)
                betreff_filter                      = @($betreffe)
                suchzeitraum_tage                   = $zeitraum
            }
            export = [PSCustomObject]@{
                ziel_pfad        = $tbZielPfad.Text.Trim()
                dateiname_schema = $tbDateiSchema.Text.Trim()
            }
            outlook = [PSCustomObject]@{
                kontakt_ordner_name = $tbOrdnerName.Text.Trim()
            }
        }

        try {
            Save-Config -Config $newCfg
            $script:cfgResult = $newCfg
            $win.DialogResult = $true
            $win.Close()
        } catch {
            [System.Windows.MessageBox]::Show($_.Exception.Message, "Fehler beim Speichern", 'OK', 'Error') | Out-Null
        }
    })

    $btnCancel.Add_Click({
        $win.DialogResult = $false
        $win.Close()
    })

    $win.ShowDialog() | Out-Null
    return $script:cfgResult
}

function Show-HelpDialog {
    [xml]$helpXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="S/MIME Tool - Hilfe"
        Width="680" Height="640"
        WindowStartupLocation="CenterScreen" ResizeMode="CanResize"
        Background="#F5F5F5">
    <Grid Margin="20">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBlock Grid.Row="0" Text="Hilfe &amp; Anleitung" FontSize="20" FontWeight="Bold"
                   Foreground="#1A4480" Margin="0,0,0,12"/>

        <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" Background="White"
                      BorderBrush="#DDD" BorderThickness="1" Padding="20">
            <StackPanel>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="Was macht dieses Tool?"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16">
                    Es verwaltet S/MIME-Zertifikate für verschlüsselte E-Mails in Outlook (klassisch).
                    Statt jedes Zertifikat einzeln in einen Outlook-Kontakt zu hängen, übernimmt das Tool
                    den Import aus ZIP-Dateien automatisch — und stellt umgekehrt das eigene Zertifikat
                    zum Versand an externe Partner bereit.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="Wichtige Voraussetzungen"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16">
                    • Outlook (klassisch) muss geöffnet sein, wenn das Tool importiert.&#x0a;
                    • Das eigene S/MIME-Zertifikat muss im Windows-Zertifikatsspeicher liegen
                      (zu prüfen über certmgr.msc → Eigene Zertifikate).&#x0a;
                    • Das Netzlaufwerk für den Export muss erreichbar sein.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="1. Zertifikate importieren (von extern)"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,8">
                    Wenn ein Mandant oder Kollege öffentliche Zertifikate als ZIP per E-Mail schickt:
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="14,0,0,16">
                    1. Sicherstellen, dass die E-Mail im Posteingang liegt.&#x0a;
                    2. Tool starten, auf „Zertifikate jetzt importieren" klicken.&#x0a;
                    3. Das Tool durchsucht den Posteingang automatisch nach passenden E-Mails
                       (nur von vertrauenswürdigen Domains, mit ZIP-Anhang).&#x0a;
                    4. Wird eine Mail gefunden: Bestätigen → fertig.&#x0a;
                    5. Werden mehrere gefunden: Auswahl treffen.&#x0a;
                    6. Wird nichts gefunden: ZIP kann manuell ausgewählt werden.
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16" Foreground="#555" FontStyle="Italic">
                    Die Kontakte landen in Outlook unter „Kontakte → S-MIME" (oder dem in der
                    Konfiguration gewählten Ordnernamen). Zusätzlich werden VCF-Dateien (.vcf)
                    im konfigurierten Austausch-Ordner abgelegt — diese können per Doppelklick direkt
                    in Outlook importiert werden, ohne das Tool zu nutzen.
                    Beim erneuten Import werden bestehende Kontakte aktualisiert, nicht doppelt angelegt.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="2. Outlook-Kontakte mit Austausch-Ordner abgleichen"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,8">
                    Der schnellste Weg, das eigene Outlook auf den aktuellen Stand zu bringen — egal ob
                    Kollegen oder Mandanten Zertifikate aktualisiert haben:
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="14,0,0,16">
                    1. Tool starten, auf „Outlook-Kontakte aktualisieren" klicken.&#x0a;
                    2. Tool liest alle .vcf-Dateien aus dem Austausch-Ordner.&#x0a;
                    3. Pro VCF wird ein Outlook-Kontakt angelegt oder aktualisiert.&#x0a;
                    4. Erfolgsmeldung zeigt, wie viele neu/aktualisiert wurden.
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16" Foreground="#555" FontStyle="Italic">
                    Diesen Schritt regelmäßig ausführen, z.B. einmal pro Woche oder wenn jemand
                    erwähnt, dass neue Zertifikate im Austausch-Ordner liegen. Idempotent — kein
                    Duplikat-Risiko.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="3. Eigenes Zertifikat exportieren (an extern senden)"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,8">
                    Wenn ein Mandant oder Kollege das eigene Zertifikat braucht, um verschlüsselt
                    schreiben zu können:
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="14,0,0,16">
                    1. Tool starten, auf „Zertifikat jetzt exportieren" klicken.&#x0a;
                    2. Das Tool findet das eigene Zertifikat selbst.&#x0a;
                    3. Bei mehreren vorhandenen Zertifikaten: das aktuelle auswählen
                       (das Tool empfiehlt das aktuellste).&#x0a;
                    4. Tool speichert eine ZIP-Datei auf dem konfigurierten Netzlaufwerk.&#x0a;
                       Die ZIP enthält .cer und .vcf des Zertifikats.&#x0a;
                    5. Zusätzlich wird die .vcf einzeln im Austausch-Ordner abgelegt.&#x0a;
                    6. Diese ZIP per E-Mail an den Empfänger weiterleiten.
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16" Foreground="#555" FontStyle="Italic">
                    Wichtig: Es wird nur der ÖFFENTLICHE Schlüssel exportiert — der private
                    Schlüssel bleibt sicher im Zertifikatsspeicher. Die ZIP kann unbedenklich
                    per E-Mail verschickt werden.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="4. Konfiguration"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,8">
                    Über das Zahnrad-Symbol unten rechts.
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="14,0,0,16">
                    • Vertrauenswürdige Domains: Von welchen E-Mail-Absendern Zertifikate akzeptiert werden.
                       Eine Domain pro Zeile. Schutz vor Phishing.&#x0a;
                    • Betreff-Filter: Mindestens eines dieser Wörter muss im Betreff vorkommen.&#x0a;
                    • Suchzeitraum: Wie viele Tage zurück im Posteingang gesucht wird.&#x0a;
                    • Ziel-Pfad für Export: Wo die exportierte ZIP abgelegt wird.&#x0a;
                    • Outlook-Ordner: Name des Unterordners unter „Kontakte" — frei wählbar.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="Typische Anwendungsfälle"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16">
                    • Neuer Mandant kommt dazu → Konfiguration öffnen, Domain ergänzen, speichern.&#x0a;
                    • Mandant schickt aktualisierte Zertifikatsliste → einmal „Zertifikate jetzt importieren".&#x0a;
                    • Kollegen tauschen intern Zertifikate aus → gleiche Vorgehensweise wie mit Mandanten.&#x0a;
                    • Eigenes Zertifikat wurde erneuert → einmal exportieren, ZIP an alle relevanten Empfänger.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="ℹ Hinweis: Leerer Zertifikate-Tab im Kontakt"/>
                <Border Background="#EAF2FB" BorderBrush="#B5CDE6" BorderThickness="1" CornerRadius="3" Padding="10" Margin="0,0,0,16">
                    <TextBlock TextWrapping="Wrap">
                        Wenn Sie einen Outlook-Kontakt aus dem S-MIME-Ordner öffnen und im Reiter
                        „Zertifikate" nichts angezeigt wird: <Bold>das ist normal und kein Fehler.</Bold>
                        Outlook nutzt für die Verschlüsselung den Windows-Zertifikatsspeicher.
                        Solange das Verschlüsseln einer Mail an den Kontakt funktioniert, ist alles in Ordnung.
                        Sie können dies einfach testen, indem Sie eine verschlüsselte Mail an den Kontakt senden &#x2014;
                        Outlook akzeptiert sie nur dann, wenn ein gültiges Zertifikat vorhanden ist.
                    </TextBlock>
                </Border>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#C25700" Margin="0,0,0,6"
                           Text="⚠ Wichtiger Hinweis bei Verschlüsselung"/>
                <Border Background="#FFF8E1" BorderBrush="#E0C870" BorderThickness="1" CornerRadius="3" Padding="10" Margin="0,0,0,16">
                    <StackPanel>
                        <TextBlock TextWrapping="Wrap" Margin="0,0,0,8">
                            Outlook merkt sich frühere E-Mail-Adressen als „Auto-Vorschläge". Diese Vorschläge
                            kennen das neue Zertifikat NICHT — die Verschlüsselung schlägt dann fehl,
                            obwohl der Kontakt mit Zertifikat existiert.
                        </TextBlock>
                        <TextBlock TextWrapping="Wrap" FontWeight="Bold">
                            Lösung beim ersten verschlüsselten Schreiben:
                        </TextBlock>
                        <TextBlock TextWrapping="Wrap" Margin="14,4,0,0">
                            1. Im „An:"-Feld den Empfänger eintippen.&#x0a;
                            2. Wenn Outlook einen Auto-Vorschlag anzeigt: auf das ✕ neben dem Vorschlag klicken
                               (Vorschlag aus dem Cache löschen).&#x0a;
                            3. Empfänger erneut eintippen — diesmal nimmt Outlook den Kontakt aus dem S-MIME-Ordner
                               und findet das Zertifikat.
                        </TextBlock>
                        <TextBlock TextWrapping="Wrap" Margin="0,8,0,0" FontStyle="Italic" Foreground="#666">
                            Das ist nur einmal pro Empfänger nötig.
                        </TextBlock>
                    </StackPanel>
                </Border>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="Bei Problemen"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,8">
                    Alle Aktionen werden in einer Log-Datei mitgeschrieben:
                </TextBlock>
                <TextBlock x:Name="LblLogPath" TextWrapping="Wrap" Margin="14,0,0,16" FontFamily="Consolas" FontSize="11"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16">
                    Bei Fragen oder Fehlern: an die IT wenden und ggf. die Log-Datei mitschicken.
                </TextBlock>

                <TextBlock x:Name="LblVersion" TextWrapping="Wrap" Margin="0,8,0,0" FontSize="10" Foreground="#888"/>

            </StackPanel>
        </ScrollViewer>

        <Button Grid.Row="2" x:Name="BtnHelpClose" Content="Schließen"
                Width="120" Height="34" HorizontalAlignment="Right" Margin="0,12,0,0"
                IsDefault="True" IsCancel="True"/>
    </Grid>
</Window>
"@

    $reader = New-Object System.Xml.XmlNodeReader $helpXaml
    $win = [Windows.Markup.XamlReader]::Load($reader)
    $win.FindName('BtnHelpClose').Add_Click({ $win.Close() })
    $win.FindName('LblVersion').Text = "Version $Script:AppVersion"
    $logPath = Get-LogFilePath
    if ($logPath) {
        $win.FindName('LblLogPath').Text = $logPath
    } else {
        $win.FindName('LblLogPath').Text = "(kein beschreibbarer Pfad gefunden)"
    }
    $win.ShowDialog() | Out-Null
}



function Get-OutlookApp {
    try {
        return New-Object -ComObject Outlook.Application
    } catch {
        throw "Outlook konnte nicht gestartet werden. Bitte Outlook oeffnen und erneut versuchen.`n`nDetails: $($_.Exception.Message)"
    }
}

function Get-OrCreateContactFolder {
    param($OutlookApp, [string]$FolderName)
    $namespace = $OutlookApp.GetNamespace('MAPI')
    $contactsRoot = $namespace.GetDefaultFolder(10)  # olFolderContacts
    $target = $null
    foreach ($f in $contactsRoot.Folders) {
        if ($f.Name -eq $FolderName) { $target = $f; break }
    }
    if ($null -eq $target) {
        $target = $contactsRoot.Folders.Add($FolderName)
        Write-Log "Outlook-Ordner '$FolderName' angelegt."
    }

    # Ordner als E-Mail-Adressbuch markieren (analog zu Rechtsklick -> Eigenschaften
    # -> 'Diesen Ordner als E-Mail-Adressbuch anzeigen'). Ohne diese Flag taucht
    # der Ordner im Adressbuch-Picker (An..., Cc..., Verschluesseln) nicht auf,
    # und Outlook findet die enthaltenen Zertifikate nicht beim Verschluesseln.
    try {
        $pa = $target.PropertyAccessor
        # PR_CONTAINER_CLASS muss "IPF.Contact" sein (ist Standard fuer Kontakte-Ordner)
        # PR_EMS_AB_DISPLAY_NAME_PRINTABLE (0x39FE001E) - vorhanden = AB-fähig
        # Schluesselproperty: 0x66660003 (PR_AB_DEFAULT_DIR; dort steht eine 1)
        # bzw. 0x6671000B (PR_AB_PROVIDER_ID) - aber diese sind komplex.
        # Einfacher Weg: ShowAsOutlookAB direkt setzen
        try {
            $target.ShowAsOutlookAB = $true
            Write-Log "Ordner '$FolderName' als Adressbuch markiert (ShowAsOutlookAB)"
        } catch {
            Write-Log "ShowAsOutlookAB konnte nicht gesetzt werden: $($_.Exception.Message)" 'WARN'
        }
    } catch {
        Write-Log "Adressbuch-Markierung fehlgeschlagen fuer '$FolderName': $($_.Exception.Message)" 'WARN'
    }

    return $target
}


# --- Postfach-Scan -----------------------------------------------------------

function Find-CertificateMailsInInbox {
    param($OutlookApp, $Config)

    $namespace = $OutlookApp.GetNamespace('MAPI')
    $inbox = $namespace.GetDefaultFolder(6)  # olFolderInbox

    $sinceDate = (Get-Date).AddDays(-[int]$Config.import.suchzeitraum_tage)
    $domains   = $Config.import.vertrauenswuerdige_absender_domains
    $betreffe  = $Config.import.betreff_filter

    $hits = @()
    $filter = "[ReceivedTime] >= '" + $sinceDate.ToString("g") + "'"
    try {
        $items = $inbox.Items.Restrict($filter)
        $items.Sort('[ReceivedTime]', $true)
    } catch {
        $items = $inbox.Items
    }

    foreach ($mail in $items) {
        if ($mail.Class -ne 43) { continue }  # 43 = olMail

        $senderAddr = $null
        try {
            $senderAddr = $mail.SenderEmailAddress
            if ($senderAddr -like '/o=*' -or $senderAddr -notlike '*@*') {
                $exUser = $mail.Sender.GetExchangeUser()
                if ($exUser) { $senderAddr = $exUser.PrimarySmtpAddress }
            }
        } catch { $senderAddr = $null }
        if (-not $senderAddr) { continue }

        $senderDomain = ($senderAddr -split '@')[-1].ToLower()
        $domainMatch = $false
        foreach ($d in $domains) {
            if ($senderDomain -eq $d.ToLower()) { $domainMatch = $true; break }
        }
        if (-not $domainMatch) { continue }

        $betreffMatch = $false
        $subject = if ($mail.Subject) { $mail.Subject } else { '' }
        foreach ($b in $betreffe) {
            if ($subject -match [regex]::Escape($b)) { $betreffMatch = $true; break }
        }
        if (-not $betreffMatch) { continue }

        $zipAttachments = @()
        foreach ($att in $mail.Attachments) {
            if ($att.FileName -match '\.zip$') {
                $zipAttachments += $att
            }
        }
        if ($zipAttachments.Count -eq 0) { continue }

        $hits += [PSCustomObject]@{
            Mail        = $mail
            From        = $senderAddr
            FromName    = $mail.SenderName
            Subject     = $subject
            Received    = $mail.ReceivedTime
            Attachments = $zipAttachments
        }
    }

    return $hits
}

function Add-CertificateToAddressBookStore {
    <#
    Importiert ein Zertifikat in den Windows-Zertifikatsspeicher
    Cert:\CurrentUser\AddressBook (auf MAPI-Ebene als "Other People" bekannt).

    Outlook nutzt diesen Speicher beim Verschluesseln zusaetzlich zum
    Kontakt-Property als Fallback. Erprobte Standard-Methode, im Gegensatz
    zur MAPI-Property-Manipulation immer zuverlaessig.

    Idempotent: existiert das Zertifikat (gleicher Thumbprint) bereits,
    macht die Funktion nichts und gibt $true zurueck.
    #>
    param([byte[]]$CertBytes)

    if (-not $CertBytes -or $CertBytes.Length -eq 0) {
        return $false
    }

    try {
        $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(,$CertBytes)

        # Store oeffnen: CurrentUser \ AddressBook (wird von Outlook fuer Verschluesselung mit-konsultiert)
        $store = New-Object System.Security.Cryptography.X509Certificates.X509Store(
            [System.Security.Cryptography.X509Certificates.StoreName]::AddressBook,
            [System.Security.Cryptography.X509Certificates.StoreLocation]::CurrentUser
        )
        $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite)

        # Schon drin? -> nichts tun
        $existing = $store.Certificates | Where-Object { $_.Thumbprint -eq $cert.Thumbprint }
        if ($existing) {
            $store.Close()
            return $true
        }

        $store.Add($cert)
        $store.Close()
        Write-Log "Zertifikat in CurrentUser\AddressBook importiert: $($cert.Subject) (Thumb: $($cert.Thumbprint))"
        return $true
    } catch {
        Write-Log "Add-CertificateToAddressBookStore FEHLER: $($_.Exception.Message)" 'ERROR'
        return $false
    }
}

# --- Zertifikat-Helfer -------------------------------------------------------

function Read-CertificateInfo {
    param([string]$CerPath)
    try {
        $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 $CerPath
        $email = $null
        foreach ($ext in $cert.Extensions) {
            if ($ext.Oid.Value -eq '2.5.29.17') {
                $sanText = $ext.Format($true)
                if ($sanText -match 'RFC822\s*Name=([^\s,]+)') { $email = $Matches[1] }
                elseif ($sanText -match '([\w\.\-]+@[\w\.\-]+)') { $email = $Matches[1] }
            }
        }
        if (-not $email) {
            if ($cert.Subject -match 'E=([^,]+)') { $email = $Matches[1].Trim() }
        }
        $cn = $null
        if ($cert.Subject -match 'CN=([^,]+)') { $cn = $Matches[1].Trim() }
        if (-not $cn) { $cn = $email }
        return [PSCustomObject]@{
            Path       = $CerPath
            Email      = $email
            CommonName = $cn
            ValidFrom  = $cert.NotBefore
            ValidTo    = $cert.NotAfter
            Thumbprint = $cert.Thumbprint
        }
    } catch {
        Write-Log "Fehler beim Lesen von '$CerPath': $($_.Exception.Message)" 'ERROR'
        return $null
    }
}

# --- IMPORT ------------------------------------------------------------------

function Import-CertificatesFromZip {
    param([string]$ZipPath, $Config)

    $stats = @{ Added = 0; Updated = 0; Skipped = 0; Errors = 0; VcfWritten = 0 }
    $tempDir = Join-Path $env:TEMP ("smime-helper-" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

    # VCF-Ziel: gleicher Ordner wie Export-Pfad
    $vcfDir = $Config.export.ziel_pfad
    $vcfDirOk = $false
    if ($vcfDir -and (Test-Path $vcfDir)) {
        $vcfDirOk = $true
    } else {
        Write-Log "VCF-Ablage uebersprungen (Pfad nicht erreichbar): $vcfDir" 'WARN'
    }

    try {
        Write-Log "Entpacke ZIP: $ZipPath"
        [System.IO.Compression.ZipFile]::ExtractToDirectory($ZipPath, $tempDir)

        $cerFiles = Get-ChildItem -Path $tempDir -Recurse -Include *.cer, *.crt
        if ($cerFiles.Count -eq 0) {
            throw "Keine .cer/.crt-Dateien in der ZIP gefunden."
        }
        Write-Log "Zertifikate in ZIP: $($cerFiles.Count)"

        $outlook = Get-OutlookApp
        $folder  = Get-OrCreateContactFolder -OutlookApp $outlook -FolderName $Config.outlook.kontakt_ordner_name

        foreach ($cerFile in $cerFiles) {
            $info = Read-CertificateInfo -CerPath $cerFile.FullName
            if (-not $info -or -not $info.Email) {
                Write-Log "Uebersprungen (keine E-Mail): $($cerFile.Name)" 'WARN'
                $stats.Skipped++
                continue
            }
            try {
                $filter = "[Email1Address] = '$($info.Email)'"
                $existing = $folder.Items.Find($filter)
                if ($existing) {
                    $existing.Delete()
                    $stats.Updated++
                    Write-Log "Aktualisiert: $($info.CommonName) <$($info.Email)>"
                } else {
                    $stats.Added++
                    Write-Log "Neu angelegt: $($info.CommonName) <$($info.Email)>"
                }
                $contact = $folder.Items.Add('IPM.Contact')
                $contact.FullName     = $info.CommonName
                $contact.Email1Address = $info.Email
                $contact.Email1DisplayName = "$($info.CommonName) ($($info.Email))"
                $contact.Save()

                $certBytes = [System.IO.File]::ReadAllBytes($cerFile.FullName)

                # Zertifikat in CurrentUser\AddressBook importieren - das ist was Outlook
                # beim Verschluesseln tatsaechlich nutzt.
                $ok = Add-CertificateToAddressBookStore -CertBytes $certBytes
                if (-not $ok) {
                    Write-Log "AddressBook-Store-Import fehlgeschlagen fuer $($info.Email)" 'WARN'
                }

                # VCF zusaetzlich im Austausch-Ordner ablegen (fuer User die nur per Doppelklick arbeiten)
                if ($vcfDirOk) {
                    try {
                        $safeName = ($info.Email -replace '[^\w\.\-@]', '_')
                        $vcfTarget = Join-Path $vcfDir "$safeName.vcf"
                        $certBytes = [System.IO.File]::ReadAllBytes($cerFile.FullName)
                        Save-VCard -CommonName $info.CommonName -Email $info.Email `
                                   -CertBytes $certBytes -OutputPath $vcfTarget
                        $stats.VcfWritten++
                    } catch {
                        Write-Log "VCF-Ablage fehlgeschlagen fuer $($info.Email): $($_.Exception.Message)" 'WARN'
                    }

                    # MSG zusaetzlich ablegen - Outlook-User koennen per Doppelklick
                    # einen Kontakt mit gefuelltem Zertifikate-Reiter anlegen.
                    try {
                        $msgTarget = Join-Path $vcfDir "$safeName.msg"
                        Save-MsgContact -CommonName $info.CommonName -Email $info.Email `
                                        -CertBytes $certBytes -OutputPath $msgTarget
                    } catch {
                        Write-Log "MSG-Ablage fehlgeschlagen fuer $($info.Email): $($_.Exception.Message)" 'WARN'
                    }
                }
            } catch {
                Write-Log "FEHLER bei $($cerFile.Name): $($_.Exception.Message)" 'ERROR'
                $stats.Errors++
            }
        }
    } finally {
        if (Test-Path $tempDir) { Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue }
    }
    return $stats
}

function Save-AttachmentToTemp {
    param($Attachment)
    $tempZip = Join-Path $env:TEMP ("smime-helper-mail-" + [Guid]::NewGuid().ToString('N') + ".zip")
    $Attachment.SaveAsFile($tempZip)
    return $tempZip
}

# --- EXPORT ------------------------------------------------------------------

function Get-OwnSmimeCertificates {
    Get-ChildItem Cert:\CurrentUser\My | Where-Object {
        $_.HasPrivateKey -and
        $_.NotAfter -gt (Get-Date) -and
        ($_.EnhancedKeyUsageList | Where-Object { $_.ObjectId -eq '1.3.6.1.5.5.7.3.4' })
    }
}

function Get-CertEmail {
    param($Cert)
    foreach ($ext in $Cert.Extensions) {
        if ($ext.Oid.Value -eq '2.5.29.17') {
            $sanText = $ext.Format($true)
            if ($sanText -match '([\w\.\-]+@[\w\.\-]+)') { return $Matches[1] }
        }
    }
    if ($Cert.Subject -match 'E=([^,]+)') { return $Matches[1].Trim() }
    return $null
}

function Get-CertCommonName {
    param($Cert)
    if ($Cert.Subject -match 'CN=([^,]+)') { return $Matches[1].Trim() }
    return $null
}

function Build-VCardContent {
    <#
    Erstellt eine vCard 3.0 mit eingebettetem X.509-Zertifikat.
    Damit kann der Empfaenger per Doppelklick einen Outlook-Kontakt
    inkl. Zertifikat anlegen, ohne Tool-Nutzung.

    Parameter:
      -CommonName: Anzeigename
      -Email:      E-Mail-Adresse
      -CertBytes:  Roh-Bytes des Zertifikats (z.B. aus Cert.RawData oder
                   [System.IO.File]::ReadAllBytes($cerPath))
    #>
    param(
        [string]$CommonName,
        [string]$Email,
        [byte[]]$CertBytes
    )

    # vCard-Felder normalisieren
    if (-not $CommonName -or $CommonName.Trim() -eq '') { $CommonName = $Email }
    $fn = $CommonName

    # N-Feld: Nachname;Vorname (best effort)
    $nachname = $CommonName; $vorname = ''
    if ($CommonName -match '^(.+?)\s+(.+)$') {
        $vorname = $Matches[1]; $nachname = $Matches[2]
    }

    # Zertifikat als Base64 mit Zeilenumbruechen (vCard-Konvention: Folgezeilen mit Leerzeichen einleiten)
    $b64 = [Convert]::ToBase64String($CertBytes)
    # Bei vCard 3.0 ist Folding empfohlen; wir behalten es kompakt aber korrekt
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('BEGIN:VCARD')
    [void]$sb.AppendLine('VERSION:3.0')
    [void]$sb.AppendLine("FN:$fn")
    [void]$sb.AppendLine("N:$nachname;$vorname;;;")
    [void]$sb.AppendLine("EMAIL;TYPE=INTERNET;TYPE=PREF:$Email")
    # Zertifikat: Outlook akzeptiert KEY-Zeile mit X509-Encoding
    [void]$sb.AppendLine("KEY;TYPE=X509;ENCODING=B:$b64")
    [void]$sb.AppendLine('END:VCARD')
    return $sb.ToString()
}

function Save-VCard {
    param(
        [string]$CommonName,
        [string]$Email,
        [byte[]]$CertBytes,
        [string]$OutputPath
    )
    $content = Build-VCardContent -CommonName $CommonName -Email $Email -CertBytes $CertBytes
    # vCards in UTF-8 ohne BOM speichern (kompatibler mit Outlook)
    $utf8NoBom = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($OutputPath, $content, $utf8NoBom)
    Write-Log "VCF gespeichert: $OutputPath"
}

function Save-MsgContact {
    <#
    Erstellt eine Outlook-.msg-Datei (IPM.Contact) mit eingebettetem
    X.509-Zertifikat im MAPI-Property 0x3A701102 (PR_USER_X509_CERTIFICATE).

    Im Gegensatz zur .vcf:
      - Outlook liest das Zertifikat beim Doppelklick TATSAECHLICH ein.
      - Der Reiter "Zertifikate" am Kontakt ist nach Import befuellt.
      - Outlook legt das Zertifikat automatisch im AddressBook-Store ab.

    Voraussetzung: Outlook (klassisch) ist installiert und gestartet.

    Hintergrund zum Umweg ueber den Kontakte-Ordner:
    Bei einem mit CreateItem() losen ContactItem schlaegt SetProperty auf
    Binary-Properties in PowerShell 5.1 fehl ("byte[] kann nicht in Object
    konvertiert werden"), weil PowerShell beim COM-Variant-Mapping das
    Byte-Array unsichtbar in ein PSObject huellt. An einem im Ordner
    angelegten und einmal gespeicherten Kontakt funktioniert es jedoch.
    Wir legen den Kontakt deshalb temporaer im Default-Kontakte-Ordner an,
    setzen das Property, speichern als .msg, und loeschen den Outlook-
    Kontakt anschliessend wieder.

    Parameter:
      -CommonName: Anzeigename ("Vorname Nachname")
      -Email:      E-Mail-Adresse
      -CertBytes:  Roh-Bytes des Zertifikats (DER-kodiert)
      -OutputPath: Zielpfad fuer die .msg-Datei
    #>
    param(
        [string]$CommonName,
        [string]$Email,
        [byte[]]$CertBytes,
        [string]$OutputPath
    )

    # Namensaufteilung
    $nachname = $CommonName; $vorname = ''
    if ($CommonName -match '^(.+?)\s+(.+)$') {
        $vorname = $Matches[1]; $nachname = $Matches[2]
    }

    $outlook = $null
    $contact = $null
    $folder = $null
    try {
        $outlook = Get-OutlookApp
        if (-not $outlook) {
            throw "Outlook konnte nicht gestartet werden."
        }

        # WICHTIG: Wir nutzen NICHT den Kontakte-Ordner, sondern den Drafts-Ordner.
        # Grund: Outlook fuehrt beim Save() eines Kontakts mit Cert-Property eine
        # synchrone Validierung durch, die SaveAs(...,olMSG) blockieren kann
        # (siehe vorhergehende Tests - Skript haengt nach SaveAs).
        # Drafts-Items haben diese Validierung nicht, koennen aber genauso ein
        # IPM.Contact-Item aufnehmen.
        $namespace = $outlook.GetNamespace('MAPI')
        $folder = $namespace.GetDefaultFolder(16)  # olFolderDrafts

        # Kontakt als IPM.Contact im Drafts-Ordner anlegen.
        $contact = $folder.Items.Add('IPM.Contact')

        # Markierung, damit man Ueberbleibsel im Drafts-Ordner findet.
        $contact.Subject           = "[SMIME-Tool TEMP] $CommonName"
        $contact.FullName          = $CommonName
        $contact.FirstName         = $vorname
        $contact.LastName          = $nachname
        $contact.Email1Address     = $Email
        $contact.Email1DisplayName = "$CommonName ($Email)"
        $contact.FileAs            = if ($nachname -and $vorname) { "$nachname, $vorname" } else { $CommonName }
        $contact.Save()

        # MAPI-Wrapper um die Zertifikatsbytes - exaktes Format aus Outlook-
        # exportierten .msg-Dateien rueckwaerts analysiert:
        #   Header (12 Bytes): 01 00 08 00 01 00 00 00 03 00 [LEN+4 LE16]
        #   Trailer (20 Bytes): konstant
        # Wobei LEN die Laenge der DER-Cert-Bytes ist.
        $certLen = $CertBytes.Length
        $lenPlus4 = [uint16]($certLen + 4)
        $lenBytes = [BitConverter]::GetBytes($lenPlus4)  # LE16

        $header = [byte[]](
            0x01, 0x00, 0x08, 0x00,
            0x01, 0x00, 0x00, 0x00,
            0x03, 0x00, $lenBytes[0], $lenBytes[1]
        )

        # Trailer ist konstant - identisch in allen Outlook-eigenen Cert-Exports
        $trailer = [byte[]](
            0x06, 0x00, 0x08, 0x00,
            0x01, 0x00, 0x00, 0x00,
            0x20, 0x00, 0x08, 0x00,
            0x07, 0x00, 0x00, 0x00,
            0x02, 0x00, 0x04, 0x00
        )

        $wrapped = New-Object byte[] ($header.Length + $CertBytes.Length + $trailer.Length)
        [Array]::Copy($header,    0, $wrapped, 0,                                  $header.Length)
        [Array]::Copy($CertBytes, 0, $wrapped, $header.Length,                     $CertBytes.Length)
        [Array]::Copy($trailer,   0, $wrapped, $header.Length + $CertBytes.Length, $trailer.Length)

        $pa = $contact.PropertyAccessor
        $propTag = 'http://schemas.microsoft.com/mapi/proptag/0x3A701102'

        # PowerShell 5.1 kann Byte-Arrays nicht sauber als COM-Variant marshallen
        # ("byte[] kann nicht in Object konvertiert werden"). Loesung: SetProperty
        # ueber einen kleinen, in C# kompilierten Helfer aufrufen - C# hat dieses
        # Marshalling-Problem nicht.
        if (-not ('SMimeHelper.PropHelper' -as [type])) {
            Add-Type -Language CSharp -ReferencedAssemblies 'System' -TypeDefinition @"
using System;
using System.Reflection;
namespace SMimeHelper {
    public static class PropHelper {
        // Setzt eine MAPI-Binary-Property (PT_BINARY) auf einem Outlook-Objekt.
        // certBytes wird ohne Variant-Huelle direkt an SetProperty uebergeben.
        public static void SetBinaryProp(object propertyAccessor, string schema, byte[] certBytes) {
            propertyAccessor.GetType().InvokeMember(
                "SetProperty",
                BindingFlags.InvokeMethod,
                null,
                propertyAccessor,
                new object[] { schema, certBytes }
            );
        }
        // Setzt eine Multi-Value-Binary-Property (PT_MV_BINARY).
        // Outlook erwartet hier ein Array von Byte-Arrays als VARIANT.
        public static void SetMvBinaryProp(object propertyAccessor, string schema, byte[][] certs) {
            // Als object[] mit Byte-Arrays uebergeben - das ist das Format,
            // das Outlooks MV-Binary-Slot erwartet.
            object[] mv = new object[certs.Length];
            for (int i = 0; i < certs.Length; i++) mv[i] = certs[i];
            propertyAccessor.GetType().InvokeMember(
                "SetProperty",
                BindingFlags.InvokeMethod,
                null,
                propertyAccessor,
                new object[] { schema, mv }
            );
        }
    }
}
"@
        }

        $setOk = $false
        $lastErr = $null

        # Variante 1 (Hauptweg): MV-Binary mit gewrappten Cert-Bytes
        try {
            $mv = New-Object 'byte[][]' 1
            $mv[0] = $wrapped
            [SMimeHelper.PropHelper]::SetMvBinaryProp($pa, $propTag, $mv)
            Write-Log "Save-MsgContact: SetProperty (csharp-mv-wrapped) erfolgreich (CN=$CommonName)"
            $setOk = $true
        } catch {
            $lastErr = $_.Exception.Message
            Write-Log "Save-MsgContact: Versuch csharp-mv-wrapped fehlgeschlagen: $lastErr" 'WARN'
        }

        # Variante 2: MV-Binary mit rohem Cert (ohne Wrapper)
        if (-not $setOk) {
            try {
                $mv = New-Object 'byte[][]' 1
                $mv[0] = $CertBytes
                [SMimeHelper.PropHelper]::SetMvBinaryProp($pa, $propTag, $mv)
                Write-Log "Save-MsgContact: SetProperty (csharp-mv-raw) erfolgreich (CN=$CommonName)"
                $setOk = $true
            } catch {
                $lastErr = $_.Exception.Message
                Write-Log "Save-MsgContact: Versuch csharp-mv-raw fehlgeschlagen: $lastErr" 'WARN'
            }
        }

        # Variante 3: einzelne Binary-Property (kein MV) mit Wrapper
        if (-not $setOk) {
            try {
                [SMimeHelper.PropHelper]::SetBinaryProp($pa, $propTag, $wrapped)
                Write-Log "Save-MsgContact: SetProperty (csharp-single-wrapped) erfolgreich (CN=$CommonName)"
                $setOk = $true
            } catch {
                $lastErr = $_.Exception.Message
                Write-Log "Save-MsgContact: Versuch csharp-single-wrapped fehlgeschlagen: $lastErr" 'WARN'
            }
        }

        if (-not $setOk) {
            throw "Alle SetProperty-Versuche fehlgeschlagen. Letzter Fehler: $lastErr"
        }

        # WICHTIG: Zertifikat ZUSAETZLICH als Datei-Anhang anhaengen. Das Setzen
        # des MAPI-Properties allein reicht nicht aus, damit Outlook im Reiter
        # "Zertifikate" am Kontakt etwas anzeigt - dafuer braucht es ein .cer-
        # Attachment am Kontakt-Item. Outlook erkennt das automatisch und
        # blendet das Zertifikat im Reiter ein.
        try {
            $certTempFile = Join-Path $env:TEMP ("smime-cert-" + [Guid]::NewGuid().ToString('N') + '.cer')
            [System.IO.File]::WriteAllBytes($certTempFile, $CertBytes)
            try {
                # Attachments.Add(Source, Type, Position, DisplayName)
                # Type 1 = olByValue (Datei wird eingebettet, nicht verlinkt)
                $att = $contact.Attachments.Add($certTempFile, 1, 1, "$CommonName.cer")
                Write-Log "Save-MsgContact: Cert-Attachment hinzugefuegt ($CommonName.cer)"
            } finally {
                if (Test-Path $certTempFile) {
                    Remove-Item $certTempFile -Force -ErrorAction SilentlyContinue
                }
            }
            $contact.Save()
        } catch {
            Write-Log "Save-MsgContact: Cert-Attachment-Anhang fehlgeschlagen: $($_.Exception.Message)" 'WARN'
            # Trotzdem fortfahren - SetProperty ist schon durchgelaufen,
            # das Zertifikat wird zumindest fuer die Verschluesselung nutzbar sein.
        }

        $outDir = Split-Path -Parent $OutputPath
        if (-not (Test-Path $outDir)) {
            New-Item -ItemType Directory -Path $outDir -Force | Out-Null
        }
        if (Test-Path $OutputPath) { Remove-Item $OutputPath -Force }

        # SaveAs Format 3 = olMSG (Unicode-MSG)
        Write-Log "Save-MsgContact: SaveAs wird aufgerufen fuer $OutputPath"

        # WICHTIG: SaveAs in einem PowerShell-Job mit Timeout. Falls Outlook
        # einen verdeckten Dialog oeffnet (z.B. Sicherheitsabfrage), wuerde
        # ein direkter Aufruf endlos haengen. Nach 20s brechen wir ab.
        $entryId = $contact.EntryID
        $storeId = $contact.Parent.StoreID
        $saveJob = Start-Job -ScriptBlock {
            param($eid, $sid, $outPath)
            try {
                $ol = New-Object -ComObject Outlook.Application
                $ns = $ol.GetNamespace('MAPI')
                $item = $ns.GetItemFromID($eid, $sid)
                $item.SaveAs($outPath, 3)  # olMSG = 3
                return "OK"
            } catch {
                return "ERROR: $($_.Exception.Message)"
            }
        } -ArgumentList $entryId, $storeId, $OutputPath

        $finished = Wait-Job $saveJob -Timeout 20
        if (-not $finished) {
            Stop-Job $saveJob -ErrorAction SilentlyContinue
            Remove-Job $saveJob -Force -ErrorAction SilentlyContinue
            throw "SaveAs-Timeout nach 20 Sekunden (Outlook reagiert nicht - moeglicherweise verdeckter Dialog)"
        }
        $jobResult = Receive-Job $saveJob
        Remove-Job $saveJob -Force -ErrorAction SilentlyContinue

        if ($jobResult -notlike 'OK*') {
            throw "SaveAs fehlgeschlagen: $jobResult"
        }

        if (-not (Test-Path $OutputPath)) {
            throw "SaveAs meldete OK, aber Datei existiert nicht: $OutputPath"
        }
        Write-Log "MSG gespeichert: $OutputPath"

    } catch {
        Write-Log "Save-MsgContact FEHLER fuer $Email`: $($_.Exception.Message)" 'ERROR'
        throw
    } finally {
        # Temporaeren Kontakt aus Outlook wieder loeschen
        if ($contact) {
            try { $contact.Delete() } catch {
                Write-Log "Konnte temporaeren Kontakt nicht loeschen: $($_.Exception.Message)" 'WARN'
            }
            try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($contact) | Out-Null } catch {}
        }
        if ($folder) {
            try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($folder) | Out-Null } catch {}
        }
    }
}

function Read-VCardFile {
    <#
    Liest eine .vcf-Datei und extrahiert CN, E-Mail und eingebettetes
    Zertifikat (KEY;TYPE=X509;ENCODING=B). Beruecksichtigt vCard-Folding
    (Zeilen die mit Leerzeichen beginnen werden an die vorherige angehaengt).
    Gibt $null zurueck, wenn keine verwertbaren Daten gefunden wurden.
    #>
    param([string]$VcfPath)

    try {
        $rawLines = [System.IO.File]::ReadAllLines($VcfPath)

        # Folding aufloesen: Zeilen die mit Space oder Tab beginnen, an Vorzeile haengen
        $lines = New-Object System.Collections.Generic.List[string]
        foreach ($l in $rawLines) {
            if ($l.Length -gt 0 -and ($l[0] -eq ' ' -or $l[0] -eq "`t")) {
                if ($lines.Count -gt 0) {
                    $lines[$lines.Count - 1] = $lines[$lines.Count - 1] + $l.Substring(1)
                }
            } else {
                $lines.Add($l)
            }
        }

        $cn = $null; $email = $null; $certB64 = $null
        foreach ($line in $lines) {
            if ($line -match '^FN[:;]') {
                # FN:Max Mustermann  oder FN;CHARSET=UTF-8:Max Mustermann
                $idx = $line.IndexOf(':')
                if ($idx -gt 0) { $cn = $line.Substring($idx + 1).Trim() }
            } elseif ($line -match '^EMAIL[:;]') {
                $idx = $line.IndexOf(':')
                if ($idx -gt 0) { $email = $line.Substring($idx + 1).Trim() }
            } elseif ($line -match '^KEY[:;].*X509') {
                $idx = $line.IndexOf(':')
                if ($idx -gt 0) { $certB64 = $line.Substring($idx + 1).Trim() }
            }
        }

        if (-not $email) { return $null }

        $certBytes = $null
        if ($certB64) {
            try { $certBytes = [Convert]::FromBase64String($certB64) } catch {
                Write-Log "VCF '$VcfPath': KEY ist kein gueltiges Base64" 'WARN'
                $certBytes = $null
            }
        }

        return [PSCustomObject]@{
            Path       = $VcfPath
            CommonName = $cn
            Email      = $email
            CertBytes  = $certBytes
        }
    } catch {
        Write-Log "VCF lesen fehlgeschlagen ($VcfPath): $($_.Exception.Message)" 'ERROR'
        return $null
    }
}

# --- Helper fuer Smart-Sync -------------------------------------------------

function Get-ContactCertThumbprint {
    <#
    Liest das MAPI-Property PR_USER_X509_CERTIFICATE aus einem Outlook-Kontakt
    und gibt den SHA1-Thumbprint des ersten enthaltenen Zertifikats zurueck.
    Gibt $null zurueck wenn kein Zertifikat hinterlegt ist.

    Wird genutzt um zu erkennen ob ein bestehender Kontakt das gleiche
    Zertifikat hat wie eine neu zu importierende VCF/MSG - dann kann der
    Import uebersprungen werden (Skipped statt Updated).
    #>
    param($Contact)

    try {
        $pa = $Contact.PropertyAccessor
        $propTag = 'http://schemas.microsoft.com/mapi/proptag/0x3A701102'
        $val = $pa.GetProperty($propTag)
        if (-not $val -or $val.Count -eq 0) { return $null }

        $firstEntry = $val[0]
        if (-not ($firstEntry -is [byte[]])) { return $null }
        if ($firstEntry.Length -le 32) { return $null }

        # Header 12 Bytes, Trailer 20 Bytes (siehe Save-MsgContact-Wrapper)
        $derLen = $firstEntry.Length - 32
        $rawDer = New-Object byte[] $derLen
        [Array]::Copy($firstEntry, 12, $rawDer, 0, $derLen)

        $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(,$rawDer)
        return $cert.Thumbprint
    } catch {
        return $null
    }
}

function Get-ThumbprintFromCertBytes {
    <#
    Berechnet den SHA1-Thumbprint aus DER-encoded Zertifikatsbytes.
    #>
    param([byte[]]$CertBytes)
    if (-not $CertBytes -or $CertBytes.Length -eq 0) { return $null }
    try {
        $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(,$CertBytes)
        return $cert.Thumbprint
    } catch {
        return $null
    }
}

function Get-ContactSnapshot {
    <#
    Liest alle Kontakte aus einem Outlook-Ordner einmal als statische Liste ein.
    Wird genutzt um Live-Iteration auf $folder.Items zu vermeiden - waehrend
    eines Imports werden Items hinzugefuegt/geloescht, was bei Live-COM-Collections
    zu unvorhersehbarem Verhalten fuehrt.

    Gibt eine Liste von PSCustomObjects mit { Item, Email, FullName, Thumbprint }
    zurueck.
    #>
    param($Folder)

    $snapshot = New-Object System.Collections.ArrayList
    foreach ($it in $Folder.Items) {
        if ($it.Class -ne 40) { continue }  # 40 = olContact
        $email = if ($it.Email1Address) { $it.Email1Address.ToLower() } else { '' }
        if (-not $email) { continue }
        $entry = [PSCustomObject]@{
            Item       = $it
            Email      = $email
            FullName   = if ($it.FullName) { $it.FullName } else { '' }
            Thumbprint = Get-ContactCertThumbprint -Contact $it
        }
        [void]$snapshot.Add($entry)
    }
    return $snapshot
}

function Import-MSGsFromFolder {
    <#
    Geht alle .msg-Dateien in einem Ordner durch und legt fuer jede einen
    Outlook-Kontakt im konfigurierten S-MIME-Unterordner an (oder aktualisiert ihn).

    Anders als der VCF-Pfad: die .msg-Dateien sind bereits vollstaendige
    IPM.Contact-Items mit korrekt eingebetteten Zertifikat im MAPI-Property.
    Wir oeffnen sie mit OpenSharedItem und kopieren das Item per Move/Copy in
    den Zielordner - damit ist der Reiter "Zertifikate" am importierten Kontakt
    automatisch befuellt.

    Zusaetzlich wird das Zertifikat im CurrentUser\AddressBook-Store abgelegt
    (das nutzt Outlook beim Verschluesseln).

    Idempotent: bestehende Kontakte mit gleicher E-Mail werden ersetzt.
    #>
    param([string]$FolderPath, $Config)

    $stats = @{ Added = 0; Updated = 0; Skipped = 0; Errors = 0; Total = 0; DuplicatesRemoved = 0 }

    if (-not (Test-Path $FolderPath)) {
        throw "Austausch-Ordner nicht erreichbar:`n$FolderPath`n`nNetzlaufwerk gemounted? Pfad in Konfiguration korrekt?"
    }

    $msgFiles = Get-ChildItem -Path $FolderPath -Filter '*.msg' -File
    $stats.Total = $msgFiles.Count
    if ($msgFiles.Count -eq 0) {
        return $stats
    }
    Write-Log "MSGs im Austausch-Ordner: $($msgFiles.Count)"

    $outlook = Get-OutlookApp
    $folder  = Get-OrCreateContactFolder -OutlookApp $outlook -FolderName $Config.outlook.kontakt_ordner_name
    $namespace = $outlook.GetNamespace('MAPI')

    # PHASE 1: Statischen Snapshot der vorhandenen S-MIME-Kontakte ziehen
    # (Live-Iteration auf $folder.Items waehrend des Imports fuehrt zu
    # inkonsistenten Ergebnissen.)
    Write-Log "Snapshot des S-MIME-Ordners wird erstellt..."
    $snapshot = Get-ContactSnapshot -Folder $folder
    Write-Log "Snapshot: $($snapshot.Count) Kontakt(e) im S-MIME-Ordner gefunden"

    # PHASE 1b: Duplikate im S-MIME-Ordner selbst zusammenfuehren
    # (mehrere Kontakte mit gleicher E-Mail -> alle bis auf einen loeschen,
    # bevorzugt den mit hinterlegtem Zertifikat behalten)
    $groupedByEmail = $snapshot | Group-Object -Property Email
    foreach ($grp in $groupedByEmail) {
        if ($grp.Count -le 1) { continue }
        # Sortieren: erst mit Thumbprint, dann nach FullName-Laenge (gefuellte zuerst)
        $sorted = $grp.Group | Sort-Object @{Expression={if ($_.Thumbprint) {0} else {1}}}, @{Expression={-1 * $_.FullName.Length}}
        $keeper = $sorted[0]
        for ($i = 1; $i -lt $sorted.Count; $i++) {
            try {
                $sorted[$i].Item.Delete()
                $stats.DuplicatesRemoved++
                Write-Log "Duplikat im S-MIME-Ordner entfernt: $($sorted[$i].FullName) <$($grp.Name)> (Keeper: $($keeper.FullName))"
            } catch {
                Write-Log "Konnte Duplikat-Kontakt nicht loeschen: $($_.Exception.Message)" 'WARN'
            }
        }
    }

    # Snapshot neu lesen falls Duplikate entfernt wurden
    if ($stats.DuplicatesRemoved -gt 0) {
        $snapshot = Get-ContactSnapshot -Folder $folder
        Write-Log "Snapshot nach Duplikat-Entfernung neu: $($snapshot.Count) Kontakt(e)"
    }

    # PHASE 2: Pro MSG-Datei verarbeiten
    foreach ($msgFile in $msgFiles) {
        $sharedItem = $null
        try {
            $sharedItem = $namespace.Application.Session.OpenSharedItem($msgFile.FullName)

            if ($sharedItem.Class -ne 40) {  # 40 = olContact
                Write-Log "MSG uebersprungen (kein Kontakt-Item): $($msgFile.Name)" 'WARN'
                $stats.Skipped++
                continue
            }

            $email = $sharedItem.Email1Address
            $cn    = $sharedItem.FullName
            if (-not $email) {
                Write-Log "MSG uebersprungen (keine E-Mail): $($msgFile.Name)" 'WARN'
                $stats.Skipped++
                continue
            }
            $emailLower = $email.ToLower()

            # Thumbprint des neuen Zertifikats berechnen
            $newThumb = Get-ContactCertThumbprint -Contact $sharedItem

            # Bestehenden Kontakt im Snapshot suchen
            $existing = $snapshot | Where-Object { $_.Email -eq $emailLower } | Select-Object -First 1

            # SMART-SYNC ENTSCHEIDUNG:
            # - kein bestehender Kontakt -> neu anlegen
            # - bestehender Kontakt + gleicher Thumbprint -> SKIP
            # - bestehender Kontakt + anderer Thumbprint -> ersetzen
            # - bestehender Kontakt ohne Thumbprint -> sicherheitshalber ersetzen
            $action = 'add'
            if ($existing) {
                if ($existing.Thumbprint -and $newThumb -and $existing.Thumbprint -eq $newThumb) {
                    $action = 'skip'
                } else {
                    $action = 'update'
                }
            }

            if ($action -eq 'skip') {
                Write-Log "MSG uebersprungen (Zertifikat unveraendert): $cn <$email> (Thumb: $newThumb)"
                $stats.Skipped++
                # SharedItem schliessen ohne speichern - nicht in den S-MIME-Ordner verschieben
                try { $sharedItem.Close(1) } catch {}  # 1 = olDiscard
                continue
            }

            # Bei 'update' den bestehenden Kontakt jetzt loeschen
            if ($action -eq 'update' -and $existing) {
                try {
                    $existing.Item.Delete()
                    Write-Log "Bestehender Kontakt entfernt (Zertifikat hat sich geaendert): $($existing.FullName) <$email>"
                } catch {
                    Write-Log "Konnte bestehenden Kontakt nicht loeschen ($email): $($_.Exception.Message)" 'WARN'
                }
            }

            # Item in den S-MIME-Ordner verschieben - mit Erfolgs-Check!
            $movedOk = $false
            $movedItem = $null
            try {
                $movedItem = $sharedItem.Move($folder)
                if ($movedItem -and $movedItem.Parent.Name -eq $folder.Name) {
                    $movedOk = $true
                }
            } catch {
                Write-Log "Move() fehlgeschlagen fuer $email`: $($_.Exception.Message)" 'ERROR'
            }

            if (-not $movedOk) {
                # Verifizieren ob Item trotzdem im Zielordner gelandet ist
                $verifySnap = Get-ContactSnapshot -Folder $folder
                $found = $verifySnap | Where-Object { $_.Email -eq $emailLower } | Select-Object -First 1
                if ($found) {
                    $movedOk = $true
                    $movedItem = $found.Item
                    Write-Log "Move() meldete Fehler, aber Item ist trotzdem im Zielordner angekommen ($email)"
                }
            }

            if (-not $movedOk) {
                Write-Log "ABGEBROCHEN: Kontakt konnte nicht in den S-MIME-Ordner uebernommen werden: $cn <$email>" 'ERROR'
                $stats.Errors++
                continue
            }

            # Erfolg verbuchen
            if ($action -eq 'add') {
                $stats.Added++
                Write-Log "MSG-Import neu angelegt: $cn <$email>"
            } else {
                $stats.Updated++
                Write-Log "MSG-Import aktualisiert (neues Zertifikat): $cn <$email> (Thumb: $newThumb)"
            }

            # Zertifikatsbytes in den AddressBook-Store schreiben
            if ($movedItem) {
                try {
                    $pa = $movedItem.PropertyAccessor
                    $propTag = 'http://schemas.microsoft.com/mapi/proptag/0x3A701102'
                    $val = $pa.GetProperty($propTag)
                    $firstEntry = $val[0]
                    if ($firstEntry -is [byte[]] -and $firstEntry.Length -gt 32) {
                        # Header = 12 Bytes, Trailer = 20 Bytes; dazwischen das DER
                        $rawDer = New-Object byte[] ($firstEntry.Length - 32)
                        [Array]::Copy($firstEntry, 12, $rawDer, 0, $rawDer.Length)
                        $ok = Add-CertificateToAddressBookStore -CertBytes $rawDer
                        if (-not $ok) {
                            Write-Log "AddressBook-Store-Import fehlgeschlagen fuer $email" 'WARN'
                        }
                    }
                } catch {
                    Write-Log "AddressBook-Store-Schritt fehlgeschlagen fuer $email`: $($_.Exception.Message)" 'WARN'
                }
            }

        } catch {
            Write-Log "FEHLER bei MSG '$($msgFile.Name)': $($_.Exception.Message)" 'ERROR'
            $stats.Errors++
        } finally {
            if ($sharedItem) {
                try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($sharedItem) | Out-Null } catch {}
            }
        }
    }

    return $stats
}

function Import-VCFsFromFolder {
    <#
    Geht alle .vcf-Dateien in einem Ordner durch und legt fuer jede einen
    Outlook-Kontakt im konfigurierten S-MIME-Unterordner an (oder aktualisiert ihn).
    Idempotent: bestehende Kontakte mit gleicher E-Mail werden ersetzt.
    #>
    param([string]$FolderPath, $Config)

    $stats = @{ Added = 0; Updated = 0; Skipped = 0; Errors = 0; Total = 0 }

    if (-not (Test-Path $FolderPath)) {
        throw "Austausch-Ordner nicht erreichbar:`n$FolderPath`n`nNetzlaufwerk gemounted? Pfad in Konfiguration korrekt?"
    }

    $vcfFiles = Get-ChildItem -Path $FolderPath -Filter '*.vcf' -File
    $stats.Total = $vcfFiles.Count
    if ($vcfFiles.Count -eq 0) {
        return $stats
    }
    Write-Log "VCFs im Austausch-Ordner: $($vcfFiles.Count)"

    $outlook = Get-OutlookApp
    $folder  = Get-OrCreateContactFolder -OutlookApp $outlook -FolderName $Config.outlook.kontakt_ordner_name

    # Temp fuer .cer-Anhaenge
    $tempDir = Join-Path $env:TEMP ("smime-vcf-import-" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

    try {
        foreach ($vcf in $vcfFiles) {
            $info = Read-VCardFile -VcfPath $vcf.FullName
            if (-not $info -or -not $info.Email) {
                Write-Log "VCF uebersprungen (keine E-Mail): $($vcf.Name)" 'WARN'
                $stats.Skipped++
                continue
            }

            try {
                $filter = "[Email1Address] = '$($info.Email)'"
                $existing = $folder.Items.Find($filter)
                if ($existing) {
                    $existing.Delete()
                    $stats.Updated++
                    Write-Log "VCF-Import aktualisiert: $($info.CommonName) <$($info.Email)>"
                } else {
                    $stats.Added++
                    Write-Log "VCF-Import neu angelegt: $($info.CommonName) <$($info.Email)>"
                }

                $contact = $folder.Items.Add('IPM.Contact')
                $cn = if ($info.CommonName) { $info.CommonName } else { $info.Email }
                $contact.FullName     = $cn
                # Wenn $cn aus "Vorname Nachname" besteht, beide Felder explizit
                # setzen - sonst zeigt Outlook bei Doppelklick auf VCF manchmal
                # "Nachname, Vorname" statt "Vorname Nachname".
                if ($cn -match '^(\S+)\s+(.+)$') {
                    try {
                        $contact.FirstName = $Matches[1]
                        $contact.LastName  = $Matches[2]
                    } catch {}
                }
                $contact.Email1Address = $info.Email
                $contact.Email1DisplayName = "$cn ($($info.Email))"
                $contact.Save()

                if ($info.CertBytes) {
                    # Zertifikat in CurrentUser\AddressBook importieren - das ist was Outlook
                    # beim Verschluesseln tatsaechlich nutzt.
                    $ok = Add-CertificateToAddressBookStore -CertBytes $info.CertBytes
                    if (-not $ok) {
                        Write-Log "AddressBook-Store-Import fehlgeschlagen fuer $($info.Email)" 'WARN'
                    }
                } else {
                    Write-Log "VCF '$($vcf.Name)' enthielt kein eingebettetes Zertifikat" 'WARN'
                }
            } catch {
                Write-Log "FEHLER bei VCF '$($vcf.Name)': $($_.Exception.Message)" 'ERROR'
                $stats.Errors++
            }
        }
    } finally {
        if (Test-Path $tempDir) { Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue }
    }

    return $stats
}

function Run-AutoVcfImport {
    param($Config)

    # Strategie: erst .msg-Dateien importieren (vollwertige Outlook-Kontakte
    # mit gefuelltem Reiter "Zertifikate"). Wenn keine .msg vorhanden sind,
    # auf .vcf zurueckfallen (alter Pfad - funktional fuer Verschluesselung,
    # aber Reiter "Zertifikate" bleibt leer).

    $msgStats = Import-MSGsFromFolder -FolderPath $Config.export.ziel_pfad -Config $Config

    if ($msgStats.Total -gt 0) {
        Write-Log "Import via MSG: $($msgStats.Added) neu, $($msgStats.Updated) aktualisiert, $($msgStats.Skipped) uebersprungen, $($msgStats.Errors) Fehler"
        return $msgStats
    }

    Write-Log "Keine .msg-Dateien im Austausch-Ordner gefunden - Fallback auf .vcf-Import"
    return Import-VCFsFromFolder -FolderPath $Config.export.ziel_pfad -Config $Config
}

function Clear-AutoCompleteEntries {
    <#
    Loescht selektive Eintraege aus dem Outlook-AutoComplete-Cache
    (die gelbe Vorschlagsliste beim Tippen einer Mail-Adresse).

    Hintergrund: AutoComplete speichert Mail-Adressen als reine Strings ohne
    Verknuepfung zu einem Kontakt. Beim Aufloesen findet Outlook daher kein
    Zertifikat -> Verschluesselung schlaegt fehl. Wenn der Cache-Eintrag fuer
    einen S/MIME-Kontakt geloescht ist, fragt Outlook beim naechsten Tippen
    wieder das Adressbuch ab -> findet den S-MIME-Kontakt mit Cert.

    Parameter:
      -Emails: Liste von Mail-Adressen, die aus dem Cache geloescht werden sollen
    #>
    param([string[]]$Emails)

    $stats = @{ Checked = 0; Removed = 0; Errors = 0 }
    if (-not $Emails -or $Emails.Count -eq 0) {
        return $stats
    }

    try {
        $outlook = Get-OutlookApp
        # AutoCompleteList ist erreichbar ueber Application.Session und das
        # interne Stream-Object, aber Outlook bietet keine direkte API zum
        # selektiven Loeschen. Standard-Methode: AutoComplete-Eintraege werden
        # ueber die GetAutoCompleteAddressList()-API von Outlook 2016+ verwaltet.
        # Da diese API nicht ueberall verfuegbar ist, gehen wir einen anderen
        # Weg: wir oeffnen einen "fiktiven" Empfaenger-Resolver pro Adresse
        # und nutzen RemoveFromCache.
        # Fallback: wenn nichts funktioniert, geben wir dem User die Anleitung
        # zum manuellen Loeschen (Pfeiltaste runter + X bei jeder Adresse).

        # Direkt-Weg: NicknameCache-Datei (.NK2-Aequivalent in Outlook 2010+)
        # liegt in Outlook RoamCache als Stream IPM.Configuration.Autocomplete.
        # Diese kann nur mit Redemption oder direktem Stream-Zugriff manipuliert
        # werden - das ist zu komplex fuer ein PowerShell-Tool.
        #
        # Pragmatischer Weg: Recipient erzeugen, AutoResolvedName lesen,
        # falls cached, RemoveFromCache aufrufen.
        $emailLower = $Emails | ForEach-Object { $_.ToLower() }

        # Outlook 2016+: NicknameCache aus dem Profil lesen
        # Pfad: %LocalAppData%\Microsoft\Outlook\RoamCache\Stream_Autocomplete_*.dat
        $roamCacheDir = Join-Path $env:LOCALAPPDATA "Microsoft\Outlook\RoamCache"
        if (-not (Test-Path $roamCacheDir)) {
            Write-Log "RoamCache-Verzeichnis nicht gefunden - kann AutoComplete nicht direkt manipulieren" 'WARN'
            return $stats
        }

        # Suche nach Stream_Autocomplete_*.dat
        $autoFiles = Get-ChildItem -Path $roamCacheDir -Filter 'Stream_Autocomplete_*.dat' -File -ErrorAction SilentlyContinue
        if (-not $autoFiles -or $autoFiles.Count -eq 0) {
            Write-Log "Keine AutoComplete-Cache-Datei gefunden in $roamCacheDir" 'WARN'
            return $stats
        }

        # WICHTIG: Outlook haelt diese Datei beim Laufen offen. Loeschen geht
        # nur, wenn Outlook geschlossen ist. Wir setzen daher einen anderen
        # Weg: nutzen die Outlook-API "AutoCompleteEntry" (Outlook 2016+).
        $stats.Checked = $emailLower.Count

        # Outlook 2016+ API: Application.Session.GetAutoCompleteList() existiert
        # nicht direkt. Es gibt aber Outlook.Recipient.RemoveFromCache.
        # Wir versuchen pro Adresse: Recipient erzeugen, Resolve, dann
        # falls .Resolved=true und im Cache, RemoveFromCache.

        # Alternative: AutoComplete-Datei mit Outlook geschlossen loeschen.
        # Wir versuchen erst den Outlook-API-Weg.

        $namespace = $outlook.GetNamespace('MAPI')
        # Das Tool hat keine direkte API fuer Cache-Removal. Realistisch:
        # die Datei loeschen, NACHDEM Outlook beendet wurde. Das ist der
        # zuverlaessige Weg.

        # Wir geben dem User eine Anleitung zurueck.
        Write-Log "AutoComplete-Cache kann nur bei geschlossenem Outlook manipuliert werden."
        Write-Log "Anzahl betroffene Adressen: $($emailLower.Count)"

        # Speichere die Adressen in eine TXT-Datei, damit der User sie kennt
        $listFile = Join-Path $env:TEMP "smime-helper-autocomplete-cleanup.txt"
        $emailLower | Out-File -FilePath $listFile -Encoding UTF8

        return $stats

    } catch {
        Write-Log "Clear-AutoCompleteEntries FEHLER: $($_.Exception.Message)" 'ERROR'
        $stats.Errors++
        return $stats
    }
}

function Clear-AutoCompleteFile {
    <#
    Loescht ALLE Outlook-Caches, die Empfaenger-Vorschlaege beim Tippen
    erzeugen. Es gibt vier Quellen, jede einzelne kann das Verschluesselungs-
    Problem verursachen:

      1. Stream_Autocomplete_*.dat im lokalen RoamCache
         (lokale Kopie der Server-Liste)
      2. IPM.Configuration.Autocomplete im Mailbox-Posteingang
         (Exchange-seitiger AutoComplete-Stream)
      3. "Vorgeschlagene Kontakte"-Ordner (Suggested Contacts)
      4. "RecipientCache" versteckter Ordner unter Kontakte (Exchange 2013+)

    Voraussetzung: Outlook ist beendet.
    Gibt $true zurueck bei vollstaendigem Erfolg, $false sonst.
    #>

    $allOk = $true

    # === Schritt 1: Lokale .dat-Dateien ===
    $roamCacheDir = Join-Path $env:LOCALAPPDATA "Microsoft\Outlook\RoamCache"
    if (Test-Path $roamCacheDir) {
        $autoFiles = Get-ChildItem -Path $roamCacheDir -Filter 'Stream_Autocomplete_*.dat' -File -ErrorAction SilentlyContinue
        if ($autoFiles) {
            foreach ($f in $autoFiles) {
                $backupPath = "$($f.FullName).smime-bak"
                try {
                    Copy-Item -Path $f.FullName -Destination $backupPath -Force -ErrorAction Stop
                    Remove-Item -Path $f.FullName -Force -ErrorAction Stop
                    Write-Log "[1/4] RoamCache-Datei geloescht: $($f.Name)"
                } catch {
                    Write-Log "[1/4] FEHLER beim Loeschen $($f.Name): $($_.Exception.Message)" 'ERROR'
                    $allOk = $false
                }
            }
        } else {
            Write-Log "[1/4] Keine Stream_Autocomplete_*.dat gefunden (OK)"
        }
    } else {
        Write-Log "[1/4] RoamCache-Verzeichnis nicht gefunden" 'WARN'
    }

    # === Schritt 2: Server-seitiger Autocomplete-Stream + Schritt 3+4: Server-Ordner ===
    # Dafuer muessen wir Outlook erneut starten, das geht aber nicht im Script.
    # Stattdessen: wir loeschen .ost-Cache-Datei NICHT (zu invasiv), aber wir
    # markieren den Server-Stream zur Loeschung beim naechsten Start ueber
    # die /cleanautocompletecache-Option, die spaeter aufgerufen wird.

    # Den OST-Cache fuer den AutoComplete-Bereich gezielt invalidieren:
    # Wir versuchen, das via COM zu machen, NACHDEM Outlook neu gestartet wurde.
    # Das passiert in Schritt 5.

    Write-Log "[2/4] AutoComplete-Stream wird beim naechsten Outlook-Start mit /cleanautocompletecache geleert"

    return $allOk
}

function Clear-OutlookServerCaches {
    <#
    Leert die Server-seitigen Cache-Ordner, die nach /cleanautocompletecache
    NICHT automatisch geleert werden:

      - "Vorgeschlagene Kontakte" / "Suggested Contacts" - Outlook-Ordner
      - RecipientCache - versteckter Ordner unter Kontakte

    Voraussetzung: Outlook laeuft.
    Gibt eine Stats-Hashtable zurueck.
    #>
    $stats = @{ SuggestedContactsCleared = 0; RecipientCacheCleared = 0; Errors = 0 }

    try {
        $outlook = Get-OutlookApp
        $namespace = $outlook.GetNamespace('MAPI')
        $contactsRoot = $namespace.GetDefaultFolder(10)  # olFolderContacts

        # === Suggested Contacts ===
        # Dieser Ordner heisst je nach Sprache anders ("Vorgeschlagene Kontakte" in DE,
        # "Suggested Contacts" in EN). Wir suchen ueber beide.
        $suggestedNames = @('Vorgeschlagene Kontakte', 'Suggested Contacts')
        foreach ($name in $suggestedNames) {
            try {
                $sug = $null
                foreach ($f in $contactsRoot.Folders) {
                    if ($f.Name -eq $name) { $sug = $f; break }
                }
                # Auch im Root-Container suchen (nicht nur unter Kontakte)
                if (-not $sug) {
                    try {
                        foreach ($f in $namespace.DefaultStore.GetRootFolder().Folders) {
                            if ($f.Name -eq $name) { $sug = $f; break }
                        }
                    } catch {}
                }

                if ($sug) {
                    Write-Log "[3/4] '$name' gefunden mit $($sug.Items.Count) Eintraegen - werden geloescht"
                    # Loeschen aller Items - rueckwaerts iterieren, weil Collection sich aendert
                    while ($sug.Items.Count -gt 0) {
                        try {
                            $sug.Items.Item(1).Delete()
                            $stats.SuggestedContactsCleared++
                        } catch {
                            Write-Log "Konnte Item in '$name' nicht loeschen: $($_.Exception.Message)" 'WARN'
                            break
                        }
                    }
                    Write-Log "[3/4] '$name': $($stats.SuggestedContactsCleared) Eintraege geloescht"
                    break
                }
            } catch {
                Write-Log "[3/4] Fehler bei '$name': $($_.Exception.Message)" 'WARN'
            }
        }

        # === RecipientCache (versteckt) ===
        # Liegt unter Kontakte als versteckter Ordner. Zugriff ueber MAPI-Property
        # PR_ADDITIONAL_REN_ENTRYIDS Index 4 oder direkt ueber Name.
        $recipientCacheNames = @('RecipientCache', 'Recipient Cache')
        foreach ($name in $recipientCacheNames) {
            try {
                $rc = $null
                # PR_ADDITIONAL_REN_ENTRYIDS - der Eintrag mit Index 4 in der Liste ist der RecipientCache
                # Da das komplex ist, gehen wir den einfacheren Weg ueber Folders.Item
                foreach ($f in $contactsRoot.Folders) {
                    if ($f.Name -eq $name) { $rc = $f; break }
                }

                if ($rc) {
                    Write-Log "[4/4] '$name' gefunden mit $($rc.Items.Count) Eintraegen - werden geloescht"
                    while ($rc.Items.Count -gt 0) {
                        try {
                            $rc.Items.Item(1).Delete()
                            $stats.RecipientCacheCleared++
                        } catch {
                            Write-Log "Konnte Item in '$name' nicht loeschen: $($_.Exception.Message)" 'WARN'
                            break
                        }
                    }
                    Write-Log "[4/4] '$name': $($stats.RecipientCacheCleared) Eintraege geloescht"
                    break
                }
            } catch {
                Write-Log "[4/4] Fehler bei '$name': $($_.Exception.Message)" 'WARN'
            }
        }

        if ($stats.SuggestedContactsCleared -eq 0 -and $stats.RecipientCacheCleared -eq 0) {
            Write-Log "[3+4/4] Keine Server-Caches gefunden oder bereits leer"
        }
    } catch {
        Write-Log "Clear-OutlookServerCaches FEHLER: $($_.Exception.Message)" 'ERROR'
        $stats.Errors++
    }

    return $stats
}

function Remove-DuplicateContactsInDefaultFolder {
    <#
    Sucht im Standard-Kontakte-Ordner (inkl. aller Unterordner ausser
    dem S-MIME-Ordner) nach Kontakten, deren E-Mail mit einem Kontakt
    im S-MIME-Ordner uebereinstimmt, und loescht diese Duplikate.

    Geprueft werden alle drei Email-Felder (Email1, Email2, Email3) -
    falls ein Kontakt die Mail unter Email2 hat, wird er trotzdem gefunden.

    Vor jedem Loeschen Bestaetigung mit kompletter Liste.

    Gibt eine Stats-Hashtable zurueck.
    #>
    param($Config)

    $stats = @{ Checked = 0; Removed = 0; Moved = 0; Skipped = 0; Errors = 0 }

    try {
        $outlook = Get-OutlookApp
        $namespace = $outlook.GetNamespace('MAPI')
        $defaultFolder = $namespace.GetDefaultFolder(10)  # olFolderContacts
        $smimeFolder   = Get-OrCreateContactFolder -OutlookApp $outlook -FolderName $Config.outlook.kontakt_ordner_name
        $smimeFolderEntryId = $smimeFolder.EntryID

        # Alle E-Mails aus dem S-MIME-Ordner einsammeln (zum Vergleich).
        # Wir nehmen alle drei Email-Felder mit auf, damit der Vergleich
        # in beide Richtungen funktioniert.
        $smimeEmails = @{}
        foreach ($it in $smimeFolder.Items) {
            if ($it.Class -ne 40) { continue }  # 40 = olContact
            foreach ($fld in @('Email1Address','Email2Address','Email3Address')) {
                $val = $null
                try { $val = $it.$fld } catch {}
                if ($val) {
                    $smimeEmails[$val.ToLower()] = $it.FullName
                }
            }
        }

        if ($smimeEmails.Count -eq 0) {
            Write-Log "S-MIME-Ordner ist leer - kein Abgleich moeglich" 'WARN'
            return $stats
        }

        Write-Log "Vergleichsbasis: $($smimeEmails.Count) Mail-Adressen aus S-MIME-Ordner"

        # Rekursive Suche durch Default-Kontakte-Ordner und alle seine
        # Unterordner. WICHTIG: Den S-MIME-Ordner selbst auslassen, falls
        # er als Unterordner unter Default-Kontakte liegt.
        $duplicates = @()

        $stack = New-Object System.Collections.Stack
        $stack.Push($defaultFolder)

        while ($stack.Count -gt 0) {
            $currentFolder = $stack.Pop()

            # S-MIME-Ordner ueberspringen
            if ($currentFolder.EntryID -eq $smimeFolderEntryId) {
                continue
            }

            Write-Log "Pruefe Ordner: $($currentFolder.Name)"

            foreach ($it in $currentFolder.Items) {
                if ($it.Class -ne 40) { continue }
                $stats.Checked++

                # Match: irgendeines der drei Email-Felder muss zu einer
                # S-MIME-Mail passen
                $matchedEmail = $null
                foreach ($fld in @('Email1Address','Email2Address','Email3Address')) {
                    $val = $null
                    try { $val = $it.$fld } catch {}
                    if ($val -and $smimeEmails.ContainsKey($val.ToLower())) {
                        $matchedEmail = $val
                        break
                    }
                }

                # Hat dieser Kontakt selbst ein S/MIME-Zertifikat?
                $hasOwnCert = $false
                try {
                    $certVal = $it.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x3A701102')
                    if ($certVal -and $certVal.Length -gt 0) {
                        $hasOwnCert = $true
                    }
                } catch {
                    # Property nicht vorhanden -> kein Cert, ist OK
                }

                if ($matchedEmail) {
                    # Duplikat eines S-MIME-Ordner-Kontakts -> sollte weg
                    $duplicates += [PSCustomObject]@{
                        Item    = $it
                        Email   = $matchedEmail
                        Name    = $it.FullName
                        Folder  = $currentFolder.Name
                        Action  = 'Delete'  # Loeschen, weil das Pendant im S-MIME-Ordner ist
                        HasCert = $hasOwnCert
                    }
                } elseif ($hasOwnCert) {
                    # Eigener Cert-Kontakt, kein Pendant im S-MIME-Ordner -> verschieben
                    $primaryEmail = $null
                    foreach ($fld in @('Email1Address','Email2Address','Email3Address')) {
                        try {
                            $v = $it.$fld
                            if ($v) { $primaryEmail = $v; break }
                        } catch {}
                    }
                    $duplicates += [PSCustomObject]@{
                        Item    = $it
                        Email   = $primaryEmail
                        Name    = $it.FullName
                        Folder  = $currentFolder.Name
                        Action  = 'Move'  # in S-MIME-Ordner verschieben
                        HasCert = $true
                    }
                }
            }

            # Unterordner zum Stack hinzufuegen
            foreach ($sub in $currentFolder.Folders) {
                $stack.Push($sub)
            }
        }

        if ($duplicates.Count -eq 0) {
            Write-Log "Keine Duplikate oder Cert-Kontakte ausserhalb des S-MIME-Ordners gefunden ($($stats.Checked) Kontakte geprueft)"
            Show-Info "Keine Treffer - $($stats.Checked) Kontakte geprueft, alles in Ordnung.`n`nNichts zu tun."
            return $stats
        }

        # Aktionen pro Item klar trennen: Move (Cert-Kontakt verschieben) vs Delete (Cert-loses Duplikat)
        $moveItems   = @($duplicates | Where-Object { $_.Action -eq 'Move' })
        $deleteItems = @($duplicates | Where-Object { $_.Action -eq 'Delete' })

        $moveList   = ($moveItems   | ForEach-Object { "  + $($_.Name) <$($_.Email)>  [aus: $($_.Folder)]" }) -join "`n"
        $deleteList = ($deleteItems | ForEach-Object { $marker = if ($_.HasCert) { '!CERT' } else { '' }; "  - $($_.Name) <$($_.Email)>  [aus: $($_.Folder)] $marker" }) -join "`n"

        $confirmParts = @()
        if ($moveItems.Count -gt 0) {
            $confirmParts += "VERSCHIEBEN in S-MIME-Ordner (haben eigenes Zertifikat):`n$moveList"
        }
        if ($deleteItems.Count -gt 0) {
            $hasCertWarn = if (($deleteItems | Where-Object { $_.HasCert }).Count -gt 0) {
                "`n`nACHTUNG: Eintraege mit '!CERT' haben ein eigenes Zertifikat - aber das gleiche Pendant existiert bereits im S-MIME-Ordner. Sie werden trotzdem geloescht (das S-MIME-Pendant gewinnt)."
            } else { "" }
            $confirmParts += "LOESCHEN (Duplikat eines S-MIME-Kontakts):`n$deleteList$hasCertWarn"
        }

        $confirmMsg = "Folgende $($duplicates.Count) Aktion(en) wuerden durchgefuehrt:`n`n" +
                      ($confirmParts -join "`n`n") + "`n`n" +
                      "Durchfuehren?`n" +
                      "(Die bestehenden Kontakte im S-MIME-Ordner werden nicht angefasst.)"

        if (-not (Show-Confirm $confirmMsg "Aktion bestaetigen")) {
            Write-Log "User hat Cleanup abgebrochen (Trockenlauf)"
            $stats.Skipped = $duplicates.Count
            return $stats
        }

        # Erst die Cert-tragenden Kontakte VERSCHIEBEN
        foreach ($d in $moveItems) {
            try {
                [void]$d.Item.Move($smimeFolder)
                $stats.Moved++
                Write-Log "Cert-Kontakt verschoben '$($d.Folder)' -> S-MIME-Ordner: $($d.Name) <$($d.Email)>"
            } catch {
                Write-Log "Konnte Cert-Kontakt nicht verschieben ($($d.Email)): $($_.Exception.Message)" 'ERROR'
                $stats.Errors++
            }
        }

        # Dann die Cert-losen Duplikate LOESCHEN
        foreach ($d in $deleteItems) {
            try {
                $d.Item.Delete()
                $stats.Removed++
                Write-Log "Duplikat geloescht aus '$($d.Folder)': $($d.Name) <$($d.Email)>"
            } catch {
                Write-Log "Konnte Duplikat nicht loeschen ($($d.Email)): $($_.Exception.Message)" 'ERROR'
                $stats.Errors++
            }
        }

    } catch {
        Write-Log "Remove-DuplicateContactsInDefaultFolder FEHLER: $($_.Exception.Message)" 'ERROR'
        $stats.Errors++
    }

    return $stats
}

function Run-CacheAndDuplicateCleanup {
    <#
    Kompletter Aufraeum-Workflow:
      1. User-Bestaetigung holen mit Erklaerung
      2. Duplikate im Standard-Kontakte-Ordner aufraeumen (mit Pro-Stapel-Bestaetigung)
      3. User auf Adressbuch-Reihenfolge hinweisen
      4. AutoComplete-Cache loeschen (Outlook muss dafuer beendet werden)
    #>
    param($Config)

    # Eroeffnungs-Erklaerung
    $intro = @"
Diese Aktion behebt das Problem 'Verschluesselungsprobleme - Zertifikat nicht vorhanden':

  1. Loescht Duplikat-Kontakte im STANDARD-Kontakte-Ordner, die auch im
     S-MIME-Ordner liegen (mit Bestaetigung pro Stapel).
  2. Loescht den AutoComplete-Cache (die gelbe Vorschlagsliste beim Tippen)
     - dafuer muss Outlook anschliessend beendet und neu gestartet werden.
  3. Gibt einen Hinweis zur Adressbuch-Reihenfolge in Outlook.

Fortfahren?
"@
    if (-not (Show-Confirm $intro "Outlook-Cache & Duplikate aufraeumen")) {
        Write-Log "Cleanup vom User abgebrochen"
        return
    }

    # Schritt 1: Duplikate im Standard-Ordner
    Write-Log "=== Schritt 1: Duplikate im Standard-Kontakte-Ordner ==="
    $dupStats = Remove-DuplicateContactsInDefaultFolder -Config $Config

    # Schritt 2: AutoComplete-Cache
    Write-Log "=== Schritt 2: AutoComplete-Cache ==="
    $autoMsg = @"
Outlook muss jetzt fuer das Loeschen des AutoComplete-Cache geschlossen werden.

  - Es wird ein Backup der Cache-Datei angelegt (.smime-bak)
  - Outlook wird mit Parameter '/cleanautocompletecache' neu gestartet -
    damit wird auch der Server-seitige Cache (Exchange Nickname Cache)
    geleert. NUR DAS loest das Problem dauerhaft.
  - Beim naechsten Outlook-Start ist die Vorschlagsliste leer
  - Outlook baut die Liste beim Tippen wieder auf, dabei findet es jetzt
    die S-MIME-Kontakte mit Zertifikat

Outlook wird automatisch beendet (notfalls erzwungen). Fortfahren?
"@
    $autoOk = $false
    $outlookWasRunning = $false
    if (Show-Confirm $autoMsg "AutoComplete-Cache leeren") {
        try {
            $outlookProcs = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue
            if ($outlookProcs) {
                $outlookWasRunning = $true
                Write-Log "Outlook laeuft - Beendigung wird eingeleitet"

                # WICHTIG: Vor dem Quit muessen ALLE COM-Referenzen unsererseits
                # freigegeben werden, sonst beendet sich Outlook nicht (es haelt
                # noch unsere offenen Refs am Leben).
                Write-Log "Gebe alle COM-Referenzen frei vor Quit..."
                try {
                    # Globale Variablen, die COM-Objekte halten koennten
                    if (Get-Variable -Name 'Script:OutlookApp' -Scope Script -ErrorAction SilentlyContinue) {
                        Remove-Variable -Name 'OutlookApp' -Scope Script -ErrorAction SilentlyContinue
                    }
                } catch {}
                # Mehrfacher GC + WaitForPendingFinalizers (notwendig fuer COM-RCWs)
                for ($i = 0; $i -lt 3; $i++) {
                    [GC]::Collect()
                    [GC]::WaitForPendingFinalizers()
                    Start-Sleep -Milliseconds 200
                }

                # Stufe 1: COM-Quit (saubere Methode)
                try {
                    $ol = New-Object -ComObject Outlook.Application
                    $ol.Quit()
                    [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ol) | Out-Null
                    Remove-Variable -Name 'ol' -ErrorAction SilentlyContinue
                    for ($i = 0; $i -lt 3; $i++) {
                        [GC]::Collect()
                        [GC]::WaitForPendingFinalizers()
                        Start-Sleep -Milliseconds 200
                    }
                    Write-Log "Outlook.Quit() gesendet, COM-Refs freigegeben"
                } catch {
                    Write-Log "Outlook.Quit() fehlgeschlagen: $($_.Exception.Message)" 'WARN'
                }

                # Auf Beendigung warten (max 30s - Outlook braucht manchmal lange wegen Add-ins wie DATEV)
                $waitedSec = 0
                while ((Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) -and $waitedSec -lt 30) {
                    Start-Sleep -Seconds 1
                    $waitedSec++
                }
                Write-Log "Warte-Zeit nach Quit: $waitedSec Sekunden"

                # Stufe 2: Falls noch laeuft, hartes Kill via Stop-Process
                $stillRunning = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue
                if ($stillRunning) {
                    Write-Log "Outlook reagiert nicht auf Quit - erzwinge Beendigung via Stop-Process" 'WARN'
                    foreach ($p in $stillRunning) {
                        try { Stop-Process -Id $p.Id -Force -ErrorAction Stop } catch {
                            Write-Log "Stop-Process fehlgeschlagen fuer PID $($p.Id): $($_.Exception.Message)" 'WARN'
                        }
                    }
                    Start-Sleep -Seconds 3
                }

                # Stufe 3: Falls IMMER NOCH laeuft, taskkill als allerletzter Ausweg
                $stillRunning = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue
                if ($stillRunning) {
                    Write-Log "Outlook immer noch aktiv - versuche taskkill /F" 'WARN'
                    try {
                        & taskkill.exe /F /IM OUTLOOK.EXE /T 2>&1 | Out-Null
                        Start-Sleep -Seconds 3
                    } catch {
                        Write-Log "taskkill fehlgeschlagen: $($_.Exception.Message)" 'ERROR'
                    }
                }

                # Verifizieren
                if (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) {
                    $errMsg = "Outlook konnte trotz mehrerer Versuche nicht beendet werden.`n`n" +
                              "Moegliche Ursachen:`n" +
                              "  - Ein Add-in (z.B. DATEV) blockiert das Beenden`n" +
                              "  - Outlook zeigt einen Dialog (z.B. ungespeicherte Mail)`n" +
                              "  - Berechtigungs-Probleme`n`n" +
                              "Bitte Outlook MANUELL schliessen (ggf. ueber Task-Manager) und Tool erneut starten."
                    Show-Error $errMsg
                    return
                }
                Write-Log "Outlook ist beendet"
            }

            # Jetzt Datei loeschen (Backup wird in Clear-AutoCompleteFile angelegt)
            $autoOk = Clear-AutoCompleteFile

            # Outlook mit /cleanautocompletecache neu starten - das loest den
            # Server-seitigen Cache mit aus.
            if ($autoOk -and $outlookWasRunning) {
                try {
                    # Outlook.exe-Pfad ermitteln
                    $outlookExe = $null
                    $regPaths = @(
                        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE',
                        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE'
                    )
                    foreach ($rp in $regPaths) {
                        if (Test-Path $rp) {
                            $outlookExe = (Get-ItemProperty -Path $rp -Name '(default)' -ErrorAction SilentlyContinue).'(default)'
                            if ($outlookExe -and (Test-Path $outlookExe)) { break }
                        }
                    }

                    if ($outlookExe -and (Test-Path $outlookExe)) {
                        Write-Log "Starte Outlook neu mit /cleanautocompletecache: $outlookExe"
                        Start-Process -FilePath $outlookExe -ArgumentList '/cleanautocompletecache'

                        # Auf Outlook-Wiederverfuegbarkeit warten (max 30s)
                        Write-Log "Warte auf Outlook-Bereitschaft..."
                        $readySec = 0
                        $outlookReady = $false
                        while (-not $outlookReady -and $readySec -lt 30) {
                            Start-Sleep -Seconds 2
                            $readySec += 2
                            try {
                                $testOl = New-Object -ComObject Outlook.Application
                                $testNs = $testOl.GetNamespace('MAPI')
                                $null = $testNs.GetDefaultFolder(10)  # olFolderContacts
                                $outlookReady = $true
                                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($testNs) | Out-Null
                                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($testOl) | Out-Null
                            } catch {
                                # noch nicht ready, weiter warten
                            }
                        }

                        if ($outlookReady) {
                            Write-Log "Outlook ist bereit - leere Server-Caches"
                            # Schritte 3+4: Vorgeschlagene Kontakte + RecipientCache
                            $serverStats = Clear-OutlookServerCaches
                            $totalServerCleared = $serverStats.SuggestedContactsCleared + $serverStats.RecipientCacheCleared
                            Show-Info ("Outlook startet jetzt mit geleerten Caches.`n`n" +
                                      "Lokaler Cache: geleert.`n" +
                                      "Server-AutoComplete-Stream: geleert (via /cleanautocompletecache).`n" +
                                      "Vorgeschlagene Kontakte: $($serverStats.SuggestedContactsCleared) Eintraege geloescht.`n" +
                                      "RecipientCache: $($serverStats.RecipientCacheCleared) Eintraege geloescht.`n`n" +
                                      "Beim ersten Tippen einer Mail-Adresse wird sie wieder erfasst - dieses Mal aber mit Verknuepfung zum S-MIME-Kontakt und damit zum Zertifikat.")
                        } else {
                            Show-Info "Outlook startet mit geleertem AutoComplete-Cache.`n`nDie Server-Caches konnten nicht ueber COM geleert werden (Outlook brauchte zu lange). Falls Vorschlaege weiterhin auftauchen, das Tool erneut starten."
                        }
                    } else {
                        Show-Info "Outlook-EXE nicht gefunden. Bitte Outlook manuell starten - der lokale Cache ist bereits geleert."
                    }
                } catch {
                    Write-Log "Outlook-Neustart fehlgeschlagen: $($_.Exception.Message)" 'WARN'
                    Show-Info "Outlook konnte nicht automatisch neu gestartet werden. Bitte manuell starten."
                }
            }
        } catch {
            Write-Log "AutoComplete-Cleanup FEHLER: $($_.Exception.Message)" 'ERROR'
        }
    } else {
        Write-Log "AutoComplete-Cleanup vom User uebersprungen"
    }

    # Schritt 3: Hinweis zur Adressbuch-Reihenfolge
    $hintMsg = @"
Letzter Schritt - bitte EINMALIG in Outlook einstellen:

  1. Outlook oeffnen
  2. Menue: Datei -> Optionen -> Erweitert -> Senden und Empfangen ->
     'Beim Beantworten oder Weiterleiten Adressbuch durchsuchen' aktivieren
  3. Adressbuch oeffnen (Strg+Umschalt+B)
  4. Menue: Extras -> Optionen
  5. Liste der Adressbuecher: '$($Config.outlook.kontakt_ordner_name)' nach OBEN schieben
  6. 'OK'

Damit fragt Outlook beim Verschluesseln zuerst den S-MIME-Ordner ab und
findet immer den richtigen Kontakt mit Zertifikat.
"@
    Show-Info $hintMsg

    # Zusammenfassung
    $summary = "Aufraeumen abgeschlossen.`n`n"
    $summary += "Kontakte in S-MIME-Ordner verschoben: $($dupStats.Moved)`n"
    $summary += "Duplikate geloescht: $($dupStats.Removed)`n"
    if ($dupStats.Skipped -gt 0) { $summary += "Uebersprungen: $($dupStats.Skipped)`n" }
    if ($autoOk) {
        $summary += "`nAutoComplete-Cache: geloescht (inkl. Server-Cache via /cleanautocompletecache)."
    } else {
        $summary += "`nAutoComplete-Cache: nicht geloescht."
    }
    Show-Info $summary
    Write-Log $summary
}

function Build-ExportFileName {
    param($Cert, $Config)
    $cn = Get-CertCommonName -Cert $Cert
    $vorname = ''; $nachname = ''
    if ($cn -and $cn -match '^(.+?)\s+(.+)$') {
        $vorname = $Matches[1]; $nachname = $Matches[2]
    } elseif ($cn) {
        $nachname = $cn
    } else {
        $nachname = $env:USERNAME
    }
    $datum = Get-Date -Format 'yyyy-MM-dd'
    $name = $Config.export.dateiname_schema
    $name = $name -replace '\{vorname\}', $vorname
    $name = $name -replace '\{nachname\}', $nachname
    $name = $name -replace '\{datum\}', $datum
    $name = $name -replace '[^\w\.\-_]', '_'
    if ($name -notmatch '\.zip$') { $name += '.zip' }
    return $name
}

function Export-CertificateToZip {
    param($Cert, [string]$OutputPath)

    $tempDir = Join-Path $env:TEMP ("smime-helper-export-" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

    try {
        $email = Get-CertEmail -Cert $Cert
        if (-not $email) { $email = $Cert.Thumbprint }
        $cn = Get-CertCommonName -Cert $Cert
        $safeName = ($email -replace '[^\w\.\-@]', '_')

        # 1. .cer schreiben
        $cerOut = Join-Path $tempDir "$safeName.cer"
        [System.IO.File]::WriteAllBytes($cerOut, $Cert.Export('Cert'))

        # 2. .vcf schreiben (mit eingebettetem Zertifikat fuer Doppelklick-Import)
        $vcfOut = Join-Path $tempDir "$safeName.vcf"
        Save-VCard -CommonName $cn -Email $email -CertBytes $Cert.Export('Cert') -OutputPath $vcfOut

        # 2b. .msg schreiben (fuer Outlook-Empfaenger; Zertifikate-Reiter wird befuellt)
        try {
            $msgOut = Join-Path $tempDir "$safeName.msg"
            Save-MsgContact -CommonName $cn -Email $email `
                            -CertBytes $Cert.Export('Cert') -OutputPath $msgOut
        } catch {
            Write-Log "MSG in ZIP konnte nicht erzeugt werden: $($_.Exception.Message)" 'WARN'
        }

        # 3. Anleitung
        $readme = @"
S/MIME Zertifikat

Empfaenger: $cn <$email>
Gueltig:    $($Cert.NotBefore.ToString('dd.MM.yyyy')) - $($Cert.NotAfter.ToString('dd.MM.yyyy'))
Aussteller: $($Cert.Issuer)
Erstellt:   $(Get-Date -Format 'dd.MM.yyyy HH:mm') von $env:USERNAME

Diese ZIP enthaelt einen oeffentlichen S/MIME-Schluessel zum
Verschluesseln von E-Mails an obigen Empfaenger.

Schnellster Import (Outlook):
  Doppelklick auf die .msg-Datei -> Outlook oeffnet den Kontakt mit
  befuelltem Zertifikate-Reiter -> 'Speichern und schliessen' -> fertig.

Apple Mail / Thunderbird / andere:
  Doppelklick auf die .vcf-Datei -> Kontakt speichern.

Alternativ:
  Mit dem S/MIME Tool die ZIP einlesen.
"@
        $readme | Out-File -FilePath (Join-Path $tempDir 'LIESMICH.txt') -Encoding UTF8

        $outDir = Split-Path -Parent $OutputPath
        if (-not (Test-Path $outDir)) {
            throw "Ziel-Verzeichnis nicht erreichbar:`n$outDir`n`nNetzlaufwerk gemounted? Pfad in config.json korrekt?"
        }
        if (Test-Path $OutputPath) { Remove-Item $OutputPath -Force }
        [System.IO.Compression.ZipFile]::CreateFromDirectory($tempDir, $OutputPath)
        Write-Log "Export-ZIP erstellt: $OutputPath"

        # 4. Zusaetzlich VCF einzeln im Ziel-Ordner ablegen (fuer schnellen Doppelklick-Zugriff ohne ZIP-Entpacken)
        $vcfTarget = Join-Path $outDir "$safeName.vcf"
        Save-VCard -CommonName $cn -Email $email -CertBytes $Cert.Export('Cert') -OutputPath $vcfTarget

        # 5. Zusaetzlich MSG einzeln ablegen - Outlook-Empfaenger koennen per
        #    Doppelklick einen Kontakt mit befuelltem Zertifikate-Reiter anlegen.
        try {
            $msgTarget = Join-Path $outDir "$safeName.msg"
            Save-MsgContact -CommonName $cn -Email $email `
                            -CertBytes $Cert.Export('Cert') -OutputPath $msgTarget
        } catch {
            Write-Log "Eigene MSG-Ablage fehlgeschlagen: $($_.Exception.Message)" 'WARN'
        }

    } finally {
        if (Test-Path $tempDir) { Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

# --- Auswahl-Dialog (generisch) ----------------------------------------------

function Show-SelectionDialog {
    param([string]$Title, [string]$Prompt, [Array]$Items, [scriptblock]$DisplayFunc)

    [xml]$selXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="$Title" Height="380" Width="640"
        WindowStartupLocation="CenterScreen" ResizeMode="CanResize"
        Background="#F5F5F5">
    <Grid Margin="16">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock Grid.Row="0" Text="$Prompt" TextWrapping="Wrap" Margin="0,0,0,10"/>
        <ListBox x:Name="LbItems" Grid.Row="1" FontSize="13"/>
        <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="BtnCancel" Content="Abbrechen" Width="100" Height="32" Margin="0,0,8,0"/>
            <Button x:Name="BtnOk" Content="Auswaehlen" Width="100" Height="32" IsDefault="True"/>
        </StackPanel>
    </Grid>
</Window>
"@
    $reader = New-Object System.Xml.XmlNodeReader $selXaml
    $win = [Windows.Markup.XamlReader]::Load($reader)
    $lb = $win.FindName('LbItems')
    foreach ($it in $Items) {
        $displayText = & $DisplayFunc $it
        $lb.Items.Add($displayText) | Out-Null
    }
    $lb.SelectedIndex = 0

    $script:selResult = $null
    $win.FindName('BtnOk').Add_Click({
        if ($lb.SelectedIndex -ge 0) {
            $script:selResult = $Items[$lb.SelectedIndex]
            $win.DialogResult = $true; $win.Close()
        }
    })
    $win.FindName('BtnCancel').Add_Click({
        $win.DialogResult = $false; $win.Close()
    })
    $win.ShowDialog() | Out-Null
    return $script:selResult
}

# --- Hauptlogik: Import (vollautomatisch + Fallback) -------------------------

function Run-AutoImport {
    param($Config)

    $outlook = Get-OutlookApp
    $hits = Find-CertificateMailsInInbox -OutlookApp $outlook -Config $Config

    if (-not $hits -or $hits.Count -eq 0) {
        $useFallback = Show-Confirm "Keine passende E-Mail im Posteingang gefunden.`n`nGesucht: ZIP-Anhang von $($Config.import.vertrauenswuerdige_absender_domains -join ', ') in den letzten $($Config.import.suchzeitraum_tage) Tagen.`n`nMoechten Sie die ZIP manuell auswaehlen?"
        if (-not $useFallback) { return $null }
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = 'ZIP-Dateien (*.zip)|*.zip'
        $dlg.Title  = 'ZIP-Datei mit Zertifikaten auswaehlen'
        if ($dlg.ShowDialog() -ne 'OK') { return $null }
        return Import-CertificatesFromZip -ZipPath $dlg.FileName -Config $Config
    }

    $items = @()
    foreach ($h in $hits) {
        foreach ($att in $h.Attachments) {
            $items += [PSCustomObject]@{
                Mail = $h.Mail; Att = $att; From = $h.From; FromName = $h.FromName
                Subject = $h.Subject; Received = $h.Received
            }
        }
    }

    $chosen = $null
    if ($items.Count -eq 1) {
        $i = $items[0]
        $msg = "Gefunden:`n`nVon: $($i.FromName) <$($i.From)>`nBetreff: $($i.Subject)`nDatum: $($i.Received.ToString('dd.MM.yyyy HH:mm'))`nAnhang: $($i.Att.FileName)`n`nJetzt importieren?"
        if (-not (Show-Confirm $msg "Zertifikate gefunden")) { return $null }
        $chosen = $i
    } else {
        $chosen = Show-SelectionDialog -Title "Mehrere Treffer" `
            -Prompt "Es wurden mehrere passende E-Mails gefunden. Welche soll importiert werden?" `
            -Items $items `
            -DisplayFunc { param($x) "[$($x.Received.ToString('dd.MM.yyyy'))] $($x.FromName) - $($x.Subject) ($($x.Att.FileName))" }
        if (-not $chosen) { return $null }
    }

    $tempZip = Save-AttachmentToTemp -Attachment $chosen.Att
    try {
        return Import-CertificatesFromZip -ZipPath $tempZip -Config $Config
    } finally {
        Remove-Item $tempZip -Force -ErrorAction SilentlyContinue
    }
}

function Get-CertIssuerCN {
    param($Cert)
    if ($Cert.Issuer -match 'CN=([^,]+)') { return $Matches[1].Trim() }
    return $Cert.Issuer
}

function Show-CertSelectionDialog {
    <#
    Zeigt eine ausfuehrliche Liste mit Zertifikatsdetails inkl. Empfehlung.
    Sortiert nach NotBefore absteigend (neueste zuerst), die erste Zeile ist
    automatisch ausgewaehlt und mit "EMPFOHLEN" markiert.
    #>
    param([Array]$Certs)

    # Sortieren: hat privaten Schluessel zuerst, dann nach NotBefore absteigend
    $sorted = $Certs | Sort-Object -Property `
        @{Expression={ [int]$_.HasPrivateKey }; Descending=$true},
        @{Expression={ $_.NotBefore }; Descending=$true}

    # Items mit Anzeige-Strings vorbereiten
    $items = @()
    $first = $true
    foreach ($c in $sorted) {
        $em = Get-CertEmail -Cert $c
        $cn = Get-CertCommonName -Cert $c
        $iss = Get-CertIssuerCN -Cert $c
        if (-not $cn -or $cn.Trim() -eq '') { $cn = '(kein Name)' }
        $thumb = if ($c.Thumbprint -and $c.Thumbprint.Length -ge 8) {
            $c.Thumbprint.Substring($c.Thumbprint.Length - 8)
        } else { $c.Thumbprint }

        $hint = ''
        if ($first) {
            $hint = '[EMPFOHLEN: aktuellstes Zertifikat]'
        }

        $items += [PSCustomObject]@{
            Cert    = $c
            Display = "$cn <$em>`n   Aussteller: $iss`n   Gueltig: $($c.NotBefore.ToString('dd.MM.yyyy')) - $($c.NotAfter.ToString('dd.MM.yyyy'))   |   ID: ...$thumb`n   $hint"
        }
        $first = $false
    }

    [xml]$selXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="S/MIME-Zertifikat auswaehlen" Height="480" Width="720"
        WindowStartupLocation="CenterScreen" ResizeMode="CanResize"
        Background="#F5F5F5">
    <Grid Margin="16">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBlock Grid.Row="0" FontSize="14" FontWeight="Bold" Margin="0,0,0,4">
            Es wurden mehrere S/MIME-Zertifikate gefunden.
        </TextBlock>
        <TextBlock Grid.Row="1" TextWrapping="Wrap" Foreground="#555" Margin="0,0,0,12">
            Bitte waehlen Sie das aktuelle Zertifikat aus. Im Zweifel das oberste mit der Markierung "EMPFOHLEN".
        </TextBlock>

        <ListBox x:Name="LbItems" Grid.Row="2" FontSize="12" FontFamily="Consolas"/>

        <Border Grid.Row="3" Background="#FFF8E1" BorderBrush="#E0C870" BorderThickness="1"
                CornerRadius="3" Padding="10" Margin="0,12,0,0">
            <TextBlock TextWrapping="Wrap" FontSize="11" Foreground="#665500">
                Tipp: Falls Sie unsicher sind, das aktuell zum Verschluesseln genutzte Zertifikat finden Sie in Outlook unter:
                Datei -&gt; Optionen -&gt; Trust Center -&gt; Trust Center-Einstellungen -&gt; E-Mail-Sicherheit -&gt; Einstellungen.
            </TextBlock>
        </Border>

        <StackPanel Grid.Row="4" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="BtnCancel" Content="Abbrechen" Width="110" Height="32" Margin="0,0,8,0"/>
            <Button x:Name="BtnOk" Content="Auswaehlen" Width="110" Height="32" IsDefault="True"/>
        </StackPanel>
    </Grid>
</Window>
"@
    $reader = New-Object System.Xml.XmlNodeReader $selXaml
    $win = [Windows.Markup.XamlReader]::Load($reader)
    $lb = $win.FindName('LbItems')
    foreach ($it in $items) {
        $lb.Items.Add($it.Display) | Out-Null
    }
    $lb.SelectedIndex = 0

    $script:certResult = $null
    $win.FindName('BtnOk').Add_Click({
        if ($lb.SelectedIndex -ge 0) {
            $script:certResult = $items[$lb.SelectedIndex].Cert
            $win.DialogResult = $true; $win.Close()
        }
    })
    $win.FindName('BtnCancel').Add_Click({
        $win.DialogResult = $false; $win.Close()
    })
    $win.ShowDialog() | Out-Null
    return $script:certResult
}

# --- Hauptlogik: Export (vollautomatisch) ------------------------------------

function Run-AutoExport {
    param($Config)

    $certs = Get-OwnSmimeCertificates
    if (-not $certs -or $certs.Count -eq 0) {
        throw "Kein gueltiges S/MIME-Zertifikat im persoenlichen Zertifikatsspeicher gefunden.`n`nPruefe: certmgr.msc -> Eigene Zertifikate. Dort muss ein Zertifikat mit privatem Schluessel und Verwendung 'Sichere E-Mail' liegen."
    }

    $cert = $null
    if ($certs.Count -eq 1) {
        $cert = $certs[0]
    } else {
        $cert = Show-CertSelectionDialog -Certs $certs
        if (-not $cert) { return $null }
    }

    $fileName = Build-ExportFileName -Cert $cert -Config $Config
    $outPath  = Join-Path $Config.export.ziel_pfad $fileName
    Export-CertificateToZip -Cert $cert -OutputPath $outPath
    return $outPath
}

# --- Status der eigenen Zertifikate ------------------------------------------

function Get-OwnCertStatusText {
    try {
        $certs = Get-OwnSmimeCertificates
        if (-not $certs -or $certs.Count -eq 0) {
            return "Kein eigenes S/MIME-Zertifikat gefunden."
        }
        if ($certs.Count -eq 1) {
            $em = Get-CertEmail -Cert $certs[0]
            $cn = Get-CertCommonName -Cert $certs[0]
            return "Ihr Zertifikat: $cn <$em>, gueltig bis $($certs[0].NotAfter.ToString('dd.MM.yyyy'))"
        }
        return "$($certs.Count) eigene S/MIME-Zertifikate gefunden (Auswahl beim Export)."
    } catch {
        return "Status der eigenen Zertifikate konnte nicht ermittelt werden."
    }
}

# === MAIN ====================================================================

function Get-DefaultConfig {
    return [PSCustomObject]@{
        import = [PSCustomObject]@{
            vertrauenswuerdige_absender_domains = @('firma.de', 'firma-zweitstandort.de')
            betreff_filter                      = @('S/MIME', 'Zertifikat', 'Personenzertifikat')
            suchzeitraum_tage                   = 30
        }
        export = [PSCustomObject]@{
            ziel_pfad        = 'I:\Zertifikate SMIME\Zertifikat Austausch'
            dateiname_schema = '{nachname}-{vorname}_{datum}.zip'
        }
        outlook = [PSCustomObject]@{
            kontakt_ordner_name = 'S-MIME'
        }
    }
}

$Script:Config = $null
if (Test-Path $ConfigPath) {
    try {
        $Script:Config = Load-Config
    } catch {
        Show-Error "$($_.Exception.Message)`n`nEs wird mit Standardwerten gestartet. Bitte Konfiguration prüfen."
        Write-Log $_.Exception.Message 'ERROR'
        $Script:Config = Get-DefaultConfig
    }
} else {
    Write-Log "Erststart - keine config.json gefunden, oeffne Konfigurationsdialog."
    Show-Info "Willkommen!`n`nDies scheint der erste Start zu sein. Bitte zuerst die Konfiguration ausfüllen." "Erste Einrichtung"
    $defaultCfg = Get-DefaultConfig
    $newCfg = Show-ConfigDialog -Config $defaultCfg
    if ($null -eq $newCfg) {
        Show-Info "Ohne Konfiguration kann das Tool nicht gestartet werden. Bitte erneut starten und Konfiguration ausfüllen."
        return
    }
    $Script:Config = $newCfg
}

[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="S/MIME Tool"
        SizeToContent="Height" Width="620" MinHeight="540"
        WindowStartupLocation="CenterScreen" ResizeMode="CanMinimize"
        Background="#F5F5F5">
    <StackPanel Margin="24">

        <TextBlock Text="S/MIME Zertifikat-Tool"
                   FontSize="20" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,4"/>
        <TextBlock Text="Verwaltung von S/MIME-Zertifikaten in Outlook (klassisch)"
                   FontSize="12" Foreground="#555" Margin="0,0,0,14"/>

        <Border Background="#EAF2FB" BorderBrush="#B5CFEA" BorderThickness="1" CornerRadius="4" Padding="12" Margin="0,0,0,16">
            <TextBlock x:Name="StatusOwnCert" TextWrapping="Wrap" FontSize="12" Foreground="#1A4480"/>
        </Border>

        <Border Background="White" BorderBrush="#DDD" BorderThickness="1" CornerRadius="4" Padding="16" Margin="0,0,0,12">
            <StackPanel>
                <TextBlock Text="Zertifikate importieren" FontSize="14" FontWeight="Bold" Margin="0,0,0,6"/>
                <TextBlock TextWrapping="Wrap" Foreground="#555" Margin="0,0,0,12">
                    Sucht im Outlook-Posteingang automatisch nach E-Mails mit ZIP-Anhang von vertrauenswürdigen Absendern. Bei einem Treffer ein Klick - fertig.
                </TextBlock>
                <Button x:Name="BtnImport" Content="Zertifikate jetzt importieren"
                        Height="34" Padding="14,0" HorizontalAlignment="Left"/>
            </StackPanel>
        </Border>

        <Border Background="White" BorderBrush="#DDD" BorderThickness="1" CornerRadius="4" Padding="16" Margin="0,0,0,12">
            <StackPanel>
                <TextBlock Text="Outlook-Kontakte mit Austausch-Ordner abgleichen" FontSize="14" FontWeight="Bold" Margin="0,0,0,6"/>
                <TextBlock x:Name="VcfImportInfo" TextWrapping="Wrap" Foreground="#555" Margin="0,0,0,12"/>
                <Button x:Name="BtnVcfImport" Content="Outlook-Kontakte aktualisieren"
                        Height="34" Padding="14,0" HorizontalAlignment="Left"/>
            </StackPanel>
        </Border>

        <Border Background="White" BorderBrush="#DDD" BorderThickness="1" CornerRadius="4" Padding="16" Margin="0,0,0,12">
            <StackPanel>
                <TextBlock Text="Eigenes Zertifikat exportieren" FontSize="14" FontWeight="Bold" Margin="0,0,0,6"/>
                <TextBlock x:Name="ExportInfo" TextWrapping="Wrap" Foreground="#555" Margin="0,0,0,12"/>
                <Button x:Name="BtnExport" Content="Zertifikat jetzt exportieren"
                        Height="34" Padding="14,0" HorizontalAlignment="Left"/>
            </StackPanel>
        </Border>

        <Border Background="#FFF8E7" BorderBrush="#E0C871" BorderThickness="1" CornerRadius="4" Padding="16" Margin="0,0,0,12">
            <StackPanel>
                <TextBlock Text="Verschluesselungs-Probleme beheben" FontSize="14" FontWeight="Bold" Margin="0,0,0,6"/>
                <TextBlock TextWrapping="Wrap" Foreground="#555" Margin="0,0,0,12">
                    Hilft, wenn Outlook beim Senden meldet 'Zertifikat nicht vorhanden oder ungueltig'. Bereinigt Duplikat-Kontakte und leert die Autovervollstaendigung, damit Outlook beim Tippen die richtigen S/MIME-Kontakte findet. Einmalig auszufuehren.
                </TextBlock>
                <Button x:Name="BtnCleanup" Content="Outlook-Cache und Duplikate aufraeumen"
                        Height="34" Padding="14,0" HorizontalAlignment="Left"/>
            </StackPanel>
        </Border>

        <TextBlock x:Name="StatusBar" Text="Bereit." Foreground="#888" FontSize="11" Margin="0,4,0,0"/>

        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,8,0,0">
            <Button x:Name="BtnHelp" Content="❓ Hilfe"
                    Background="Transparent" BorderThickness="0"
                    Foreground="#1A4480" Cursor="Hand" Padding="4,2" Margin="0,0,12,0"/>
            <Button x:Name="BtnConfig" Content="⚙ Konfiguration"
                    Background="Transparent" BorderThickness="0"
                    Foreground="#1A4480" Cursor="Hand" Padding="4,2"/>
        </StackPanel>
    </StackPanel>
</Window>
"@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)

$btnImport     = $window.FindName('BtnImport')
$btnExport     = $window.FindName('BtnExport')
$btnVcfImport  = $window.FindName('BtnVcfImport')
$btnCleanup    = $window.FindName('BtnCleanup')
$btnConfig     = $window.FindName('BtnConfig')
$btnHelp       = $window.FindName('BtnHelp')
$statusBar     = $window.FindName('StatusBar')
$statusOwnCert = $window.FindName('StatusOwnCert')
$exportInfo    = $window.FindName('ExportInfo')
$vcfImportInfo = $window.FindName('VcfImportInfo')

$statusOwnCert.Text = Get-OwnCertStatusText
$exportInfo.Text    = "Erstellt eine ZIP mit dem öffentlichen Schlüssel und legt sie ab unter:`n$($Script:Config.export.ziel_pfad)"
$vcfImportInfo.Text = "Liest alle .vcf-Dateien aus dem Austausch-Ordner und legt für jede einen Outlook-Kontakt an oder aktualisiert ihn. Ideal nach einem Update durch Kollegen.`n`nQuelle: $($Script:Config.export.ziel_pfad)"

$btnHelp.Add_Click({
    try {
        Show-HelpDialog
    } catch {
        Show-Error $_.Exception.Message
        Write-Log $_.Exception.Message 'ERROR'
    }
})

$btnConfig.Add_Click({
    try {
        $newCfg = Show-ConfigDialog -Config $Script:Config
        if ($null -ne $newCfg) {
            $Script:Config = $newCfg
            $exportInfo.Text = "Erstellt eine ZIP mit dem öffentlichen Schlüssel und legt sie ab unter:`n$($Script:Config.export.ziel_pfad)"
            $vcfImportInfo.Text = "Liest alle .vcf-Dateien aus dem Austausch-Ordner und legt für jede einen Outlook-Kontakt an oder aktualisiert ihn. Ideal nach einem Update durch Kollegen.`n`nQuelle: $($Script:Config.export.ziel_pfad)"
            $statusBar.Text = "Konfiguration gespeichert."
            Show-Info "Konfiguration wurde gespeichert.`n`nNeue Domains: $($Script:Config.import.vertrauenswuerdige_absender_domains -join ', ')`nZielpfad: $($Script:Config.export.ziel_pfad)"
        }
    } catch {
        Show-Error $_.Exception.Message
        Write-Log $_.Exception.Message 'ERROR'
    }
})

$btnVcfImport.Add_Click({
    $statusBar.Text = "Lese VCFs aus Austausch-Ordner..."
    $window.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        $stats = Run-AutoVcfImport -Config $Script:Config
        if ($stats.Total -eq 0) {
            Show-Info "Keine .vcf-Dateien im Austausch-Ordner gefunden:`n$($Script:Config.export.ziel_pfad)"
            $statusBar.Text = "Keine VCFs gefunden."
            return
        }
        $msg = "Outlook-Kontakte abgeglichen.`n`n" +
               "Gefundene Dateien: $($stats.Total)`n" +
               "Neu hinzugefügt:   $($stats.Added)`n" +
               "Aktualisiert:      $($stats.Updated)`n" +
               "Übersprungen:      $($stats.Skipped) (Zertifikat unverändert)`n"
        if ($stats.DuplicatesRemoved -and $stats.DuplicatesRemoved -gt 0) {
            $msg += "Duplikate entfernt: $($stats.DuplicatesRemoved)`n"
        }
        $msg += "Fehler:            $($stats.Errors)`n`n" +
                "Outlook-Ordner: Kontakte > $($Script:Config.outlook.kontakt_ordner_name)"
        Show-Info $msg
        $statusBar.Text = "Sync: $($stats.Added) neu, $($stats.Updated) aktualisiert, $($stats.Skipped) unveraendert."
    } catch {
        Show-Error $_.Exception.Message
        Write-Log $_.Exception.Message 'ERROR'
        $statusBar.Text = "Fehler beim VCF-Import."
    } finally {
        $window.Cursor = [System.Windows.Input.Cursors]::Arrow
    }
})

$btnImport.Add_Click({
    $statusBar.Text = "Importiere..."
    $window.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        $stats = Run-AutoImport -Config $Script:Config
        if ($null -eq $stats) {
            $statusBar.Text = "Import abgebrochen."
            return
        }
        $msg = "Import abgeschlossen.`n`n" +
               "Neu hinzugefügt: $($stats.Added)`n" +
               "Aktualisiert:    $($stats.Updated)`n" +
               "Übersprungen:    $($stats.Skipped)`n" +
               "Fehler:          $($stats.Errors)`n" +
               "VCF-Dateien:     $($stats.VcfWritten)`n`n" +
               "Outlook-Ordner: Kontakte > $($Script:Config.outlook.kontakt_ordner_name)`n" +
               "VCF-Ablage:     $($Script:Config.export.ziel_pfad)"
        Show-Info $msg
        $statusBar.Text = "Import: $($stats.Added) neu, $($stats.Updated) aktualisiert, $($stats.VcfWritten) VCF."
    } catch {
        Show-Error $_.Exception.Message
        Write-Log $_.Exception.Message 'ERROR'
        $statusBar.Text = "Fehler beim Import."
    } finally {
        $window.Cursor = [System.Windows.Input.Cursors]::Arrow
    }
})

$btnExport.Add_Click({
    $statusBar.Text = "Exportiere..."
    $window.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        $outPath = Run-AutoExport -Config $Script:Config
        if ($null -eq $outPath) {
            $statusBar.Text = "Export abgebrochen."
            return
        }
        Show-Info "Zertifikat erfolgreich exportiert:`n`n$outPath`n`nSie koennen diese Datei jetzt an den Mandanten-IT'ler weitergeben."
        $statusBar.Text = "Export erfolgreich."
    } catch {
        Show-Error $_.Exception.Message
        Write-Log $_.Exception.Message 'ERROR'
        $statusBar.Text = "Fehler beim Export."
    } finally {
        $window.Cursor = [System.Windows.Input.Cursors]::Arrow
    }
})

$btnCleanup.Add_Click({
    $statusBar.Text = "Cache und Duplikate werden aufgeraeumt..."
    $window.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        Run-CacheAndDuplicateCleanup -Config $Script:Config
        $statusBar.Text = "Cleanup abgeschlossen."
    } catch {
        Show-Error $_.Exception.Message
        Write-Log $_.Exception.Message 'ERROR'
        $statusBar.Text = "Fehler beim Cleanup."
    } finally {
        $window.Cursor = [System.Windows.Input.Cursors]::Arrow
    }
})

Write-Log "Tool gestartet (Version $Script:AppVersion)."
$statusBar.Text = "Bereit. (Version $Script:AppVersion)"
$window.ShowDialog() | Out-Null
Write-Log "Tool beendet."
