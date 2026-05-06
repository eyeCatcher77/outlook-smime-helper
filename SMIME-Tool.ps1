<#
.SYNOPSIS
    S/MIME Tool für Outlook (klassisch) - Vollautomatisch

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
    Logging unter %APPDATA%\SMIME-Tool\smime-tool.log

.NOTES
    Autor:   Stefan Diller
    Lizenz:  MIT
    Repo:    https://github.com/StefanDiller/outlook-smime-helper
    Version: 1.0.0

    Voraussetzung: Outlook (klassisch) installiert und gestartet beim Importieren.
#>

# --- Setup -------------------------------------------------------------------

$Script:AppVersion = '1.0.0'
$Script:VersionCheckUrl = 'https://raw.githubusercontent.com/StefanDiller/outlook-smime-helper/main/version.txt'
$Script:ReleasesUrl     = 'https://github.com/StefanDiller/outlook-smime-helper/releases/latest'

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.IO.Compression.FileSystem

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ConfigPath = Join-Path $ScriptDir 'config.json'
$LogDir  = Join-Path $env:APPDATA 'SMIME-Tool'
$LogFile = Join-Path $LogDir 'smime-tool.log'
if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }

function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $line = "{0} [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -Path $LogFile -Value $line -Encoding UTF8
}

function Test-ForUpdate {
    <#
    Prueft asynchron auf neue Version. Gibt zurueck:
    - $null wenn keine Pruefung moeglich (offline, GitHub down, etc.)
    - PSCustomObject @{ Current=...; Latest=...; UpdateAvailable=$true/$false }
    #>
    try {
        $req = [System.Net.WebRequest]::Create($Script:VersionCheckUrl)
        $req.Timeout = 3000  # 3 Sekunden, sonst weiterstarten
        $req.Method = 'GET'
        $req.Headers.Add('User-Agent', "SMIME-Tool/$Script:AppVersion")
        $resp = $req.GetResponse()
        $reader = New-Object System.IO.StreamReader($resp.GetResponseStream())
        $latest = $reader.ReadToEnd().Trim()
        $reader.Close()
        $resp.Close()

        # Nur Versionsnummern-Format akzeptieren (z.B. "1.2.3")
        if ($latest -notmatch '^\d+\.\d+\.\d+$') {
            Write-Log "Versions-Check: ungueltiges Format zurueckgegeben: '$latest'" 'WARN'
            return $null
        }

        $current = [Version]$Script:AppVersion
        $latestV = [Version]$latest
        $hasUpdate = ($latestV -gt $current)
        Write-Log "Versions-Check: aktuell=$current, neueste=$latestV, Update=$hasUpdate"

        return [PSCustomObject]@{
            Current         = $Script:AppVersion
            Latest          = $latest
            UpdateAvailable = $hasUpdate
        }
    } catch {
        Write-Log "Versions-Check fehlgeschlagen (offline?): $($_.Exception.Message)" 'WARN'
        return $null
    }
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
            $sample = $sample -replace '\{vorname\}', 'Stefan'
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
                    Wenn ein Mandant oder Kollege seine öffentlichen Zertifikate als ZIP per E-Mail schickt:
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
                    Konfiguration gewählten Ordnernamen). Beim erneuten Import werden bestehende
                    Kontakte aktualisiert, nicht doppelt angelegt.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="2. Eigenes Zertifikat exportieren (an extern senden)"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,8">
                    Wenn ein Mandant oder Kollege das eigene Zertifikat braucht, um verschlüsselt
                    schreiben zu können:
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="14,0,0,16">
                    1. Tool starten, auf „Zertifikat jetzt exportieren" klicken.&#x0a;
                    2. Das Tool findet das eigene Zertifikat selbst.&#x0a;
                    3. Bei mehreren vorhandenen Zertifikaten: das aktuelle auswählen.&#x0a;
                    4. Tool speichert eine ZIP-Datei auf dem konfigurierten Netzlaufwerk.&#x0a;
                    5. Diese ZIP per E-Mail an den Empfänger weiterleiten.
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16" Foreground="#555" FontStyle="Italic">
                    Wichtig: Es wird nur der ÖFFENTLICHE Schlüssel exportiert — der private
                    Schlüssel bleibt sicher im Zertifikatsspeicher. Die ZIP kann unbedenklich
                    per E-Mail verschickt werden.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="3. Konfiguration"/>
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
                           Text="Bei Problemen"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,8">
                    Alle Aktionen werden in einer Log-Datei mitgeschrieben:
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="14,0,0,16" FontFamily="Consolas" FontSize="11">
                    %APPDATA%\SMIME-Tool\smime-tool.log
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16">
                    Bei Fragen oder Fehlern: an die IT wenden und ggf. die Log-Datei mitschicken.
                </TextBlock>

                <TextBlock FontSize="15" FontWeight="Bold" Foreground="#1A4480" Margin="0,0,0,6"
                           Text="Über dieses Tool"/>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,4">
                    Version: <Run x:Name="LblVersion" FontWeight="Bold"/>
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,4">
                    Autor: Stefan Diller
                </TextBlock>
                <TextBlock TextWrapping="Wrap" Margin="0,0,0,16">
                    Quellcode &amp; Updates:
                    <Hyperlink x:Name="LnkRepo" NavigateUri="https://github.com/StefanDiller/outlook-smime-helper">github.com/StefanDiller/outlook-smime-helper</Hyperlink>
                </TextBlock>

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
    $win.FindName('LblVersion').Text = $Script:AppVersion
    $lnk = $win.FindName('LnkRepo')
    $lnk.Add_RequestNavigate({
        param($s, $e)
        try { Start-Process $e.Uri.AbsoluteUri } catch {}
        $e.Handled = $true
    })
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

    $stats = @{ Added = 0; Updated = 0; Skipped = 0; Errors = 0 }
    $tempDir = Join-Path $env:TEMP ("smime-tool-" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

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
                $attachPath = Join-Path $tempDir ("$($info.Thumbprint).cer")
                Copy-Item $cerFile.FullName $attachPath -Force
                $contact.Attachments.Add($attachPath, 1, 1, $info.CommonName) | Out-Null
                $contact.Save()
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
    $tempZip = Join-Path $env:TEMP ("smime-tool-mail-" + [Guid]::NewGuid().ToString('N') + ".zip")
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

    $tempDir = Join-Path $env:TEMP ("smime-tool-export-" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

    try {
        $email = Get-CertEmail -Cert $Cert
        if (-not $email) { $email = $Cert.Thumbprint }
        $safeName = ($email -replace '[^\w\.\-@]', '_')
        $cerOut = Join-Path $tempDir "$safeName.cer"
        [System.IO.File]::WriteAllBytes($cerOut, $Cert.Export('Cert'))

        $cn = Get-CertCommonName -Cert $Cert
        $readme = @"
S/MIME Zertifikat

Empfaenger: $cn <$email>
Gueltig:    $($Cert.NotBefore.ToString('dd.MM.yyyy')) - $($Cert.NotAfter.ToString('dd.MM.yyyy'))
Erstellt:   $(Get-Date -Format 'dd.MM.yyyy HH:mm') von $env:USERNAME

Diese ZIP enthaelt einen oeffentlichen S/MIME-Schluessel zum
Verschluesseln von E-Mails an obigen Empfaenger.
"@
        $readme | Out-File -FilePath (Join-Path $tempDir 'LIESMICH.txt') -Encoding UTF8

        $outDir = Split-Path -Parent $OutputPath
        if (-not (Test-Path $outDir)) {
            throw "Ziel-Verzeichnis nicht erreichbar:`n$outDir`n`nNetzlaufwerk gemounted? Pfad in config.json korrekt?"
        }
        if (Test-Path $OutputPath) { Remove-Item $OutputPath -Force }
        [System.IO.Compression.ZipFile]::CreateFromDirectory($tempDir, $OutputPath)
        Write-Log "Export erstellt: $OutputPath"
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
        $useFallback = Show-Confirm "Keine passende E-Mail im Posteingang gefunden.`n`nGesucht: ZIP-Anhang von $($Config.import.vertrauenswuerdige_absender_domains -join ', ') in den letzten $($Config.import.suchzeitraum_tage) Tagen.`n`nMoechtest du die ZIP manuell auswaehlen?"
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
        $cert = Show-SelectionDialog -Title "Mehrere Zertifikate" `
            -Prompt "Es wurden mehrere S/MIME-Zertifikate gefunden. Welches soll exportiert werden?" `
            -Items $certs `
            -DisplayFunc {
                param($c)
                $em = Get-CertEmail -Cert $c
                $cn = Get-CertCommonName -Cert $c
                "$cn <$em> - gueltig bis $($c.NotAfter.ToString('dd.MM.yyyy'))"
            }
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
            return "Dein Zertifikat: $cn <$em>, gueltig bis $($certs[0].NotAfter.ToString('dd.MM.yyyy'))"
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
            vertrauenswuerdige_absender_domains = @('beispiel-firma.de')
            betreff_filter                      = @('S/MIME', 'Zertifikat', 'Personenzertifikat')
            suchzeitraum_tage                   = 30
        }
        export = [PSCustomObject]@{
            ziel_pfad        = "$env:USERPROFILE\Desktop"
            dateiname_schema = '{nachname}-{vorname}_{datum}.zip'
        }
        outlook = [PSCustomObject]@{
            kontakt_ordner_name = 'S-MIME Mandanten'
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
                <TextBlock Text="Eigenes Zertifikat exportieren" FontSize="14" FontWeight="Bold" Margin="0,0,0,6"/>
                <TextBlock x:Name="ExportInfo" TextWrapping="Wrap" Foreground="#555" Margin="0,0,0,12"/>
                <Button x:Name="BtnExport" Content="Zertifikat jetzt exportieren"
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
$btnConfig     = $window.FindName('BtnConfig')
$btnHelp       = $window.FindName('BtnHelp')
$statusBar     = $window.FindName('StatusBar')
$statusOwnCert = $window.FindName('StatusOwnCert')
$exportInfo    = $window.FindName('ExportInfo')

$statusOwnCert.Text = Get-OwnCertStatusText
$exportInfo.Text    = "Erstellt eine ZIP mit dem öffentlichen Schlüssel und legt sie ab unter:`n$($Script:Config.export.ziel_pfad)"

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
            $statusBar.Text = "Konfiguration gespeichert."
            Show-Info "Konfiguration wurde gespeichert.`n`nNeue Domains: $($Script:Config.import.vertrauenswuerdige_absender_domains -join ', ')`nZielpfad: $($Script:Config.export.ziel_pfad)"
        }
    } catch {
        Show-Error $_.Exception.Message
        Write-Log $_.Exception.Message 'ERROR'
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
               "Fehler:          $($stats.Errors)`n`n" +
               "Outlook-Ordner: Kontakte > $($Script:Config.outlook.kontakt_ordner_name)"
        Show-Info $msg
        $statusBar.Text = "Import: $($stats.Added) neu, $($stats.Updated) aktualisiert."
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
        Show-Info "Zertifikat erfolgreich exportiert:`n`n$outPath`n`nDu kannst diese Datei jetzt an den Mandanten-IT'ler weitergeben."
        $statusBar.Text = "Export erfolgreich."
    } catch {
        Show-Error $_.Exception.Message
        Write-Log $_.Exception.Message 'ERROR'
        $statusBar.Text = "Fehler beim Export."
    } finally {
        $window.Cursor = [System.Windows.Input.Cursors]::Arrow
    }
})

Write-Log "Tool gestartet (Version $Script:AppVersion)."

# Versions-Check beim Start (nicht-blockierend, kein Fehler bei Offline)
$updateInfo = Test-ForUpdate
if ($null -ne $updateInfo -and $updateInfo.UpdateAvailable) {
    $statusBar.Text = "Update verfügbar: Version $($updateInfo.Latest) (aktuell: $($updateInfo.Current))"
    $statusBar.Foreground = '#C25700'  # Orange-Hinweis
    $statusBar.Cursor = [System.Windows.Input.Cursors]::Hand
    $statusBar.ToolTip = "Klicken um zur Download-Seite zu gehen"
    $statusBar.Add_MouseLeftButtonUp({
        try { Start-Process $Script:ReleasesUrl } catch { Write-Log "Browser-Start fehlgeschlagen: $($_.Exception.Message)" 'ERROR' }
    })
} elseif ($null -ne $updateInfo) {
    $statusBar.Text = "Bereit. (Version $($updateInfo.Current) - aktuell)"
} else {
    $statusBar.Text = "Bereit. (Version $Script:AppVersion)"
}

$window.ShowDialog() | Out-Null
Write-Log "Tool beendet."
