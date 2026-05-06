# S/MIME Tool für Outlook (klassisch)

Ein vollautomatisches Tool zum Verwalten von S/MIME-Zertifikaten in Outlook (klassisch). Importiert öffentliche Zertifikate aus E-Mail-Anhängen direkt in Outlook-Kontakte und exportiert das eigene Zertifikat zum Versand an externe Partner — ohne manuelles Anlegen von Kontakten oder Klicken durch Zertifikatsspeicher.

Speziell für Steuerberatungen, Kanzleien und ähnliche Umgebungen mit häufigem Zertifikataustausch zwischen internen Mitarbeitern und externen Partnern.

## Features

- **Voll-automatischer Import**: Tool durchsucht Outlook-Posteingang nach passenden ZIP-Anhängen von vertrauenswürdigen Absender-Domains und importiert die enthaltenen Zertifikate als Outlook-Kontakte
- **Voll-automatischer Export**: Findet das eigene S/MIME-Zertifikat im Windows-Zertifikatsspeicher und legt eine versandfertige ZIP auf konfiguriertem Pfad ab
- **Idempotent**: Bestehende Kontakte werden aktualisiert statt dupliziert
- **GUI mit Konfiguration**: Alle Einstellungen über ein Settings-Fenster, kein JSON-Editor nötig
- **Eingebaute Hilfe**: Schritt-für-Schritt-Anleitung im Tool selbst
- **Versions-Check**: Hinweis bei verfügbaren Updates beim Start

## Voraussetzungen

- Windows mit **Outlook (klassisch)**, mindestens einmal gestartet
- PowerShell 5.1 oder neuer (in Windows 10/11 Standard)
- Eigenes S/MIME-Zertifikat im Windows-Zertifikatsspeicher (`certmgr.msc` → Eigene Zertifikate)
- Schreibzugriff auf den konfigurierten Export-Pfad (lokal oder Netzlaufwerk)

## Installation

1. Letztes Release von [Releases](https://github.com/StefanDiller/outlook-smime-helper/releases/latest) herunterladen
2. ZIP an einen Ort entpacken (lokal oder Netzlaufwerk)
3. `SMIME-Tool starten.bat` doppelklicken

Beim ersten Start öffnet sich automatisch der Konfigurations-Dialog. Domains der vertrauenswürdigen Absender und Export-Pfad eintragen, fertig.

## Konfiguration

Beim ersten Start wird eine `config.json` neben dem Skript angelegt. Alle Werte sind über das Konfigurations-Fenster im Tool änderbar — Direkt-Edit der JSON-Datei ist nicht nötig.

| Einstellung | Bedeutung | Beispiel |
|---|---|---|
| Vertrauenswürdige Domains | Von welchen E-Mail-Absendern ZIPs akzeptiert werden | `kanzlei-mueller.de` |
| Betreff-Filter | Mindestens eines dieser Wörter muss im Betreff vorkommen | `S/MIME`, `Zertifikat` |
| Suchzeitraum (Tage) | Wie weit zurück im Posteingang gesucht wird | `30` |
| Ziel-Pfad | Wo exportierte ZIPs abgelegt werden | `\\server\share\SMIME` |
| Dateiname-Schema | Mit Platzhaltern `{vorname}`, `{nachname}`, `{datum}` | `{nachname}-{vorname}_{datum}.zip` |
| Outlook-Ordner | Name des Unterordners unter "Kontakte" | `S-MIME` |

## Verwendung

### Import (Zertifikate von extern erhalten)

1. E-Mail mit Zertifikate-ZIP liegt im Posteingang
2. Tool starten → "Zertifikate jetzt importieren" klicken
3. Tool findet die Mail automatisch, fragt einmal nach
4. Bestätigen → fertig. Outlook hat die Kontakte.

### Export (eigenes Zertifikat an extern senden)

1. Tool starten → "Zertifikat jetzt exportieren" klicken
2. Tool nimmt automatisch das eigene S/MIME-Zertifikat
3. Speichert ZIP auf konfiguriertem Pfad
4. ZIP per E-Mail an Empfänger weiterleiten

> **Sicherheit**: Es wird nur der **öffentliche** Schlüssel exportiert. Der private Schlüssel bleibt im Windows-Zertifikatsspeicher.

## Logging

Alle Aktionen werden mitgeschrieben unter:
```
%APPDATA%\SMIME-Tool\smime-tool.log
```

Bei Problemen Log-Datei prüfen oder als Issue ans Repo melden.

## Wie es funktioniert

Das Tool nutzt:
- **Outlook COM-Interop** für Posteingang-Scan und Kontakt-Anlage
- **Windows-Zertifikatsspeicher** (`Cert:\CurrentUser\My`) für eigenes Zertifikat
- **System.Security.Cryptography.X509Certificates** zum Parsen der Zertifikate (CN, E-Mail aus SAN)
- **WPF** für die GUI

Code ist vollständig in PowerShell, keine externen Dependencies, keine Installation nötig.

## Beitragen

Issues und Pull Requests sind willkommen. Bitte Issue mit Log-Auszug bei Bug-Reports.

## Lizenz

MIT — siehe [LICENSE](LICENSE).

## Autor

[Stefan Diller](https://www.linkedin.com/in/stefan-diller) — Manager Office & Digitalisierung, Steuerfachangestellter

Entstanden aus dem Praxis-Bedürfnis, S/MIME-Verschlüsselung in einer mittelgroßen Steuerberatung mit häufig wechselnden Mandanten-Zertifikaten effizient zu handhaben.
