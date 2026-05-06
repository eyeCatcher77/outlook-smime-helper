# Changelog

Alle relevanten Änderungen an diesem Projekt werden hier dokumentiert.

Format: [Keep a Changelog](https://keepachangelog.com/de/1.1.0/),
Versionierung nach [Semantic Versioning](https://semver.org/lang/de/).

## [1.0.0] - 2026-05-05

### Initiales Release

- Voll-automatischer Import von S/MIME-Zertifikaten aus Outlook-Posteingang
- Voll-automatischer Export des eigenen Zertifikats als versandfertige ZIP
- WPF-GUI mit Konfigurations- und Hilfe-Dialog
- Versions-Check beim Start gegen GitHub
- Idempotenter Kontakt-Import (Update statt Duplikat)
- Mehrzeilige Eingabefelder für Domains und Betreff-Filter
- Live-Vorschau für Dateiname-Schema im Konfig-Dialog
- Logging unter `%APPDATA%\SMIME-Tool\smime-tool.log`
