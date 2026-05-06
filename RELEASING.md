# Release-Prozess

Kurzanleitung für Releases dieses Tools.

## Versionierung

[Semantic Versioning](https://semver.org/lang/de/): `MAJOR.MINOR.PATCH`

- **MAJOR**: Inkompatible Änderungen (z.B. Config-Format ändert sich, alte Configs funktionieren nicht mehr)
- **MINOR**: Neue Features, abwärtskompatibel
- **PATCH**: Bugfixes, kleine Korrekturen

## Release-Schritte

1. **Code vorbereiten**
   - Alle Änderungen committen und gepusht
   - Tests durchgeführt (manuell auf Windows mit Outlook)

2. **Version anheben** in:
   - `SMIME-Tool.ps1` → Variable `$Script:AppVersion` (Zeile ~33)
   - `version.txt` → nur die Versionsnummer
   - `CHANGELOG.md` → neuen Eintrag oben anfügen

3. **Commit & Tag**
   ```bash
   git add SMIME-Tool.ps1 version.txt CHANGELOG.md
   git commit -m "Release v1.2.3"
   git tag v1.2.3
   git push origin main --tags
   ```

4. **GitHub-Release erstellen**
   - Auf GitHub: Releases → Draft a new release
   - Tag auswählen (`v1.2.3`)
   - Titel: `v1.2.3 - Kurzbeschreibung`
   - Beschreibung: Auszug aus dem CHANGELOG
   - **Wichtig**: Alle für Endanwender nötigen Dateien zippen und als Asset anhängen:
     - `SMIME-Tool.ps1`
     - `SMIME-Tool starten.bat`
     - `DIAGNOSE-starten.bat`
     - `config.example.json`
   - Veröffentlichen

5. **Versions-Check verifizieren**
   - Nach Push der `version.txt` auf `main`: in einer alten Tool-Version den Update-Hinweis testen
   - URL für Check: `https://raw.githubusercontent.com/StefanDiller/outlook-smime-helper/main/version.txt`

## Hotfix-Releases

Bei kritischen Bugs:
1. Branch `hotfix/x.y.z` von `main`
2. Fix + Patch-Version anheben
3. PR mergen, taggen, releasen wie oben

## ZIP-Inhalt für Releases

Empfohlene Struktur für die Release-ZIP:

```
SMIME-Tool-v1.2.3/
├── SMIME-Tool.ps1
├── SMIME-Tool starten.bat
├── DIAGNOSE-starten.bat
├── config.example.json
├── README.md
└── LICENSE
```

Die `config.json` (echte) gehört NICHT ins Release. Tool legt sie beim ersten Start an.
