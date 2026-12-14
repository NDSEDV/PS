# Tool-Katalog

Stand: 2026-12-13 (aus den Skriptköpfen und `README.md` gelesen).
Blogartikel: siehe `README.md` (der-windows-papst.de, Datum im Pfad = Veröffentlichung).

| Datei | Zweck | Version | Erstellt | UI | Kodierung | Admin |
|-------|-------|---------|----------|----|-----------|-------|
| Windows Event and String Searcher.ps1 | Ereignisprotokolle nach Text durchsuchen | 1.0 | 2024-12-29 | WinForms | UTF-8 BOM | ja |
| Create your own Security.ps1 | Selbstsignierte Zertifikate erstellen | 1.3 | 2024-12-23 | WinForms | UTF-8 BOM | ja |
| Manage your Windows Firewall-Profiles.ps1 | Netzwerkprofil (Öffentlich/Privat/Domäne) setzen | 1.0 | 2025-01-02 | WinForms | UTF-8 BOM | nein (kein Check) |
| SPN Manager.ps1 | SPNs verwalten | – | – | – | **leer** | – |
| Set RDP-Window-Size.ps1 | Fenstergröße in .rdp-Dateien setzen | 1.0 | 2025-02-11 | WinForms | **ISO-8859** | nein |
| RoboCopy Powershell GUI.ps1 | RoboCopy-Oberfläche, Logs in Desktop\RCOPYLOGS | 1.1 | 2025-02-24 | WinForms | UTF-8 BOM | ja |
| Windows Exchange Server Pre-Konfiguration.ps1 | Features/UCMA/Voraussetzungen für Exchange 2019 | 1.1 | 2025-03-05 | WinForms, Tabs | UTF-8 | ja |
| SMIME CSR Generator and PEM to PFX Converter.ps1 | CSR erzeugen, PEM→PFX (OpenSSL-Pfad in HKCU:\Software\PEMtoPFXConverter) | 1.0 | 2025-03-13 | WinForms | UTF-8 BOM | ja |
| Sign your Script.ps1 | Skripte mit Codesignatur-Zertifikat signieren | 1.1 | 2025-03-19 | WinForms | UTF-8 BOM | ja |
| Sort your files.ps1 | Dateien nach Endung oder Jahr/Monat kopieren/sortieren | 1.2 | 2025-03-20 | WinForms | UTF-8 | ja |
| Powershell Uninstaller.ps1 | Software über Registry-Uninstall-Strings entfernen | 1.0 | 2025-03-24 | WinForms/WPF | UTF-8 BOM | ja |
| Check and Clean AdminCount.ps1 | GUI für Cleanup-AdminCount (Mark Heitbrink), nur in Domäne | 1.1 | 2025-05-02 | WinForms | UTF-8 BOM | ja |
| IIS Inetpub Folder ACL Manager.ps1 | inetpub-Rechte nach Microsoft-Vorlage setzen | 1.1 | 2025-06-07 | WinForms | UTF-8 | ja |
| Manage the Networkcards from DC.ps1 | Netzwerkkarten, DC-Profilproblem (Öffentlich statt Domäne) | 1.3 | 2025-06-11 | WinForms | UTF-8 | ja |
| PowerShell File Search Tool libcurl.dll.ps1 | Dateisuche (libcurl.dll), Export/Import, Vergleich | 1.4 | 2025-07-31 | WinForms | UTF-8 | ja |
| Office zu LibreOffice Konverter.ps1 | Office-Dateien nach ODF konvertieren; Quellen löschen/verschieben | 1.3 | 2025-08-20 (Update 08-24) | WPF | UTF-8 | ja |
| PowerShell Script Launcher .bat | Menü zum Starten aller .ps1 im Ordner | – | 2025-08 | Konsole | UTF-8 (chcp 65001) | – |

## Auffälligkeiten
- `SPN Manager.ps1`: Inhalt in d86ac1e gelöscht – bewusst so belassen, nicht wiederherstellen (alter Stand in f3bd4c1).
- Kopf von `SMIME …` hat `.SYNOPSIS AD Dashboard` (Copy-Paste-Rest).
- Kopf von `RoboCopy Powershell GUI.ps1` beschreibt „AD-Benutzerinformationen exportieren“ (Copy-Paste-Rest).
- Nutzung von `Get-WmiObject` (z. B. AdminCount) – unter PowerShell 7 nicht verfügbar, `Get-CimInstance` wäre zukunftssicher.
