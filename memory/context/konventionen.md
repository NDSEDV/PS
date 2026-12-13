# Konventionen für Skripte in diesem Repo

## Aufbau einer Tool-Datei
1. Comment-Based Help (`<# .SYNOPSIS … .NOTES Version/Author/Creation Date #>`), neuere Tools mit
   `Copyright (c) Jörn Walter. All rights reserved.` und `Web: https://www.der-windows-papst.de`.
2. `function Test-Admin` (WindowsPrincipal/IsInRole), oft Alias `Test-IsAdmin`.
3. Ohne Adminrechte: Neustart über `ProcessStartInfo` mit `Verb = "runas"` und
   `-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "$PSCommandPath"`.
4. `Add-Type -AssemblyName System.Windows.Forms, System.Drawing` (bzw. PresentationFramework für WPF).
5. Formular aufbauen, Ereignisse, `ShowDialog()`.

## Regeln bei Änderungen
- Version im Kopf erhöhen; bei Funktionsänderung `Update:`-Zeile mit Datum ergänzen.
- Datei als UTF-8 **mit BOM** und CRLF speichern.
- Texte der Oberfläche auf Deutsch.
- Neues Tool: `README.md` um Name + Blog-Link ergänzen.
- Ziel: Windows PowerShell 5.1 und PowerShell 7 (Launcher bevorzugt `pwsh`).
- Keine Tests/CI vorhanden; Abnahme manuell (Skill `isw-abnahmetest` für Prüflisten).

## Git
- Bisher Commits über die GitHub-Weboberfläche („Add files via upload“, „Update X.ps1“).
