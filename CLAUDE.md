# Memory – PS (PowerShell-Toolsammlung)

## Ich
Jörn Walter, IT-Service Walter. Blog: der-windows-papst.de, Tools: isw-adtools.de.
Dieses Repo (`ndsedv/ps`) sammelt meine frei veröffentlichten PowerShell-GUI-Tools; zu jedem Tool gibt es einen Blogartikel (Links in `README.md`).

## Repo auf einen Blick
- Ein Tool = eine `.ps1`-Datei im Wurzelordner, Dateiname = Toolname (mit Leerzeichen).
- `PowerShell Script Launcher .bat` listet alle `.ps1` im Ordner und startet sie (`pwsh`, sonst `powershell`, `-NoProfile -ExecutionPolicy Bypass`).
- `README.md`: je Tool Name + Link zum Blogartikel. Neues Tool → README-Eintrag ergänzen.
- Kein Build, keine Tests, keine Module – Prüfung erfolgt manuell in Jörns Test-VM.
→ Tool-Katalog: `memory/projects/tool-katalog.md`

## Konventionen (Kurzfassung)
| Thema | Regel |
|-------|-------|
| Kopf | Comment-Based Help: `.SYNOPSIS`, `.DESCRIPTION`, `.NOTES` (Version, Author, Creation Date, ggf. Update) |
| Adminrechte | `Test-Admin` → Neustart per `runas`, meist `-WindowStyle Hidden` |
| Oberfläche | Windows Forms (`System.Windows.Forms`/`System.Drawing`), teils WPF |
| Sprache | Oberfläche und Kommentare Deutsch, läuft auch auf englischem Windows |
| Kodierung | UTF-8 mit BOM, CRLF (Windows PowerShell 5.1 liest UTF-8 ohne BOM falsch) |
| Version | Bei jeder Änderung `Version:` im Kopf hochziehen, ggf. auch im Fenstertitel |
→ Details: `memory/context/konventionen.md`

## Begriffe
| Begriff | Bedeutung |
|---------|-----------|
| **ISW** | IT-Service Walter (Jörns Firma) |
| **Windows-Papst** | Blog der-windows-papst.de |
| **DC** | Domain Controller |
| **SPN** | Service Principal Name |
| **AdminCount** | AD-Attribut geschützter Konten (SDProp/AdminSDHolder) |
| **Test-VM** | Jörns Windows-VM, in der Änderungen abgenommen werden |
→ Volles Glossar: `memory/glossary.md`

## Offene Punkte
- `SPN Manager.ps1` ist seit Commit d86ac1e leer (152 Zeilen gelöscht) – Absicht klären, Stand in f3bd4c1 wiederherstellbar.
- `Set RDP-Window-Size.ps1` ist ANSI/ISO-8859 statt UTF-8 mit BOM.
- Mehrere Dateien ohne BOM (siehe Katalog) – Umlaute unter PowerShell 5.1 prüfen.

## Präferenzen
- **Immer auf Deutsch antworten** – Chat, Rückfragen, Commit-Texte, Dokumentation. Bevorzugte Programmiersprache allgemein C#.
- Für C#/WPF-Tools gelten die ISW-Skills (`isw-adtools-standards` u. a.); dieses Repo ist reines PowerShell.
- Nur grün geprüften Code zurückgeben; neuere Änderungen von Jörn nie überschreiben.
