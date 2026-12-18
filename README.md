# PowerPoint-Vorlage

Ein kleiner Baukasten, mit dem ein KI-Agent (z. B. Claude Code) Präsentationen direkt in PowerPoint baut. Er steuert PowerPoint per PowerShell/COM, du siehst zu, wie die Folien entstehen. Der Stil ist ruhig und sachlich: viel Weißraum, graue runde Karten, Kreise mit Liniensymbolen, Diagramme ohne Kasten, kleine Quellenfußnoten.

![Beispielfolie](beispiele/05.png)

## Für Menschen

Voraussetzung: Windows, PowerPoint, PowerShell.

1. Ordner nach `%USERPROFILE%\PowerPoint-Vorlage` klonen (oder vor dem Laden `$VORLAGE` auf den Ordner setzen).
2. Beispiel bauen:
   ```powershell
   & ([ScriptBlock]::Create((Get-Content "$env:USERPROFILE\PowerPoint-Vorlage\beispiel.ps1" -Raw -Encoding UTF8)))
   ```
3. Das fertige Ergebnis liegt in `beispiele/` (`Beispiel.pptx` und Folienbilder).

## Für Agenten

Einem Agenten genügt: „Baue mir eine Präsentation mit der Vorlage in diesem Ordner.“ Er liest zuerst [`CLAUDE.md`](CLAUDE.md) (bzw. [`AGENTS.md`](AGENTS.md)), fragt dann nach **Farben**, Schrift, Logo, Publikum und Notizen und baut erst danach. Der Standard ist Gelb auf Anthrazit, das ist aber nur ein Vorschlag.

## Inhalt

| Pfad | Inhalt |
|---|---|
| `CLAUDE.md` | Anleitung und Regeln für Agenten (zuerst lesen) |
| `AGENTS.md` | Kurzhinweis auf `CLAUDE.md` |
| `baukasten.ps1` | Funktionen für Folientypen, Diagramme, Tabellen, Fußnoten |
| `beispiel.ps1` | Jeder Folientyp einmal mit Platzhaltern |
| `beispiele/` | Gebautes Beispiel und Folienbilder |
| `symbole/` | 44 Liniensymbole (SVG) und der Python-Generator dazu |

Farben ändern: `Start-Deck -FarbeAkzent "FFD000" -FarbeDunkel "3A4046" -FarbeKarte "E5E8ED"` (Hex ohne `#`).

## Lizenz

MIT, siehe [LICENSE](LICENSE).
