---
name: praesentation
description: Baut PowerPoint-Präsentationen (Folien, Diagramme, Tabellen, Agenda, Backup-Folien) per PowerShell/COM mit dem Baukasten aus dem Ordner PowerPoint-Vorlage. Verwenden, wenn jemand eine Präsentation, Folien, ein Deck oder Slides erstellen oder in diesem Stil ändern will. Nur Windows mit installiertem PowerPoint.
---

# Präsentation bauen

Der Baukasten liegt im Ordner `PowerPoint-Vorlage` (Standard `%USERPROFILE%\PowerPoint-Vorlage`, sonst vor dem Laden `$VORLAGE` auf den Ordner setzen). Fehlt er, das Repo klonen: `gh repo clone wielandjan/powerpoint-vorlage "$env:USERPROFILE\PowerPoint-Vorlage"`.

## Vor dem ersten Bauen

1. **`CLAUDE.md` im Vorlagen-Ordner vollständig lesen.** Dort stehen Ablauf, Regeln, Maße und die COM-Fallstricke.
2. **Dem Nutzer die Fragen aus Abschnitt 1 von `CLAUDE.md` stellen**, alle in einer Nachricht und mit Vorschlag: Farben (Akzent, Dunkel, Karten; Gelb ist nur ein Vorschlag), Schrift, Logo/Titelbild, Publikum und Zweck, Notizen ja/nein, Datum und Sprache, Quellen. Erst nach den Antworten bauen.

## Kernregeln (Details in `CLAUDE.md`)

- Sichtbare PowerPoint, Aufbau über COM mit `baukasten.ps1`, Beispiel in `beispiel.ps1`.
- Keine Fazit- oder Kernaussage-Balken, außer der Nutzer will sie ausdrücklich.
- Diagramme ohne Kasten, Legende zentriert unten, Säulen bei 0 beginnen lassen.
- Übertitel und Titel auf jeder Folie gleich hoch, „Backup“ im Übertitel, Backup schematisch statt als reine Tabelle.
- Quellen als kleine Fußnoten (`Quelle`), nur belegte Zahlen, nichts erfinden.
- Jede Folie als PNG exportieren (`Fertig`) und ansehen, bevor sie als fertig gilt.
- Bestehende Folien nur punktuell und live ändern, vorher `SaveCopyAs`, nie blind per Index löschen.
