# Präsentations-Vorlage (PowerPoint per COM)

Aus diesem Ordner baut ein Agent Präsentationen in einem ruhigen, sachlichen Stil: viel Weißraum, graue runde Karten, Kreise mit schwarzen Liniensymbolen, Diagramme ohne Kasten. Gebaut wird mit PowerShell direkt in einer **sichtbaren, geöffneten PowerPoint** (COM). Nichts installieren, kein python-pptx.

Diese Datei **zuerst lesen**. Danach dem Nutzer die Fragen unten stellen, bevor die erste Folie entsteht.

## 1. Zuerst fragen (alles in EINER Nachricht, mit Vorschlag)

Nicht einfach Standardwerte annehmen. Besonders **die Farben**: Der Standard ist Gelb, aber das muss nicht zum Nutzer passen.

1. **Farben** (als Hex, ohne #):
   - Akzentfarbe (Symbolkreise, Hervorhebungen, wichtigste Datenreihe). Standard: Gelb `FFD000`.
   - Dunkelfarbe (Tabellenkopf, erste Datenreihe). Standard: Anthrazit `3A4046`.
   - Kartenfarbe (graue Karten). Standard: `E5E8ED`.
   - Gibt es Firmen- oder Hochschulfarben? Dann diese vorschlagen.
2. **Schrift.** Standard Bahnschrift (sonst Segoe UI). Soll eine andere installierte Schrift verwendet werden?
3. **Logo oder Titelbild?** Optional. Fußzeilen-Logo (`-Logo`), Titelseiten-Logo (`-LogoTitel`) und Titelbild (`-Titelbild`). Ohne Angabe: neutrales Dreiecksmuster, kein Logo.
4. **Publikum und Zweck.** Wer sieht die Folien? Vortrag, Gesprächsgrundlage oder Verteidigung? Meist sieht das Publikum die Folien selbst, dann steht darauf nichts, was an den Vortragenden gerichtet ist.
5. **Notizen?** Standard: keine Sprechernotizen. Nur wenn gewünscht (Format siehe Abschnitt 4).
6. **Datum, Fußzeilentext, Sprache.** Standard Deutsch, Zahlen deutsch formatiert (7,3 TB, 2.700 €).
7. **Quellen.** Woher kommen Zahlen und Aussagen? Nur belegte Zahlen verwenden, nichts erfinden, Vorläufiges als vorläufig kennzeichnen.

Die Antworten gelten für diese Präsentation. Als dauerhafte Vorliebe nur speichern, wenn der Nutzer es ausdrücklich sagt.

## 2. Ablauf

1. Inhalte aus den Unterlagen sammeln.
2. `beispiel.ps1` als Muster nehmen, ein eigenes Skript im Scratchpad schreiben, Inhalte einsetzen.
3. PowerPoint **sichtbar** öffnen und über COM bauen. Der Nutzer will zusehen.
4. Jede Folie als PNG exportieren (`Fertig`) und **ansehen**: Überläufe, Überlappungen, abgeschnittene Bilder, leere Flächen. Korrigieren, neu bauen.
5. Präsentation offen lassen, Speicherort nennen. Nicht committen, außer der Nutzer sagt es.

```powershell
. ([ScriptBlock]::Create((Get-Content "$env:USERPROFILE\PowerPoint-Vorlage\baukasten.ps1" -Raw -Encoding UTF8)))
Start-Deck -Ziel "C:\...\Name.pptx" -Datum "01.01.2027" -Fusszeile "" -FarbeAkzent "FFD000" -FarbeDunkel "3A4046" -FarbeKarte "E5E8ED"
$null = Titelfolie "Titel`rzweite Zeile" "ART DER ARBEIT" "Studiengang ...`rHochschule ...`rVon ..."
$s = Folie "Überschrift" "Leitsatz" "Übertitel"
Saeulen $s 43 112 430 340 "Güte (%)" @("A","B") @(@("Rate",$DUNKEL,@(20,27)), @("Güte",$MITTEL,@(24,29)), @("Maß",$GELB,@(22,28),"fett"))
Quelle $s "Quelle: Eigene Darstellung."
Fertig "C:\...\png"
```

Das eigene Skript genauso ausführen: `& ([ScriptBlock]::Create((Get-Content <datei> -Raw -Encoding UTF8)))`. Komplettes Beispiel: `beispiel.ps1`, Ergebnis in `beispiele/`. Wurde der Ordner nicht nach `%USERPROFILE%\PowerPoint-Vorlage` geklont, vorher `$VORLAGE` auf den Ordner setzen.

## 3. Regeln aus der Praxis (der Nutzer hat sie so entschieden)

**Gestaltung**
- **Keine Fazit-, Ergebnis- oder Kernaussage-Balken** am Folienende. Sie sind fast nie sinnvoll. `Banner` und `Empfehlung` existieren, aber nur auf ausdrücklichen Wunsch verwenden. Die Aussage steht im Titel oder Leitsatz.
- **Diagramme ohne Kasten.** Fetter Diagrammtitel links oben, Säulen direkt nebeneinander, dünne Grundlinie, keine Achsen und kein Gitter, Werte über den Säulen, die Hauptkennzahl fett, **Legende zentriert unter dem Diagramm**. `Saeulen` und `Balken` machen das.
- **Achsen nie abschneiden.** Säulen beginnen bei 0. Ist der Unterschied nahe 100 % schwer zu sehen, lieber zusätzlich eine Folie mit dem Fehler (100 − Wert) zeigen als Balken kürzen.
- Wenn die genaue Lage von Datenpunkten zählt (Rohdaten auf einer Linie), eigene Formen statt Diagramm-Marker zeichnen. Marker verrutschen je nach Rendering.
- **Übertitel und Titel haben auf jeder Folie dieselbe Höhe** (Übertitel 14 pt grau bei y 20, Titel bei y 49). Das Wort „Backup“ steht im Übertitel.
- Backup-Folien zeigen Details **schematisch oder als Grafik**, nicht als reine Tabelle. Eine Backup-Übersicht mit Karten verlinkt jede Backup-Folie, jede Backup-Folie hat einen Link zurück zur Übersicht.
- **Symbole müssen zum Inhalt passen** (Uhr = Laufzeit, Trichter = Filter, Waage = Abwägung, Lupe = Suchen, Warndreieck = Einschränkung). Kein Füllsymbol. Fehlt eines, in `symbole/symbole_erzeugen.py` neu zeichnen. Keine zufälligen Punkte oder Zierformen.
- Quellen als **kleine Fußnoten** (`Quelle`), mit Seitenzahl, wenn es ein Zitat ist.
- Jede Abkürzung auf der Folie einmal erklären. Folien sachlich, kurze Sätze, keine Floskeln, nichts, das nach Textgenerator klingt.
- Farbbedeutung beachten: Rot nur für Fehler oder wenn die Daten so heißen, Gelb/Orange für Warnung, Grün für gut. Neutrale Zustände nie in Warnfarbe.
- Folien dürfen informationsreich sein. Ergebnisse als Diagramm oder Tabelle zeigen, nicht als Textkarte. Vorgehen und Versuche zeigen: was ausprobiert, was herauskam, was entschieden wurde und warum.
- Nichts an den Vortragenden Gerichtetes auf Folien („Spickzettel“, „Falls er fragt“, „Merksatz“).
- Vertrauliche absolute Zahlen (Gesamtkosten, Kapazitäten) nicht ohne Freigabe auf Folien. Sätze pro Einheit sind meist unkritisch.

**Arbeitsweise an bestehenden Präsentationen**
- Bestehende, abgenommene Folien **nur punktuell ändern**. Nichts neu bauen, was der Nutzer schon gesehen hat.
- **Live in der geöffneten Präsentation** ändern. Vorher eine Sicherung mit `SaveCopyAs` ins Scratchpad, nach der Änderung rendern und ansehen, dann `Save()`.
- **Nie blind per Index löschen.** Vorher Titel und Folienzahl prüfen. Bei OneDrive/SharePoint kann die Datei auf einen älteren Stand zurückspringen. Nach jedem Schritt kontrollieren, ob die Änderung noch da ist.
- Eine gelöschte Folie holt `Slides.InsertFromFile(pfad, nach, von, bis)` aus einer Sicherung zurück.
- PowerPoint nie beenden. Nur selbst geöffnete Präsentationen schließen.

## 4. Notizen (nur auf Wunsch)

Notizen sind ein Spicker, kein Sprechtext: Was auf der Folie steht, nicht wiederholen. Standardabkürzungen und auf der Folie erklärte Abkürzungen nicht in die Notizen. Inhalt: Zusammenfassung der Quellen (welche Seite, wofür der Beleg) und mögliche Rückfragen mit Antworten. Format: fette Überschriften, Aufzählungspunkte, 11 pt. Keine Einstiegs- oder Sprechvorschläge. `Notiz $s "Text"` setzt die Notizen.

## 5. Maße und Design-System (Punkt, Folie 960 × 540, 16:9)

| Element | Maße und Schrift |
|---|---|
| Rand links/rechts | x = 43 bis 922 (Breite 879) |
| Übertitel (optional) | x 43, y 20, 14 pt grau |
| Titel | x 43, y 49, 28 pt fett (Kopfschrift) |
| Leitsatz (optional) | y 88, 17 pt |
| Inhaltsbereich | y 112 bis 480 (ohne Leitsatz ab 134) |
| Quelle | Strich y 486, Text y 490, 9 pt grau |
| Fußzeile | y 516, 10 pt grau: Seitenzahl x 43, Datum x 78, Text x 170, Logo x 831 (y 514, Breite 91) |
| Karten | Kartenfarbe, Eckenradius ca. 12, Abstand 14 |
| Symbolkreis | 34 (Karte), 48 (Spalten), 56 (Agenda/Kennzahlen); Symbol 66 % des Kreises |
| Titelfolie | Titel 24 pt fett bei 43/43, Strich 57 × 6 bei y 141, Art 14 pt fett y 176, Angaben 14 pt y 206, Datum y 480, Muster rechts |
| Tabelle | Kopf in Dunkelfarbe/weiß fett, Zeilen abwechselnd Karte/weiß, Kernzeile in aufgehelltem Akzent, 12–13 pt |
| Diagramm | kein Hintergrund, Titel 14 pt fett, Werte 12 pt, Legende 12 pt unten |

Farben im Skript (Namen bleiben fest, Werte kommen aus `Start-Deck`):

| Variable | Standard | Verwendung |
|---|---|---|
| `$GELB` | FFD000 | **Akzent** (heißt historisch so, auch wenn der Akzent anders ist) |
| `$DUNKEL` | 3A4046 | Tabellenkopf, erste Datenreihe |
| `$GRAU` | E5E8ED | Karten |
| `$MITTEL` | 888E94 | Beschriftung, zweite Datenreihe |
| `$HELL` | BDC4CA | Linien, Hilfsfarbe |
| `$MARKE` | aus Akzent | Tabellen-Hervorhebung |
| `$ROT` | C8372D | nur wenn die Daten „Rot“ heißen |

Datenreihen: zuerst Akzent gegen Dunkel oder Mittelgrau.

## 6. Folientypen und Funktionen (`baukasten.ps1`)

| Typ | Funktion |
|---|---|
| Titel | `Titelfolie` |
| Agenda mit Nummern, bis 8 | `Agenda` |
| Kennzahlen 2 × 2 | `Kennzahlen` |
| Karten mit Symbol links | `Karte` |
| Karten nebeneinander, Symbol oben | `Spalten` |
| Prozesskette mit Pfeilen | `Prozess` |
| Tabelle | `Tabelle` |
| Säulen / liegende Balken (ohne Kasten, mit Legende unten) | `Saeulen`, `Balken`, `Legende` |
| Bild mit Unterschrift | `Bild`, `Unter` |
| Fußnote / Notizen | `Quelle`, `Notiz` |
| Kernaussage-Balken (nur auf Wunsch) | `Banner`, `Empfehlung` |
| Bausteine | `Folie`, `Box`, `Txt`, `Sym`, `Nummer` |

Gliederung für große Vorträge: Titel, Agenda, Motivation (Kennzahlen), Zielsetzung und Forschungsfrage, Ausgangslage (Prozess), Anforderungen, Verfahren, Methodik, Ergebnisse (mehrere Diagramme), Grenzen, Empfehlung, Ausblick, Backup.

## 7. Fallstricke mit COM und PowerShell (alle schon passiert)

- **InvalidCast beim Setzen von Eigenschaften:** Der COM-Binder merkt sich Typen je Aufrufstelle. Zahlen-Parameter in eigenen Funktionen immer typisieren (`[single]`, `[int]`, `[string]`). Positionen und Größen als `[single]`.
- **PowerShell-Namen sind nicht case-sensitiv.** `$Dunkel` und `$DUNKEL` sind dieselbe Variable und kollidieren (so wurde aus „Türen“ einmal „TÜren“, und ein Parameter `-Dunkel` ließ sich nicht binden). Parameter und Variablen eindeutig benennen.
- **Umlaute:** Skripte mit `Get-Content -Raw -Encoding UTF8` laden, nicht direkt starten. Typografische Apostrophe nie in einfachen Quotes verwenden.
- **Alias-Kollisionen:** Hilfsfunktionen nicht wie eingebaute Aliase nennen (`Mv`, `rd`, `sc` …).
- **Texte kürzen:** `Characters(1, Länge-1)` lässt das letzte Zeichen stehen. In Arrays `'a'+[char]+'b'` klammern.
- **OneDrive:** `Presentation.FullName` ist eine https-URL. Offene Dateien über `.Name` erkennen, sonst schlägt `SaveAs` mit E_FAIL fehl. Nach `SaveCopyAs` die Kopie anhängen, nicht die gesperrte Originaldatei.
- **Offene Präsentationen finden:** `foreach($x in $app.Presentations){ if($x.Name -like 'Teil*'){ $p=$x } }`. Daneben ist oft eine zweite Datei offen, nicht verwechseln.
- **RPC_E_CALL_REJECTED / hängt:** PowerPoint ist beschäftigt. Kurz warten und neu starten.
- **Dateipfade in der Datei:** Bei jedem Bild `AlternativeText` setzen (macht `Bild`/`Sym`), sonst steht der Pfad in der Präsentation.
- **Dokumentdaten:** `Fertig` entfernt Autor und Firma. Zur Kontrolle die pptx als Zip öffnen und nach Namen suchen.
- **Linienformat kopieren:** `PickUp()` / `Apply()`. **Hyperlink auf Folie:** `ActionSettings(1).Hyperlink.SubAddress = "SlideID,Index,Titel"`. **Notizfeld:** Shape mit `Type -eq 14` und `PlaceholderFormat.Type -eq 2`.
- **Freiform bearbeiten:** `Nodes.SetPosition(i, x, y)`.

## 8. Inhalt dieses Ordners

| Pfad | Inhalt |
|---|---|
| `baukasten.ps1` | alle Funktionen |
| `beispiel.ps1` | jeder Folientyp einmal mit Platzhaltern |
| `beispiele/` | gebautes Beispiel (`Beispiel.pptx`) und Folienbilder |
| `symbole/` | 44 SVG-Symbole und `symbole_erzeugen.py` (Generator) |
