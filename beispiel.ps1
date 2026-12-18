# Beispiel mit Platzhaltern: jeder Folientyp einmal. Für eine neue Präsentation kopieren und Inhalte ersetzen.
# Ausführen (PowerShell):
#   & ([ScriptBlock]::Create((Get-Content "$env:USERPROFILE\PowerPoint-Vorlage\beispiel.ps1" -Raw -Encoding UTF8)))
. ([ScriptBlock]::Create((Get-Content "$env:USERPROFILE\PowerPoint-Vorlage\baukasten.ps1" -Raw -Encoding UTF8)))
$name = "Beispiel"
# Farben und Schrift vorher mit dem Nutzer klären (siehe CLAUDE.md), dann hier setzen:
Start-Deck -Ziel "$VORLAGE\beispiele\$name.pptx" -Datum "01.01.2027" -FarbeAkzent "FFD000" -FarbeDunkel "3A4046" -FarbeKarte "E5E8ED"

$null = Titelfolie "Titel der Arbeit`rüber zwei bis drei Zeilen" "ART DER ARBEIT" "des Studiengangs Beispielstudiengang`ran der Beispiel-Hochschule`r`rVon Vorname Nachname, Matrikelnummer, Kurs"

$null = Agenda @(@("Ausgangslage","lupe"), @("Zielsetzung","ziel"), @("Vorgehen","zahnrad"), @("Versuche","netz"),
                 @("Ergebnisse","diagramm"), @("Grenzen","schloss"), @("Fazit","pokal"), @("Ausblick","kompass"))

$s = Folie "Kennzahlen" "Leitsatz: die wichtigste Aussage der Folie in einem Satz"
Kennzahlen $s @(@("datenbank","≈ 7,3 TB","Was die Zahl bedeutet, mit Bezug und Zeitraum"), @("diagramm","≈ 90 %","Anteil wovon, gemessen wie"),
                @("euro","2.700 €","Kosten je Einheit"), @("regel","Zielkonflikt","Ersparnis gegen Güte"))
Quelle $s "Quelle: Eigene Erhebung, Zeitraum und Stichprobe nennen."

$s = Folie "Vorgehen als Prozesskette" "Jeder Schritt mit Symbol, Inhalt und Begründung" "Kapitel 3 Methodik"
Prozess $s @(@("video","Eingabe","Was reingeht, Menge, Format","Warum diese Quelle"), @("crop","Aufbereiten","Was gefiltert oder zugeschnitten wird","Warum so"),
             @("lupe","Finden","Verfahren und Parameter","Besser als die Alternative"), @("netz","Modell","Architektur, Training","Ergebnis des Vergleichs"),
             @("ziel","Messung","Metrik und Vergleichswert","Fairer Vergleich")) 112 340

$s = Folie "Versuche als Tabelle und Diagramm" "Was ausprobiert wurde und was dabei herauskam"
Tabelle $s 43 112 @(60,180,230) @(@("Nr.","Versucht","Ergebnis"), @("V1","Ansatz A","zu langsam"), @("V2","Ansatz B","kein Gewinn"), @("V3","Ansatz C","übernommen"), @("V4","Ansatz D","vorläufig")) 12 30 @(4)
Saeulen $s 527 112 395 340 "Güte je Variante (%)" @("A","B","C") @(@("Rate", $DUNKEL, @(14.1,20.3,27.0)), @("Güte", $MITTEL, @(13.9,23.8,29.4)), @("Maß", $GELB, @(14.0,22.0,28.2), "fett")) 34 "0.0"
Quelle $s "Quelle: Eigene Darstellung, eigene Messung."

$s = Folie "Laufzeiten und Bild" "Liegende Balken für Dauer oder Rangfolgen, Bilder mit Unterschrift"
Balken $s 43 112 520 270 "Laufzeit je Lauf (Stunden)" @(@("Detektion",4.0,$GELB), @("Verarbeitung",7.3,$GELB), @("Training 1",4.9,$DUNKEL), @("Training 2",6.6,$DUNKEL))
Add-Type -AssemblyName System.Drawing
$bmp = New-Object System.Drawing.Bitmap 684, 480; $g = [System.Drawing.Graphics]::FromImage($bmp); $g.Clear([System.Drawing.Color]::FromArgb(229,232,237))
$g.DrawString("Platzhalter", (New-Object System.Drawing.Font("Segoe UI", 28)), [System.Drawing.Brushes]::DimGray, 220, 200)
$g.Dispose(); $platzhalter = Join-Path $env:TEMP "platzhalter_bild.png"; $bmp.Save($platzhalter, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
Bild $s $platzhalter 580 112 342 "Beispielbild"
Unter $s 580 360 342 "Bildunterschrift: was man sieht und worauf man achten soll"

$s = Folie "Karten" "Mehrere gleichrangige Punkte mit passendem Symbol"
Karte $s 43 112 283 130 "chip" "Rechnen" "Wo gerechnet wird, womit, wie lange."
Karte $s 341 112 283 130 "ordner" "Ablage" "Wo Code, Daten und Ergebnisse liegen."
Karte $s 639 112 283 130 "werkzeug" "Werkzeuge" "Was selbst gebaut wurde."
Karte $s 43 256 283 126 "warnung" "Stolpersteine" "Was nicht ging und warum."
Karte $s 341 256 283 126 "haken" "Erledigt" "Was fertig und geprüft ist."
Karte $s 639 256 283 126 "frage" "Offen" "Was noch ungeklärt ist."

$s = Folie "Grenzen der Untersuchung"
Spalten $s @(@("gruppe","Stichprobe","Wie ausgewählt und was das bedeutet"), @("regel","Annahme","Nicht belegte Gewichtung"), @("euro","Kostenwerte","Informelle Schätzung"), @("teilen","Breite","Nur ein Teil der Klassen betrachtet"), @("globus","Übertragbarkeit","Gilt nur für diesen Fall")) 134 220

$s = Folie "Details zur Methode" "" "Backup"
Prozess $s @(@("diagramm","Eingabe","Rohdaten je Tag","Schematisch statt Tabelle"), @("trichter","Verfahren","Schritt für Schritt erklärt","Details für Nachfragen"), @("ziel","Ergebnis","Kennzahl je Tag","Backup bleibt kurz")) 134 260
Quelle $s "Quelle: Eigene Darstellung."

Fertig "$env:TEMP\ppt_vorlage_pruefung\$name"
