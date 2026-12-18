# Baukasten für Präsentationen (PowerPoint über COM). Anleitung: CLAUDE.md
# Laden (immer so, damit Umlaute stimmen):
#   . ([ScriptBlock]::Create((Get-Content "$env:USERPROFILE\PowerPoint-Vorlage\baukasten.ps1" -Raw -Encoding UTF8)))
# Alle Maße in Punkt auf 960 x 540. Alle Zahlen-Parameter sind typisiert (sonst InvalidCast im COM-Binder).

$ErrorActionPreference = "Stop"
if (-not $VORLAGE) { $global:VORLAGE = "$env:USERPROFILE\PowerPoint-Vorlage" }
function C([int]$r, [int]$g, [int]$b) { $r + 256*$g + 65536*$b }
function Hex([string]$h) { $h = $h.TrimStart('#'); C ([Convert]::ToInt32($h.Substring(0,2),16)) ([Convert]::ToInt32($h.Substring(2,2),16)) ([Convert]::ToInt32($h.Substring(4,2),16)) }
function Mischen([int]$a, [int]$b, [double]$anteil) {
  # mischt Farbe $a mit $b; $anteil = Anteil von $b (0..1)
  $r = [int]((($a -band 255) * (1-$anteil)) + (($b -band 255) * $anteil))
  $g = [int](((($a -shr 8) -band 255) * (1-$anteil)) + ((($b -shr 8) -band 255) * $anteil))
  $bl = [int](((($a -shr 16) -band 255) * (1-$anteil)) + ((($b -shr 16) -band 255) * $anteil))
  C $r $g $bl
}

# Standardfarben. Vor dem Bauen mit dem Nutzer klären (siehe CLAUDE.md) und per Start-Deck -FarbeAkzent/-FarbeDunkel/-FarbeKarte ändern.
$global:GELB    = C 255 208 0      # FFD000  Akzent: Symbolkreise, Hervorhebung (Name bleibt $GELB, auch wenn der Akzent anders ist)
$global:GRAU    = C 229 232 237    # E5E8ED  Karten
$global:FLAECHE = C 245 246 248    # F5F6F8  heller Hintergrund
$global:HELL    = C 189 196 202    # BDC4CA  Linien, Hilfsfarbe
$global:MITTEL  = C 136 142 148    # 888E94  Bildunterschriften, Fußzeile, zweite Datenreihe
$global:GRAU4   = C 107 114 120    # 6B7278
$global:DUNKEL  = C 58 64 70       # 3A4046  Tabellenkopf, erste Datenreihe, Banner
$global:SCHWARZ = 0
$global:WEISS   = C 255 255 255
$global:ROT     = C 200 55 45      # nur wenn die Daten "Rot" heißen
$global:MARKE   = C 255 236 153    # hervorgehobene Tabellenzeile (aus dem Akzent abgeleitet)

function Start-Deck {
  # Legt eine neue, sichtbare Präsentation an und speichert sie sofort unter $Ziel.
  # -FarbeAkzent/-FarbeDunkel/-FarbeKarte: Hex-Farben ohne #. -Logo: Bild für die Fußzeile (rechts unten). -LogoTitel + -Titelbild: Bild-Titelseite
  # statt Dreiecksmuster. -SchriftText/-SchriftKopf: installierte Schriften (Standard Bahnschrift, sonst Segoe UI).
  param([Parameter(Mandatory)][string]$Ziel, [string]$Fusszeile = "", [string]$Datum = (Get-Date -Format "dd.MM.yyyy"),
        [string]$FarbeAkzent = "FFD000", [string]$FarbeDunkel = "3A4046", [string]$FarbeKarte = "E5E8ED",
        [string]$Logo = "", [string]$LogoTitel = "", [string]$Titelbild = "", [string]$SchriftText = "", [string]$SchriftKopf = "")
  Add-Type -AssemblyName System.Drawing
  $global:GELB = Hex $FarbeAkzent; $global:DUNKEL = Hex $FarbeDunkel; $global:GRAU = Hex $FarbeKarte
  $global:MARKE = Mischen $GELB $WEISS 0.6
  $schriften = (New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object Name
  $standard = "Bahnschrift"; if ($schriften -notcontains $standard) { $standard = "Segoe UI" }
  $text = $standard; $kopf = $standard
  if ($SchriftText -and ($schriften -contains $SchriftText)) { $text = $SchriftText }
  if ($SchriftKopf -and ($schriften -contains $SchriftKopf)) { $kopf = $SchriftKopf }
  $pp = New-Object -ComObject PowerPoint.Application
  $pp.Visible = -1
  # nur eine frühere Fassung DIESER Datei schließen (FullName ist bei OneDrive eine https-URL, deshalb über den Namen)
  $name = Split-Path $Ziel -Leaf
  foreach ($o in @($pp.Presentations)) { if ($o.Name -eq $name) { $o.Saved = -1; $o.Close() } }
  $p = $pp.Presentations.Add(-1)
  $p.PageSetup.SlideWidth = 960; $p.PageSetup.SlideHeight = 540
  $th = $p.SlideMaster.Theme
  $th.ThemeFontScheme.MajorFont.Item(1).Name = $kopf; $th.ThemeFontScheme.MinorFont.Item(1).Name = $text
  $farben = @($SCHWARZ, $WEISS, $DUNKEL, $GELB, $GRAU, $HELL, $MITTEL, $GRAU4, (C 81 88 93), $DUNKEL)
  for ($i = 1; $i -le 10; $i++) { $th.ThemeColorScheme.Colors($i).RGB = [int]$farben[$i-1] }
  New-Item -ItemType Directory -Force (Split-Path $Ziel) | Out-Null
  $p.SaveAs($Ziel, 24)
  $global:D = @{ p = $p; ziel = $Ziel; text = $text; kopf = $kopf; fuss = $Fusszeile; datum = $Datum; logo = $Logo; logotitel = $LogoTitel; titelbild = $Titelbild }
}

# ---------- Grundformen ----------
function Txt($s, [single]$x, [single]$y, [single]$w, [single]$h, [string]$text, [single]$size = 12, [int]$col = 0, [int]$bold = 0, [int]$align = 1, [string]$font = "") {
  $b = $s.Shapes.AddTextbox(1, $x, $y, $w, $h)
  $f = $b.TextFrame; $f.WordWrap = -1; $f.AutoSize = 0
  $f.MarginLeft = 0; $f.MarginRight = 0; $f.MarginTop = 0; $f.MarginBottom = 0
  if (-not $font) { $font = [string]$D.text }
  $r = $f.TextRange; $r.Text = $text; $r.Font.Name = $font; $r.Font.Size = $size; $r.Font.Color.RGB = $col; $r.Font.Bold = $bold
  $r.ParagraphFormat.Alignment = $align
  $b.Height = $h
  $b
}
function Box($s, [single]$x, [single]$y, [single]$w, [single]$h, [int]$fill, [int]$rund = 1) {
  $form = 1; if ($rund) { $form = 5 }
  $b = $s.Shapes.AddShape($form, $x, $y, $w, $h)
  $b.Line.Visible = 0; $b.Fill.ForeColor.RGB = $fill; $b.Shadow.Visible = 0
  if ($rund) { $b.Adjustments.Item(1) = [single][Math]::Min(0.5, 12 / [Math]::Min($w, $h)) }
  $b
}
function Nummer($s, [single]$x, [single]$y, [single]$d, [string]$text, [int]$fill = 0, [int]$col = 16777215) {
  # schwarzer Kreis mit weißer Nummer (Agenda, Schritte, Kriterien)
  $b = $s.Shapes.AddShape(9, $x, $y, $d, $d); $b.Line.Visible = 0; $b.Fill.ForeColor.RGB = $fill; $b.Shadow.Visible = 0
  $f = $b.TextFrame; $f.MarginLeft = 0; $f.MarginRight = 0; $f.MarginTop = 0; $f.MarginBottom = 0; $f.WordWrap = 0
  $r = $f.TextRange; $r.Text = $text; $r.Font.Name = [string]$D.text; $r.Font.Size = [single]($d * 0.5); $r.Font.Bold = -1; $r.Font.Color.RGB = $col
  $r.ParagraphFormat.Alignment = 2
}
function Sym($s, [single]$x, [single]$y, [single]$d, [string]$name, [int]$fill = $GELB) {
  # Kreis in der Akzentfarbe mit schwarzem Linien-Symbol; $name = Datei in symbole\ ohne .svg, oder voller Pfad
  $o = $s.Shapes.AddShape(9, $x, $y, $d, $d); $o.Line.Visible = 0; $o.Fill.ForeColor.RGB = $fill; $o.Shadow.Visible = 0
  $datei = $name; if (-not (Test-Path $datei)) { $datei = "$VORLAGE\symbole\$name.svg" }
  if (-not (Test-Path $datei)) { throw "Symbol fehlt: $name (symbole\symbole_erzeugen.py ergänzen)" }
  $q = [single]($d * 0.66)
  $b = $s.Shapes.AddPicture($datei, 0, -1, [single]($x + ($d-$q)/2), [single]($y + ($d-$q)/2), $q, $q)
  $n = [IO.Path]::GetFileNameWithoutExtension($datei)
  $b.AlternativeText = "Symbol $n"; $b.Name = "Symbol_$($n)_$($s.Shapes.Count)"
}
function Bild($s, [string]$datei, [single]$x, [single]$y, [single]$w, [string]$alt = "Abbildung", [single]$maxh = 0) {
  # AlternativeText immer setzen, sonst speichert PowerPoint den Dateipfad in der Präsentation
  $b = $s.Shapes.AddPicture($datei, 0, -1, $x, $y)
  $b.LockAspectRatio = -1; $b.Width = $w
  if ($maxh -gt 0 -and $b.Height -gt $maxh) { $b.Height = $maxh; $b.Left = [single]($x + ($w - $b.Width)/2) }
  $b.AlternativeText = $alt; $b.Name = "$alt $($s.Shapes.Count)"
}
function Unter($s, [single]$x, [single]$y, [single]$w, [string]$text) { $null = Txt $s $x $y $w 28 $text 10 $MITTEL }
function Quelle($s, [string]$text) {
  # kleine Fußnote mit kurzem Strich darüber (y 486), über der Fußzeile. Jede Zahl und jedes Zitat gehört hier belegt.
  $l = $s.Shapes.AddLine(43, 486, 100, 486); $l.Line.ForeColor.RGB = [int]$MITTEL; $l.Line.Weight = 0.5; $l.Name = "Quelle Strich"
  $b = Txt $s 43 490 879 22 $text 9 $MITTEL; $b.Name = "Quelle"
}
function Notiz($s, [string]$text) {
  # Notizseite beschreiben (nur auf Wunsch; sonst keine Notizen). 11 pt.
  foreach ($sh in $s.NotesPage.Shapes) {
    if ($sh.Type -eq 14 -and $sh.PlaceholderFormat.Type -eq 2) { $sh.TextFrame.TextRange.Text = $text; $sh.TextFrame.TextRange.Font.Size = 11 }
  }
}

# ---------- Folien ----------
function Titelfolie([string]$titel, [string]$art, [string]$zeilen) {
  # $titel mit `r umbrechen (max. 3 Zeilen), $art in Großbuchstaben, $zeilen = Studiengang, Hochschule, Name ...
  $s = $D.p.Slides.Add($D.p.Slides.Count + 1, 12)
  if ($D.titelbild) {
    $b = $s.Shapes.AddPicture($D.titelbild, 0, -1, 300, 0, 660, 540)
    $b.PictureFormat.Brightness = [single]0.72; $b.AlternativeText = "Muster"; $b.Name = "Muster"
    if ($D.logotitel) { $null = Box $s 699 440 232 52 $WEISS 0; Bild $s $D.logotitel 699 453 217 "Logo" }
  } else {
    for ($zeile = 0; $zeile -lt 19; $zeile++) {
      $start = 12 - [Math]::Min(12, 4 + ($zeile % 5) * 2)
      for ($sp = $start; $sp -lt 12; $sp++) {
        $farbe = $HELL; if ((($sp + $zeile) % 4) -eq 0) { $farbe = $GELB }
        $q = $s.Shapes.AddShape(8, [single](645 + $sp*25), [single](24 + $zeile*26), 7, 7); $q.Line.Visible = 0; $q.Fill.ForeColor.RGB = [int]$farbe
      }
    }
  }
  $null = Txt $s 43 43 560 94 $titel 24 $SCHWARZ -1 1 $D.kopf
  $null = Box $s 43 141 57 6 $SCHWARZ 0
  $null = Txt $s 43 176 560 18 $art 14 $SCHWARZ -1
  $null = Txt $s 43 206 560 220 $zeilen 14
  $null = Txt $s 43 480 220 20 $D.datum 14
  $s
}
function Folie([string]$titel, [string]$lead = "", [string]$label = "") {
  # Inhaltsfolie. $label = Übertitel in Grau über dem Titel (Fragenummer, Kapitel oder "Backup"), Titel immer bei y 49.
  # Optional Leitsatz (43/88). Inhalt zwischen y=112 und y=480, Quelle bei y 486, Fußzeile bei y 516.
  $s = $D.p.Slides.Add($D.p.Slides.Count + 1, 12)
  if ($label) { $null = Txt $s 43 20 879 25 $label 14 $MITTEL }
  $null = Txt $s 43 49 879 34 $titel 28 $SCHWARZ -1 1 $D.kopf
  if ($lead) { $null = Txt $s 43 88 879 24 $lead 17 }
  $null = Txt $s 43 516 30 12 ([string]$D.p.Slides.Count) 10 $MITTEL
  $null = Txt $s 78 516 80 12 $D.datum 10 $MITTEL
  if ($D.fuss) { $null = Txt $s 170 516 600 12 $D.fuss 10 $MITTEL }
  if ($D.logo) { Bild $s $D.logo 831 514 91 "Logo" }
  $s
}
function Agenda($punkte) {
  # $punkte = @( @("Text","symbol"), ... ) bis 8 Stück, 4 je Zeile
  $s = Folie "Agenda"
  for ($i = 0; $i -lt $punkte.Count; $i++) {
    $x = 43 + ($i % 4) * 223.7; $y = 134 + [Math]::Floor($i / 4) * 173
    $null = Box $s $x $y 208 142 $GRAU
    Nummer $s ($x+10) ($y+10) 28 ([string]($i+1))
    Sym $s ($x+76) ($y+25) 56 $punkte[$i][1]
    $null = Txt $s ($x+8) ($y+89) 192 40 $punkte[$i][0] 15 $SCHWARZ -1 2
  }
  $s
}

# ---------- Bausteine ----------
function Karte($s, [single]$x, [single]$y, [single]$w, [single]$h, [string]$sym, [string]$titel, [string]$text, [single]$size = 12) {
  # Karte mit Symbol links oben, Titel daneben, Fließtext darunter
  $null = Box $s $x $y $w $h $GRAU
  Sym $s ($x+10) ($y+10) 34 $sym
  $null = Txt $s ($x+52) ($y+19) ($w-58) 18 $titel 14 $SCHWARZ -1
  $null = Txt $s ($x+12) ($y+52) ($w-22) ($h-58) $text $size
}
function Spalten($s, $karten, [single]$y = 112, [single]$h = 250) {
  # 2 bis 5 Karten nebeneinander, Symbol zentriert oben. $karten = @( @("symbol","Titel","Text"), ... )
  $n = $karten.Count; $luecke = 14; $w = (879 - ($n-1)*$luecke) / $n
  for ($i = 0; $i -lt $n; $i++) {
    $x = 43 + $i*($w+$luecke)
    $null = Box $s $x $y $w $h $GRAU
    Sym $s ($x + $w/2 - 24) ($y+14) 48 $karten[$i][0]
    $null = Txt $s ($x+8) ($y+74) ($w-16) 36 $karten[$i][1] 14 $SCHWARZ -1 2
    $null = Txt $s ($x+12) ($y+112) ($w-24) ($h-118) $karten[$i][2] 12 $SCHWARZ 0 2
  }
}
function Kennzahlen($s, $werte, [single]$y = 112, [single]$h = 135) {
  # 2 x 2 große Zahlen. $werte = @( @("symbol","7,3 TB","Beschreibung"), ... ) 2 bis 4 Stück
  for ($i = 0; $i -lt $werte.Count; $i++) {
    $x = 43 + ($i % 2) * 447; $yy = $y + [Math]::Floor($i / 2) * ($h + 14)
    $null = Box $s $x $yy 432 $h $GRAU
    Sym $s ($x+22) ($yy+16) 56 $werte[$i][0]
    $null = Txt $s ($x+96) ($yy+30) 320 32 $werte[$i][1] 26 $SCHWARZ -1
    $null = Txt $s ($x+26) ($yy+86) 392 ($h-92) $werte[$i][2] 14
  }
}
function Prozess($s, $schritte, [single]$y = 112, [single]$h = 250) {
  # Prozesskette. $schritte = @( @("symbol","Titel","Text","Warum (optional)"), ... ) 3 bis 7 Stück
  $n = $schritte.Count; $w = (879 - ($n-1)*14) / $n
  for ($i = 0; $i -lt $n; $i++) {
    $x = 43 + $i*($w+14); $z = $schritte[$i]
    $null = Box $s $x $y $w $h $GRAU
    Nummer $s ($x+7) ($y+7) 18 ([string]($i+1))
    Sym $s ($x + $w/2 - 20) ($y+12) 40 $z[0]
    $null = Txt $s ($x+5) ($y+58) ($w-10) 32 $z[1] 12 $SCHWARZ -1 2
    $null = Txt $s ($x+8) ($y+94) ($w-14) 90 $z[2] 11
    if ($z.Count -gt 3 -and $z[3]) {
      $null = Txt $s ($x+8) ($y+$h-98) ($w-14) 13 "Warum" 10 $MITTEL -1
      $null = Txt $s ($x+8) ($y+$h-82) ($w-14) 80 $z[3] 10.5 $DUNKEL
    }
    if ($i -lt $n-1) { $a = Box $s ($x+$w+1) ($y+26) 12 11 $DUNKEL 0; $a.AutoShapeType = 33 }
  }
}
function Tabelle($s, [single]$x, [single]$y, $breiten, $zeilen, [single]$size = 12, [single]$zh = 26, $markiert = @()) {
  # erste Zeile = Kopf; $markiert = Zeilennummern (1-basiert, inkl. Kopf), die in der Akzentfarbe hinterlegt werden
  $n = $zeilen.Count; $m = $breiten.Count
  $w = [single](($breiten | Measure-Object -Sum).Sum)
  $t = $s.Shapes.AddTable($n, $m, $x, $y, $w, [single]($n*$zh)).Table
  $t.ApplyStyle("{2D5ABB26-0587-4C30-8999-92F81FD0307C}")
  for ($j = 1; $j -le $m; $j++) { $t.Columns.Item($j).Width = [single]$breiten[$j-1] }
  for ($i = 1; $i -le $n; $i++) {
    for ($j = 1; $j -le $m; $j++) {
      $c = $t.Cell($i, $j); $f = $c.Shape.TextFrame
      $f.MarginTop = 2; $f.MarginBottom = 2; $f.MarginLeft = 6; $f.MarginRight = 4; $f.VerticalAnchor = 3
      $r = $f.TextRange; $r.Text = [string]$zeilen[$i-1][$j-1]; $r.Font.Name = [string]$D.text; $r.Font.Size = $size
      $c.Shape.Fill.Visible = -1; $c.Shape.Fill.Solid()
      if ($i -eq 1) { $c.Shape.Fill.ForeColor.RGB = [int]$DUNKEL; $r.Font.Color.RGB = [int]$WEISS; $r.Font.Bold = -1 }
      else {
        $farbe = $WEISS; if ($i % 2 -eq 0) { $farbe = $GRAU }
        if ($markiert -contains $i) { $farbe = $MARKE; $r.Font.Bold = -1 }
        $r.Font.Color.RGB = 0; $c.Shape.Fill.ForeColor.RGB = [int]$farbe
      }
    }
    $t.Rows.Item($i).Height = $zh
  }
}
function Zahl([double]$v, [string]$fmt = "0") { $v.ToString($fmt, [Globalization.CultureInfo]::GetCultureInfo("de-DE")) }
function Legende($s, [single]$x, [single]$w, [single]$y, $eintraege) {
  # Legende unter einem Diagramm, mittig in [x, x+w]. $eintraege = @( @("Name", $FARBE), ... )
  $gesamt = 0; foreach ($e in $eintraege) { $gesamt += 20 + 6.3 * $e[0].Length + 22 }
  $gesamt -= 22; $lx = $x + ($w - $gesamt) / 2
  foreach ($e in $eintraege) {
    $null = Box $s $lx ($y+2) 10 10 ([int]$e[1]) 0
    $null = Txt $s ($lx+16) $y 200 14 $e[0] 12 $DUNKEL
    $lx += 20 + 6.3 * $e[0].Length + 22
  }
}
function Saeulen($s, [single]$x, [single]$y, [single]$w, [single]$h, [string]$titel, $kategorien, $reihen, [double]$max = 0, [string]$fmt = "0") {
  # gruppierte Säulen OHNE Kasten: fetter Titel links oben, Säulen direkt nebeneinander, dünne Grundlinie, keine Achsen/Gitter,
  # Werte über den Säulen, Kategorien darunter, Legende ganz unten. Eine Reihe ohne Legende: @(,@("", $GELB, @(1,2)))
  # $reihen = @( @("Name", $FARBE, @(werte), "fett"), ... ); vierter Eintrag "fett" macht die Werte dieser Reihe fett (Hauptkennzahl).
  if ($max -le 0) { $max = 1.12 * (($reihen | ForEach-Object { $_[2] } | Measure-Object -Maximum).Maximum) }
  $null = Txt $s $x $y $w 20 $titel 14 $SCHWARZ -1
  $legende = @(); foreach ($r in $reihen) { if ($r[0]) { $legende += ,@($r[0], $r[1]) } }
  $unten = $y + $h - 22; if ($legende.Count -gt 0) { $unten = $y + $h - 44 }
  $hoehe = $unten - ($y + 44); $gb = $w / $kategorien.Count; $n = $reihen.Count
  $bb = [Math]::Min(40, ($gb * 0.78) / $n)
  $l = $s.Shapes.AddLine([single]$x, [single]$unten, [single]($x+$w), [single]$unten); $l.Line.ForeColor.RGB = [int]$MITTEL; $l.Line.Weight = 0.75
  for ($i = 0; $i -lt $kategorien.Count; $i++) {
    $start = $x + $i*$gb + ($gb - $n*$bb)/2
    for ($k = 0; $k -lt $n; $k++) {
      $v = [double]$reihen[$k][2][$i]; $bh = [Math]::Max(1, $hoehe * $v / $max)
      $null = Box $s ($start + $k*$bb) ($unten - $bh) $bb $bh ([int]$reihen[$k][1]) 0
      $fett = 0; if ($reihen[$k].Count -gt 3 -and $reihen[$k][3] -eq "fett") { $fett = -1 }
      $null = Txt $s ($start + $k*$bb - 8) ($unten - $bh - 16) ($bb+16) 14 (Zahl $v $fmt) 12 $SCHWARZ $fett 2
    }
    $null = Txt $s ($x + $i*$gb) ($unten+7) $gb 16 $kategorien[$i] 12 $DUNKEL 0 2
  }
  if ($legende.Count -gt 0) { Legende $s $x $w ($y + $h - 16) $legende }
}
function Balken($s, [single]$x, [single]$y, [single]$w, [single]$h, [string]$titel, $werte, [string]$fmt = "0.0", [single]$beschriftung = 200) {
  # liegende Balken ohne Kasten. $werte = @( @("Name", 4.0, $FARBE), ... )
  $null = Txt $s $x $y $w 20 $titel 14 $SCHWARZ -1
  $max = ($werte | ForEach-Object { $_[1] } | Measure-Object -Maximum).Maximum
  $je = ($h - 34) / $werte.Count; $platz = $w - $beschriftung - 70
  for ($i = 0; $i -lt $werte.Count; $i++) {
    $yy = $y + 30 + $i*$je; $bh = [Math]::Min(30, $je*0.65); $len = [Math]::Max(1, $platz * $werte[$i][1] / $max)
    $farbe = $GELB; if ($werte[$i].Count -gt 2) { $farbe = $werte[$i][2] }
    $null = Txt $s $x ($yy + $bh/2 - 7) $beschriftung 15 $werte[$i][0] 12
    $null = Box $s ($x+4+$beschriftung) $yy $len $bh ([int]$farbe) 0
    $null = Txt $s ($x+10+$beschriftung+$len) ($yy + $bh/2 - 7) 50 15 (Zahl $werte[$i][1] $fmt) 12 $SCHWARZ -1
  }
}
function Banner($s, [string]$kopf, [string]$text, [string]$sym = "info", [single]$y = 401, [single]$h = 77) {
  # NUR AUF AUSDRÜCKLICHEN WUNSCH. Dunkles Kernaussage-Banner unten; der Nutzer will diese Balken fast nie.
  $null = Box $s 43 $y 879 $h $DUNKEL
  Sym $s 59 ($y + ($h-48)/2) 48 $sym
  $null = Txt $s 122 ($y+14) 785 16 $kopf 13 $GELB -1
  $null = Txt $s 122 ($y+34) 785 ($h-38) $text 14 $WEISS
}
function Empfehlung($s, [string]$kopf, [string]$text, [string]$sym = "pokal", [single]$y = 373, [single]$h = 105) {
  # NUR AUF AUSDRÜCKLICHEN WUNSCH (wie Banner): großes Ergebnis-Banner.
  $null = Box $s 43 $y 879 $h $DUNKEL
  Sym $s 59 ($y + ($h-52)/2) 52 $sym
  $null = Txt $s 128 ($y+18) 780 22 $kopf 18 $WEISS -1
  $null = Txt $s 128 ($y+46) 780 ($h-50) $text 17 $WEISS
}
function Fertig([string]$PngOrdner) {
  # entfernt persönliche Dokumentdaten, speichert, exportiert jede Folie als PNG zum Prüfen. Präsentation bleibt offen.
  $p = $D.p
  try { $p.RemoveDocumentInformation(8) } catch {}
  $p.Save()
  if (-not $PngOrdner) { $PngOrdner = Join-Path $env:TEMP "folien_$([IO.Path]::GetFileNameWithoutExtension($D.ziel))" }
  New-Item -ItemType Directory -Force $PngOrdner | Out-Null
  Remove-Item (Join-Path $PngOrdner "*.png") -Force -ErrorAction SilentlyContinue
  foreach ($sl in $p.Slides) { $sl.Export((Join-Path $PngOrdner ("{0:D2}.png" -f $sl.SlideIndex)), "PNG", 960, 540) }
  $p.Windows.Item(1).View.GotoSlide(1)
  "gespeichert: $($D.ziel) ($($p.Slides.Count) Folien), PNG: $PngOrdner"
}
