"""Erzeugt die Linien-Symbole (schwarz, 48x48) für die gelben Symbolkreise.
Aufruf: python symbole_erzeugen.py   -> schreibt <name>.svg neben dieses Skript.
Neues Symbol: Eintrag in I ergänzen, neu erzeugen. Nur Symbole nehmen, die zum Inhalt passen."""
import os
out = os.path.dirname(os.path.abspath(__file__))
K = "#000000"
C = lambda x, y, r, f="none": f'<circle cx="{x}" cy="{y}" r="{r}" fill="{f}"/>'
P = lambda d, f="none": f'<path d="{d}" fill="{f}"/>'
R = lambda x, y, w, h, rx=2: f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{rx}" fill="none"/>'
E = lambda x, y, rx, ry: f'<ellipse cx="{x}" cy="{y}" rx="{rx}" ry="{ry}" fill="none"/>'
I = {
 # allgemein
 "ziel": C(24, 24, 18) + C(24, 24, 10) + C(24, 24, 3, K),
 "frage": P("M16 17 C 17 6, 34 7, 33 17 C 32 24, 24 23, 24 31") + C(24, 40, 2.6, K),
 "info": C(24, 24, 18) + P("M24 22 V34") + C(24, 15, 2.4, K),
 "haken": C(24, 24, 18) + P("M15 25 L22 32 L34 17"),
 "warnung": P("M24 6 L44 41 H4 Z M24 18 V29") + C(24, 35, 1.8, K),
 "pfeil": P("M7 24 H38 M27 13 L39 24 L27 35"),
 "uhr": C(24, 24, 18) + P("M24 12 V24 L33 29"),
 "kalender": R(7, 10, 34, 32) + P("M7 19 H41 M15 6 V14 M33 6 V14 M15 27 H19 M29 27 H33 M15 35 H19"),
 "lampe": P("M17 31 C 7 23, 11 7, 24 7 C 37 7, 41 23, 31 31 V35 H17 Z M19 41 H29"),
 "regel": P("M24 7 V41 M12 41 H36 M9 12 H39 M9 12 L3 26 H15 Z M39 12 L33 26 H45 Z"),
 "pokal": P("M15 7 H33 V19 C 33 31, 15 31, 15 19 Z M15 11 H7 C 7 21, 13 22, 16 22 M33 11 H41 C 41 21, 35 22, 32 22 M24 28 V37 M15 42 H33 M19 37 H29"),
 "kompass": C(24, 24, 18) + P("M31 17 L27 27 L17 31 L21 21 Z"),
 "globus": C(24, 24, 18) + E(24, 24, 8, 18) + P("M6 24 H42"),
 "schloss": R(10, 21, 28, 21) + P("M16 21 V15 C 16 5, 32 5, 32 15 V21") + C(24, 31, 3, K),
 "schild": P("M24 5 L40 11 V23 C 40 33, 33 40, 24 44 C 15 40, 8 33, 8 23 V11 Z M17 24 L22 29 L32 19"),
 "pause": C(24, 24, 18) + P("M19 16 V32 M29 16 V32"),
 "play": C(24, 24, 18) + P("M19 15 L35 24 L19 33 Z", K),
 # Daten, Technik
 "datenbank": E(24, 11, 15, 5) + P("M9 11 V37 C 9 44, 39 44, 39 37 V11 M9 24 C 9 31, 39 31, 39 24"),
 "chip": R(13, 13, 22, 22) + R(19, 19, 10, 10, 1) + P("M19 13 V5 M29 13 V5 M19 43 V35 M29 43 V35 M13 19 H5 M13 29 H5 M43 19 H35 M43 29 H35"),
 "wolke": P("M13 36 C 3 36, 3 22, 13 22 C 14 10, 32 9, 34 20 C 46 19, 46 36, 35 36 Z"),
 "ordner": P("M5 12 H19 L23 17 H43 V39 H5 Z"),
 "dokument": P("M11 5 H30 L39 14 V43 H11 Z M30 5 V14 H39 M17 23 H33 M17 30 H33 M17 37 H27"),
 "zahnrad": C(24, 24, 6) + C(24, 24, 13) + P("M24 11 V5 M24 43 V37 M11 24 H5 M43 24 H37 M15 15 L11 11 M33 33 L37 37 M33 15 L37 11 M15 33 L11 37"),
 "werkzeug": P("M31 6 C 23 7, 20 15, 23 21 L7 37 C 5 41, 8 44, 12 42 L27 26 C 35 29, 43 24, 42 15 L36 21 L28 20 L27 12 Z"),
 "netz": P("M11 12 L24 24 L11 36 M24 24 L37 15 M24 24 L37 33 M11 12 L24 8 L37 15 M11 36 L24 40 L37 33") + C(11, 12, 4, K) + C(11, 36, 4, K) + C(24, 24, 4, K) + C(37, 15, 4, K) + C(37, 33, 4, K),
 "kette": P("M20 28 L28 20 M17 21 L12 26 C 6 32, 16 42, 22 36 L27 31 M31 27 L36 22 C 42 16, 32 6, 26 12 L21 17"),
 "diagramm": P("M7 6 V42 H43 M15 42 V28 M25 42 V16 M35 42 V23"),
 "kurve": P("M7 6 V42 H43 M10 34 L19 24 L27 29 L41 11"),
 "trichter": P("M6 8 H42 L29 24 V40 L19 35 V24 Z"),
 "lupe": C(20, 20, 13) + P("M30 30 L43 43"),
 "lupe_plus": C(20, 20, 13) + P("M30 30 L43 43 M20 14 V26 M14 20 H26"),
 "stift": P("M8 40 L10 30 L33 7 L41 15 L18 38 Z M29 11 L37 19"),
 "muell": P("M9 12 H39 M19 12 V7 H29 V12 M13 12 L15 43 H33 L35 12 M20 20 V35 M28 20 V35"),
 # Wirtschaft, Menschen
 "euro": C(24, 24, 18) + P("M32 16 C 22 8, 15 18, 16 24 C 15 30, 22 40, 32 32 M12 21 H27 M12 27 H25"),
 "fabrik": P("M6 42 V22 L18 29 V22 L30 29 V8 H40 V42 Z M13 35 H17 M24 35 H28"),
 "mensch": C(24, 15, 8) + P("M9 43 C 10 25, 38 25, 39 43"),
 "gruppe": C(15, 15, 6) + C(33, 15, 6) + C(24, 28, 6) + P("M12 44 C 13 33, 35 33, 36 44"),
 # Bild, Video, Bienen-Projekt
 "video": R(4, 13, 28, 22, 3) + P("M32 21 L44 14 V34 L32 27 Z") + C(12, 20, 2, K),
 "bild": R(5, 9, 38, 30) + C(16, 19, 3.5) + P("M8 36 L20 25 L27 31 L34 23 L41 31"),
 "crop": P("M13 4 V35 H44 M4 13 H35 V44"),
 "kacheln": R(6, 6, 15, 15) + R(27, 6, 15, 15) + R(6, 27, 15, 15) + R(27, 27, 15, 15),
 "teilen": R(5, 12, 10, 24) + R(19, 12, 10, 24) + R(33, 12, 10, 24),
 "track": C(9, 38, 4, K) + P("M9 38 C 12 22, 24 40, 28 24 S 36 12, 40 10") + C(40, 10, 4),
 "biene": E(24, 29, 9, 14) + P("M16 25 H32 M16 33 H32 M21 15 L17 6 M27 15 L31 6") + E(9, 22, 7, 5) + E(39, 22, 7, 5),
}
for name, body in I.items():
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="48" height="48" viewBox="0 0 48 48">'
           f'<g stroke="{K}" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round">{body}</g></svg>')
    open(os.path.join(out, name + ".svg"), "w", encoding="utf-8").write(svg)
print(len(I), "Symbole:", ", ".join(sorted(I)))
