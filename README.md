# Zeitstrahl / timeline

Python-Tool zur automatischen Erstellung einer Chronik (vertikaler Zeitstrahl) aus einer Excel-Datei.  
Die Ausgabe erfolgt als PNG (eine durchgehende Bahn) und/oder PDF (A4-Seiten).

Python tool for automatically generating a chronicle (vertical timeline) from an Excel file.  
Output is PNG (one continuous strip) and/or PDF (A4 pages).

---

## Screenshots

Die mitgelieferte `Zeitstrahl.xlsx` enthält eine **frei erfundene** Beispiel-Chronik (Kunstraub aus einem fiktiven Museum, ca. 200 Einträge). Alle Personen, Orte und Ereignisse sind ausgedacht.  
The included `Zeitstrahl.xlsx` contains a **fictional** example chronicle (art theft from a made-up museum, about 200 entries). All people, places and events are invented.

**Seite 1 / Page 1** — Titel, Legende, gestauchte Lücken / title, legend, compressed gaps:  
![Zeitstrahl Seite 1](pictures/Zeitstrahl_Chronik_Seite1.png)

**Dichter Tag / Busy day** — Zeitspannen mit Klammern, Block „ohne Zeitangabe“, mehrere Personen, wichtige Ereignisse / ranges with brackets, untimed block, several people, important events:  
![Zeitstrahl Tattag](pictures/Zeitstrahl_Chronik_Tattag.png)

---

## Voraussetzungen / Prerequisites

```
pip install openpyxl matplotlib numpy
```

Eigenständige `.exe` (kein Python nötig) / Standalone `.exe` (no Python required):

```
pyinstaller --onefile --hidden-import matplotlib.backends.backend_agg --hidden-import matplotlib.backends.backend_pdf zeitstrahl.py
```

---

## Verwendung / Usage

1. `Zeitstrahl.xlsx` befüllen (siehe Struktur unten) / Fill in `Zeitstrahl.xlsx` (see structure below)
2. `zeitstrahl.py` oder / or `zeitstrahl.exe` ausführen / run  
   Ohne Angabe wird `Zeitstrahl.xlsx` im Ordner des Programms gelesen / without a path, `Zeitstrahl.xlsx` next to the program is used.  
   Optional mit Pfad zur Excel-Datei / optionally with path to the Excel file: `python zeitstrahl.py MeineDatei.xlsx`  
   Per Doppelklick gestartet bleibt das Fenster am Ende offen, bis Enter gedrückt wird / when started by double-click, the window stays open until Enter is pressed.
3. Ausgabe im Ordner `output/` neben der Excel-Datei / Output in folder `output/` next to the Excel file: `YYYYMMDD_HHMMSS_Zeitstrahl.png` / `.pdf`

Version anzeigen / Show version: `zeitstrahl.exe --version` (bzw. / or `python zeitstrahl.py --version`).  
Die Version steht außerdem in der Kopfzeile von PNG/PDF, in der PDF-Fußzeile und in den Datei-Metadaten.  
The version is also shown in the PNG/PDF header, the PDF footer and the file metadata.

---

## Meldungen / Messages

Nach dem Einlesen zeigt das Programm, wie viele Einträge gelesen wurden und was mit ihnen passiert ist. Probleme in einzelnen Zeilen werden als Hinweis mit Zeilennummern gemeldet, der Zeitstrahl wird trotzdem erstellt.  
After reading, the program shows how many entries were read and what happened to them. Problems in single rows are reported as hints with row numbers; the timeline is still created.

```
Zeitstrahl v1.2
Zeitstrahl.xlsx: 227 Einträge im Blatt 'Zeitstrahl_1'
  220  angezeigt (davon 21 Zeitspannen)
    5  ausgeblendet (Kategorie auf 'Nein')
    2  ohne gültiges Datum (Spalte A)
Hinweis: Datum in Spalte A fehlt oder wird nicht als Datum erkannt, Zeile übersprungen: Zeilen 57, 112
Hinweis: Ende liegt nicht nach dem Start, keine Zeitspanne: Zeile 88
```

Hinweise gibt es u. a. für / Hints are given e.g. for:

- Datum fehlt oder ist Text (Spalte A), keine Kategorie (G–I) / missing or text date, no category
- Uhrzeit nicht erkannt (C, E) / time not recognized
- Datum Ende nicht erkannt oder Ende vor dem Start (D, E) / end date not recognized or end before start
- Ungültiger Wert in B2, unbekannte oder sehr helle Farbe, Kategorie fehlt im Blatt `Einstellungen` / invalid B2, unknown or very light color, category missing in `Einstellungen`

Kann nichts erstellt werden (Datei nicht gefunden, keine `.xlsx`, Blatt fehlt, kein Ereignis im Zeitraum, keine Schreibrechte), erklärt eine Fehlermeldung den Grund.  
If nothing can be created (file not found, not an `.xlsx`, sheet missing, no event in the date range, no write permission), an error message explains why.

---

## Darstellung / Layout

- Ein Ereignis pro Zeile: links die Uhrzeit, auf der Achse ein farbiger Punkt je Kategorie, rechts der Text und darunter klein Kategorie · Text 2 · Quelle.  
  One event per row: time on the left, one colored dot per category on the axis, text on the right with category · text 2 · source below.
- Jeder Tag beginnt mit einer Kopfzeile (`Mittwoch, 15.07.2026 – 56 Ereignisse`).  
  Each day starts with a header row.
- Ereignisse ohne Uhrzeit stehen als eigener Block direkt unter der Tageskopfzeile: „ohne Zeitangabe“ statt Uhrzeit, Raute statt Punkt, gestrichelte Linie zu den Ereignissen mit Uhrzeit.  
  Events without time form a block right below the day header ("ohne Zeitangabe", diamond instead of dot, dashed separator).
- Lange Lücken zwischen Ereignissen werden gestaucht und gestrichelt mit Dauer angezeigt (z. B. `18 Std.`).  
  Long gaps are compressed and shown dashed with their duration.
- Zeitspannen (Ende gesetzt): Das Ende erscheint als eigene Zeile an der richtigen Stelle („Ende: …“, hohler Ring auf der Achse, Uhrzeit links). Eine farbige Klammer links der Achse verbindet Start und Ende, je Kategorie eine. Über Seitenumbrüche läuft sie mit ▼ weiter.  
  Time ranges: the end gets its own row at the right position (hollow ring, end time). A colored bracket left of the axis connects start and end, one per category; it continues across page breaks (▼).
- Wichtige Ereignisse: gelb hinterlegt, fett, größere Punkte.  
  Important events: yellow background, bold text, larger dots.
- PDF: A4 hoch, Seitenumbruch nur zwischen Ereignissen, Tageskopfzeile mit „(Fortsetzung)“ auf Folgeseiten, Fußzeile mit Seitenzahl.  
  PDF: A4 portrait, page breaks only between events, day header repeated with "(Fortsetzung)", footer with page number.

---

## Excel-Struktur / Excel Structure

Die Datei benötigt zwei Tabellenblätter / The file requires two sheets:

- **`Zeitstrahl_1`** — Ereignisse / Events
- **`Einstellungen`** — Kategorien und Einstellungen / Categories and settings

### Blatt `Zeitstrahl_1` — Spalten / Columns A–M (ab Zeile / from row 2)

| Spalte / Column | Inhalt / Content |
|--------|--------|
| A | Datum / Date |
| B | Wochentag / Weekday (Formel, nur Anzeige / formula, display only) |
| C | Uhrzeit / Time (optional, z. B. / e.g. `14:30`, `14.30`, `14 Uhr`) |
| D | Datum Ende / End date (optional) |
| E | Uhrzeit Ende / End time (optional, Formate wie C / same formats as C — ohne Datum Ende gilt der Starttag / without end date the start day is used) |
| F | Quelle / Source |
| G | Kategorie 1 / Category 1 |
| H | Kategorie 2 / Category 2 (optional) |
| I | Kategorie 3 / Category 3 (optional) |
| J | Text 1 |
| K | Text 2 / Additional text (z. B. Ort) |
| L | Wichtig / Important (`Ja` / `Nein`) |
| M | Bemerkung / Remark (wird nicht angezeigt / not displayed) |

Kategorien müssen im Blatt `Einstellungen` (Spalte C) stehen. Ein Ereignis wird angezeigt, wenn mindestens eine seiner Kategorien sichtbar ist; es bekommt einen Punkt pro sichtbarer Kategorie.  
Categories must be listed in `Einstellungen` column C. An event is shown if at least one of its categories is visible; it gets one dot per visible category.

### Blatt `Einstellungen` — Kategorien / Categories (Spalten / Columns C–E, ab Zeile / from row 2)

| Spalte / Column | Inhalt / Content |
|--------|--------|
| C | Kategoriename / Category name |
| D | Farbe / Color (german: `rot`, `blau`, … or hex code) |
| E | Anzeigen / Visible (`Ja` / `Nein`) |

### Blatt `Einstellungen` — Einstellungen / Settings

| Zelle / Cell | Inhalt / Content |
|-------|--------|
| B2 | Lücken stauchen ab (Std., Zahl größer 0) / Compress gaps from (hours, number greater than 0), Standard / default `6` |
| F2 / G2 | Startdatum / Startzeit — Start date / time (leer = alle / empty = all) |
| H2 / I2 | Enddatum / Endzeit — End date / time (leer = alle; Enddatum ohne Zeit schließt den ganzen Tag ein / end date without time includes the whole day) |
| J2 | Textgröße / Font size (`klein`, `normal`, `groß`) |
| K2 | Zeitstrahl-Name / Title |
| L2 | Dateityp / File format (`png`, `pdf`, `beides`) |

---

## Unterstützte Farbnamen / Supported Color Names

`schwarz`, `rot`, `grün`, `blau`, `gelb`, `orange`, `lila`, `violett`, `pink`, `rosa`, `grau`, `braun`, `cyan`, `magenta`, `weiß`

Alternativ / Alternatively: beliebiger Hex-Code / any hex code (e.g. `#FF5733`)

---

## Lizenz / License

Dieses Projekt steht unter der MIT-Lizenz – es darf frei verwendet, verändert und weitergegeben werden, auch kommerziell. Details siehe [LICENSE](LICENSE).

This project is licensed under the MIT License – free to use, modify and distribute, including commercially. See [LICENSE](LICENSE) for details.
