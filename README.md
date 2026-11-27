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
   Optional mit Pfad zur Excel-Datei / optionally with path to the Excel file: `python zeitstrahl.py MeineDatei.xlsx`
3. Ausgabe im Ordner / Output in folder `output/`: `YYYYMMDD_HHMMSS_Zeitstrahl.png` / `.pdf`

Version anzeigen / Show version: `zeitstrahl.exe --version` (bzw. / or `python zeitstrahl.py --version`).  
Die Version steht außerdem in der Kopfzeile von PNG/PDF, in der PDF-Fußzeile und in den Datei-Metadaten.  
The version is also shown in the PNG/PDF header, the PDF footer and the file metadata.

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
| C | Uhrzeit / Time (optional) |
| D | Datum Ende / End date (optional) |
| E | Uhrzeit Ende / End time (optional — ohne Datum Ende gilt der Starttag / without end date the start day is used) |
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
| B2 | Lücken stauchen ab (Std.) / Compress gaps from (hours), Standard / default `6` |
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
