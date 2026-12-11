"""Zeitstrahl als vertikale Chronik aus einer Excel-Datei (PNG und/oder A4-PDF).

Aufruf:  python zeitstrahl.py [Datei.xlsx]      (Standard: Zeitstrahl.xlsx neben dem Programm)
         python zeitstrahl.py --version
Ausgabe: Ordner "output" neben der Excel-Datei.
"""
__version__ = "1.2"   # bei jeder neuen Version hier hochzählen (MAJOR.MINOR)

import errno
import os
import sys
import traceback
import warnings
import zipfile
from contextlib import contextmanager
from datetime import datetime, timedelta, time as dtime

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException
import matplotlib
matplotlib.use("Agg")  # dateibasiertes Backend, kein GUI nötig
import matplotlib.pyplot as plt
from matplotlib.backends.backend_agg import RendererAgg
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.colors import is_color_like, to_rgb
from matplotlib.font_manager import FontProperties, findfont
from matplotlib.patches import FancyBboxPatch

# openpyxl warnt bei jeder Datei mit Dropdowns; betrifft nur das Speichern, wir lesen nur
warnings.filterwarnings("ignore", message="Data Validation extension", module="openpyxl")

# Deutsche Farbnamen → Hex
GERMAN_COLORS = {
    "schwarz": "#000000", "rot": "#CC0000", "grün": "#228B22", "gruen": "#228B22",
    "blau": "#1F5FAD", "gelb": "#DAA520", "orange": "#E07000", "lila": "#800080",
    "violett": "#800080", "pink": "#C71585", "rosa": "#FF69B4", "grau": "#808080",
    "weiß": "#FFFFFF", "weiss": "#FFFFFF", "braun": "#8B4513",
    "cyan": "#008B8B", "magenta": "#8B008B",
}
FALLBACK_COLOR = "#808080"  # für unbekannte Farbnamen

# ---------------------------------------------------------------- Excel-Layout

# Blatt Zeitstrahl_1 (0-basiert). Spalte B (Wochentag) ist nur eine Excel-Formel.
COL_DATUM = 0               # A
COL_UHRZEIT = 2             # C
COL_DATUM_ENDE = 3          # D
COL_UHRZEIT_ENDE = 4        # E
COL_QUELLE = 5              # F
COL_KATEGORIEN = (6, 7, 8)  # G, H, I  (Kategorie 1–3)
COL_TEXT1 = 9               # J
COL_TEXT2 = 10              # K
COL_WICHTIG = 11            # L
COL_BEMERKUNG = 12          # M (wird nicht angezeigt)
N_COLS = 13

# Blatt Einstellungen
CFG_LUECKE = "B2"                                        # Lücken stauchen ab (Stunden)
CFG_KAT_NAME, CFG_KAT_FARBE, CFG_KAT_ANZEIGEN = 2, 3, 4  # Spalten C, D, E (0-basiert)
CFG_START_DATUM, CFG_START_ZEIT = "F2", "G2"
CFG_ENDE_DATUM, CFG_ENDE_ZEIT = "H2", "I2"
CFG_TEXTGROESSE = "J2"
CFG_NAME = "K2"
CFG_DATEITYP = "L2"

# ---------------------------------------------------------------- Gestaltung

WOCHENTAGE = ["Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag", "Sonntag"]

INK = "#1f2933"
MUTED = "#6b7785"
FAINT = "#d5dbe1"
CONNECTOR_MULTI = "#9aa5b1"
DAY_BG = "#eef2f6"
WICHTIG_BG = "#fffbeb"
WICHTIG_EDGE = "#f3dfa2"
WICHTIG_ACCENT = "#d97706"

DPI = 200
PAGE_W, PAGE_H = 8.27, 11.69   # A4 hoch, Zoll
MARGIN_X = 0.45
MARGIN_TOP = 0.45
MARGIN_BOTTOM = 0.6            # Platz für Fußzeile (PDF)

X_AXIS = 1.50                  # Zeitachse (rückt bei vielen Zeitspannen-Spuren nach rechts, siehe Style)
X_TIME = X_AXIS - 0.40         # rechte Kante der Uhrzeit (bleibt immer fest)
X_LABEL = X_AXIS + 0.32        # linke Kante des Textes
LABEL_W = PAGE_W - MARGIN_X - 0.1 - X_LABEL

DAY_H = 0.28                   # Höhe Tageskopfzeile
DAY_GAP = 0.22                 # Abstand vor neuer Tageskopfzeile
SCALE_PER_H = 0.22             # Zoll pro Stunde zwischen Ereignissen
MAX_ADV = 0.55                 # max. zeitproportionaler Abstand
GAP_SIZE = 0.42                # Höhe einer gestauchten Lücke
MIN_SPACE = 0.07               # Mindestabstand zwischen Textblöcken
WICHTIG_SPACE = 0.05           # zusätzlicher Abstand rund um wichtige Boxen
DOT_SPACING = 0.10             # Abstand mehrerer Punkte (mehrere Kategorien)
LANE_STEP = 0.075              # Abstand der Zeitspannen-Spuren
LANES_FREI = 2                 # so viele Spuren passen zwischen Uhrzeit und Achse
SEP_SPACE = 0.12               # zusätzlicher Abstand nach dem Block "ohne Uhrzeit"

TEXTGROESSE = {"klein": 0.9, "normal": 1.0, "groß": 1.12, "gross": 1.12}
LUECKE_STANDARD = 6.0          # Stunden, wenn B2 leer oder ungültig
HELL_GRENZE = 0.92             # Helligkeit, ab der ein Punkt auf Weiß kaum zu sehen ist
MAX_ZEILEN_HINWEIS = 10        # so viele Zeilennummern je Hinweis, danach "+N weitere"

EXCEL_ENDUNGEN = (".xlsx", ".xlsm", ".xltx", ".xltm")

# Zusammenfassung nach dem Einlesen: Zähler → Text (Reihenfolge = Ausgabe)
ZAEHLER = {
    "angezeigt": "angezeigt",
    "ausserhalb": "außerhalb des Zeitraums (Einstellungen F2–I2)",
    "ausgeblendet": "ausgeblendet (Kategorie auf 'Nein')",
    "unbekannt": "Kategorie fehlt im Blatt 'Einstellungen'",
    "ohne_kat": "ohne Kategorie",
    "ohne_datum": "ohne gültiges Datum (Spalte A)",
}

PROGRAMM = f"Zeitstrahl v{__version__}"


class Abbruch(Exception):
    """Fehler mit verständlicher Meldung für den Nutzer: wird ohne Traceback ausgegeben."""


def _pick_font():
    for name in ("Segoe UI", "Arial", "DejaVu Sans"):
        try:
            findfont(name, fallback_to_default=False)
            return name
        except ValueError:
            continue
    return "DejaVu Sans"


FONT = _pick_font()
plt.rcParams["font.family"] = [FONT, "DejaVu Sans"]
plt.rcParams["pdf.fonttype"] = 42  # echte Schrift im PDF (durchsuchbar)
plt.rcParams["text.parse_math"] = False  # "$" im Text wörtlich nehmen, nicht als Formel setzen


# ---------------------------------------------------------------- Excel lesen

def resolve_color(raw):
    """Deutscher Name, Matplotlib-Name oder Hex → Farbe; None, wenn unbekannt."""
    s = str(raw).strip() if raw is not None else ""
    if not s:
        return "#000000"
    color = GERMAN_COLORS.get(s.lower(), s)
    return color if is_color_like(color) else None


def _parse_time(val):
    """Uhrzeit aus einer Zelle: Excel-Uhrzeit, Tagesbruchteil (0,5 = 12:00) oder Text wie
    14:30, 14.30, 14 Uhr. None, wenn leer oder nicht erkannt."""
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.time()
    if isinstance(val, dtime):
        return val
    if isinstance(val, timedelta):  # Zellformat [h]:mm
        val = val.total_seconds() / 86400
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if not 0 <= val < 1:
            return None
        sec = min(round(val * 86400), 86399)
        return dtime(sec // 3600, sec % 3600 // 60, sec % 60)
    s = str(val).strip().lower()
    if s.endswith("uhr"):
        s = s[:-3].strip()
    for fmt in ("%H:%M", "%H:%M:%S", "%H.%M", "%H"):
        try:
            return datetime.strptime(s, fmt).time()
        except ValueError:
            pass
    return None


def parse_cell_datetime(date_val, time_val):
    # Kombiniert Datums- und Zeitzelle; ohne Uhrzeit → 00:00
    if not isinstance(date_val, datetime):
        return None
    return datetime.combine(date_val.date(), _parse_time(time_val) or dtime(0, 0))


def _ist_ja(val):
    return val is not None and str(val).strip().lower() == "ja"


def _ist_nein(val):
    return val is not None and str(val).strip().lower() == "nein"


def _clean(val):
    return " ".join(str(val).split()) if val is not None else ""


def _nicht_leer(val):
    # Leere Texte und reine Leerzeichen wie leere Zellen behandeln
    return val if _clean(val) else None


def _ist_hell(color):
    r, g, b = to_rgb(color)
    return 0.299 * r + 0.587 * g + 0.114 * b >= HELL_GRENZE


def _lade_arbeitsmappe(path):
    """Öffnet die Excel-Datei und prüft die Blätter; bei Problemen Abbruch mit Erklärung."""
    voll = os.path.abspath(path)
    if not os.path.isfile(voll):
        raise Abbruch(f"Excel-Datei nicht gefunden: {voll}\n"
                      "Die Datei in diesen Ordner legen oder den Pfad angeben, z. B.: "
                      'zeitstrahl.exe "C:\\Ordner\\MeineDatei.xlsx"')
    endung = os.path.splitext(voll)[1].lower()
    if endung == ".xls":
        raise Abbruch(f"Das alte Excel-Format .xls wird nicht unterstützt: {voll}\n"
                      "In Excel öffnen und über 'Datei > Speichern unter' als 'Excel-Arbeitsmappe (*.xlsx)' speichern.")
    if endung not in EXCEL_ENDUNGEN:
        raise Abbruch(f"Keine Excel-Datei im Format .xlsx: {voll}")
    try:
        wb = openpyxl.load_workbook(voll, data_only=True)
    except PermissionError:
        raise Abbruch(f"Excel-Datei kann nicht gelesen werden (keine Berechtigung oder gesperrt): {voll}") from None
    except (zipfile.BadZipFile, InvalidFileException, KeyError):
        raise Abbruch(f"Excel-Datei ist beschädigt oder keine gültige .xlsx-Datei: {voll}") from None
    except OSError as ex:
        raise Abbruch(f"Excel-Datei kann nicht gelesen werden: {voll}\n{ex.strerror or ex}") from None

    fehlend = [f"'{n}'" for n in ("Zeitstrahl_1", "Einstellungen") if n not in wb.sheetnames]
    if fehlend:
        was = f"Blatt {fehlend[0]} fehlt" if len(fehlend) == 1 else f"Blätter {' und '.join(fehlend)} fehlen"
        raise Abbruch(f"{was} in {os.path.basename(voll)}.\n"
                      f"Vorhandene Blätter: {', '.join(repr(n) for n in wb.sheetnames)}")
    return wb


def _luecke_stunden(raw, hinweis):
    """B2 'Lücken stauchen ab' in Stunden. Leer → Standard; ungültig oder ≤ 0 → Standard mit Hinweis."""
    if not _clean(raw):
        return LUECKE_STANDARD
    try:
        stunden = float(str(raw).replace(",", "."))
    except ValueError:
        stunden = None
    if stunden is None or not stunden > 0:  # "not > 0" fängt auch NaN ab
        hinweis(f"'Lücken stauchen ab' (Einstellungen B2) = '{_clean(raw)}' ist keine Zahl größer 0, "
                f"es gilt der Standard von {LUECKE_STANDARD:g} Std.")
        return LUECKE_STANDARD
    return stunden


def _zeitspanne(datum, dt, d_end, t_end, hinweis):
    """Ende eines Ereignisses aus Spalte D/E → (Ende oder None, Ende mit Uhrzeit?)."""
    if t_end is not None and _parse_time(t_end) is None:
        hinweis("Uhrzeit Ende (Spalte E) nicht erkannt, wird ignoriert")
        t_end = None
    if d_end is None and t_end is None:
        return None, False
    if d_end is not None and not isinstance(d_end, datetime):
        hinweis("Datum Ende (Spalte D) nicht erkannt, keine Zeitspanne")
        return None, False
    implizit = d_end is None  # nur Uhrzeit Ende: gilt für den Starttag
    end_has_time = t_end is not None
    end = parse_cell_datetime(d_end or datum, t_end)
    if not end_has_time:
        if end.date() == dt.date():
            return None, False  # Ende am selben Tag ohne Uhrzeit: keine Zeitspanne
        end = datetime.combine(end.date(), dtime(23, 59))  # Enddatum ohne Zeit → Ende des Tages
    if end <= dt:
        if not implizit:
            hinweis("Ende liegt nicht nach dem Start, keine Zeitspanne")
            return None, False
        end += timedelta(days=1)  # nur Uhrzeit Ende, früher als der Start → über Mitternacht
    return end, end_has_time


def load_excel(path):
    wb = _lade_arbeitsmappe(path)
    ws = wb["Zeitstrahl_1"]
    cfg = wb["Einstellungen"]

    hinweise = {}  # Hinweistext → Zeilennummern (leer bei Hinweisen ohne Zeilenbezug)

    def hinweis(text, zeile=None):
        nummern = hinweise.setdefault(text, [])
        if zeile is not None:
            nummern.append(zeile)

    # Kategorien: Name → Farbe, sichtbar ja/nein (Reihenfolge = Legende)
    colors, visible, bad_colors = {}, set(), []
    for row in cfg.iter_rows(min_row=2, values_only=True):
        name = _clean(row[CFG_KAT_NAME])
        if not name:
            continue
        color = resolve_color(row[CFG_KAT_FARBE])
        if color is None:
            bad_colors.append(f"{name} ('{_clean(row[CFG_KAT_FARBE])}')")
            color = FALLBACK_COLOR
        colors[name] = color
        if not _ist_nein(row[CFG_KAT_ANZEIGEN]):
            visible.add(name)
    if bad_colors:
        hinweis("Unbekannte Farbe im Blatt 'Einstellungen' (wird grau dargestellt): " + ", ".join(bad_colors))

    settings = {
        "gap_hours": _luecke_stunden(cfg[CFG_LUECKE].value, hinweis),
        "start": parse_cell_datetime(cfg[CFG_START_DATUM].value, cfg[CFG_START_ZEIT].value),
        "end": parse_cell_datetime(cfg[CFG_ENDE_DATUM].value, cfg[CFG_ENDE_ZEIT].value),
        "scale": TEXTGROESSE.get(_clean(cfg[CFG_TEXTGROESSE].value).lower(), 1.0),
        "project": _clean(cfg[CFG_NAME].value),
        "file_format": _clean(cfg[CFG_DATEITYP].value).lower() or "beides",
    }
    # Enddatum ohne Uhrzeit: ganzer Tag einschließen
    if settings["end"] is not None and cfg[CFG_ENDE_ZEIT].value is None:
        settings["end"] += timedelta(days=1) - timedelta(seconds=1)

    events, undefiniert = [], set()
    sichtbar = []  # Zeitpunkte aller sichtbaren Ereignisse, auch außerhalb des Zeitraums
    zaehler = dict.fromkeys(ZAEHLER, 0)
    for nr, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        row = list(row) + [None] * (N_COLS - len(row))
        if not any(_clean(row[c]) for c in (COL_QUELLE, COL_TEXT1, COL_TEXT2, *COL_KATEGORIEN)):
            continue  # leere Zeile, auch wenn nur das Datum vorbefüllt ist
        datum = row[COL_DATUM]
        if not isinstance(datum, datetime):
            zaehler["ohne_datum"] += 1
            hinweis("Datum in Spalte A fehlt oder wird nicht als Datum erkannt, Zeile übersprungen", nr)
            continue

        # Kategorien aus bis zu 3 Spalten; "A+B" in einer Zelle wird ebenfalls getrennt
        names = []
        for c in COL_KATEGORIEN:
            for part in _clean(row[c]).split("+"):
                part = part.strip()
                if part and part not in names:
                    names.append(part)
        undefiniert.update(n for n in names if n not in colors)
        cats = [n for n in names if n in visible]
        if not cats:
            if not names:
                zaehler["ohne_kat"] += 1
                hinweis("Keine Kategorie (Spalten G–I), Zeile nicht angezeigt", nr)
            elif any(n in colors for n in names):
                zaehler["ausgeblendet"] += 1
            else:
                zaehler["unbekannt"] += 1
            continue

        dt = parse_cell_datetime(datum, row[COL_UHRZEIT])
        sichtbar.append(dt)
        if settings["start"] and dt < settings["start"] or settings["end"] and dt > settings["end"]:
            zaehler["ausserhalb"] += 1
            continue

        has_time = _parse_time(row[COL_UHRZEIT]) is not None
        if _clean(row[COL_UHRZEIT]) and not has_time:
            hinweis("Uhrzeit (Spalte C) nicht erkannt, als 'ohne Zeitangabe' dargestellt", nr)
        end, end_has_time = _zeitspanne(datum, dt, _nicht_leer(row[COL_DATUM_ENDE]),
                                        _nicht_leer(row[COL_UHRZEIT_ENDE]), lambda text: hinweis(text, nr))

        events.append({
            "dt": dt,
            "end": end,
            "end_has_time": end_has_time,
            "has_time": has_time,
            "cats": cats,
            "text": _clean(row[COL_TEXT1]),
            "text2": _clean(row[COL_TEXT2]),
            "quelle": _clean(row[COL_QUELLE]),
            "wichtig": _ist_ja(row[COL_WICHTIG]),
        })

    if undefiniert:
        hinweis("Kategorien ohne Eintrag im Blatt 'Einstellungen' (werden nicht angezeigt): "
                + ", ".join(sorted(undefiniert)))
    used = {c for e in events for c in e["cats"]}
    hell = [c for c in colors if c in used and _ist_hell(colors[c])]
    if hell:
        hinweis("Farbe auf weißem Hintergrund kaum sichtbar (Blatt 'Einstellungen', Spalte D): " + ", ".join(hell))

    events.sort(key=lambda e: e["dt"])
    zaehler["angezeigt"] = len(events)
    stats = {"zaehler": zaehler, "sichtbar": sichtbar, "hinweise": hinweise}
    return events, colors, settings, stats


def zusammenfassung(stats, events, dateiname):
    """Konsolenzeilen: wie viele Einträge gelesen wurden und was mit ihnen passiert ist."""
    z = stats["zaehler"]
    gesamt = sum(z.values())
    breite = len(str(gesamt))
    zeilen = [f"{dateiname}: {gesamt} {'Eintrag' if gesamt == 1 else 'Einträge'} im Blatt 'Zeitstrahl_1'"]
    for key, text in ZAEHLER.items():
        if key == "angezeigt":
            n_spannen = sum(1 for e in events if e["end"])
            if n_spannen:
                text += f" (davon {n_spannen} Zeitspanne{'n' if n_spannen != 1 else ''})"
        elif not z[key]:
            continue
        zeilen.append(f"  {z[key]:>{breite}}  {text}")
    return zeilen


def hinweise_text(hinweise):
    """Konsolenzeilen für die gesammelten Hinweise, Zeilennummern je Art gebündelt."""
    zeilen = []
    for text, nummern in hinweise.items():
        if nummern:
            liste = ", ".join(map(str, nummern[:MAX_ZEILEN_HINWEIS]))
            if len(nummern) > MAX_ZEILEN_HINWEIS:
                liste += f" … (+{len(nummern) - MAX_ZEILEN_HINWEIS} weitere)"
            text += f": {'Zeile' if len(nummern) == 1 else 'Zeilen'} {liste}"
        zeilen.append(f"Hinweis: {text}")
    return zeilen


def _fmt_grenze(dt):
    # Ohne eigene Uhrzeit (00:00 bzw. ganzer Tag bis 23:59:59) nur das Datum zeigen
    return dt.strftime("%d.%m.%Y" if dt.time() in (dtime(0, 0), dtime(23, 59, 59)) else "%d.%m.%Y %H:%M")


def keine_ereignisse_grund(stats, settings):
    """Erklärt, warum nach dem Einlesen kein Ereignis übrig bleibt."""
    z = stats["zaehler"]
    gesamt = sum(z.values())
    if not gesamt:
        return "Im Blatt 'Zeitstrahl_1' ist ab Zeile 2 nichts eingetragen."
    if z["ohne_datum"] == gesamt:
        return "Kein Eintrag hat in Spalte A ein gültiges Datum."
    sichtbar = stats["sichtbar"]
    if not sichtbar:
        return ("Kein Eintrag hat eine sichtbare Kategorie.\n"
                "Kategorien im Blatt 'Einstellungen' prüfen (Spalte C: Name, Spalte E: Anzeigen = Ja).")
    start, end = settings["start"], settings["end"]
    if start and end and start > end:
        return (f"Das Startdatum ({_fmt_grenze(start)}) liegt nach dem Enddatum ({_fmt_grenze(end)}).\n"
                "Blatt 'Einstellungen', Zellen F2–I2 prüfen.")
    if start and end:
        zeitraum = f"{_fmt_grenze(start)} – {_fmt_grenze(end)}"
    elif start:
        zeitraum = f"ab {_fmt_grenze(start)}"
    else:
        zeitraum = f"bis {_fmt_grenze(end)}"
    zeilen = [f"Eingestellter Zeitraum (Blatt 'Einstellungen', F2–I2): {zeitraum}",
              f"Darin liegt kein Ereignis. Alle Ereignisse: {min(sichtbar):%d.%m.%Y} – {max(sichtbar):%d.%m.%Y}"]
    davor = max((d for d in sichtbar if start and d < start), default=None)
    danach = min((d for d in sichtbar if end and d > end), default=None)
    if davor and danach:  # Zeitraum liegt mitten in einer Lücke
        zeilen.append(f"Nächste Ereignisse: davor am {_fmt_grenze(davor)}, danach am {_fmt_grenze(danach)}")
    zeilen.append("Zeitraum anpassen oder F2–I2 leeren, dann werden alle Ereignisse angezeigt.")
    return "\n".join(zeilen)


# ---------------------------------------------------------------- Text messen / umbrechen

_RENDERER = RendererAgg(10, 10, 72)  # 72 dpi → Breite in Punkt
_WIDTH_CACHE = {}


def _text_width(s, fp):
    key = (s, fp.get_size_in_points(), fp.get_weight())
    w = _WIDTH_CACHE.get(key)
    if w is None:
        w = _RENDERER.get_text_width_height_descent(s, fp, ismath=False)[0] / 72
        _WIDTH_CACHE[key] = w
    return w


def wrap_text(text, fp, max_w):
    lines, cur = [], ""
    for word in text.split():
        cand = f"{cur} {word}" if cur else word
        if _text_width(cand, fp) <= max_w:
            cur = cand
            continue
        if cur:
            lines.append(cur)
        while _text_width(word, fp) > max_w:  # überlanges Wort hart trennen
            k = len(word) - 1
            while k > 1 and _text_width(word[:k], fp) > max_w:
                k -= 1
            lines.append(word[:k])
            word = word[k:]
        cur = word
    if cur:
        lines.append(cur)
    return lines


class Style:
    def __init__(self, scale, n_lanes=0):
        # Mehr Spuren als Platz: Achse und Text nach rechts rücken, die Uhrzeit bleibt stehen
        shift = max(0, n_lanes - LANES_FREI) * LANE_STEP
        self.x_axis = X_AXIS + shift
        self.x_label = X_LABEL + shift
        self.label_w = LABEL_W - shift

        self.fs_text = 8.6 * scale
        self.fs_meta = 6.9 * scale
        self.fs_time = 7.8 * scale
        self.fs_day = 9.5 * scale
        self.fs_day_meta = 7.5 * scale
        self.lh_text = self.fs_text * 1.32 / 72
        self.lh_meta = self.fs_meta * 1.35 / 72
        self.fp_text = FontProperties(family=FONT, size=self.fs_text)
        self.fp_text_bold = FontProperties(family=FONT, size=self.fs_text, weight="bold")
        self.fp_meta = FontProperties(family=FONT, size=self.fs_meta)
        self.fp_legend = FontProperties(family=FONT, size=7 * scale)
        self.fp_end = FontProperties(family=FONT, size=self.fs_meta * 1.1, style="italic")


# ---------------------------------------------------------------- Layout

OHNE_ZEIT = "ohne\nZeitangabe"   # zweizeilig, damit es nicht in den linken Seitenrand ragt


def _time_str(e):
    if not e["has_time"]:
        s = OHNE_ZEIT
        if e["end"] is not None:
            bis = []
            if e["end"].date() != e["dt"].date():
                bis.append(e["end"].strftime("%d.%m."))
            if e["end_has_time"]:
                bis.append(e["end"].strftime("%H:%M"))
            if bis:
                s += "\nbis " + " ".join(bis)
        return s
    s = e["dt"].strftime("%H:%M")
    if e["end"] is not None:
        if e["end"].date() == e["dt"].date():
            s += "–" + e["end"].strftime("%H:%M")
        else:
            s += " –\n" + e["end"].strftime("%d.%m. %H:%M" if e["end_has_time"] else "%d.%m.")
    return s


def _end_time_str(e):
    return e["end"].strftime("%H:%M") if e["end_has_time"] else OHNE_ZEIT


def _gap_str(hours):
    return f"{hours:.0f} Std." if hours < 48 else f"{hours / 24:.0f} Tage"


def _fit_line(text, fp, max_w):
    if _text_width(text, fp) <= max_w:
        return text
    while text and _text_width(text + " …", fp) > max_w:
        text = text[:-1]
    return text.rstrip() + " …"


def _dot_xs(e, x_axis):
    k = len(e["cats"])
    spacing = DOT_SPACING * (1.25 if e["wichtig"] else 1)
    return [x_axis + (j - (k - 1) / 2) * spacing for j in range(k)]


def _assign_lanes(events):
    """Zeitspannen-Balken auf Spuren links der Achse verteilen (über alle Seiten gleich).
    Gibt die Anzahl der benötigten Spuren zurück."""
    lane_end = []
    for e in events:
        if e["end"] is None:
            continue
        e["lanes"] = []
        for _ in e["cats"]:
            lane = next((k for k, t in enumerate(lane_end) if t <= e["dt"] and k not in e["lanes"]), None)
            if lane is None:
                lane = len(lane_end)
                lane_end.append(e["end"])
            else:
                lane_end[lane] = e["end"]
            e["lanes"].append(lane)
    return len(lane_end)


def _lane_x(lane, x_axis):
    return x_axis - DOT_SPACING - 0.14 - lane * LANE_STEP


def _build_rows(events):
    """Ereignisse plus je Zeitspanne eine Ende-Zeile. Pro Tag zuerst der Block ohne Uhrzeit,
    danach chronologisch (Ende vor Start bei gleicher Zeit)."""
    rows = [{"kind": "event", "e": e, "dt": e["dt"], "timed": e["has_time"]} for e in events]
    rows += [{"kind": "end", "e": e, "dt": e["end"], "timed": e["end_has_time"]}
             for e in events if e["end"] is not None]
    rows.sort(key=lambda r: (r["dt"].date(), r["timed"], r["dt"], r["kind"] == "event"))
    return rows


def layout(rows, st, gap_hours, first_top, page_h=None):
    """Verteilt die Zeilen auf Seiten (page_h=None → eine durchgehende Seite).
    Alle y-Werte in Zoll von oben."""
    pages = []

    def new_page(top):
        p = {"items": [], "days": [], "gaps": [], "seps": [], "bottom": top}
        pages.append(p)
        return p

    limit = page_h - MARGIN_BOTTOM if page_h else float("inf")
    page = new_page(first_top)
    first_dot = DAY_H + 0.14 + st.lh_text / 2
    prev = prev_dot = None

    for r in rows:
        e = r["e"]
        if r["kind"] == "event":
            fp = st.fp_text_bold if e["wichtig"] else st.fp_text
            lines = wrap_text(e["text"], fp, st.label_w) if e["text"] else []
            meta = " · ".join(p for p in [", ".join(e["cats"]),
                                          e["text2"],
                                          e["quelle"] and f"Quelle: {e['quelle']}"] if p)
            meta_lines = wrap_text(meta, st.fp_meta, st.label_w)
            block_h = max(len(lines), 1) * st.lh_text + len(meta_lines) * st.lh_meta + 0.06
        else:
            lines = [_fit_line(f"Ende: {e['text'] or ', '.join(e['cats'])}", st.fp_end, st.label_w)]
            meta_lines = []
            block_h = st.lh_text + 0.04

        if prev is None or r["dt"].date() != prev["dt"].date():
            day_top = page["bottom"] + (DAY_GAP if page["items"] else 0)
            if day_top + first_dot - st.lh_text / 2 + block_h > limit:
                page = new_page(MARGIN_TOP)
                day_top = MARGIN_TOP
            skipped = (r["dt"].date() - prev["dt"].date()).days - 1 if prev else 0
            page["days"].append({"y": day_top, "date": r["dt"].date(), "skipped": skipped, "cont": False})
            dot_y = day_top + first_dot
        else:
            sep = r["timed"] and not prev["timed"]   # Übergang vom Block "ohne Uhrzeit" zu Zeilen mit Uhrzeit
            wichtig_paar = (r["kind"] == "event" and e["wichtig"]) or (
                prev["kind"] == "event" and prev["e"]["wichtig"])
            space = MIN_SPACE + (WICHTIG_SPACE if wichtig_paar else 0)
            if r["timed"] and prev["timed"]:
                dh = (r["dt"] - prev["dt"]).total_seconds() / 3600
                is_gap = dh >= gap_hours
                adv = GAP_SIZE if is_gap else min(dh * SCALE_PER_H, MAX_ADV)
                dot_y = max(prev_dot + adv, page["bottom"] + space + st.lh_text / 2)
            else:
                is_gap, dh = False, 0
                dot_y = page["bottom"] + space + (SEP_SPACE if sep else 0) + st.lh_text / 2
            if dot_y - st.lh_text / 2 + block_h > limit:
                page = new_page(MARGIN_TOP)
                page["days"].append({"y": MARGIN_TOP, "date": r["dt"].date(), "skipped": 0, "cont": True})
                dot_y = MARGIN_TOP + first_dot
            elif is_gap:
                page["gaps"].append({"y0": prev_dot, "y1": dot_y, "hours": dh})
            elif sep:
                page["seps"].append((page["bottom"] + dot_y - st.lh_text / 2) / 2)

        top = dot_y - st.lh_text / 2
        page["items"].append({"row": r, "y": dot_y, "top": top, "h": block_h,
                              "lines": lines, "meta": meta_lines})
        page["bottom"] = top + block_h
        prev, prev_dot = r, dot_y
    return pages


def _range_segments(pages, x_axis):
    """Je Seite die Balkenstücke der Zeitspannen: (y0, y1, Farbe, Lane, Start hier?, Ende hier?, Dot-x)."""
    pos = {}
    for pi, page in enumerate(pages):
        for it in page["items"]:
            pos[(id(it["row"]["e"]), it["row"]["kind"])] = (pi, it["y"])
    segs = [[] for _ in pages]
    for pi, page in enumerate(pages):
        for it in page["items"]:
            r = it["row"]
            if r["kind"] != "event" or r["e"]["end"] is None:
                continue
            e = r["e"]
            p0, y0 = pi, it["y"]
            p1, y1 = pos[(id(e), "end")]
            for cat, lane, x_dot in zip(e["cats"], e["lanes"], _dot_xs(e, x_axis)):
                for p in range(p0, p1 + 1):
                    top = y0 if p == p0 else pages[p]["content_top"]
                    bottom = y1 if p == p1 else pages[p]["bottom"] + 0.08
                    segs[p].append((top, bottom, cat, lane, p == p0, p == p1, x_dot))
    return segs


def _legend_rows(cats, st):
    rows, x, y = [], MARGIN_X, 0.0
    for c in cats:
        w = 0.2 + _text_width(c, st.fp_legend) + 0.18
        if x + w > PAGE_W - MARGIN_X and x > MARGIN_X:
            x, y = MARGIN_X, y + 0.18
        rows.append((x, y, c))
        x += w
    return rows, y


# ---------------------------------------------------------------- Zeichnen

def _new_figure(height):
    fig = plt.figure(figsize=(PAGE_W, height))
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, PAGE_W)
    ax.set_ylim(height, 0)
    ax.axis("off")
    fig.patch.set_facecolor("white")
    return fig, ax


def _draw_header(ax, st, settings, events, colors, legend):
    title = settings["project"] or "Zeitstrahl"
    ax.text(MARGIN_X, MARGIN_TOP + 0.12, title, fontsize=17 * (st.fs_text / 8.6), fontweight="bold",
            color=INK, va="baseline")
    sub = (f"{events[0]['dt']:%d.%m.%Y} – {events[-1]['dt']:%d.%m.%Y}   ·   {len(events)} Ereignisse   ·   "
           f"erstellt {datetime.now():%d.%m.%Y %H:%M} mit {PROGRAMM}")
    ax.text(MARGIN_X, MARGIN_TOP + 0.36, sub, fontsize=8, color=MUTED, va="baseline")
    rows, last_y = legend
    y0 = MARGIN_TOP + 0.6
    for x, y, c in rows:
        ax.plot(x + 0.05, y0 + y, "o", ms=6, color=colors[c])
        ax.text(x + 0.14, y0 + y, c, fontproperties=st.fp_legend, color=INK, va="center")
    line_y = y0 + last_y + 0.2
    ax.plot([MARGIN_X, PAGE_W - MARGIN_X], [line_y, line_y], color=FAINT, lw=0.8)
    return line_y + 0.18  # Beginn des Inhalts


def _header_height(legend):
    return MARGIN_TOP + 0.6 + legend[1] + 0.38


def _draw_footer(ax, settings, page_no, n_pages, height):
    y = height - 0.32
    ax.plot([MARGIN_X, PAGE_W - MARGIN_X], [y - 0.14, y - 0.14], color=FAINT, lw=0.6)
    ax.text(MARGIN_X, y, settings["project"] or "Zeitstrahl", fontsize=7, color=MUTED, va="center")
    ax.text(PAGE_W - MARGIN_X, y, f"{PROGRAMM}   ·   Seite {page_no} / {n_pages}", fontsize=7, color=MUTED,
            va="center", ha="right")


def _draw_page(ax, page, segs, st, colors, day_counts):
    items = page["items"]
    if not items:
        return

    # Achse
    ax.plot([st.x_axis, st.x_axis], [page["content_top"], page["bottom"] + 0.1], color=FAINT, lw=2, zorder=1,
            solid_capstyle="round")

    # Trennlinie nach dem Block "ohne Uhrzeit"
    for y in page["seps"]:
        ax.plot([MARGIN_X, PAGE_W - MARGIN_X], [y, y], color="#c3ccd5", lw=0.7, ls=(0, (3, 3)), zorder=1.2)

    # gestauchte Lücken
    for g in page["gaps"]:
        y0, y1 = g["y0"] + 0.1, g["y1"] - 0.1
        if y1 <= y0:
            continue
        ax.plot([st.x_axis, st.x_axis], [y0, y1], color="white", lw=3, zorder=1.5)
        ax.plot([st.x_axis, st.x_axis], [y0, y1], color=MUTED, lw=1, ls=(0, (1.5, 2.5)), zorder=1.6)
        ax.text(X_TIME, (y0 + y1) / 2, _gap_str(g["hours"]), fontsize=st.fs_meta, color=MUTED,
                ha="right", va="center", style="italic")

    # Tageskopfzeilen (Hintergrund über den Zeitspannen-Balken, damit das Datum lesbar bleibt)
    for d in page["days"]:
        y = d["y"]
        ax.add_patch(FancyBboxPatch((MARGIN_X - 0.1, y), PAGE_W - 2 * MARGIN_X + 0.2, DAY_H,
                                    boxstyle="round,pad=0,rounding_size=0.05", fc=DAY_BG, ec="none", zorder=2.5))
        label = f"{WOCHENTAGE[d['date'].weekday()]}, {d['date']:%d.%m.%Y}"
        if d["cont"]:
            label += "  (Fortsetzung)"
        ax.text(MARGIN_X + 0.08, y + DAY_H / 2, label, fontsize=st.fs_day, fontweight="bold", color=INK,
                va="center", zorder=3)
        n = day_counts.get(d["date"], 0)
        parts = [f"{n} Ereignis{'se' if n != 1 else ''}"] if n else []
        if d["skipped"] > 0:
            parts.append(f"{d['skipped']} Tag{'e' if d['skipped'] != 1 else ''} ohne Einträge davor")
        ax.text(PAGE_W - MARGIN_X - 0.08, y + DAY_H / 2, "  ·  ".join(parts), fontsize=st.fs_day_meta,
                color=MUTED, va="center", ha="right", zorder=3)

    # Zeitspannen: Klammer links der Achse – Querstrich zum Startpunkt, Balken, Querstrich zum Endring
    for y0, y1, cat, lane, has_start, has_end, x_dot in segs:
        xb = _lane_x(lane, st.x_axis)
        color = colors[cat]
        ax.plot([xb, xb], [y0, y1], color=color, lw=2.4, alpha=0.6, solid_capstyle="butt", zorder=2)
        for y, here in ((y0, has_start), (y1, has_end)):
            if here:
                ax.plot([xb, x_dot - 0.04], [y, y], color=color, lw=1.2, alpha=0.6, zorder=2)
        if not has_end:  # läuft auf der nächsten Seite weiter
            ax.plot(xb, y1, marker="v", ms=4, color=color, alpha=0.8, zorder=2)

    # Zeilen
    for i in items:
        r, e = i["row"], i["row"]["e"]
        y, top = i["y"], i["top"]
        xs = _dot_xs(e, st.x_axis)
        x_conn = xs[-1] + 0.07

        # Ohne Uhrzeit: Raute statt Punkt, Zeitangabe grau und kursiv
        marker = "o" if r["timed"] else "D"
        size = 1.0 if r["timed"] else 1.05
        time_style = "normal" if r["timed"] else "italic"

        if r["kind"] == "end":
            for x, cat in zip(xs, e["cats"]):
                ax.plot(x, y, marker, ms=6 * size, mfc="white", mec=colors[cat], mew=1.6, zorder=4)
            ax.plot([x_conn, st.x_label - 0.04], [y, y], color=CONNECTOR_MULTI, lw=0.8, ls=(0, (2, 2)), zorder=3)
            ax.text(X_TIME, y, _end_time_str(e), fontsize=st.fs_time, color=MUTED, ha="right", va="center",
                    fontweight="semibold", style=time_style, zorder=4)
            ax.text(st.x_label,y, i["lines"][0], fontproperties=st.fp_end, color=MUTED, va="center", zorder=4)
            continue

        box_x = st.x_label - 0.11
        if e["wichtig"]:
            box_y, box_h = top - 0.04, i["h"] + 0.02
            box = FancyBboxPatch((box_x, box_y), PAGE_W - MARGIN_X - box_x - 0.05, box_h,
                                 boxstyle="round,pad=0,rounding_size=0.04",
                                 fc=WICHTIG_BG, ec=WICHTIG_EDGE, lw=0.5, zorder=2)
            ax.add_patch(box)
            bar = FancyBboxPatch((box_x, box_y), 0.035, box_h, boxstyle="square,pad=0",
                                 fc=WICHTIG_ACCENT, ec="none", zorder=2.1)
            ax.add_patch(bar)
            bar.set_clip_path(box)
        for j, (x, cat) in enumerate(zip(xs, e["cats"])):
            ax.plot(x, y, marker, ms=(9 if e["wichtig"] else 6.5) * size, color=colors[cat],
                    mec="white", mew=1.3, zorder=4 + j * 0.01)
        conn_color = colors[e["cats"][0]] if len(xs) == 1 else CONNECTOR_MULTI
        conn_end = box_x - 0.02 if e["wichtig"] else st.x_label - 0.04
        if conn_end > x_conn:
            ax.plot([x_conn, conn_end], [y, y], color=conn_color, lw=0.8, alpha=0.6, zorder=3)
        ax.text(X_TIME, y, _time_str(e), fontsize=st.fs_time, color=INK if e["has_time"] else MUTED,
                ha="right", va="center", fontweight="semibold", style=time_style, zorder=4, linespacing=1.1)
        if i["lines"]:
            ax.text(st.x_label,top, "\n".join(i["lines"]), fontproperties=st.fp_text_bold if e["wichtig"]
                    else st.fp_text, color=INK, va="top", linespacing=1.32, zorder=4)
        if i["meta"]:
            ax.text(st.x_label,top + max(len(i["lines"]), 1) * st.lh_text + 0.01, "\n".join(i["meta"]),
                    fontproperties=st.fp_meta, color=MUTED, va="top", linespacing=1.35, zorder=4)


def _used_categories(events, colors):
    used = {c for e in events for c in e["cats"]}
    return [c for c in colors if c in used]


def _day_counts(events):
    counts = {}
    for e in events:
        counts[e["dt"].date()] = counts.get(e["dt"].date(), 0) + 1
    return counts


def _prepare(events, colors, settings, page_h):
    st = Style(settings["scale"], _assign_lanes(events))
    legend = _legend_rows(_used_categories(events, colors), st)
    pages = layout(_build_rows(events), st, settings["gap_hours"], _header_height(legend), page_h=page_h)
    for p in pages:
        p["content_top"] = p["days"][0]["y"] + DAY_H if p["days"] else p["items"][0]["top"]
    return st, legend, pages, _range_segments(pages, st.x_axis)


def save_png(events, colors, settings, path):
    st, legend, pages, segs = _prepare(events, colors, settings, None)
    page = pages[0]
    height = page["bottom"] + 0.5
    fig, ax = _new_figure(height)
    _draw_header(ax, st, settings, events, colors, legend)
    _draw_page(ax, page, segs[0], st, colors, _day_counts(events))
    fig.savefig(path, dpi=DPI, facecolor="white",
                metadata={"Software": PROGRAMM, "Title": settings["project"] or "Zeitstrahl"})
    plt.close(fig)


def save_pdf(events, colors, settings, path):
    st, legend, pages, segs = _prepare(events, colors, settings, PAGE_H)
    counts = _day_counts(events)
    with PdfPages(path, metadata={"Creator": PROGRAMM, "Title": settings["project"] or "Zeitstrahl"}) as pdf:
        for n, page in enumerate(pages, start=1):
            fig, ax = _new_figure(PAGE_H)
            if n == 1:
                _draw_header(ax, st, settings, events, colors, legend)
            _draw_page(ax, page, segs[n - 1], st, colors, counts)
            _draw_footer(ax, settings, n, len(pages), PAGE_H)
            pdf.savefig(fig, facecolor="white")
            plt.close(fig)
    return len(pages)


def _eigenes_fenster():
    """True, wenn die exe per Doppelklick läuft: Das Konsolenfenster gehört dann nur ihr und
    ginge am Ende sofort zu. Aus cmd/PowerShell gestartet hängt die Shell mit an der Konsole."""
    if not getattr(sys, "frozen", False) or os.name != "nt":
        return False
    try:
        import ctypes
        ids = (ctypes.c_uint * 16)()
        n = ctypes.windll.kernel32.GetConsoleProcessList(ids, len(ids))
    except Exception:
        return True
    return n <= 2  # exe (--onefile) = Starter + Programm; gemessen: Doppelklick 2, aus einer Shell 4–5


def _warten_auf_enter():
    try:
        input("\nEnter drücken zum Schließen …")
    except (EOFError, KeyboardInterrupt):
        pass


def main():
    code = 0
    try:
        run()
    except Abbruch as ex:
        print(f"\nFehler: {ex}")
        code = 1
    except KeyboardInterrupt:
        print("\nAbgebrochen.")
        sys.exit(1)  # bewusst beendet: nicht noch auf Enter warten
    except Exception:
        print("\nUnerwarteter Fehler – technische Details:\n")
        traceback.print_exc(file=sys.stdout)
        code = 1
    if _eigenes_fenster():
        _warten_auf_enter()
    sys.exit(code)


def _programmordner():
    # exe: Ordner der exe selbst (nicht der temporäre Entpack-Ordner); Skript: Ordner der .py
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


@contextmanager
def _schreiben(pfad):
    """Schreibfehler (keine Rechte, gesperrt, Datenträger voll) als verständliche Meldung."""
    try:
        yield
    except PermissionError:
        raise Abbruch(f"Keine Berechtigung zum Schreiben: {pfad}\n"
                      "Die Excel-Datei in einen Ordner legen, in dem gespeichert werden darf "
                      "(z. B. unter Dokumente), und von dort starten.") from None
    except OSError as ex:
        if ex.errno != errno.ENOSPC:
            raise
        raise Abbruch(f"Datenträger voll, nicht gespeichert: {pfad}") from None


def run():
    print(PROGRAMM)
    if len(sys.argv) > 1 and sys.argv[1] in ("--version", "-v", "-V"):
        return
    # Angegebener Pfad zählt ab dem aktuellen Ordner, ohne Angabe liegt die Datei neben dem Programm
    if len(sys.argv) > 1:
        path = os.path.abspath(sys.argv[1])
    else:
        path = os.path.join(_programmordner(), "Zeitstrahl.xlsx")
    events, colors, settings, stats = load_excel(path)
    for zeile in zusammenfassung(stats, events, os.path.basename(path)) + hinweise_text(stats["hinweise"]):
        print(zeile)
    if not events:
        raise Abbruch("Keine Ereignisse gefunden.\n" + keine_ereignisse_grund(stats, settings))

    # Ausgabe in "output" neben der Excel-Datei, unabhängig davon, von wo das Programm gestartet wurde
    ordner = os.path.join(os.path.dirname(path), "output")
    with _schreiben(ordner):
        os.makedirs(ordner, exist_ok=True)
    base = os.path.join(ordner, f"{datetime.now():%Y%m%d_%H%M%S}_Zeitstrahl")
    fmt = settings["file_format"]
    beide = {"beide", "beides"}
    if fmt in {"png"} | beide:
        with _schreiben(f"{base}.png"):
            save_png(events, colors, settings, f"{base}.png")
        print(f"PNG gespeichert: {base}.png")
    if fmt in {"pdf"} | beide:
        with _schreiben(f"{base}.pdf"):
            n = save_pdf(events, colors, settings, f"{base}.pdf")
        print(f"PDF gespeichert: {base}.pdf ({n} Seiten)")


if __name__ == "__main__":
    main()
