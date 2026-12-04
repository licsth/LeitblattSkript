import csv
import argparse
import os
import math
import shutil
import unicodedata
from odf import teletype
from odf.opendocument import load
from odf.element import Element
from odf.table import Table, TableRow, TableColumn, TableCell, CoveredTableCell
from odf.text import P
from odf.style import (Style, MasterPage, PageLayout, PageLayoutProperties, TableColumnProperties,
                       TableCellProperties, ParagraphProperties, TextProperties)
import subprocess


# ----------------------------
# Argumente
# ----------------------------

def parse_args():
    parser = argparse.ArgumentParser()
    parser.add_argument("csvfiles", help="File path(s) to participant data (.csv, .txt or .ods)", nargs="+")
    parser.add_argument("--numTasks", type=int, default=0, help="Number of tasks, >= 3")
    parser.add_argument("--minSheets", type=int, default=0, help="Generate at least this many sheets, even if not necessary based on participant count "
                                                                 "(per file with --files separate)")
    parser.add_argument("--offset", type=int, default=0, help="Start the numbering of participants at this number. The numbering of sheets will start accordingly.")
    parser.add_argument("--files", choices=["combine", "separate"], default="combine",
                        help="combine: participants from all files form one dataset (default); separate: each file is sorted "
                             "and split into sheets on its own and starts a new sheet, while participant and sheet numbers "
                             "continue across files")
    parser.add_argument("--sort", action="store_true", help="Sort participants alphabetically (same as --sortBy name); "
                                                            "across all files, or within each file with --files separate")
    parser.add_argument("--sortBy", choices=["name", "matnr"],
                        help="Sort participants by name or by Matrikelnummer; "
                             "across all files, or within each file with --files separate")
    parser.add_argument("--split", choices=["fill", "even"], default="fill",
                        help="fill: fill sheets with 20 participants each, last sheet gets the rest (default); even: distribute participants evenly across sheets")
    parser.add_argument("--checkboxes", action=argparse.BooleanOptionalAction, default=True,
                        help="Show the 'Sortiert?' and 'Überprüft?' checkboxes at the top of each sheet "
                             "(on by default, turn off with --no-checkboxes)")
    parser.add_argument("--sortRange", action=argparse.BooleanOptionalAction, default=True,
                        help="Show the first and last sort key of each sheet in large print to the right of the table "
                             "(Matrikelnummer with --sortBy matnr, otherwise Nachname; "
                             "on by default, turn off with --no-sortRange)")
    parser.add_argument("--pdf", action="store_true",
                        help="Generate PDF file with all sheets (requires LibreOffice in PATH)")
    parser.add_argument("--pdfOnly", action="store_true",
                        help="Only keep the PDF: implies --pdf and deletes the generated .ods file afterwards")
    parser.add_argument("--fancyxlsx", action="store_true",
                        help="Also generate an .xlsx file for entering the points: all participants grouped by "
                             "Stapel-Nr., with sums, grades, a grade table, statistics and a grade chart "
                             "(requires openpyxl)")
    args = parser.parse_args()
    if args.pdfOnly:
        args.pdf = True
    return args

def load_template():
    template_path = os.path.join(os.path.dirname(__file__), "data", "template.ods")
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template file not found: {template_path}")
    return template_path

# ----------------------------
# Eingabedateien einlesen (CSV/TXT oder ODS)
# ----------------------------

def read_csv_rows(filename):
    """Read a ;- or tab-separated file into a list of rows (lists of strings)."""
    with open(filename, "r", encoding="iso-8859-1", newline="") as f:
        # Sample lesen für Delimiter-Erkennung
        sample = f.read(4096)
        f.seek(0)
        dialect = csv.Sniffer().sniff(sample, delimiters=";\t")
        return list(csv.reader(f, dialect))


def read_ods_rows(filename):
    """Read the first sheet of an .ods file into a list of rows (lists of strings)."""
    sheet = load(filename).spreadsheet.getElementsByType(Table)[0]
    result = []
    for row in sheet.getElementsByType(TableRow):
        values = []
        pending_empty = 0  # leere Zellen erst einfügen, wenn noch ein Wert folgt
        for cell in row.childNodes:
            if cell.qname[1] not in ("table-cell", "covered-table-cell"):
                continue
            repeat = int(cell.getAttribute("numbercolumnsrepeated") or 1)
            text = "\n".join(teletype.extractText(p) for p in cell.getElementsByType(P))
            if text.strip():
                values.extend([""] * pending_empty)
                pending_empty = 0
                values.extend([text] * repeat)
            else:
                pending_empty += repeat
        if not values:
            # Leere (oft tausendfach wiederholte) Zeilen nicht aufblähen
            result.append([])
            continue
        result.extend([values] * int(row.getAttribute("numberrowsrepeated") or 1))
    return result


def read_file(filename):
    """Read one participant file into (rows as dicts, exam name).

    The exam name comes from the metadata row of .csv/.txt files; if there is none (.ods files)
    or it is empty, the file name without extension is used."""
    klausurname = ""
    if filename.lower().endswith(".ods"):
        # ODS: erste Zeile = Header, keine Meta-Zeile (kein Klausurname)
        table = read_ods_rows(filename)
        if not table:
            raise ValueError(f"{filename}: expected a header row")
        header, *data_rows = table
    else:
        # CSV/TXT: erste Zeile = Meta-Zeile, zweite Zeile = Header
        table = read_csv_rows(filename)
        if len(table) < 2:
            raise ValueError(f"{filename}: expected a metadata row and a header row")
        meta_row, header, *data_rows = table
        klausurname = meta_row[1].strip() if len(meta_row) > 1 else ""

    rows = []
    for values in data_rows:
        if not any(v.strip() for v in values):
            continue  # Leerzeilen überspringen
        values = values + [""] * (len(header) - len(values))
        rows.append(dict(zip(header, values)))
    if not klausurname:
        klausurname = os.path.splitext(os.path.basename(filename))[0]
    return rows, klausurname


def read_groups(filenames, combine=True):
    """Read all files into a list of (rows, exam name) groups, each of which gets its own set of sheets.

    combine=True: one group with the participants of all files and the exam name of the first file;
    combine=False: one group per file, with that file's exam name."""
    per_file = [read_file(filename) for filename in filenames]
    if not combine:
        return per_file
    all_rows = [row for rows, _ in per_file for row in rows]
    return [(all_rows, per_file[0][1])]


def prepare_data(rows, sort_by=None, offset=0, number_offset=0):
    """Build the participant entries of one group, sort them and number them.

    Generated numbers start at offset + 1; existing Prüfungsnummern (only kept when not sorting)
    are shifted by number_offset."""
    prepared = []
    one_has_number = False
    for row in rows:
        vorname = (row.get("Vorname") or "").strip()
        mittelname = (row.get("Mittelname") or "").strip()
        full_vorname = f"{vorname} {mittelname}".strip()
        if row.get("Prüfungsnummer", "").strip():
            one_has_number = True
        
        prepared.append({
            "Name": get_required(row, "Name", "Nachname"),
            "Vorname": full_vorname,
            "Matrikelnummer": get_required(row, "Matrikelnummer", "MatNr"),
            "Nummer": int(row.get("Prüfungsnummer", "").strip()) + number_offset if row.get("Prüfungsnummer", "").strip() else ""
        })

    def german_sort_key(s):
        return s.lower().translate(str.maketrans({
            "ä": "a",
            "ö": "o",
            "ü": "u",
            "ß": "ss",
        }))

    if sort_by == "name":
        prepared.sort(key=lambda x: (
            german_sort_key(x["Name"]),
            german_sort_key(x["Vorname"])
        ))
    elif sort_by == "matnr":
        prepared.sort(key=matnr_sort_key)

    if sort_by or not one_has_number:
        for i, row in enumerate(prepared, start=1+offset):
            row["Nummer"] = i

    return prepared


def get_required(row, *names):
    """Return the stripped value of the first of `names` present as a column in `row`."""
    for name in names:
        if name in row:
            return (row[name] or "").strip()
    raise KeyError(f"Missing column: expected one of {', '.join(names)}")


def matnr_sort_key(student):
    """Sort numeric Matrikelnummern by value; non-numeric or empty ones go last."""
    matnr = student["Matrikelnummer"]
    if matnr.isdigit():
        return (0, int(matnr), "")
    return (1, 0, matnr)



# ----------------------------
# Aufteilen
# ----------------------------

def split_into_chunks(data, min_sheets, mode="fill", max_per_sheet=20):
    total = len(data)
    needed = math.ceil(total / max_per_sheet)
    sheets = max(min_sheets, needed)

    # Mehr Blätter als nötig (--minSheets): immer gleichmäßig verteilen
    if mode == "even" or sheets > needed:
        # Gleichmäßig verteilen: Größen unterscheiden sich höchstens um 1
        base, extra = divmod(total, sheets) if sheets else (0, 0)
        sizes = [base + (1 if i < extra else 0) for i in range(sheets)]
    else:
        # Auffüllen: alle Blätter voll, das letzte bekommt den Rest
        sizes = [max(0, min(max_per_sheet, total - i * max_per_sheet)) for i in range(sheets)]

    chunks = []
    start = 0
    for size in sizes:
        chunks.append(data[start:start + size])
        start += size
    return chunks


# ----------------------------
# ODS beschreiben
# ----------------------------

def write_to_ods(template_path, output_path, students, klausurname, num_tasks, sheet_number, checkboxes=False,
                 sort_range=None):
    shutil.copy(template_path, output_path)

    doc = load(output_path)
    sheet = doc.spreadsheet.getElementsByType(Table)[0]
    # reset name of the sheet
    sheet.setAttribute("name", f"Sheet{sheet_number}")
    rows = sheet.getElementsByType(TableRow)

    

    # -------------------------------------
    # 1️⃣ Titel in A1 setzen
    # -------------------------------------
    first_row = rows[0]
    first_row_cells = first_row.getElementsByType(TableCell)

    set_cell(first_row_cells[0], f"Ergebnisse {klausurname}")

    # Checkboxen ("Sortiert? □", "Überprüft? □") nur behalten, wenn gewünscht
    if not checkboxes:
        remove_checkboxes(first_row_cells)

    # Sheet-Nummer in letzte Spalte von Zeile 1
    last_cell = first_row_cells[-2]
    set_cell(last_cell, f"{sheet_number}")

    start_row_index = 3  # Zeile 4 (0-basiert)
    num_duplications = num_tasks - 3

    for i in range(num_duplications):
        new_column = TableColumn()
        template_column = sheet.getElementsByType(TableColumn)[4]
        new_column.setAttribute("stylename", template_column.getAttribute("stylename"))
        sheet.insertBefore(new_column, template_column)  # Am Ende der Spalten einfügen
        for row in rows:
            cells = row.getElementsByType(TableCell)
            dupulcation_index = 5 if len(cells) >= 6 else 1
            if len(cells) < dupulcation_index + 1:
                continue  # Nicht genug Zellen, überspringen
            copy_cell = cells[dupulcation_index]
            new_cell = TableCell()
            new_cell.setAttribute("stylename", copy_cell.getAttribute("stylename"))
            row.insertBefore(new_cell, copy_cell)
    
    header_row = rows[start_row_index - 1]
    header_cells = header_row.getElementsByType(TableCell)
    for excercise in range(num_duplications+2):
        set_cell(header_cells[excercise+5], f"{excercise + 2}.")

    for i, student in enumerate(students):
        row = rows[start_row_index + i]
        cells = row.getElementsByType(TableCell)

        # A-D setzen
        set_cell(cells[0], str(student["Nummer"]))
        set_cell(cells[1], student["Name"])
        set_cell(cells[2], student["Vorname"])
        set_cell(cells[3], student["Matrikelnummer"])

    # Erster/letzter Sortierschlüssel rechts neben dem Tabellenkörper
    if sort_range:
        add_sort_range(doc, sheet, rows, start_row_index, *sort_range,
                       num_tasks=max(3, num_tasks))

    doc.save(output_path)


# ----------------------------
# Sortierbereich ("erster - letzter") neben der Tabelle
# ----------------------------

def sheet_sort_ranges(chunks, key):
    """For every sheet the (first, last) label shown next to the table (None for sheets without participants).

    Names: the shortest prefixes of the first/last Nachname that still tell neighbouring sheets apart.
    Matrikelnummern: between two sheets the number with the most trailing zeros is chosen as boundary;
    it is the first label of the next sheet, boundary - 1 (ending in 9s) the last label of the previous one."""
    filled = [(chunk[0][key], chunk[-1][key]) for chunk in chunks if chunk]
    if not filled:
        return [None] * len(chunks)
    numeric = key == "Matrikelnummer" and all(v.isdigit() for pair in filled for v in pair)

    # Außenränder: erster/letzter Schlüssel insgesamt haben keinen Nachbarn
    if numeric:
        first_labels = [round_down_leading_digit(filled[0][0])]
        last_labels = []
    else:
        first_labels = [filled[0][0][:1]]
        last_labels = []
    for (_, last), (first, _) in zip(filled, filled[1:]):
        if numeric:
            last_label, first_label = number_boundary(last, first)
        else:
            last_label, first_label = shortest_prefix(last, first), shortest_prefix(first, last)
        last_labels.append(last_label)
        first_labels.append(first_label)
    last_labels.append(round_up_leading_digit(filled[-1][1]) if numeric else filled[-1][1][:1])

    labels = iter(zip(first_labels, last_labels))
    return [next(labels) if chunk else None for chunk in chunks]


def fold_char(c):
    """Character as compared for sorting: lower case, without umlauts/accents."""
    c = c.lower()
    if c == "ß":
        return "s"
    return unicodedata.normalize("NFD", c)[0]


def shortest_prefix(value, neighbour):
    """Shortest prefix of `value` that differs from `neighbour` (at least one character)."""
    common = 0
    while (common < min(len(value), len(neighbour))
           and fold_char(value[common]) == fold_char(neighbour[common])):
        common += 1
    return value[:common + 1]


def number_boundary(last, first):
    """(last label, first label) for the boundary between two sheets ending with `last` and starting with `first`:
    the boundary is the number in (last, first] with the most trailing zeros (the largest of those, i.e. `first`
    rounded down); the previous sheet ends at boundary - 1."""
    low, high = int(last), int(first)
    if low >= high:
        return last, first  # unsortiert oder doppelt: keine sinnvolle Grenze
    step = 1
    while (high // (step * 10)) * (step * 10) > low:
        step *= 10
    boundary = (high // step) * step
    return str(boundary - 1).zfill(len(last)), str(boundary).zfill(len(first))


def round_down_leading_digit(value):
    """2261850 -> 2000000"""
    return value[0] + "0" * (len(value) - 1)


def round_up_leading_digit(value):
    """3803547 -> 3999999"""
    return value[0] + "9" * (len(value) - 1)


BODY_ROWS = 20              # Teilnehmerzeilen im Template
SORT_RANGE_FONT_SIZE = "40pt"
SORT_RANGE_COLUMN_STYLE = "coSortRange"
SORT_RANGE_CELL_STYLE = "ceSortRange"


def add_sort_range(doc, sheet, rows, start_row_index, first, last, num_tasks):
    """Put "first / - / last" in one merged cell spanning all body rows, in the column after the table."""
    # Spalten: A-D, Aufgaben, Σ, Note, Bemerkung, schmale Trennspalte -> danach unsere Spalte
    col = 4 + num_tasks + 4

    used_width = sum(column_widths_cm(doc, sheet, col))
    width = max(2.0, printable_width_cm(doc, sheet) - used_width - 0.2)
    add_style(doc, Style(name=SORT_RANGE_COLUMN_STYLE, family="table-column"),
              TableColumnProperties(columnwidth=f"{width:.3f}cm", breakbefore="auto"))
    add_style(doc, Style(name=SORT_RANGE_CELL_STYLE, family="table-cell", parentstylename="Default"),
              TableCellProperties(verticalalign="middle", shrinktofit="true", wrapoption="no-wrap", padding="0.3cm"),
              ParagraphProperties(textalign="center"),
              TextProperties(fontsize=SORT_RANGE_FONT_SIZE, fontweight="bold",
                             fontsizeasian=SORT_RANGE_FONT_SIZE, fontweightasian="bold",
                             fontsizecomplex=SORT_RANGE_FONT_SIZE, fontweightcomplex="bold"))
    column_at(sheet, col).setAttribute("stylename", SORT_RANGE_COLUMN_STYLE)

    cell = cell_at(rows[start_row_index], col)
    cell.setAttribute("stylename", SORT_RANGE_CELL_STYLE)
    cell.setAttribute("numberrowsspanned", str(BODY_ROWS))
    cell.setAttribute("numbercolumnsspanned", "1")
    cell.setAttribute("valuetype", "string")
    for child in list(cell.childNodes):
        cell.removeChild(child)
    for line in (str(first), "-", str(last)):
        cell.addElement(P(text=line))

    # Die übrigen Zellen des Bereichs werden zu überdeckten Zellen
    for row in rows[start_row_index + 1:start_row_index + BODY_ROWS]:
        old = cell_at(row, col)
        row.insertBefore(CoveredTableCell(), old)
        row.removeChild(old)

    # Druckbereich fest bis zu unserer Spalte: sonst hängt LibreOffice eine leere Seite an,
    # sobald der große Text die Spaltenbreite (fast) erreicht
    name = sheet.getAttribute("name")
    last_row = start_row_index + BODY_ROWS + 1  # inkl. "Namenszeichen"-Zeile, 1-basiert
    sheet.setAttribute("printranges", f"${name}.$A$1:.${column_letter(col)}${last_row}")


def column_letter(index):
    """0 -> A, 25 -> Z, 26 -> AA"""
    letters = ""
    index += 1
    while index:
        index, rest = divmod(index - 1, 26)
        letters = chr(ord("A") + rest) + letters
    return letters


def add_style(doc, style, *properties):
    for prop in properties:
        style.addElement(prop)
    doc.automaticstyles.addElement(style)


def split_repeated(parent, element, index, attr):
    """Split a repeated element (`attr` = repeat attribute) so that its `index`-th copy is a standalone element; return it."""
    count = int(element.getAttribute(attr) or 1)
    if count == 1:
        return element

    def copy(n):
        new = Element(qname=element.qname)
        for key, value in element.attributes.items():
            new.attributes[key] = value
        if n > 1:
            new.setAttribute(attr, str(n))
        else:
            new.removeAttribute(attr)
        return new

    # Das Original wird zum Ziel; Kopien davor/danach übernehmen die restlichen Wiederholungen.
    # (Das Original nicht entfernen: odfpy kennt neu erzeugte Elemente nicht in seinen Caches.)
    before, after = index, count - index - 1
    if after > 0:
        siblings = parent.childNodes
        position = siblings.index(element)
        following = siblings[position + 1] if position + 1 < len(siblings) else None
        parent.insertBefore(copy(after), following)
    if before > 0:
        parent.insertBefore(copy(before), element)
    element.removeAttribute(attr)
    return element


def element_at(parent, kinds, index, attr):
    pos = 0
    for element in list(parent.childNodes):
        if element.qname[1] not in kinds:
            continue
        count = int(element.getAttribute(attr) or 1)
        if pos + count > index:
            return split_repeated(parent, element, index - pos, attr)
        pos += count
    raise IndexError(f"No element at position {index}")


def cell_at(row, index):
    """Cell at logical column `index` of `row`, splitting repeated cells as needed."""
    return element_at(row, ("table-cell", "covered-table-cell"), index, "numbercolumnsrepeated")


def column_at(sheet, index):
    """Column definition at logical column `index`, splitting repeated columns as needed."""
    return element_at(sheet, ("table-column",), index, "numbercolumnsrepeated")


def length_cm(value):
    units = {"cm": 1.0, "mm": 0.1, "in": 2.54, "pt": 2.54 / 72, "pc": 2.54 / 6}
    for unit, factor in units.items():
        if value.endswith(unit):
            return float(value[:-len(unit)]) * factor
    raise ValueError(f"Unknown length: {value}")


def style_property(doc, name, family, prop_type, attr):
    for style in doc.automaticstyles.getElementsByType(Style):
        if style.getAttribute("name") == name and style.getAttribute("family") == family:
            for prop in style.getElementsByType(prop_type):
                value = prop.getAttribute(attr)
                if value:
                    return value
    return None


def column_widths_cm(doc, sheet, count):
    """Widths of the first `count` columns of the sheet."""
    widths = []
    for column in sheet.getElementsByType(TableColumn):
        width = style_property(doc, column.getAttribute("stylename"), "table-column",
                               TableColumnProperties, "columnwidth")
        widths += [length_cm(width) if width else 0.0] * int(column.getAttribute("numbercolumnsrepeated") or 1)
        if len(widths) >= count:
            break
    return widths[:count]


def printable_width_cm(doc, sheet):
    """Page width minus left/right margins of the sheet's page style."""
    master_name = None
    for style in doc.automaticstyles.getElementsByType(Style):
        if style.getAttribute("name") == sheet.getAttribute("stylename"):
            master_name = style.getAttribute("masterpagename")
    layout_name = next((m.getAttribute("pagelayoutname") for m in doc.masterstyles.getElementsByType(MasterPage)
                        if m.getAttribute("name") == master_name), None)
    for layout in doc.automaticstyles.getElementsByType(PageLayout):
        if layout.getAttribute("name") == layout_name:
            props = layout.getElementsByType(PageLayoutProperties)[0]
            return (length_cm(props.getAttribute("pagewidth"))
                    - length_cm(props.getAttribute("marginleft"))
                    - length_cm(props.getAttribute("marginright")))
    raise ValueError("Could not determine the page width of the template")


CHECKBOX_CHAR = "□"


def remove_checkboxes(cells):
    """Empty every cell whose text contains a checkbox; keep the cell itself (and its style) so the layout stays the same."""
    for cell in cells:
        text = "".join(teletype.extractText(p) for p in cell.getElementsByType(P))
        if CHECKBOX_CHAR not in text:
            continue
        for child in list(cell.childNodes):
            cell.removeChild(child)
        # Zelle wieder als leer markieren (office:value-type / calcext:value-type)
        for key in list(cell.attributes):
            if key[1] == "value-type":
                del cell.attributes[key]


def set_cell(cell, value):
    # Alten Inhalt löschen
    for child in list(cell.childNodes):
        cell.removeChild(child)

    cell.addElement(P(text=value))

def convert_to_pdf(path):
    # Liste der möglichen Pfade zu soffice
    possible_paths = [
        "soffice",  # Standard: im PATH
        "/Applications/LibreOffice.app/Contents/MacOS/soffice"  # macOS Standard
    ]

    for lo_path in possible_paths:
        try:
            subprocess.run(
                [
                    lo_path,
                    "--headless",
                    "--convert-to", "pdf",
                    "--outdir", os.path.dirname(path),
                    path,
                ],
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL
            )
            # Erfolgreich → Funktion beenden
            return
        except FileNotFoundError:
            continue  # Nächster Pfad
        except subprocess.CalledProcessError:
            print(f"PDF conversion failed for {path}")
            return

    # Wenn keiner der Pfade funktioniert hat
    print("LibreOffice (soffice) not found. Please install it or add it to your PATH.")


def combine_ods(ods_files, output_path):
    if not ods_files:
        print("No ODS files to combine.")
        return

    # Lade das erste Dokument als Basis
    base_doc = load(ods_files[0])
    # base_sheet = base_doc.spreadsheet.getElementsByType(Table)[0]

    for ods_file in ods_files[1:]:
        doc = load(ods_file)
        sheet = doc.spreadsheet.getElementsByType(Table)[0]
        base_doc.spreadsheet.addElement(sheet)
        
    base_doc.save(output_path)

# ----------------------------
# XLSX zum Eintragen der Punkte (--fancyxlsx)
# ----------------------------

XLSX_GRADES = [1.0, 1.3, 1.7, 2.0, 2.3, 2.7, 3.0, 3.3, 3.7, 4.0, 5.0]
XLSX_PASS_GRADE = 4.0
XLSX_RED_MARGIN = 2           # Σ höchstens so viele Punkte unter der 4.0-Grenze -> rot
XLSX_ROW_HEIGHT_PT = 15       # feste Zeilenhöhe, damit die Stapel-Nr. gleichmäßig verteilt werden kann
XLSX_STAPEL_FONT_PT = 18
XLSX_STAPEL_LINE_PT = 22      # ungefähre Höhe einer Textzeile in XLSX_STAPEL_FONT_PT
XLSX_STAPEL_MAX_REPEAT = 3
XLSX_STAPEL_ROWS_PER_REPEAT = 7


def write_fancy_xlsx(output_path, stapel, num_tasks):
    """Write an .xlsx file for entering the points.

    `stapel` is a list of (Stapel-Nr., participants) in sheet order. Sheet "Ergebnisse" lists all
    participants (merged Stapel-Nr., Nr., names, Matrikelnummer, one column per task, Σ, Note, Einsicht);
    sheet "Statistik" holds the grade thresholds to fill in, the number of each grade, statistics and a chart.
    A grade is "A" while no points are entered, "?" while only some are, and computed once all are."""
    try:
        from openpyxl import Workbook
        from openpyxl.chart import BarChart, Reference
        from openpyxl.chart.label import DataLabelList
        from openpyxl.formatting.rule import FormulaRule
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter as col
    except ImportError:
        print("openpyxl not found, could not create the .xlsx file. Install it with: pip install openpyxl")
        return

    stapel = [(nr, students) for nr, students in stapel if students]
    if not stapel:
        print("No participants, no .xlsx file created.")
        return

    thin, thick = Side(style="thin"), Side(style="medium")
    box = Border(thin, thin, thin, thin)
    header_border = Border(thin, thin, thick, thick)
    bold = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="D9D9D9")
    input_fill = PatternFill("solid", fgColor="FFF2CC")
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "Ergebnisse"
    st = wb.create_sheet("Statistik")

    def header(sheet, row, column, text):
        cell = sheet.cell(row, column, text)
        cell.font, cell.fill, cell.alignment, cell.border = bold, header_fill, center, header_border

    def styled(cell, alignment=center, font=None, number_format=None, fill=None, border=box):
        cell.alignment, cell.border = alignment, border
        if font:
            cell.font = font
        if number_format:
            cell.number_format = number_format
        if fill:
            cell.fill = fill
        return cell

    # Spalten "Ergebnisse"
    c_stapel, c_nr, c_name, c_vorname, c_matnr, c_task1 = 1, 2, 3, 4, 5, 6
    c_sum = c_task1 + num_tasks
    c_note = c_sum + 1
    c_einsicht = c_note + 1
    first_row = 2
    last_row = first_row + sum(len(students) for _, students in stapel) - 1
    avg_row = last_row + 1

    # Notentabelle "Statistik": Note | Punkte | Anzahl, darunter A, ?, Gesamt
    g_note, g_pts, g_cnt, g_pct = 1, 2, 3, 4
    g_first = 2
    g_last_grade = g_first + len(XLSX_GRADES) - 1
    g_a, g_q, g_total = g_last_grade + 1, g_last_grade + 2, g_last_grade + 3
    g_pass = g_first + XLSX_GRADES.index(XLSX_PASS_GRADE)

    def absolute(sheet, column, row1, row2=None):
        ref = f"'{sheet.title}'!${col(column)}${row1}"
        return ref if row2 is None else f"{ref}:${col(column)}${row2}"

    grade_range = absolute(st, g_note, g_first, g_last_grade)
    points_range = absolute(st, g_pts, g_first, g_last_grade)
    pass_points = absolute(st, g_pts, g_pass)
    note_col = absolute(ws, c_note, first_row, last_row)
    sum_col = absolute(ws, c_sum, first_row, last_row)

    # ---- Ergebnisse ----
    for column, text in enumerate(["Stapel-Nr.", "Nr.", "Nachname", "Vorname", "Matrikel-Nr."]
                                  + [f"{i}." for i in range(1, num_tasks + 1)]
                                  + ["Σ", "Note", "Einsicht"], start=1):
        header(ws, 1, column, text)

    row = first_row
    single_rows = []
    for stapel_nr, students in stapel:
        top = row
        for student in students:
            nummer = student["Nummer"]
            styled(ws.cell(row, c_nr, None if nummer == "" else nummer))
            styled(ws.cell(row, c_name, student["Name"]), left)
            styled(ws.cell(row, c_vorname, student["Vorname"]), left)
            styled(ws.cell(row, c_matnr, student["Matrikelnummer"]), left)
            for column in range(c_task1, c_sum):
                styled(ws.cell(row, column), fill=input_fill)
            tasks = f"{col(c_task1)}{row}:{col(c_sum - 1)}{row}"
            styled(ws.cell(row, c_sum, f'=IF(COUNT({tasks})=0,"",SUM({tasks}))'), font=bold)
            # A: keine Punkte; ?: noch nicht alle Punkte; leer: Notengrenzen noch nicht vollständig
            styled(ws.cell(row, c_note,
                           f'=IF(COUNT({tasks})=0,"A",IF(COUNT({tasks})<{num_tasks},"?",'
                           f'IF(COUNT({points_range})<{len(XLSX_GRADES)},"",'
                           f'INDEX({grade_range},COUNTIF({points_range},">"&{col(c_sum)}{row})+1))))'),
                   font=bold, number_format="0.0")
            styled(ws.cell(row, c_einsicht))
            row += 1
        size = row - top
        if size == 1:
            single_rows.append(top)

        # Stapel-Nr. in einer verbundenen Zelle, bis zu 3-mal in gleichen Abständen;
        # eine Zeile der großen Schrift ist höher als eine Tabellenzeile -> weniger Textzeilen als Tabellenzeilen
        repeat = min(XLSX_STAPEL_MAX_REPEAT, math.ceil(size / XLSX_STAPEL_ROWS_PER_REPEAT))
        num_lines = max(repeat, int(size * XLSX_ROW_HEIGHT_PT / XLSX_STAPEL_LINE_PT))
        lines = [""] * num_lines
        for i in range(repeat):
            lines[int((i + 0.5) * num_lines / repeat)] = str(stapel_nr)
        styled(ws.cell(top, c_stapel, "\n".join(lines)),
               Alignment(horizontal="center", vertical="center", wrap_text=True),
               font=Font(bold=True, size=XLSX_STAPEL_FONT_PT))
        ws.merge_cells(start_row=top, start_column=c_stapel, end_row=row - 1, end_column=c_stapel)

        # dicke Linie zwischen den Stapeln
        for r in range(top, row):
            for column in range(c_stapel, c_einsicht + 1):
                b = ws.cell(r, column).border
                ws.cell(r, column).border = Border(b.left, b.right, thick if r == top else b.top,
                                                   thick if r == row - 1 else b.bottom)

    # Durchschnittszeile: je Aufgabe über alle eingetragenen Punkte, Σ und Note über fertig bewertete
    styled(ws.cell(avg_row, c_name, "Durchschnitt"), left, bold)
    for column in range(c_task1, c_sum):
        values = f"{col(column)}{first_row}:{col(column)}{last_row}"
        ws.cell(avg_row, column, f'=IF(COUNT({values})=0,"",AVERAGE({values}))')
    ws.cell(avg_row, c_sum, f'=IF(COUNT({note_col})=0,"",AVERAGEIF({note_col},"<=5",{sum_col}))')
    ws.cell(avg_row, c_note, f'=IF(COUNT({note_col})=0,"",AVERAGE({note_col}))')
    for column in range(c_stapel, c_einsicht + 1):
        cell = ws.cell(avg_row, column)
        cell.border, cell.fill = header_border, header_fill
        if c_task1 <= column <= c_note:
            styled(cell, font=bold, number_format="0.00", border=header_border)

    # Σ rot, wenn alle Punkte eingetragen sind und höchstens XLSX_RED_MARGIN Punkte zum Bestehen fehlen
    first_sum, first_note = f"{col(c_sum)}{first_row}", f"{col(c_note)}{first_row}"
    ws.conditional_formatting.add(
        f"{col(c_sum)}{first_row}:{col(c_sum)}{last_row}",
        FormulaRule(formula=[f"AND(ISNUMBER({first_note}),{first_sum}<{pass_points},"
                             f"{first_sum}>={pass_points}-{XLSX_RED_MARGIN})"],
                    fill=PatternFill("solid", fgColor="FF9999", bgColor="FF9999"),
                    font=Font(color="9C0006", bold=True)))

    widths = {c_stapel: 10, c_nr: 5, c_name: 18, c_vorname: 16, c_matnr: 13,
              c_sum: 7, c_note: 7, c_einsicht: 10}
    widths.update({column: 6 for column in range(c_task1, c_sum)})
    for column, width in widths.items():
        ws.column_dimensions[col(column)].width = width
    for r in range(1, avg_row + 1):
        ws.row_dimensions[r].height = XLSX_ROW_HEIGHT_PT
    for r in single_rows:  # Stapel mit einer Person: Zeile hoch genug für die große Stapel-Nr.
        ws.row_dimensions[r].height = XLSX_STAPEL_LINE_PT + 2
    ws.freeze_panes = "A2"

    # ---- Statistik: Notentabelle ----
    for column, text in ((g_note, "Note"), (g_pts, "Punkte"), (g_cnt, "Anzahl")):
        header(st, 1, column, text)
    for r, grade in zip(range(g_first, g_total), XLSX_GRADES + ["A", "?"]):
        styled(st.cell(r, g_note, grade), font=bold, number_format="0.0")
        if r < g_last_grade:
            styled(st.cell(r, g_pts), fill=input_fill)  # Mindestpunktzahl, von Hand einzutragen
        else:
            styled(st.cell(r, g_pts, 0 if r == g_last_grade else None))
        # exakter Vergleich statt COUNTIF: "?" wäre dort ein Platzhalter und zählte auch "A"
        styled(st.cell(r, g_cnt, f"=SUMPRODUCT(--({note_col}={col(g_note)}{r}))"))
    styled(st.cell(g_total, g_note, "Gesamt"), left, bold)
    styled(st.cell(g_total, g_pts))
    # Anzahl der Teilnehmer direkt (nicht als Summe der Notenzeilen: ohne vollständige Notengrenzen
    # haben fertig bewertete Teilnehmer noch keine Note)
    styled(st.cell(g_total, g_cnt, f"=ROWS({note_col})"), font=bold)
    for column in (g_note, g_pts, g_cnt):
        st.cell(g_total, column).border = Border(thin, thin, thick, thin)

    # ---- Statistik: Anzahl und Anteil ----
    s = g_total + 2
    for column, text in ((g_note, ""), (g_pts, ""), (g_cnt, "Anzahl"), (g_pct, "Anteil")):
        header(st, s, column, text)
    st.merge_cells(start_row=s, start_column=g_note, end_row=s, end_column=g_pts)
    count = lambda r: f"${col(g_cnt)}${r}"
    r_all, r_present, r_graded, r_avg = s + 1, s + 2, s + 4, s + 7
    stats = [  # (Bezeichnung, Anzahl, Anteil bezogen auf die Anzahl in Zeile ...)
        ("Angemeldet", f"={count(g_total)}", r_all),
        ("Anwesend", f"={count(g_total)}-{count(g_a)}", r_all),
        ("Abwesend", f"={count(g_a)}", r_all),
        ("Bewertet", f"=COUNT({note_col})", r_present),
        ("Bestanden", f'=COUNTIF({note_col},"<={XLSX_PASS_GRADE}")', r_graded),
        ("Nicht bestanden", f'=COUNTIF({note_col},">{XLSX_PASS_GRADE}")', r_graded),
    ]
    for r, (label, formula, reference) in zip(range(s + 1, r_avg), stats):
        styled(st.cell(r, g_note, label), left, bold)
        styled(st.cell(r, g_pts))
        styled(st.cell(r, g_cnt, formula), font=bold)
        styled(st.cell(r, g_pct, f'=IF({count(reference)}=0,"",{count(r)}/{count(reference)})'),
               font=bold, number_format="0.0%")
    styled(st.cell(r_avg, g_note, "Ø Note"), left, bold)
    styled(st.cell(r_avg, g_pts))
    styled(st.cell(r_avg, g_cnt, f'=IF(COUNT({note_col})=0,"",AVERAGE({note_col}))'),
           font=bold, number_format="0.00")
    styled(st.cell(r_avg, g_pct))
    for r in range(s + 1, r_avg + 1):
        st.merge_cells(start_row=r, start_column=g_note, end_row=r, end_column=g_pts)
    st.merge_cells(start_row=r_avg, start_column=g_cnt, end_row=r_avg, end_column=g_pct)
    for column in (g_note, g_pts, g_cnt, g_pct):
        st.column_dimensions[col(column)].width = 9

    # ---- Statistik: Notenverteilung (1.0 bis 5.0) ----
    chart = BarChart()
    chart.type = "col"
    chart.title = "Notenverteilung"
    chart.legend = None
    chart.x_axis.title = "Note"
    chart.y_axis.title = "Anzahl"
    chart.y_axis.majorGridlines = None
    chart.x_axis.number_format = "0.0"
    chart.x_axis.delete = False  # neuere openpyxl-Versionen blenden die Achsen sonst aus
    chart.y_axis.delete = False
    chart.add_data(Reference(st, min_col=g_cnt, min_row=g_first, max_row=g_last_grade), titles_from_data=False)
    chart.set_categories(Reference(st, min_col=g_note, min_row=g_first, max_row=g_last_grade))
    series = chart.series[0]
    series.graphicalProperties.solidFill = "4472C4"
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    for flag in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(series.dLbls, flag, False)
    chart.gapWidth = 40
    chart.width, chart.height = 16, 8  # cm
    st.add_chart(chart, f"{col(g_pct + 2)}1")

    wb.save(output_path)

# ----------------------------
# Main
# ----------------------------

def main():
    args = parse_args()
    
    filenames = args.csvfiles

    base_name = os.path.splitext(os.path.basename(filenames[0]))[0]
    out_dir = os.path.dirname(filenames[0])

    sort_by = args.sortBy or ("name" if args.sort else None)
    groups = read_groups(filenames, combine=args.files == "combine")

    out_ods_paths = []
    xlsx_stapel = []  # (Stapel-Nr., Teilnehmer) für --fancyxlsx
    # Laufende Zähler über alle Gruppen: Teilnehmer- und Blattnummern zählen durchgehend weiter
    student_offset = args.offset
    sheet_number = math.ceil(args.offset / 20)

    for rows, klausurname in groups:
        data = prepare_data(rows, sort_by, offset=student_offset, number_offset=args.offset)
        chunks = split_into_chunks(data, args.minSheets, args.split)
        sort_ranges = [None] * len(chunks)
        if args.sortRange:
            sort_ranges = sheet_sort_ranges(chunks, "Matrikelnummer" if sort_by == "matnr" else "Name")

        for chunk, sort_range in zip(chunks, sort_ranges):
            sheet_number += 1
            out_ods_path = os.path.join(out_dir, f"{base_name}_sheet_{sheet_number}.ods")
            out_ods_paths.append(out_ods_path)
            xlsx_stapel.append((sheet_number, chunk))
            write_to_ods(
                load_template(),
                out_ods_path,
                chunk,
                klausurname,
                args.numTasks,
                sheet_number,
                args.checkboxes,
                sort_range,
            )
        student_offset += len(data)

    combined_out_ods_path = os.path.join(out_dir, f"{base_name}_Leitblätter.ods")
    combine_ods(
        out_ods_paths,
        combined_out_ods_path
    )
    
    # delete out_ods_paths
    for path in out_ods_paths:
        os.remove(path)
    
    if args.pdf:
      out_pdf_path = os.path.join(out_dir, f"{base_name}_Leitblätter.pdf")
      convert_to_pdf(combined_out_ods_path)
      # Die PDF wird automatisch im gleichen Ordner wie das .ods erzeugt
      generated_pdf = os.path.splitext(combined_out_ods_path)[0] + ".pdf"
      if os.path.exists(generated_pdf):
          shutil.move(generated_pdf, out_pdf_path)
      if args.pdfOnly:
          # .ods nur löschen, wenn die PDF tatsächlich erzeugt wurde
          if os.path.exists(out_pdf_path):
              os.remove(combined_out_ods_path)
          else:
              print(f"PDF was not created, keeping {combined_out_ods_path}")

    if args.fancyxlsx:
        out_xlsx_path = os.path.join(out_dir, f"{base_name}_Leitblätter.xlsx")
        write_fancy_xlsx(out_xlsx_path, xlsx_stapel, max(3, args.numTasks))


if __name__ == "__main__":
    main()
