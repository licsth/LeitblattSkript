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
    parser.add_argument("--examName",
                        help="Exam name for the sheet title (overrides the name from the input file(s))")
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

    The exam name is None for .ods files, which have no metadata row."""
    klausurname = None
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
    return rows, klausurname


def read_groups(filenames, combine=True):
    """Read all files into a list of (rows, exam name) groups, each of which gets its own set of sheets.

    combine=True: one group with the participants of all files (exam name of the last .csv/.txt file);
    combine=False: one group per file."""
    per_file = [read_file(filename) for filename in filenames]
    if not combine:
        return [(rows, klausurname or "") for rows, klausurname in per_file]
    all_rows = [row for rows, _ in per_file for row in rows]
    names = [klausurname for _, klausurname in per_file if klausurname is not None]
    return [(all_rows, names[-1] if names else "")]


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
    # Laufende Zähler über alle Gruppen: Teilnehmer- und Blattnummern zählen durchgehend weiter
    student_offset = args.offset
    sheet_number = math.ceil(args.offset / 20)

    for rows, klausurname in groups:
        if args.examName is not None:
            klausurname = args.examName.strip()
        data = prepare_data(rows, sort_by, offset=student_offset, number_offset=args.offset)
        chunks = split_into_chunks(data, args.minSheets, args.split)
        sort_ranges = [None] * len(chunks)
        if args.sortRange:
            sort_ranges = sheet_sort_ranges(chunks, "Matrikelnummer" if sort_by == "matnr" else "Name")

        for chunk, sort_range in zip(chunks, sort_ranges):
            sheet_number += 1
            out_ods_path = os.path.join(out_dir, f"{base_name}_sheet_{sheet_number}.ods")
            out_ods_paths.append(out_ods_path)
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


if __name__ == "__main__":
    main()
