import csv
import argparse
import os
import math
import shutil
from odf import teletype
from odf.opendocument import load
from odf.table import Table, TableRow, TableColumn, TableCell
from odf.text import P
import subprocess


# ----------------------------
# Argumente
# ----------------------------

def parse_args():
    parser = argparse.ArgumentParser()
    parser.add_argument("csvfiles", help="File path(s) to participant data (.csv, .txt or .ods)", nargs="+")
    parser.add_argument("--numTasks", type=int, default=0, help="Number of tasks, >= 3")
    parser.add_argument("--minSheets", type=int, default=0, help="Generate at least this many sheets, even if not necessary based on participant count")
    parser.add_argument("--offset", type=int, default=0, help="Start the numbering of participants at this number. The numbering of sheets will start accordingly.")
    parser.add_argument("--sort", action="store_true", help="Sort participants alphabetically across all files (same as --sortBy name)")
    parser.add_argument("--sortBy", choices=["name", "matnr"],
                        help="Sort participants across all files by name or by Matrikelnummer")
    parser.add_argument("--examName",
                        help="Exam name for the sheet title (overrides the name from the input file)")
    parser.add_argument("--split", choices=["fill", "even"], default="fill",
                        help="fill: fill sheets with 20 participants each, last sheet gets the rest (default); even: distribute participants evenly across sheets")
    parser.add_argument("--checkboxes", action="store_true",
                        help="Show the 'Sortiert?' and 'Überprüft?' checkboxes at the top of each sheet")
    parser.add_argument("--pdf", action="store_true",
                        help="Generate PDF file with all sheets (requires LibreOffice in PATH)")
    return parser.parse_args()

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


def read_and_prepare_data(filenames, sort_by=None, offset=0):
    rows = []
    klausurname = ""
    for filename in filenames:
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

        for values in data_rows:
            if not any(v.strip() for v in values):
                continue  # Leerzeilen überspringen
            values = values + [""] * (len(header) - len(values))
            rows.append(dict(zip(header, values)))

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
            "Nummer": int(row.get("Prüfungsnummer", "").strip()) + offset if row.get("Prüfungsnummer", "").strip() else ""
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

    return prepared, klausurname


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

def write_to_ods(template_path, output_path, students, klausurname, num_tasks, sheet_number, checkboxes=False):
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

    doc.save(output_path)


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
    data, klausurname = read_and_prepare_data(filenames, sort_by, offset=args.offset)
    if args.examName is not None:
        klausurname = args.examName.strip()
    chunks = split_into_chunks(data, args.minSheets, args.split)

    out_ods_paths = []

    for i, chunk in enumerate(chunks, start=1):
        out_ods_path = os.path.join(out_dir, f"{base_name}_sheet_{i + math.ceil(args.offset/20)}.ods")
        out_ods_paths.append(out_ods_path)
        write_to_ods(
            load_template(),
            out_ods_path,
            chunk,
            klausurname,
            args.numTasks,
            i+math.ceil(args.offset/20),
            args.checkboxes,
        )
        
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


if __name__ == "__main__":
    main()
