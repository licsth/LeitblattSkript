# Usage (through pip install)

1. install package with

```console
pip install git+https://github.com/licsth/LeitblattSkript.git
```

2. run `leitblatt <file>`, e.g. `leitblatt data.csv`; use the file containing the participant data as provided by the university. The file can be a `.csv`/`.txt` file (format from the Studienbüro) or an `.ods` spreadsheet (pure student data). You can give multiple files, e.g. `leitblatt data1.csv data2.ods`, in which case the participants from all files will be combined into one set of sheets
3. optionally add any of the following options:

| Option                   | Example                        | Description                                                                                                                                                                                                                                                   |
| ------------------------ | ------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `--numTasks <number>`    | `--numTasks 5`                 | Number of tasks on the sheets; must be at least 3                                                                                                                                                                                                             |
| `--pdf`                  |                                | Also generate a PDF                                                                                                                                                                                                                                           |
| `--noOds`                |                                | Delete the generated `.ods` file once the PDF has been created, so only the PDF remains; requires `--pdf`                                                                                                                                                     |
| `--minSheets <number>`   | `--minSheets 3`                | Always generate at least this many sheets                                                                                                                                                                                                                     |
| `--sort`                 |                                | Sort participants alphabetically across all files (same as `--sortBy name`)                                                                                                                                                                                   |
| `--sortBy <name\|matnr>` | `--sortBy matnr`               | Sort participants across all files by name or by Matrikelnummer; if neither `--sort` nor `--sortBy` is set, the order from the input file(s) is preserved                                                                                                     |
| `--examName <name>`      | `--examName "Lineare Algebra"` | Exam name shown in the sheet title                                                                                                                                                                                                                            |
| `--split <fill\|even>`   | `--split even`                 | How participants are split into sheets: `fill` (default: 20 per sheet, last sheet gets the rest) or `even` (evenly distributed across sheets); if `--minSheets` requires more sheets than needed, participants are always distributed evenly                  |
| `--checkboxes`           |                                | Show the "Sortiert? □" and "Überprüft? □" checkboxes at the top of each sheet (off by default)                                                                                                                                                                |
| `--sortRange`            |                                | Show the first and last sort key of each sheet ("first - last") in large print to the right of the table; the key is the Matrikelnummer with `--sortBy matnr`, otherwise the Nachname. Only the shortest prefix that tells neighbouring sheets apart is shown |
