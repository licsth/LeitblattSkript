# Usage (through pip install)

1. install package with

```console
pip install git+https://github.com/licsth/LeitblattSkript.git
```

2. run `leitblatt <file>`, e.g. `leitblatt data.csv`; use the file containing the participant data as provided by the university. The file can be a `.csv`/`.txt` file (format from the Studienbüro) or an `.ods` spreadsheet (pure student data). You can give multiple files, e.g. `leitblatt data1.csv data2.ods`, in which case the participants from all files will be combined into one set of sheets
3. to specify number of tasks, add `--numTasks <number>` option, e.g. `--numTasks 5` to generate sheets with 5 tasks, must be at least 3
4. to generate a PDF too, add `--pdf` option
5. to specify minimum number of sheets, add `--minSheets <number>` option, e.g. `--minSheets 3` to always generate at least 3 sheets
6. to sort participants alphabetically across all files, add `--sort` option; to sort by Matrikelnummer instead, add `--sortBy matnr` (`--sortBy name` is the same as `--sort`); if neither is set, the order from the input file(s) is preserved
7. to set the exam name shown in the sheet title, add `--examName <name>` option, e.g. `--examName "Lineare Algebra"`
8. to choose how participants are split into sheets, add `--split fill` (default: 20 per sheet, last sheet gets the rest) or `--split even` (evenly distributed across sheets); if `--minSheets` requires more sheets than needed, participants are always distributed evenly
9. to show the "Sortiert? □" and "Überprüft? □" checkboxes at the top of each sheet, add `--checkboxes` option (off by default)
