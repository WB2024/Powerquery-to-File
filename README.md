# Powerquery-to-File

Extract every Power Query (M code) from an Excel workbook into individual `.txt` files — one file per query, named exactly as the query is named in Excel.

Excel doesn't store Power Query M code as plain text: it's embedded inside the workbook as a binary blob (`DataMashup`) buried in `customXml`. This script unpacks that blob and writes out clean, plain-text `.m`/M code for each query, so it can be diffed, version-controlled, or edited outside Excel.

## Requirements

- Python 3.9+
- No third-party dependencies (standard library only)

## Usage

Run with a workbook path as an argument:

```
python powerquery_to_file.py "C:\path\to\Workbook.xlsx"
```

Or run with no argument to be prompted for a path:

```
python powerquery_to_file.py
Path to Excel workbook: C:\path\to\Workbook.xlsx
```

Output `.txt` files are written one per query into a subfolder next to the workbook, named `<Workbook> PQ text files`, e.g.:

```
Workbook.xlsx
Workbook PQ text files/
    BPSearch.txt
    BPGet.txt
    NominalCodes.txt
    ...
```

Each file contains just the query body (e.g. `let ... in ...`), matching what you'd see if you copied the query out of the Power Query Advanced Editor — no `shared QueryName =` wrapper, no trailing semicolon.

## Supported files

Works with any zip-based Excel workbook that contains Power Query data: `.xlsx`, `.xlsm`, `.xlsb`. Legacy binary `.xls` workbooks are not supported (Power Query wasn't stored this way in that format).

## Notes

- Query names with characters that aren't valid in Windows filenames (`\ / : * ? " < > |`) are sanitized (replaced with `_`) in the output filename.
- If the workbook is currently open in Excel, reading it usually still works (it reads the last-saved contents on disk), but changes since your last save won't be reflected.
- If two queries somehow produce the same sanitized filename, the script will warn and overwrite the earlier one.

## License

MIT — see [LICENSE](LICENSE).
