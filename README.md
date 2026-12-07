# Excel Cleaner

A small open-source Python desktop application for cleaning Excel tables, with English and Sorani Kurdish interface options.

## Features
- Open an .xlsx workbook and select a worksheet.
- Trim whitespace, remove duplicate rows, and search across all columns.
- Reset edits and export the filtered data to a new workbook.
- Preview up to 1,000 rows; export includes all matching rows.

## Run
Install Python 3.10+ (with Tkinter), then run:

```sh
python -m pip install -r requirements.txt
python excel_cleaner.py
```

## Limitations
This is an initial prototype, not an established project with measured usage. It exports table data only, not original formatting, formulas, images, macros, or other worksheets. Keep the original file. The GUI has not yet been tested on Windows.

## Tests
```sh
python -m unittest test_excel_cleaner.py
```

## License
MIT. Contributions and bug reports are welcome.
