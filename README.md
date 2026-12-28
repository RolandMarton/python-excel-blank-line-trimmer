# Excel blank line trimmer ✂️

A Python script of twenty lines that takes an Excel file and throws out every empty row, on every sheet. Your original stays as it was; the clean copy is a new file.

**Made with** Python 3 and openpyxl

## Run it

```bash
git clone https://github.com/RolandMarton/python-excel-blank-line-trimmer.git
cd python-excel-blank-line-trimmer
python3 -m venv .venv
.venv/bin/pip install openpyxl
```

On Windows the last line is `.venv\Scripts\pip install openpyxl`.

Put your workbook beside the script, name it `test.xlsx`, then:

```bash
.venv/bin/python trimmer.py
```

It says which sheet it is cleaning and writes `cleaned_file.xlsx`. Other file names? They stand in `trimmer.py`, one near the top and one near the end.

## Good to know

- **Formulas are not moved along.** A cell with `=B3+B6` still says `=B3+B6` after the rows above it are gone, so it may add up the wrong things. The script is happiest with plain data.
- A row counts as empty only when every cell in it is empty. A single space is already something.
- `cleaned_file.xlsx` is written over without a question if it is there from last time.
