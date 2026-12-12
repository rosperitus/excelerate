# excelerate for Python

Read, write and recalculate spreadsheets from Python. The work is done by
[excelerate](https://github.com/rosperitus/excelerate), a Rust library;
this package is a thin layer over it with no Python dependencies.

```text
pip install excelerate-rs
```

The distribution is `excelerate-rs` (the name `excelerate` on PyPI belongs
to another project); the module is imported as `excelerate`.

```python
import excelerate

wb = excelerate.open("report.xlsx")       # xlsx, xlsm, xlsb, xls, ods, csv, ...
ws = wb["Sales"]                          # or wb[0], wb.active

ws["B2"] = 5
ws["C2"] = "=B2*2"                        # a string starting with = is a formula
wb.recalculate()
print(ws["C2"].value)                     # 10.0
print(ws["C2"].formula, ws["C2"].text)    # =B2*2 10

rows = ws.values("A1:D100")               # a list per row, in one call
ws["F1:G2"] = [["name", "qty"], ["a", 1]]
frame = ws.to_pandas()                    # needs pandas

wb.save("report.xlsb")                    # the extension picks the format
data = wb.to_bytes("xlsx")
```

Rows and columns count from 1, as Excel shows them.

A value is `None`, `bool`, `float`, `str`, `datetime` (a number under a
date format; `time` for a time of day alone) or `CellError("#DIV/0!")` -
an error is a value in a cell, not an exception. A formula's value is its
last computed result: call `recalculate()` after changing what it reads.
Setting a `datetime` or `date` stores its serial number and gives the cell a
date format.

Reading, writing and recalculating release the interpreter lock, so other
threads run while a large workbook loads.

## Building

```text
cd python
uv venv && uv pip install maturin pytest pandas
maturin develop --release
pytest tests
```
