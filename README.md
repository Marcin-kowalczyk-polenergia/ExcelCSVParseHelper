# ExcelCSVParseHelper

Read selected CSV columns, map their values to worksheet cells, and update
existing Excel workbooks. You can also read worksheet ranges and split
positive and negative values for further processing.

## Upgrading directly from 1.2.3

Check destination cells before writing to an existing template. With
`skip_after_four=True`, later entries move to avoid overwriting each other.
Explicit multi-row ranges now copy every row. To reproduce the old layout,
see the 1.2.4 notes on `legacy_skip_mode` and the 1.2.5 notes on
`ExcelCSVParseHelper.legacy`. CSV searches can now find matches after short
records. A blank or invalid report date in A1 raises `ValueError`.

## Installation

Requires Python 3.11 or later, pandas 2.2.2 or later, openpyxl 3.1.5 or later,
and LockFileSemaphore 3.1.5 or later. Windows also uses psutil and pywin32.
Building from source requires setuptools 77.0.3 or later. The source
distribution includes the functional tests. Both distributions declare
the MIT license using SPDX metadata.

```bash
python -m pip install ExcelCSVParseHelper
```

## Upgrade notes for 1.2.7

CSV paths now use `utf-8-sig` by default in `tag_scanner_csv_helper_v5`,
`sniff_delimiter`, and `prepare_source`. A UTF-8 byte order mark (BOM) at
the start of the file is skipped before parsing. This fixes searches that
could match the wrong column when the first header was quoted and contained
the delimiter. Plain UTF-8 files read as before.

If your scanner or delimiter lookup relies on a literal leading U+FEFF,
pass `encoding="utf-8"` to that function to restore its previous decoding.
For `prepare_source`, pass an already-open text stream as `base_path` to
choose the decoding yourself (for example, `open(path, encoding="utf-8",
newline="")` or `gzip.open(path, "rt", encoding="utf-8", newline="")`).

## Upgrade notes for 1.2.6

- `tag_scanner_csv_helper_v5` recognizes the `.gz` and `.gzip` suffixes
  regardless of case. For example, it reads `cities.csv.GZ` and
  `cities.csv.Gzip` as gzip-compressed CSV files.
- On Windows, `close_excel_file_if_open(file_path)` saves and closes an
  open workbook only when Excel's full path identifies the requested file.
  For example, requesting `current/report.xlsx` leaves an open
  `archive/report.xlsx` alone. Relative paths resolve from the current
  working directory. The helper returns `True` when it closes the workbook
  and `False` if it cannot verify a match or close it.

## Upgrade notes for 1.2.5

**Check calls that specify more than one row before updating existing workbooks.**
Both `parse_range` and `parse_from_excel` now read through the specified end row,
inclusive. Values are collected left to right, then top to bottom, in one flat
list. Cells read as `None` are skipped, including formulas without cached
results. Zeros are retained. For example, rows containing 21, 22 and 31, 32
produce `[21.0, 22.0, 31.0, 32.0]`. Row boundaries and blank positions are
not preserved. An entirely blank range produces an empty list.

`parse_from_excel` maps this sequence down one destination column, adding
the optional header once. Writing the mapping can overwrite cells below the
old output. A short first row can also bring later values into a fixed-size
downstream window. Test on a copy of your template first.

For one row, set `end_row=start_row`. Omitting `end_row` in `parse_range`
or passing `None` in either function also reads one row. Both functions
keep their existing parameters. To preserve first-row behaviour throughout
an older script without changing its calls, explicitly import the helpers
below in place of their normal imports.

```python
from ExcelCSVParseHelper.legacy import parse_range, parse_from_excel
```

### Searching uneven CSV rows

When searching selected columns, `tag_scanner_csv_helper_v5` now checks
the fields present in each record and continues past short records.
These records still count toward the returned row number. A missing field
does not match an exact empty-string search. An explicitly empty field
does. Negative indices count from the end of each individual record.
When delimiter sniffing is inconclusive on short rows, the scanner tries the
allowed separators against the header and data records. A full-width data row
can confirm the separator even if another row omits trailing fields.
Unknown header names still raise `ValueError` when selecting by name.

## Upgrade notes for 1.2.4

**If you use `skip_after_four=True`, check your workbook templates.** In
1.2.3, the fifth and sixth entries could map to the same cell. The sixth
value then replaced the fifth. Version 1.2.4 keeps both values and leaves
one worksheet row untouched after every four entries. Later values may
move, so review any workarounds before updating existing workbooks.

With the first entry in A1, the first nine values now go to A1–A4,
A6–A9 and A11. Any formulas or labels in A5 and A10 stay in place.
An included header counts as the first entry.

For applications that must reproduce the 1.2.3 layout, pass
`skip_after_four=True, legacy_skip_mode=True` to `set_source` or
`prepare_cells`. **This can silently discard values.** The keyword-only
`legacy_skip_mode` defaults to `False` and has no effect when skipping
is off. Calls that omit `skip_after_four` still use consecutive rows.

## Map an explicit list of cells

When you supply the exact cell addresses yourself, use `standalone=True`.
Supply one unique key per value and one additional key for an included
header. Duplicate keys and mismatched counts raise `ValueError`.

```python
from ExcelCSVParseHelper import build_dict

values = [0, 12]
cells = build_dict(["B1", "B2", "B3"], values, "MW", True, standalone=True)
assert cells == {"B1": "MW", "B2": 0, "B3": 12}
assert values == [0, 12]
```

For keys from `prepare_cells`, keep the default mode. It expects two extra
addresses and inserts an included header into the supplied list.

## Write a CSV column to a workbook

This example creates a temporary CSV and workbook, writes five values,
then reopens the workbook to verify that the spacer row was preserved.

```python
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from ExcelCSVParseHelper import insert_data_to_excel, set_source

with TemporaryDirectory() as folder:
    csv_path = Path(folder) / "input.csv"
    book_path = Path(folder) / "report.xlsx"
    csv_path.write_text("value;unit\n10;kW\n20;kW\n30;kW\n40;kW\n50;kW\n", encoding="utf-8")

    book = Workbook()
    book.active.title = "Data"
    book.active["A5"] = "=SUM(A1:A4)"
    book.save(book_path)
    book.close()

    data = set_source(
        base_path=str(csv_path),
        sep=";",
        columns_to_keep=["value"],
        column_target="value",
        file_path=str(book_path),
        prefix_letter="A",
        start_int=0,
        skip_after_four=True,
    )
    insert_data_to_excel(data["file_path"], data["column_insert"], sheet_arg="Data")

    book = load_workbook(book_path)
    try:
        sheet = book["Data"]
        assert [sheet[f"A{i}"].value for i in range(1, 7)] == [
            10, 20, 30, 40, "=SUM(A1:A4)", 50
        ]
    finally:
        book.close()
```

### Save results and text limits

Pass an existing workbook and worksheet name to `insert_data_to_excel`.
It returns `True` after saving. If the write fails, it prints a warning and
returns `False`. Use `raise_on_error=True` to receive the original exception.
Versions before 1.3.2 returned `None`.

A successful save can still shorten a text cell. Exactly 32,767 characters
fit. For longer text, the helper emits a `UserWarning` naming the worksheet,
cell, and original length. With Python's default warning filters, the first
32,767 characters are saved and the call returns `True`, including when
`raise_on_error=True`.

For a seekable binary stream such as `BytesIO`, the helper writes the new
workbook to a temporary file before copying it back in chunks. If a cell
cannot be serialized, the stream retains its original contents. A failure
while writing back to the destination can leave it partially updated.
`set_source` passes a destination workbook stream through in its returned
`file_path`, so the mapping can be written back to that same stream.
Open an existing workbook in `r+b` mode when passing a file handle. Custom
streams must overwrite at the current seek position. Append mode is unsupported.
Append mode forces writes to the end of the file, so the helper rejects it.

### NaN in workbook cells and numeric lists

Since 1.3.3, writing the string `"NaN"` to a cell and reading it with
`parse_range` preserves the text. When reading a CSV, pandas can interpret
the same token as a missing value before it reaches the workbook writer.

For CSV infinity markers in an otherwise numeric column, pass
`dtype={"power": str}` to `prepare_source` or `set_source` to preserve the
spelling of tokens such as `-INF` and `+Infinity`. The workbook writer then
keeps those tokens as text and converts finite numeric strings as usual.
Omitting `dtype` uses pandas' usual column types. A numeric infinity written
with the defaults can reopen as a blank cell. Use `zero_nonfinite=True` on
the writer if the report calls for zero. pandas' missing-value recognition
still applies when a string dtype is requested.

Both sign splitters keep one output entry per input. Floating-point NaN and text
such as `"NaN"`, `"+nan"`, and `" -NaN "` contribute zero to both lists.
For example, `split_positives([-2, "NaN", 3])` returns `[0, 0, 3]`, and
`split_negatives([-2, "NaN", 3])` returns `[-2, 0, 0]`.

When splitting, decimal NaNs also contribute zero. Explicit infinity text
such as `" -INF "` and `"+Infinity"` follows the same sign rules as numeric
infinity. For example, `split_negatives(["-INF", "+Infinity"])` returns
`[-inf, 0]`. Other text, including `"offline"` and `"1e999"`, still raises
`TypeError` in the default splitters.

To use numeric zero for **all three non-finite values** (NaN, positive infinity,
and negative infinity), pass `zero_nonfinite=True` at the operation where you
want the conversion. For example, `insert_data_to_excel(path, cells, "Data",
zero_nonfinite=True)` writes zero for numeric infinities, text such as
`" -INF "`, and text such as `"1e999"` that overflows to infinity. This also
works for numeric NaN produced during CSV import. A genuinely empty Excel cell
still reads as empty and is skipped by `parse_range`.

The same keyword is available on `check_isnumber`, `parse_range`,
`parse_from_excel`, both sign splitters, and `split_on_header`. It defaults
to `False`. Use it on the writer to change what is stored, or on a reader
or splitter to change only the values returned to your code.

## Select or exclude CSV columns

The CSV scanner and delimiter lookup accept string paths and text filesystem
paths such as `pathlib.Path`, including for gzip files.

With the default parser, omitting `sep` lets `prepare_source` infer the
delimiter. With `infer=False, header_start=1`, it uses the second CSV record
as the header, so a one-field report title above a TSV or semicolon-delimited
table can be read without specifying `sep`. For a multi-row header such as
`header_start=[1, 3]`, each selected level must have the same number of
columns. The reader checks the data after the last selected level. Short
records can omit trailing fields. A header such as `A_B`
can describe two columns even in an empty table. A single column headed
`power_meter` with identifier values such as `main_meter` keeps its name.
The same text could describe an underscore-delimited table. Pass `sep="_"`
for that interpretation, or specify the delimiter whenever the format is known.

Column selection happens after delimiter detection. Whole-table reads, names,
positions, callable selectors, workbook mappings and scans use the same evidence
when a header mixes separators. The scanner's default candidates are comma,
semicolon, tab, pipe, caret, tilde and colon. Explicit `sep`, `delimiter` and
`sniff_candidates` continue to take precedence.

A semicolon export can put `Power,kW` or `Power, kW` in any column. When a
comma appears only in the header, a separator that fills the alternative
header in at least one data record wins. Detection can read to the end of a
mixed table, so a late comma record counts even after thousands of short rows.
When both separators split the data, quoting can establish the dialect.
Otherwise comma takes precedence, with the existing wide-table convention
for values containing consistently padded commas such as `Warsaw, MZ`.
An import can replay a forward-only stream. A standalone `sniff_delimiter`
on a forward-only handle uses at most the next 65,536 characters.

For example, `meter;Power,kW;status` followed by `M01;12;ALARM` produces
three columns. On those bytes, `prepare_source([1], ...)` returns `12` under
`Power,kW`. A two-column comma export whose trailing field is always omitted
can produce identical bytes. On this example, versions 1.2.3 and 1.3.5
returned a missing value under `kW;status`. Calls that already specify
`sep=","` or `delimiter=","` keep the comma interpretation.

For a semicolon-delimited file named `input.csv` with columns `value` and
`unit`, either call below returns a DataFrame containing only `value`.

```python
from ExcelCSVParseHelper import prepare_source

selected = prepare_source(
    base_path="input.csv", sep=";", columns_to_keep=["value"]
)
filtered = prepare_source(
    base_path="input.csv", sep=";", columns_to_keep=None,
    white_list=False, columns_to_drop=["unit"]
)
```

## Choose the report date

Existing calls to `get_date(path, sheet)` read A1 and return a `YYYY-MM-DD`
string. A1 can contain an Excel date or year-first date text. A blank or
invalid A1 raises `ValueError` identifying the workbook, sheet, and cell.
For other text conventions, supply the source format explicitly.

```python
from ExcelCSVParseHelper import get_date, get_weekday

report_date = get_date("report.xlsx", "Report", date_format="%d/%m/%Y")
weekday = get_weekday(report_date)  # English abbreviation, e.g. "Fri"

report_date = get_date(use_today=True)            # local date at call time
report_date = get_date(date_value="2027-01-15")   # explicit report date
```

Either override skips the workbook, even when a path and sheet are supplied.
Using both overrides together raises `ValueError`. Both helpers accept Python
`date` and `datetime` values directly. For text, both accept the keyword
`date_format`. Invalid weekday input still prints an error and returns `None`.

## Coordinate workbook updates

The helper installs `LockFileSemaphore` automatically.
Upgrade all processes sharing a lock together. Older clients may reclaim a
live lock after 60 seconds, even when newer clients use a longer timeout.

If several processes update a workbook, have each one use the same lock
path around the entire read, edit and save operation. The writer does not
acquire a lock automatically.

```python
from LockFileSemaphore import FileLock
from ExcelCSVParseHelper import insert_data_to_excel

with FileLock("report.xlsx.lock"):
    insert_data_to_excel("report.xlsx", {"B2": 100}, sheet_arg="Data")
```

## Platform notes

CSV parsing and workbook updates use pandas and openpyxl. On Windows,
pip also installs `psutil` and `pywin32` for the Excel process helpers.
On macOS and Linux, close the workbook manually if needed.
`reopen_excel_file` attempts to launch the default application.
