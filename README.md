# jason-excel-check

A small, read-only preflight for a real Excel import problem: a vendor changes
“商品编码” to “SKU”, or sends two rows for the same item and location. Validate
the workbook before passing it into a report, inventory import, or pandas job.

- Configurable header aliases, required columns and cells, and compound keys.
- Errors identify the worksheet, physical row, and Excel column(s).
- Duplicate keys flag **all** participating rows; nothing is silently dropped.
- Text IDs keep leading zeros. No formulas are evaluated; formula and error cells
  in required fields or keys are held for review.
- JSON output reports counts and coordinates, not worksheet cell contents.
- Supports .xlsx files. No writes to the input, network calls, or telemetry.

## Try it

From this source tree:

```sh
python -m pip install .
python examples/demo.py inventory.xlsx
jason-excel-check inventory.xlsx --sheet Inventory --schema examples/inventory.json
```

Exit codes: 0 = valid; 1 = validation findings; 2 = input or usage error.
Use `--header-row 3` for a table whose headers start on row 3. The first
worksheet is used if a name is not supplied. Redirect output to a new file,
never to the input workbook.

```python
from jason_excel_check import check_workbook

report = check_workbook(
    "inventory.xlsx", sheet="Inventory",
    aliases={"sku": ["商品编码", "SKU"], "bin": ["库位"]},
    required=["sku", "bin"], key=["sku", "bin"],
)
print(report["rows_accepted"], report["issues"])
```

Duplicate comparison is type-aware and trims surrounding whitespace in strings;
it is case-sensitive for cell values. Text "0007" and number 7 are different.
Excel numeric zero-padding is a display format, not text; store identifiers as
text to preserve leading zeros. Blank rows are ignored. Ambiguous headers stop
row validation. This is not a data cleaner, security scanner, or formula engine.

## Release status

Version 0.1.0 has been tested locally. Its first PyPI publication is pending account-side Trusted Publishing setup.
