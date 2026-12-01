"""Read-only workbook preflight."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import unicodedata
import sys

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

__all__ = ["check_workbook", "main"]


def _header(value):
    return unicodedata.normalize("NFKC", str(value)).strip().casefold()


def _blank(value):
    return value is None or isinstance(value, str) and not value.strip()


def _rules(aliases, required, key):
    if not isinstance(aliases, dict):
        raise ValueError("aliases must be an object")
    names = {}
    for canon, options in aliases.items():
        if not isinstance(canon, str) or not canon.strip() or not isinstance(options, (list, tuple)):
            raise ValueError("aliases must map field names to lists of nonempty strings")
        for raw in [canon, *options]:
            if not isinstance(raw, str) or not raw.strip():
                raise ValueError("each alias must be a nonempty string")
            norm, target = _header(raw), _header(canon)
            if norm in names and names[norm] != target:
                raise ValueError("an alias maps to multiple fields")
            names[norm] = target
    fields = []
    for values in (required, key):
        if not isinstance(values, (list, tuple)) or any(
            not isinstance(v, str) or not v.strip() for v in values
        ):
            raise ValueError("required and key must be lists of nonempty field names")
        fields.append(tuple(dict.fromkeys(names.get(_header(v), _header(v)) for v in values)))
    return names, *fields


def check_workbook(path, *, sheet=None, header_row=1, aliases=None, required=(), key=()):
    """Inspect an .xlsx without changing it; return JSON-compatible findings."""
    source = Path(path)
    if source.suffix.lower() != ".xlsx":
        raise ValueError("expected an .xlsx workbook")
    if type(header_row) is not int or not 1 <= header_row <= 1048576:
        raise ValueError("header_row must be an Excel row number")
    if sheet is not None and (not isinstance(sheet, str) or not sheet):
        raise ValueError("sheet must be a worksheet name")
    mapping, required, key = _rules({} if aliases is None else aliases, required, key)
    checked = tuple(dict.fromkeys(required + key))
    wb = load_workbook(source, read_only=True, data_only=False, keep_links=False)
    try:
        ws = wb[wb.sheetnames[0] if sheet is None else sheet]
        rows = ws.iter_rows(min_row=header_row)
        headings = next(rows, ())
        positions = {}
        issues = []
        result = {"sheet": ws.title, "header_row": header_row, "header_valid": True,
                  "rows_checked": 0, "rows_accepted": 0, "rows_flagged": 0, "issues": issues}

        def flag(code, row, columns=(), **details):
            issues.append({"code": code, "row": row,
                           "columns": [get_column_letter(c + 1) for c in columns],
                           **details})

        for i, cell in enumerate(headings):
            if _blank(cell.value):
                continue
            if cell.data_type in {"f", "e"}:
                flag("invalid_header", header_row, [i])
                continue
            label = _header(cell.value)
            positions.setdefault(mapping.get(label, label), []).append(i)
        if not positions and not issues:
            flag("empty_header", header_row)
        for field, cols in positions.items():
            if len(cols) != 1:
                flag("header_collision", header_row, cols, field=field)
        for field in checked:
            if field not in positions:
                flag("missing_header", header_row, field=field)
        if issues:
            result["header_valid"] = False
            return result

        flagged, duplicates = set(), {}
        keycols = [positions[f][0] for f in key]
        for row_num, cells in enumerate(rows, header_row + 1):
            if all(_blank(cell.value) for cell in cells):
                continue
            result["rows_checked"] += 1
            bad = set()
            for field in checked:
                i = positions[field][0]
                cell = cells[i] if i < len(cells) else None
                if cell is None or _blank(cell.value):
                    code = "missing_value"
                elif cell.data_type in {"f", "e"}:
                    code = "formula_or_error"
                else:
                    continue
                flag(code, row_num, [i], field=field)
                bad.add(field)
                flagged.add(row_num)
            if keycols and not bad.intersection(key):
                vals = [cells[i].value for i in keycols]
                exact = tuple((type(v).__name__, v.strip() if isinstance(v, str) else v) for v in vals)
                duplicates.setdefault(exact, []).append(row_num)
        for group in duplicates.values():
            if len(group) > 1:
                for row in group:
                    flagged.add(row)
                    flag("duplicate_key", row, keycols, group_size=len(group), first_row=group[0])
        issues.sort(key=lambda issue: (issue["row"], issue["code"]))
        result["rows_flagged"] = len(flagged)
        result["rows_accepted"] = result["rows_checked"] - len(flagged)
        return result
    finally:
        wb.close()


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook")
    parser.add_argument("--sheet")
    parser.add_argument("--header-row", type=int, default=1)
    parser.add_argument("--schema", type=Path, help="JSON object with aliases, required, and key")
    args = parser.parse_args(argv)
    try:
        config = json.loads(args.schema.read_text(encoding="utf-8")) if args.schema else {}
        if not isinstance(config, dict) or set(config) - {"aliases", "required", "key"}:
            raise ValueError("schema accepts only aliases, required, and key")
        result = check_workbook(args.workbook, sheet=args.sheet, header_row=args.header_row, **config)
    except Exception as e:
        # Follow CLI exit conventions, without logging cell contents or tracebacks.
        print(f"Cannot check workbook: {type(e).__name__}", file=sys.stderr)
        return 2
    print(json.dumps(result, ensure_ascii=True, indent=2))
    return int(bool(result["issues"]))
