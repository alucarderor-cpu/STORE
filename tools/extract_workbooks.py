from pathlib import Path
from datetime import date, datetime, time
import json
import openpyxl

ROOT = Path(".")
FILES = ["جنة - 1300.xlsm", "تسجيل القصات_معدل.xlsx", "s101_trend029_44_5.xlsx"]
OUT = ROOT / "analysis-output"
OUT.mkdir(exist_ok=True)

def clean(v):
    if isinstance(v, (datetime, date, time)):
        return v.isoformat()
    if isinstance(v, (str, int, float, bool)) or v is None:
        return v
    return str(v)

for filename in FILES:
    path = ROOT / filename
    if not path.exists():
        continue
    wb_formula = openpyxl.load_workbook(path, data_only=False, read_only=False, keep_vba=path.suffix.lower()==".xlsm")
    wb_values = openpyxl.load_workbook(path, data_only=True, read_only=False, keep_vba=path.suffix.lower()==".xlsm")
    result = {"file": filename, "sheets": []}
    for ws in wb_formula.worksheets:
        wsv = wb_values[ws.title]
        cells = []
        for row in ws.iter_rows():
            for cell in row:
                formula_or_value = cell.value
                cached = wsv[cell.coordinate].value
                if formula_or_value is None and cached is None:
                    continue
                item = {"cell": cell.coordinate, "value": clean(formula_or_value)}
                if isinstance(formula_or_value, str) and formula_or_value.startswith("="):
                    item["formula"] = formula_or_value
                    item["cached_value"] = clean(cached)
                cells.append(item)
        result["sheets"].append({
            "name": ws.title,
            "max_row": ws.max_row,
            "max_column": ws.max_column,
            "merged_cells": [str(r) for r in ws.merged_cells.ranges],
            "cells": cells
        })
    safe = path.stem.replace("/", "_").replace("\\\\", "_")
    outpath = OUT / (safe + ".json")
    outpath.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"{filename}: {len(result['sheets'])} sheets -> {outpath} ({outpath.stat().st_size} bytes)")

# Trigger extraction after workflow installation.

# Re-run extraction with the rebased commit workflow.
