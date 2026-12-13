#!/usr/bin/env python3
"""Lists the exact variable-field names in every populated Data workbook and the
logical row count / column count of the first table in each (the Variables
sheet). Also dumps the head of each file's Variable table so the derived field
naming / key columns are exactly as the rest of the pipeline expects.

READ-ONLY: never writes files.
"""
from __future__ import annotations

import os
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

BASE = Path(os.environ.get("MONSU_DATA", r"C:\Users\Hq1\Documents\Monsu AI\Data"))

T = "{" + "urn:oasis:names:tc:opendocument:xmlns:table:1.0" + "}"
X = "{" + "urn:oasis:names:tc:opendocument:xmlns:text:1.0" + "}"


def _cell_text(cell):
    return "".join("".join(p.itertext()) for p in cell.findall(X + "p")).strip()


def var_table(path):
    """Return list of logical rows from the Variables sheet of an ODS."""
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("content.xml").decode("utf-8"))
    tbl = None
    for t in root.iter(T + "table"):
        if t.get(T + "name") in ("Variables", "Sheet1"):
            tbl = t
            break
    if tbl is None:
        return []
    out = []
    for row in tbl.findall(T + "table-row"):
        rep = int(row.get(T + "number-rows-repeated") or 1)
        cells = row.findall(T + "table-cell") + row.findall(T + "covered-table-cell")
        vals = [_cell_text(c) for c in cells]
        while vals and vals[-1] == "":
            vals.pop()
        for _ in range(rep):
            out.append(vals)
    return out


def main():
    if not BASE.exists():
        print(f"DATA DIR NOT FOUND: {BASE}")
        return
    for path in sorted(BASE.glob("*Samp (populated).ods")) + sorted(BASE.glob("*.ods")):
        if not path.is_file():
            continue
        print(f"\n=== {path.name} ===")
        try:
            rows = var_table(path)
        except Exception as exc:
            print(f"  ERROR {exc}")
            continue
        if not rows:
            print("  (no Variables sheet)")
            continue
        header = rows[0]
        print(f"  header ({len(header)} cols): {header}")
        print(f"  data rows: {len(rows) - 1}")
        for r in rows[1:8]:
            print(f"  {r}")


if __name__ == "__main__":
    main()
