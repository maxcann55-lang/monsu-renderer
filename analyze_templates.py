#!/usr/bin/env python3
"""Structural analyzer for Monsu AI statement templates.

Walks every template (.ods) under the project root, expands repeated rows and
columns, and prints a compact table: name | logical row count | column count of
first data row | the first 8 cell texts (to see layout labels). Also reports
templates whose row count is below the TEMPLATE_SPEC guard used by
render_statements.py validate_template().

This is a read-only analysis tool: it never writes files.
"""
from __future__ import annotations

import os
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

BASE = Path(os.environ.get("MONSU_ROOT", r"C:\Users\Hq1\Documents\Monsu AI"))
T_NS = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
T = "{" + T_NS + "}"
X = "{" + "urn:oasis:names:tc:opendocument:xmlns:text:1.0" + "}"
OFF = "{" + "urn:oasis:names:tc:opendocument:xmlns:office:1.0" + "}"
ST = "{" + "urn:oasis:names:tc:opendocument:xmlns:style:1.0" + "}"
FO = "{" + "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" + "}"
DR = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"

TEMPLATE_SPEC = {
    "GoTyme Statement New Table.ods": (700, 8),
    "Mukuru New Table.ods": (160, 4),
    "ABSA Statement New.ods": (506, 5),
    "ABSA POA New Table.ods": (32, 3),
    "Nedbank POA New Table.ods": (27, 3),
    "Nedbank Test NewTbl.ods": (120, 8),
    "Capitec POP New Table.ods": (50, 5),
    "Capitec Instant Payment Notification.ods": (50, 5),
    "Capitec Personal New Table.ods": (200, 8),
    "FNB Test NewTbl.ods": (120, 8),
    "STANDARDBANK MYMO New Table.ods": (200, 8),
    "STANDARDBANK POA New Table.ods": (200, 6),
    "Nedbank Tax Cert Table.ods": (50, 5),
    "SICKNOTE V1 New Table.ods": (10, 1),
    "SICKNOTE V2 New Table.ods": (10, 1),
    "PAYSLIP V1.ods": (20, 1),
    "PAYSLIP V2.ods": (15, 1),
}

MAX_ANALYSE_ROWS = 4000


def _cell_text(cell):
    txt = ""
    for p in cell.findall(X + "p"):
        txt += "".join(p.itertext())
    return txt.strip()


def analyse(path: Path) -> dict:
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("content.xml").decode("utf-8"))

    tbl = None
    for t in root.iter(T + "table"):
        if t.get(T + "name") in ("Variables", "Sheet1"):
            continue
        tbl = t
        break
    if tbl is None:
        tbl = root.find(".//" + T + "table")

    rows = []
    for row in tbl.findall(T + "table-row"):
        rep = int(row.get(T + "number-rows-repeated") or 1)
        cells = row.findall(T + "table-cell") + row.findall(T + "covered-table-cell")
        vals = [_cell_text(c) for c in cells]
        while vals and vals[-1] == "":
            vals.pop()
        for _ in range(rep):
            rows.append(vals)

    if rows:
        last = rows[-1]
        if len(last) == 1:
            m = re.search(r"\d+", last[0])
            if m and int(m.group(0)) > 1000:
                rows = rows[:-1]

    n_rows = len(rows)
    first = rows[0] if rows else []
    n_cols = len(first)

    # Distinct column-start positions in the first data row (col-span aware).
    col_positions = []
    c = 0
    for cell in first:
        rep = int(cell.get(T + "number-columns-repeated") or 1)
        col_positions.append(c)
        c += rep

    shapes = []
    for cell in first:
        for tag in ("custom-shape", "polygon", "frame"):
            els = cell.findall("{" + DR + "}" + tag)
            if els:
                for shp in els:
                    w = shp.get("{" + SVG + "}width") or shp.get("{" + SVG + "}height")
                    shapes.append((tag, w))
                break

    return {
        "path": str(path),
        "name": path.name,
        "n_rows": n_rows,
        "n_cols": n_cols,
        "col_positions": col_positions,
        "shapes": shapes,
        "first8": first[:8],
        "spec": TEMPLATE_SPEC.get(path.name),
    }


def main():
    roots = [
        BASE,
        BASE / "Templates" / "V2",
        BASE / "Templates" / "V3",
    ]
    seen = set()
    for root in roots:
        if not root.exists():
            continue
        for path in sorted(root.rglob("*.ods")):
            if path in seen:
                continue
            seen.add(path)
            try:
                info = analyse(path)
            except Exception as exc:  # noqa: BLE001
                print(f"!! {info['path']}: ERROR {exc}")
                continue
            spec = info["spec"]
            status = "OK"
            if spec:
                mr, mc = spec
                if info["n_rows"] < mr:
                    status = f"SHORT rows({info['n_rows']} < {mr})"
                elif info["n_cols"] < mc:
                    status = f"SHORT cols({info['n_cols']} < {mc})"
            print(
                f"{info['name']:55s} rows={info['n_rows']:5d} cols={info['n_cols']:3d} "
                f"shapes={len(info['shapes']):2d}  {status}"
            )
            print(f"    first8: {info['first8']}")


if __name__ == "__main__":
    main()
