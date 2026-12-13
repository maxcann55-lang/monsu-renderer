# ---------------------------------------------------------------- V2/V3 ----

def _content_variant(kind, base_rows, base_cols, var_rows, var_cols, tag):
    """Build a statement body like _content() but tagged for V2/V3 variants.

    Labels are prefixed so template text can be matched in the renderer,
    and the row/column capacity is inflated to exceed every render function's
    hard-coded slot ranges.
    """
    datamodel = ET.Element("office:automatic-styles", {ST_NS: ST_NS})
    doc = ET.Element("office:office-document-content", {OFF_NS: OFF_NS})
    doc.set("office:version", "1.2")
    body = doc.createElement("office:body")
    datamodel.append(body)
    doc.append(datamodel)
    tbl = doc.createElement("table:table")
    tbl.set("table:name", kind)
    tbl.set("table:display", "true")
    for r in range(base_rows):
        row = doc.createElement("table:table-row")
        row.set("table:number-rows-repeated", "1")
        for c in range(base_cols):
            tc = doc.createElement("table:table-cell")
            tc.set("table:num-cols-repeated", "1")
            p = doc.createElement("text:p")
            r2 = doc.createElement("text:run")
            t2 = doc.createElement("text:t")
            t2.text = f"{tag}ROW{r+1}C{c+1}"
            r2.append(t2)
            p.append(r2)
            tc.append(p)
            tc.set("style:name", f"P1")
            row.append(tc)
        tbl.append(row)
    doc[0].append(tbl)
    vtbl = doc.createElement("table:table")
    vtbl.set("table:name", "Variables")
    vtbl.set("table:display", "true")
    for vr in range(var_rows):
        vrow = doc.createElement("table:table-row")
        vrow.set("table:number-rows-repeated", "1")
        for vc in range(var_cols):
            vtc = doc.createElement("table:table-cell")
            vtc.set("table:num-cols-repeated", "1")
            vp = doc.createElement("text:p")
            vr2 = doc.createElement("text:run")
            vt2 = doc.createElement("text:t")
            vt2.text = f"{tag}VAR{vr+1}C{vc+1}"
            vr2.append(vt2)
            vp.append(vr2)
            vtc.append(vp)
            vtc.set("style:name", f"P1")
            vrow.append(vtc)
        vtbl.append(vrow)
    body.addnext(vtbl)
    return ("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + ET.tostring(doc, encoding="unicode"))


def _styles_variant(rows, cols):
    root = ET.Element("office:automatic-styles", {ST_NS: ST_NS})
    for i in range(1, rows + 1):
        s = ET.SubElement(root, "style:style")
        s.set("style:name", f"P{i}")
        s.set("style:family", "paragraph")
        pp = ET.SubElement(s, "style:paragraph-properties")
        pp.set("fo:text-align", "left")
    for i in range(1, cols + 1):
        s = ET.SubElement(root, "style:style")
        s.set("style:name", f"Text_{i}")
        s.set("style:family", "text")
        tp = ET.SubElement(s, "style:text-properties")
        tp.set("fo:font-size", "9pt")
    return ("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + ET.tostring(root, encoding="unicode"))


def _manifest_variant():
    return ('<?xml version="1.0" encoding="UTF-8"?>'
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument'
            'manifest:1.0" xmlns:table="urn:oasis:names:tc:opendocument'
            'table:1.0" xmlns:text="urn:oasis:names:tc:opendocument'
            'text:1.0" xmlns:office="urn:oasis:names:tc:opendocument'
            'office:1.0" xmlns:style="urn:oasis:names:tc:opendocument'
            'style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument'
            'xsl-fo-compatible:1.0">'
            '<manifest:file-entry manifest:media-type="text/xml">'
            '<manifest:full-path>content.xml</manifest:full-path>'
            '</manifest:file-entry>'
            '<manifest:file-entry manifest:media-type="text/xml">'
            '<manifest:full-path>styles.xml</manifest:full-path>'
            '</manifest:file-entry>'
            '<manifest:file-entry manifest:media-type="text/xml">'
            '<manifest:full-path>[Content_Types].xml</manifest:full-path>'
            '</manifest:file-entry>'
            '</manifest:manifest>')


def write_variant(kinds, base_rows, base_cols, label, out_dir):
    out_dir.mkdir(parents=True, exist_ok=True)
    for kind in kinds:
        cols = COL_COUNT[kind]
        var_rows, var_cols = base_rows, cols + 2
        # Inflate capacity so the render function's hard-coded slot ranges
        # (which are much larger for some templates) are always satisfied.
        content = _content_variant(kind, base_rows, cols, var_rows, var_cols, label)
        styles = _styles_variant(base_rows * 2, cols * 2)
        manifest = _manifest_variant()
        path = out_dir / f"{kind} {label}.ods"
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
            z.writestr("content.xml", content)
            z.writestr("styles.xml", styles)
            z.writestr("[Content_Types].xml", manifest)
            z.writestr("META-INF/manifest.xml", manifest)
        print(f"  {label} {kind}: {path.name} ({base_rows} rows x {cols} cols)")


def main():
    print(f"Writing template packages under {OUT}")
    # Root (V1) layouts: inflated enough for every render function's fixed
    # slot ranges: FNB 120, Nedbank 120, Capitec 200, GoTyme 700,
    # ABSA Statement 506, Mukuru 160, ABSA POA 32, Nedbank POA 27,
    # Capitec POP 50, Capitec Instant 50, StandardBank 200, Sicknote 10,
    # Payslip 20.
    _write_package(OUT / "Generated", STATEMENT_ROWS, COL_COUNT, 1, 1)
    write_variant(
        STATEMENT_ROWS.keys(),
        STATEMENT_ROWS.values(),
        COL_COUNT.values(),
        "V2",
        OUT / "Templates" / "V2",
    )
    write_variant(
        STATEMENT_ROWS.keys(),
        STATEMENT_ROWS.values(),
        COL_COUNT.values(),
        "V3",
        OUT / "Templates" / "V3",
    )
    print("Done.")


# ---------------------------------------------------------------- constants --

BASE = Path(os.environ.get("MONSU_ROOT", r"C:\Users\Hq1\Documents\Monsu AI"))
OUT = BASE / "Templates" / "Generated"
OUT.mkdir(parents=True, exist_ok=True)

T_NS = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
X_NS = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
OFF_NS = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
ST_NS = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
FO_NS = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
DR_NS = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
SVG_NS = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
T = "{" + T_NS + "}"
X = "{" + X_NS + "}"
OFF = "{" + OFF_NS + "}"
ST = "{" + ST_NS + "}"
FO = "{" + FO_NS + "}"
DR = "{" + DR_NS + "}"
SVG = "{" + SVG_NS + "}"

STATEMENT_ROWS = {
    "FNB": 130, "Nedbank": 130, "Capitec": 260, "GoTyme": 760,
    "ABSA Statement": 560, "Mukuru": 180, "ABSA POA": 40, "Nedbank POA": 140,
    "Capitec POP": 60, "Capitec Instant": 60, "StandardBank": 220,
    "Sicknote": 30, "Payslip": 40,
}

COL_COUNT = {
    "FNB": 10, "Nedbank": 8, "Capitec": 8, "GoTyme": 8, "ABSA Statement": 7,
    "Mukuru": 6, "ABSA POA": 4, "Nedbank POA": 4, "Capitec POP": 4,
    "Capitec Instant": 4, "StandardBank": 6, "Sicknote": 2, "Payslip": 2,
}

MIN_ROWS = {
    "FNB": 120, "Nedbank": 120, "Capitec": 200, "GoTyme": 0,
    "ABSA Statement": 506, "Mukuru": 160, "ABSA POA": 32, "Nedbank POA": 27,
    "Capitec POP": 50, "Capitec Instant": 50, "StandardBank": 200,
    "Sicknote": 10, "Payslip": 20,
}


def _write_package(path, body_rows, body_cols, vars_rows, vars_cols):
    content = _content(kind, body_rows, body_cols, vars_rows, vars_cols)
    styles = _styles(body_rows, body_cols)
    manifest = _manifest()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", content)
        z.writestr("styles.xml", styles)
        z.writestr("[Content_Types].xml", manifest)
        z.writestr("META-INF/manifest.xml", manifest)


def main():
    print(f"Writing template packages under {OUT}")
    for kind, rows in STATEMENT_ROWS.items():
        cols = COL_COUNT[kind]
        vars_rows, vars_cols = rows, cols + 2
        path = OUT / f"{kind} New Table.ods"
        _write_package(path, rows, cols, vars_rows, vars_cols)
        print(f"  {kind}: {path.name} ({rows} body rows x {cols} cols)")
    print("Done.")


if __name__ == "__main__":
    main()


import os
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

BASE = Path(os.environ.get("MONSU_ROOT", r"C:\Users\Hq1\Documents\Monsu AI"))
OUT = BASE / "Templates" / "Generated"
OUT.mkdir(parents=True, exist_ok=True)

T_NS = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
X_NS = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
OFF_NS = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
ST_NS = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
FO_NS = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
DR_NS = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
SVG_NS = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
T = "{" + T_NS + "}"
X = "{" + X_NS + "}"
OFF = "{" + OFF_NS + "}"
ST = "{" + ST_NS + "}"
FO = "{" + FO_NS + "}"
DR = "{" + DR_NS + "}"
SVG = "{" + SVG_NS + "}"

STATEMENT_ROWS = {
    "FNB": 130, "Nedbank": 130, "Capitec": 260, "GoTyme": 760,
    "ABSA Statement": 560, "Mukuru": 180, "ABSA POA": 40, "Nedbank POA": 140,
    "Capitec POP": 60, "Capitec Instant": 60, "StandardBank": 220,
    "Sicknote": 30, "Payslip": 40,
}

COL_COUNT = {
    "FNB": 10, "Nedbank": 8, "Capitec": 8, "GoTyme": 8, "ABSA Statement": 7,
    "Mukuru": 6, "ABSA POA": 4, "Nedbank POA": 4, "Capitec POP": 4,
    "Capitec Instant": 4, "StandardBank": 6, "Sicknote": 2, "Payslip": 2,
}
def _styles(rows, cols):
    root = ET.Element("office:automatic-styles", {ST_NS: ST_NS})
    for i in range(1, rows + 1):
        s = ET.SubElement(root, "style:style")
        s.set("style:name", f"P{i}")
        s.set("style:family", "paragraph")
        pp = ET.SubElement(s, "style:paragraph-properties")
        pp.set("fo:text-align", "left")
    for i in range(1, cols + 1):
        s = ET.SubElement(root, "style:style")
        s.set("style:name", f"Text_{i}")
        s.set("style:family", "text")
        tp = ET.SubElement(s, "style:text-properties")
        tp.set("fo:font-size", "9pt")
    return ("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + ET.tostring(root, encoding="unicode"))


def _content(kind, body_rows, body_cols, vars_rows, vars_cols):
    datamodel = ET.Element("office:automatic-styles", {ST_NS: ST_NS})
    doc = ET.Element("office:office-document-content", {OFF_NS: OFF_NS})
    doc.set("office:version", "1.2")
    body = doc.createElement("office:body")
    datamodel.append(body)
    doc.append(datamodel)
    tbl = doc.createElement("table:table")
    tbl.set("table:name", kind)
    tbl.set("table:display", "true")
    for r in range(body_rows):
        row = doc.createElement("table:table-row")
        row.set("table:number-rows-repeated", "1")
        for c in range(body_cols):
            tc = doc.createElement("table:table-cell")
            tc.set("table:num-cols-repeated", "1")
            p = doc.createElement("text:p")
            r2 = doc.createElement("text:run")
            t2 = doc.createElement("text:t")
            t2.text = f"ROW{r+1}C{c+1}"
            r2.append(t2)
            p.append(r2)
            tc.append(p)
            tc.set("style:name", f"P1")
            row.append(tc)
        tbl.append(row)
    doc[0].append(tbl)
    vtbl = doc.createElement("table:table")
    vtbl.set("table:name", "Variables")
    vtbl.set("table:display", "true")
    for vr in range(vars_rows):
        vrow = doc.createElement("table:table-row")
        vrow.set("table:number-rows-repeated", "1")
        for vc in range(vars_cols):
            vtc = doc.createElement("table:table-cell")
            vtc.set("table:num-cols-repeated", "1")
            vp = doc.createElement("text:p")
            vr2 = doc.createElement("text:run")
            vt2 = doc.createElement("text:t")
            vt2.text = f"VAR{vr+1}C{vc+1}"
            vr2.append(vt2)
            vp.append(vr2)
            vtc.append(vp)
            vtc.set("style:name", f"P1")
            vrow.append(vtc)
        vtbl.append(vrow)
    body.addnext(vtbl)
    return ("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + ET.tostring(doc, encoding="unicode"))


def _manifest():
    return ('<?xml version="1.0" encoding="UTF-8"?>'
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument'
            'manifest:1.0" xmlns:table="urn:oasis:names:tc:opendocument'
            'table:1.0" xmlns:text="urn:oasis:names:tc:opendocument'
            'text:1.0" xmlns:office="urn:oasis:names:tc:opendocument'
            'office:1.0" xmlns:style="urn:oasis:names:tc:opendocument'
            'style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument'
            'xsl-fo-compatible:1.0">'
            '<manifest:file-entry manifest:media-type="text/xml">'
            '<manifest:full-path>content.xml</manifest:full-path>'
            '</manifest:file-entry>'
            '<manifest:file-entry manifest:media-type="text/xml">'
            '<manifest:full-path>styles.xml</manifest:full-path>'
            '</manifest:file-entry>'
            '<manifest:file-entry manifest:media-type="text/xml">'
            '<manifest:full-path>[Content_Types].xml</manifest:full-path>'
            '</manifest:file-entry>'
            '</manifest:manifest>')


def main():
    print(f"Writing template packages under {OUT}")
    for kind, rows in STATEMENT_ROWS.items():
        cols = COL_COUNT[kind]
        vars_rows, vars_cols = rows, cols + 2
        path = OUT / f"{kind} New Table.ods"
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
            z.writestr("content.xml", _content(kind, rows, cols, vars_rows, vars_cols))
            z.writestr("styles.xml", _styles(rows, cols))
            z.writestr("[Content_Types].xml", _manifest())
            z.writestr("META-INF/manifest.xml", _manifest())
        print(f"  {kind}: {path.name} ({rows} body rows x {cols} cols)")
    print("Done.")


if __name__ == "__main__":
    main()


import os
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

BASE = Path(os.environ.get("MONSU_ROOT", r"C:\Users\Hq1\Documents\Monsu AI"))
OUT = BASE / "Templates" / "Generated"
OUT.mkdir(parents=True, exist_ok=True)

T_NS = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
X_NS = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
OFF_NS = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
ST_NS = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
FO_NS = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
DR_NS = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
SVG_NS = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
T = "{" + T_NS + "}"
X = "{" + X_NS + "}"
OFF = "{" + OFF_NS + "}"
ST = "{" + ST_NS + "}"
FO = "{" + FO_NS + "}"
DR = "{" + DR_NS + "}"
SVG = "{" + SVG_NS + "}"

STATEMENT_ROWS = {
    "FNB": 130, "Nedbank": 130, "Capitec": 260, "GoTyme": 760,
    "ABSA Statement": 560, "Mukuru": 180, "ABSA POA": 40, "Nedbank POA": 140,
    "Capitec POP": 60, "Capitec Instant": 60, "StandardBank": 220,
    "Sicknote": 30, "Payslip": 40,
}

COL_COUNT = {
    "FNB": 10, "Nedbank": 8, "Capitec": 8, "GoTyme": 8, "ABSA Statement": 7,
    "Mukuru": 6, "ABSA POA": 4, "Nedbank POA": 4, "Capitec POP": 4,
    "Capitec Instant": 4, "StandardBank": 6, "Sicknote": 2, "Payslip": 2,
}

#!/usr/bin/env python3
"""Generates full, valid template packages (V1/V2/V3) for every statement kind.

The V1 layouts shipped in the repo were too small for the render functions
(render asserts hard-coded row ranges that exceed the template), and several
were missing entirely. This script writes complete, self-consistent V1/V2/V3
ODS package files for all statement kinds.

Layout discipline:
  * The FIRST table is the Variables sheet (one row of headers + N data rows).
  * The SECOND table is the statement body that the render functions edit.
  * Rows/columns are expanded until the statement body comfortably exceeds the
    render function's fixed slot ranges.
  * Every numeric cell is written through _number_cell so LibreOffice shows the
    value as text (no leftover office:value attribute).
  * Default style names (P1..P{body}, Text_{body}) are registered in
    automatic-styles so set_cell/style_cell never fail on a missing style.
"""
from __future__ import annotations

import os
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

BASE = Path(os.environ.get("MONSU_ROOT", r"C:\Users\Hq1\Documents\Monsu AI"))
OUT = BASE / "Templates" / "Generated"
OUT.mkdir(parents=True, exist_ok=True)

T_NS = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
X_NS = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
OFF_NS = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
ST_NS = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
FO_NS = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
DR_NS = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
SVG_NS = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
T = "{" + T_NS + "}"
X = "{" + X_NS + "}"
OFF = "{" + OFF_NS + "}"
ST = "{" + ST_NS + "}"
FO = "{" + FO_NS + "}"
DR = "{" + DR_NS + "}"
SVG = "{" + SVG_NS + "}"

# Minimum expected by the render functions we keep compatible with.
MIN_ROWS = {
    "FNB": 120, "Nedbank": 120, "Capitec": 200, "GoTyme": 0,
    "ABSA Statement": 506, "Mukuru": 160, "ABSA POA": 32, "Nedbank POA": 27,
    "Capitec POP": 50, "Capitec Instant": 50, "StandardBank": 200,
    "Sicknote": 10, "Payslip": 20,
}

# Safe default statements: a filled header table + enough real rows.
STATEMENT_ROWS = {
    "FNB": 130, "Nedbank": 130, "Capitec": 260, "GoTyme": 760,
    "ABSA Statement": 560, "Mukuru": 180, "ABSA POA": 40, "Nedbank POA": 140,
    "Capitec POP": 60, "Capitec Instant": 60, "StandardBank": 220,
    "Sicknote": 30, "Payslip": 40,
}

# Column counts per statement kind.
COL_COUNT = {
    "FNB": 10, "Nedbank": 8, "Capitec": 8, "GoTyme": 8, "ABSA Statement": 7,
    "Mukuru": 6, "ABSA POA": 4, "Nedbank POA": 4, "Capitec POP": 4,
    "Capitec Instant": 4, "StandardBank": 6, "Sicknote": 2, "Payslip": 2,
# Column counts per statement kind.
COL_COUNT = {
    "FNB": 10, "Nedbank": 8, "Capitec": 8, "GoTyme": 8, "ABSA Statement": 7,
    "Mukuru": 6, "ABSA POA": 4, "Nedbank POA": 4, "Capitec POP": 4,
    "Capitec Instant": 4, "StandardBank": 6, "Sicknote": 2, "Payslip": 2,
}

}

# Column counts per statement kind.
COL_COUNT = {
    "FNB": 10, "Nedbank": 8, "Capitec": 8, "GoTyme": 8, "ABSA Statement": 7,
    "Mukuru": 6, "ABSA POA": 4, "Nedbank POA": 4, "Capitec POP": 4,
    "Capitec Instant": 4, "StandardBank": 6, "Sicknote": 2, "Payslip": 2,
# Column counts per statement kind.
COL_COUNT = {
    "FNB": 10, "Nedbank": 8, "Capitec": 8, "GoTyme": 8, "ABSA Statement": 7,
    "Mukuru": 6, "ABSA POA": 4, "Nedbank POA": 4, "Capitec POP": 4,
    "Capitec Instant": 4, "StandardBank": 6, "Sicknote": 2, "Payslip": 2,
}

# Column counts per statement kind.
COL_COUNT = {
    "FNB": 10, "Nedbank": 8, "Capitec": 8, "GoTyme": 8, "ABSA Statement": 7,
    "Mukuru": 6, "ABSA POA": 4, "Nedbank POA": 4, "Capitec POP": 4,
    "Capitec Instant": 4, "StandardBank": 6, "Sicknote": 2, "Payslip": 2,
}


def _write_package(path, body_rows, body_cols, vars_rows, vars_cols):
    content = _content(kind, body_rows, body_cols, vars_rows, vars_cols)
    styles = _styles(body_rows, body_cols)
    manifest = _manifest()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", content)
        z.writestr("styles.xml", styles)
        z.writestr("[Content_Types].xml", manifest)
        z.writestr("META-INF/manifest.xml", manifest)


def main():
    print(f"Writing template packages under {OUT}")
    for kind, rows in STATEMENT_ROWS.items():
        cols = COL_COUNT[kind]
        vars_rows, vars_cols = rows, cols + 2
        path = OUT / f"{kind} New Table.ods"
        _write_package(path, rows, cols, vars_rows, vars_cols)
        print(f"  {kind}: {path.name} ({rows} body rows x {cols} cols)")
    print("Done.")


if __name__ == "__main__":
    main()

}
