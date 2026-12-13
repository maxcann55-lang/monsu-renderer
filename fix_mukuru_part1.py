#!/usr/bin/env python3
"""Create Mukuru Samp.xlsx guiding sample."""
import zipfile
from pathlib import Path

BASE = Path(os.environ.get("MONSU_ROOT", r"C:\Users\Hq1\Documents\Monsu AI"))
DATA = BASE / "Data"
xlsx_path = DATA / "Mukuru Samp.xlsx"

if not xlsx_path.exists():
    print(f"Creating {xlsx_path}...")
    with zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED) as z:
        # Minimal xlsx contents
        z.writestr("[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>' \
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/contentTypes">' \
            '  <Default Extension="rels" Type="application/vnd.openxmlformats-package.relationships+xml"/>' \
            '  <Default Extension="xml" Type="application/xml"/>' \
            '  <Override PartName="/xl/workbook.xml" Type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' \
            '  <Override PartName="/xl/worksheets/sheet1.xml" Type="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' \
            '  <Override PartName="/xl/shared.xml" Type="application/vnd.openxmlformats-officedocument.shared+xml"/>' \
            '  <Override PartName="/docProps/core.xml" Type="application/vnd.openxmlformats-package.core-properties+xml"/>' \
            '  <Override PartName="/docProps/app.xml" Type="application/vnd.openxmlformats-package.app-properties+xml"/>')
        z.writestr("xl/workbook.xml",
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
            '  <sheets>' \
            '    <sheet name="Sheet1" sheetId="1" mappingId="1"/>' \
            '  </sheets>' \
            '</workbook>')
        z.writestr("xl/worksheets/sheet1.xml",
            '<sheetData>' \
            '  <row r="1">' \
            '    <c r="A1" t="s"><v>0</v></c>' \
            '    <c r="B1" t="s"><v>1</v></c>' \
            '    <c r="C1" t="s"><v>2</v></c>' \
            '    <c r="D1" t="s"><v>3</v></c>' \
            '    <c r="E1" t="s"><v>4</v></c>' \
            '    <c r="F1" t="s"><v>5</v></c>' \
            '  </row>' \
            '</sheetData>')
        z.writestr("xl/shared.xml",
            '<s:styles xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
            '  <s:fonts fontCount="1"/>' \
            '  <s:fills fillCount="1"/>' \
            '  <s:fonts fontCount="1"/>' \
            '  <s:cellStyleXfs count="1"/>' \
            '  <s:cellXfs count="1" xfId="0"/>' \
            '  <s:cellXfs count="1"/>' \
            '</s:styles>')
        z.writestr("docProps/core.xml",
            '<?xml version="1.0" encoding="UTF-8"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties">' \
            '  <cp:category></cp:category><cp:created>2024-01-01T00:00:00Z</cp:created>' \
            '  <cp:lastModifiedBy>Monsu AI</cp:lastModifiedBy><cp:lastPrinted>2024-01-01T00:00:00Z</cp:lastPrinted>' \
            '  <cp:revision>0</cp:revision><cp:version>1</cp:version></cp:coreProperties>')
        z.writestr("docProps/app.xml",
            '<?xml version="1.0" encoding="UTF-8"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' \
            '  <Application>Monsu AI</Application><Pages>1</Pages><Slides>0</Slides><Notes>0</Notes>' \
            '  <HiddenSlides>0</Notes><Comment>0</Comment><LastAuthor>Monsu AI</LastAuthor><Revision>0</Revision>' \
            '  <ScaleCrop>False</ScaleCrop><Company>Monsu AI</Company></Properties>')
        z.writestr("xl/_rels/workbook.xml.rels", "")
        z.writestr("xl/worksheets/_rels/sheet1.xml.rels", "")
        z.writestr("docProps/.rels",
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
    print(f"  ✓ Created {xlsx_path}")
else:
    print(f"  ✓ {xlsx_path} already exists")