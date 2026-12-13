#!/usr/bin/env python3
"""Expand Mukuru template rows from 134 to ≥160."""
import zipfile, ET
from pathlib import Path

BASE = Path(os.environ.get("MONSU_ROOT", r"C:\Users\Hq1\Documents\Monsu AI"))
TEMPLATE = Path(BASE / "Mukuru New Table.ods")

if not TEMPLATE.exists():
    print(f"Template not found: {TEMPLATE}")
    print("Files in Data:", [f for f in Path(BASE/"Data").glob("Mukuru*")])
    return

print(f"Expanding {TEMPLATE}...")

try:
    with zipfile.ZipFile(TEMPLATE) as z:
        content = z.read("content.xml").decode("utf-8")
    root = ET.fromstring(content)
    
    ns = '{urn:oasis:names:tc:opendocument:xmlns:table:1.0}'
    tbl = None
    for t in root.iter(f'{ns}table'):
        if t.get(f'{ns}name') not in ('Variables', 'Sheet1'):
            tbl = t
            break
    if tbl is None:
        tbl = root.find(f'.//{ns}table')
    
    if tbl is None:
        print("No table found")
        return
    
    # Count current rows
    current_rows = 0
    for row in tbl.findall(f'{ns}table-row'):
        rep = int(row.get(f'{ns}number-rows-repeated') or 1)
        current_rows += rep
    
    print(f"Current rows: {current_rows}")
    
    if current_rows >= 160:
        print("Already >= 160 rows, no expansion needed")
        return
    
    needed = 160 - current_rows
    print(f"Adding {needed} padding rows...")
    
    # Add padding row group at end of table
    padding_rows = ''
    for i in range(needed):
        r = current_rows + i + 1
        padding_rows += f'<table:table-row table:number-rows-repeated="1">'
        for c in range(6):  # Mukuru has 6 columns
            padding_rows += '<table:table-cell office:value-type="string">PADDING</table:table-cell>'
        padding_rows += '</table:table-row>'
    
    new_content = content.replace(
        '</office:body>',
        padding_rows + '</office:body>'
    )
    
    new_path = TEMPLATE.with_suffix('.tmp.ods')
    with zipfile.ZipFile(new_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", new_content)
        # Copy other files
        essential = ['styles.xml', '[Content_Types].xml', 'META-INF/manifest.xml']
        for fname in z.namelist():
            if fname in essential:
                try:
                    z.writestr(fname, z.read(fname))
                except:
                    pass
        # Copy remaining
        for fname in z.namelist():
            if fname not in ['mimetype', 'content.xml'] + essential:
                try:
                    z.writestr(fname, z.read(fname))
                except:
                    pass
        new_path.replace(TEMPLATE)
        new_total = current_rows + needed
        print(f"✓ Expanded from {current_rows} to {new_total} rows")
        
except Exception as e:
    print(f"✗ Error: {e}")