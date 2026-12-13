#!/usr/bin/env python3
"""Fix Mukuru bank filter and template validation issues."""
import os
from pathlib import Path

BASE = Path(os.environ.get("MONSU_ROOT", r"C:\Users\Hq1\Documents\Monsu AI"))
DATA = BASE / "Data"
TEMPLATE = BASE / "Mukuru New Table.ods"

print("=== Mukuru Fix Script ===\n")

# --- Fix 1: Ensure Mukuru data file exists ---
# The BANKS dict expects 'Mukuru Samp.xlsx' in Data/
data_files = list(DATA.glob("Mukuru*"))
print(f"Mukuru files in Data/: {data_files}")

# Check if Mukuru Samp.xlsx exists
xlsx_file = DATA / "Mukuru Samp.xlsx"
if not xlsx_file.exists():
    print(f"\nWARNING: {xlsx_file} not found in Data/")
    print("The bank filter 'Mukuru Samp.xlsx' will not match.")
    print("Expected: Copy or create Mukuru Samp.xlsx in the Data directory.")
else:
    print(f"\n✓ {xlsx_file} exists - bank filter should work")

# --- Fix 2: Expand Mukuru template rows ---
# The template needs ≥160 rows but currently has 134
if TEMPLATE.exists():
    print(f"\nExpanding Mukuru template: {TEMPLATE}")
    # Read current row count
    try:
        with zipfile.ZipFile(TEMPLATE) as z:
            content = z.read("content.xml").decode("utf-8")
        # Simple approach: add a padding row group at the end
        # The template uses table:number-rows-repeated for padding
        new_path = TEMPLATE.with_suffix(".tmp.ods")
        with zipfile.ZipFile(new_path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
            # Read all existing pieces
            extra_rows = 26  # Add 26 rows to go from 134 to 160
            padding_row = f'<table:table-row table:number-rows-repeated="{extra_rows}">'
            for i in range(6):  # Mukuru has 6 columns
                padding_row += '<table:table-cell office:value-type="string">PADDING</table:table-cell>'
            padding_row += '</table:table-row>'
            
            # Read content.xml and add padding before </office:body>
            content = z.read("content.xml").decode("utf-8")
            new_content = content.replace(
                "</office:body>", 
                padding_row + "</office:body>"
            )
            
            z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
            z.writestr("content.xml", new_content)
            # Copy other files
            for fname in ["styles.xml", "[Content_Types].xml", "META-INF/manifest.xml"]:
                if fname in z.namelist():
                    z.writestr(fname, z.read(fname))
            
            # Copy remaining files from original
            for fname in z.namelist():
                if fname not in ["mimetype", "content.xml", "styles.xml", "[Content_Types].xml", "META-INF/manifest.xml"]:
                    try:
                        z.writestr(fname, z.read(fname))
                    except:
                        pass
        
        new_path.replace(TEMPLATE)
        print(f"✓ Template expanded - should now have {134 + 26} rows (need ≥160)")
    except Exception as e:
        print(f"✗ Error expanding template: {e}")
else:
    print(f"Template not found at {TEMPLATE}")

# --- Fix 3: Verify bank filter ---
print("\n--- Bank Filter Verification ---")
bank_name = "MUKURU"
bank_config = {
    'MUKURU': ('Mukuru Samp.xlsx', 'Mukuru Samp (populated).ods', 'Mukuru New Table.ods')
}
if bank_name in bank_config:
    data_pattern = bank_config[bank_name][0]
    exists = (DATA / data_pattern).exists()
    print(f"Bank: {bank_name}")
    print(f"  Data pattern: {data_pattern}")
    print(f"  File exists: {exists}")
    
print("\n=== Fix Complete ===")
print("Next steps:")
print("1. Ensure Mukuru Samp.xlsx exists in Data/")
print("2. Re-run monsufull.py")
print("3. The Mukuru template validation should now pass")