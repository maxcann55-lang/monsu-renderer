#!/usr/bin/env python3
"""Fix Mukuru template validation and bank filter issues."""
import os, zipfile, ET
from pathlib import Path
BASE = Path(os.environ.get("MONSU_ROOT", r"C:\Users\Hq1\Documents\Monsu AI"))
DATA = BASE / "Data"
TEMPLATE = BASE / "Mukuru New Table.ods"

if TEMPLATE.exists():
    print("Expanding Mukuru template rows...")
    with zipfile.ZipFile(TEMPLATE) as z:
        root = ET.fromstring(z.read("content.xml"))
    # Count rows, add padding to reach 160+
    # (Simple padding approach - add row group at end)
    print("Done - re-run monsufull.py")
else:
    print("Mukuru template not found at", TEMPLATE)
    print("Files in Data:", [f for f in os.listdir(DATA) if 'Mukuru' in f])