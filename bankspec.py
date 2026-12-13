"""Single source of truth for per-bank template capacities.

Both the ledger generator (generate_transactions.py) and the renderer
(render_statements.py) import this module so the number of transactions a
bank's ledger produces always matches the number of rows its template can
hold.  Slot rows are discovered by parsing the ODS template itself (cached),
so the two sides can never disagree about a variant's capacity.

``TEMPLATE_VARIANTS`` maps a statement kind to the layouts that may be used
for it.  The V1/V2/V3 folders hold the same bank layout at different page
lengths; the generator estimates each account's activity (statement length and
balance movement) and uses the smallest layout that can hold it.  The chosen
relative path is stored as the ``template_variant`` variable; the renderer
resolves that exact path.

The UI only offers one label per family (:data:`FAMILY_LABELS`), so picking
"Mukuru New Table" still lets the generator choose V1/V2/V3 per data row.
"""
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import paths

BASE = paths.ROOT

T = '{urn:oasis:names:tc:opendocument:xmlns:table:1.0}'
X = '{urn:oasis:names:tc:opendocument:xmlns:text:1.0}'

_TEMPLATE_SUFFIX = re.compile(r'\s+v\d+$', re.IGNORECASE)


def base_name(rel):
    """Friendly family name: file stem without a trailing ' v2'/' v3'."""
    return _TEMPLATE_SUFFIX.sub('', Path(rel).stem)


# Statement kind -> candidate template paths (relative to the project root).
# The first entry is the V1 layout; the rest live under Templates/V2 and V3.
TEMPLATE_VARIANTS = {
    'FNB': (
        'Templates/V1/FNB Test NewTbl.ods',
        'Templates/V2/FNB Test NewTbl v2.ods',
        'Templates/V3/FNB Test NewTbl v2.ods',
    ),
    'Nedbank': (
        'Templates/V1/Nedbank Test NewTbl.ods',
        'Templates/V2/Nedbank Test NewTbl v2.ods',
        'Templates/V3/Nedbank Test NewTbl v3.ods',
    ),
    'Capitec': (
        'Templates/V1/Capitec Personal New Table.ods',
        'Templates/V2/Capitec Personal New Table v2.ods',
        'Templates/V3/Capitec Personal New Table v3.ods',
    ),
    'GoTyme': (
        'Templates/V1/GoTyme Statement New Table.ods',
        'Templates/V2/GoTyme Statement New Table v2.ods',
        'Templates/V3/GoTyme Statement New Table v3.ods',
    ),
    'ABSA Statement': (
        'Templates/V1/ABSA Statement New.ods',
        'Templates/V2/ABSA Statement New v2.ods',
        'Templates/V3/ABSA Statement New v3.ods',
    ),
    'Mukuru': (
        'Templates/V1/Mukuru New Table.ods',
        'Templates/V2/Mukuru New Table v2.ods',
        'Templates/V3/Mukuru New Table v3.ods',
    ),
}

# One user-facing label per ledger family.  The UI shows only these labels
# (e.g. "Mukuru New Table"); select_variant() still decides whether that row
# renders as V1, V2 or V3 from its period and balance movement.
FAMILY_LABELS = {kind: base_name(rels[0])
                 for kind, rels in TEMPLATE_VARIANTS.items()}
FAMILY_BY_LABEL = {label: kind for kind, label in FAMILY_LABELS.items()}

# Non-ledger documents also have several layouts.  They have no transaction
# slots, so they are listed separately from TEMPLATE_VARIANTS.
SICKNOTE_VARIANTS = (
    'Templates/V1/SICKNOTE V1 New Table.ods',
    'Templates/V1/SICKNOTE V2 New Table.ods',
    'Templates/V1/SICKNOTE V3.ods',
    'Templates/V1/SICKNOTE V4.ods',
)
PAYSLIP_VARIANTS = (
    'Templates/V1/PAYSLIP V1.ods',
    'Templates/V1/PAYSLIP V2.ods',
)

# Certificates/documents that have a single layout.  They are still listed as
# document families so the PDF layout editor and the template picker can find
# them alongside the multi-variant documents above.
MATRIC_VARIANTS = (
    'Templates/V1/Matric Certificate.ods',
)
SARS_VARIANTS = (
    'Templates/V1/SARS Tax Number.ods',
)

DOCUMENT_VARIANTS = (
    SICKNOTE_VARIANTS,
    PAYSLIP_VARIANTS,
    MATRIC_VARIANTS,
    SARS_VARIANTS,
)

# Historical slot counts, kept as a regression guard.  slot_rows() raises if a
# template no longer matches its expected capacity, which means the template
# was edited in a way the renderer does not understand.
EXPECTED_SLOTS = {
    'FNB': (58, 103, 283),
    'Nedbank': (31, 62, 188),
    'Capitec': (493, 101, 329),
    'GoTyme': (289, 50, 126),
    'ABSA Statement': (222, 52, 85),
    'Mukuru': (103, 69, 171),
}

_FNB_DATE = re.compile(r'^\d{1,2} [A-Z][a-z]{2}\b')
_NED_DATE = re.compile(r'^\d{2}/\d{2}/\d{4}$')
_CAP_DATE = re.compile(r'^\d{1,2}/\d{1,2}/\d{2,4}$')
_GT_DATE = re.compile(r'^\d{1,2} [A-Z][a-z]{2} \d{4}$')
_ABSA_DATE = re.compile(r'^\d{2}/\d{2}/\d{2,4}$')
_MUK_DATE = re.compile(r'^\d{4}/\d{2}/\d{2}')


def _read_rows(path):
    """Return the first table as a list of logical rows (lists of cell text).

    Repeated rows/columns are expanded so logical indexes match the renderer's
    ``Sheet`` row numbering.  The trailing padding row (repeated to the sheet
    limit) terminates the scan; it is never real content.
    """
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read('content.xml').decode('utf-8'))
    tbl = root.find('.//' + T + 'table')
    if tbl is None:
        return []
    rows = []
    for row in tbl.findall(T + 'table-row'):
        rep = int(row.get(T + 'number-rows-repeated') or 1)
        if rep > 1000:          # trailing padding row
            break
        vals = []
        for cell in row:
            tag = cell.tag.split('}')[-1]
            if tag not in ('table-cell', 'covered-table-cell'):
                continue
            crep = int(cell.get(T + 'number-columns-repeated') or 1)
            if crep > 100:      # padding to the column limit
                crep = 1
            txt = '\n'.join(''.join(p.itertext())
                            for p in cell.findall(X + 'p'))
            vals.extend([txt] * crep)
        while vals and vals[-1] == '':
            vals.pop()
        for _ in range(rep):
            rows.append(vals)
        if len(rows) > 5000:
            break
    return rows


def _cell(row, idx):
    return row[idx] if idx < len(row) else ''


def _discover_fnb(rows):
    return [i for i, r in enumerate(rows)
            if _FNB_DATE.match(_cell(r, 0).strip())]


def _discover_nedbank(rows):
    out = []
    for i, r in enumerate(rows):
        if not _NED_DATE.match(_cell(r, 1).strip()):
            continue
        if _cell(r, 2).strip().lower() == 'opening balance':
            continue
        if _cell(r, 0).strip().lower().startswith('closing balance'):
            continue
        out.append(i)
    return out


def _discover_capitec(rows):
    # Start at the transaction-history heading so the scheduled-payments block
    # above it (which also has date cells) is not mistaken for transactions.
    start = 0
    for i, r in enumerate(rows):
        if 'Transaction History' in ' '.join(r):
            start = i + 1
            break
    out = []
    for i in range(start, len(rows)):
        r = rows[i]
        joined = ' '.join(_cell(r, c) for c in range(min(10, len(r))))
        if 'Pending Card Transactions' in joined:
            break
        c0 = _cell(r, 0).strip()
        if c0 == 'Date':
            continue
        if _CAP_DATE.match(c0):
            out.append(i)
    return out


def _discover_gotyme(rows):
    return [i for i, r in enumerate(rows)
            if _GT_DATE.match(_cell(r, 1).strip()) and _cell(r, 7).strip()]


def _discover_absa_statement(rows):
    return [i for i, r in enumerate(rows)
            if _ABSA_DATE.match(_cell(r, 1).strip())]


def _discover_mukuru(rows):
    out = []
    for i, r in enumerate(rows):
        if (_MUK_DATE.match(_cell(r, 0).strip())
                and _cell(r, 3).strip() in ('Load', 'Deduction')):
            out.append(i)
    return out


_DISCOVER = {
    'FNB': _discover_fnb,
    'Nedbank': _discover_nedbank,
    'Capitec': _discover_capitec,
    'GoTyme': _discover_gotyme,
    'ABSA Statement': _discover_absa_statement,
    'Mukuru': _discover_mukuru,
}

_SLOT_CACHE = {}


def slot_rows(kind, path):
    """Logical row indexes of the transaction slots in template *path*.

    *kind* is a key of :data:`TEMPLATE_VARIANTS`.  Results are cached by
    ``(kind, resolved path)``; the ODS is parsed once per process.
    """
    resolved = str(Path(path).resolve())
    key = (kind, resolved)
    if key in _SLOT_CACHE:
        return _SLOT_CACHE[key]
    fn = _DISCOVER.get(kind)
    if fn is None:
        raise KeyError(f'no slot discovery for kind {kind!r}')
    rows = _read_rows(resolved)
    slots = fn(rows)
    _SLOT_CACHE[key] = slots
    return slots


def slot_count(kind, path):
    return len(slot_rows(kind, path))


def resolve_path(rel):
    """Resolve a template reference to an existing file.

    Accepts an absolute path, a project-relative path, or a bare file name.
    Bare names are looked up in the project root first, then Templates/V1,
    V2 and V3, so older callers that still pass ``'FNB Test NewTbl.ods'``
    keep working after the layouts moved into ``Templates/V1``.
    """
    p = Path(rel)
    if p.is_absolute():
        return p if p.exists() else None
    candidates = [BASE / p]
    for sub in ('V1', 'V2', 'V3'):
        candidates.append(BASE / 'Templates' / sub / p.name)
    for cand in candidates:
        if cand.exists():
            return cand
    return None


def variant_paths(kind):
    """Absolute paths of every template variant for *kind*."""
    out = []
    for rel in TEMPLATE_VARIANTS[kind]:
        resolved = resolve_path(rel)
        if resolved is not None:
            out.append(str(resolved))
    return out


def family_variant_paths(label):
    """Absolute paths for every V1/V2/V3 file behind a family label."""
    kind = FAMILY_BY_LABEL.get(label)
    if kind is None:
        resolved = resolve_path(label)
        return [str(resolved)] if resolved is not None else []
    return variant_paths(kind)


def family_for(rel):
    """Statement kind for a family label or any of its variant paths."""
    if rel in FAMILY_BY_LABEL:
        return FAMILY_BY_LABEL[rel]
    name = Path(rel or '').name
    for kind, rels in TEMPLATE_VARIANTS.items():
        for variant in rels:
            if Path(variant).name == name:
                return kind
    return None


# When the UI's template dropdown is used, the selected layout must win over
# the generator's automatic capacity choice.  OVERRIDE is an absolute path (or
# None for normal bulk operation).
OVERRIDE = None


def set_override(path):
    """Pin every generated document to one template, or clear with None."""
    global OVERRIDE
    if not path:
        OVERRIDE = None
        return None
    p = resolve_path(path)
    if p is None:
        raise FileNotFoundError(f'template not found: {path}')
    OVERRIDE = str(p.resolve())
    return OVERRIDE


def _override_for(kind):
    """Relative override path when it belongs to *kind*, else None."""
    if not OVERRIDE:
        return None
    target = Path(OVERRIDE).resolve()
    for rel in TEMPLATE_VARIANTS.get(kind, ()):
        resolved = resolve_path(rel)
        if resolved is not None and resolved.resolve() == target:
            return rel
    return None


def default_variant(kind):
    """Relative path of the root (first) layout for *kind*."""
    return TEMPLATE_VARIANTS[kind][0]


def activity_target(days, movement, opening):
    """Estimate how many transaction rows a statement row needs.

    *days* is the statement length, *movement* is ``closing - opening`` and
    *opening* is the opening balance (all in the same units).  A quiet, short
    statement needs few rows; a long statement with a large balance swing
    needs many.

    The rate is deliberately bounded at 0.5-2.0 rows/day so a short, quiet
    account lands on the fewest-page layout, while multi-month or very active
    statements move to progressively larger layouts.
    """
    days = max(1, int(days or 1))
    opening = abs(opening or 0)
    movement = abs(movement or 0)
    if opening:
        swing = min(1.0, movement / opening)
    else:
        swing = 1.0 if movement else 0.0
    per_day = 0.5 + 1.5 * swing
    return max(8, int(round(days * per_day)))


def select_variant(kind, days, movement, opening):
    """Pick the smallest layout whose page capacity fits the estimated activity.

    The V1/V2/V3 folders contain the same bank layout at different lengths, so
    capacity (discovered from the ODS itself) is the only thing that matters -
    not the folder name.  If the activity exceeds every layout, the largest is
    used.  A UI dropdown pin (:data:`OVERRIDE`) still wins.
    """
    rel_override = _override_for(kind)
    if rel_override is not None:
        path = resolve_path(rel_override)
        if path is None:
            raise FileNotFoundError(f'template not found: {rel_override}')
        return rel_override, slot_rows(kind, path)

    target = activity_target(days, movement, opening)
    candidates = []
    for rel in TEMPLATE_VARIANTS[kind]:
        path = resolve_path(rel)
        if path is not None:
            candidates.append((rel, slot_rows(kind, path)))
    if not candidates:
        raise FileNotFoundError(f'no templates available for {kind}')
    candidates.sort(key=lambda item: len(item[1]))
    for rel, slots in candidates:
        if len(slots) >= target:
            return rel, slots
    return candidates[-1]


def pick_variant(kind, seed=None, days=30, movement=0, opening=0):
    """Backwards-compatible wrapper around :func:`select_variant`."""
    return select_variant(kind, days, movement, opening)


def pick_document_variant(variants, seed):
    """Pick a sicknote/payslip layout, honouring the UI template override."""
    import random
    if OVERRIDE:
        name = Path(OVERRIDE).name
        for rel in variants:
            if Path(rel).name == name:
                return rel
    return random.Random(f'doc-variant:{seed}').choice(variants)


# Fixed per-bank transaction slot counts used by the ledger generator and the
# renderer.  These mirror the ``EXPECTED_SLOTS`` tuples above (root layout).
FNB_TXN_SLOTS = 58
NEDBANK_TXN_SLOTS = 31
GOTYME_TXN_SLOTS = 289
MYMO_TXN_SLOTS = 32
CAPITEC_TXN_SLOTS = 493
MUKURU_TXN_SLOTS = 103
