"""Turn rendered statement spreadsheets into PDFs that match the originals.

The generated `.ods` files stay byte-for-byte valid against their templates;
all print settings (paper size, margins, master header/footer removal, print
scale and explicit page breaks) are applied to a throw-away copy.  The copy is
converted with an isolated LibreOffice profile, then each PDF page is mapped
onto the paper size taken from the reference PDFs in ``Filezz`` and centred.

Page plans are stored per template variant in ``pdf_layouts.json`` and edited
with ``pdf_layout_ui.py``.  ``Statements/_manifest.json`` records which variant
rendered each output, so a saved plan applies to every generated file from
that template.  Variants without a saved plan keep the family defaults below.

Usage:
    python pdf_export.py                 export every .ods in Statements/
    python pdf_export.py file.ods ...    export specific files
"""
from __future__ import annotations

import copy
import json
import os
import re
import shutil
import subprocess
import tempfile
import threading
import zipfile
from collections import OrderedDict
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET

import bankspec
import paths

BASE = str(paths.ROOT)
OUT = str(paths.OUT)
PDF_DIR = str(paths.PDF_DIR)
LAYOUTS_PATH = os.path.join(BASE, 'pdf_layouts.json')
MANIFEST_PATH = os.path.join(OUT, '_manifest.json')

TIMEOUT = 900

# LibreOffice is resolved at call time so a portable build, a per-user install
# or a non-default path works without editing this file.
_SOFFICE_CANDIDATES = (
    r'C:\Program Files\LibreOffice\program\soffice.com',
    r'C:\Program Files (x86)\LibreOffice\program\soffice.com',
    r'C:\Program Files\LibreOffice\program\soffice.exe',
    r'C:\Program Files (x86)\LibreOffice\program\soffice.exe',
)


def soffice_executable():
    """Return the LibreOffice binary to use, or None when not installed."""
    override = os.environ.get(paths.SOFFICE_ENV)
    if override:
        if os.path.exists(override):
            return override
        raise RuntimeError(
            f'MONSU_SOFFICE points to {override!r}, which does not exist')
    for candidate in _SOFFICE_CANDIDATES:
        if os.path.exists(candidate):
            return candidate
    for name in ('soffice.com', 'soffice', 'soffice.exe', 'libreoffice'):
        found = shutil.which(name)
        if found:
            return found
    return None


def require_soffice():
    """Return the LibreOffice binary or raise an actionable error."""
    binary = soffice_executable()
    if not binary:
        raise RuntimeError(
            'LibreOffice not found. Install LibreOffice, or set the '
            'MONSU_SOFFICE environment variable to the soffice(.com) binary.')
    return binary

NS_TABLE = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0'
NS_STYLE = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0'
NS_FO = 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0'
NS_OFFICE = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0'
NS_TEXT = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'
NS_DRAW = 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0'

T = '{%s}' % NS_TABLE
ST = '{%s}' % NS_STYLE
FO = '{%s}' % NS_FO
OF = '{%s}' % NS_OFFICE
X = '{%s}' % NS_TEXT
DR = '{%s}' % NS_DRAW


# Reference sizes measured from Filezz/*.pdf.
A4 = (595.28, 841.89)
LETTER = (612.0, 792.0)

# Spreadsheet range syntax accepted by the layout editor: a cell or a cell
# rectangle, optionally prefixed with a sheet name (``Sheet1.A1:J83``).
_RANGE_SPLIT = re.compile(r'[\n,;]+')


def normalize_ranges(raw):
    """Return a clean list of spreadsheet ranges (one entry per page)."""
    if raw is None:
        return []
    if isinstance(raw, str):
        items = _RANGE_SPLIT.split(raw)
    elif isinstance(raw, (list, tuple, set)):
        items = []
        for value in raw:
            items.extend(_RANGE_SPLIT.split(str(value)))
    else:
        items = [str(raw)]
    return [str(item).strip() for item in items if str(item).strip()]


def _qualified_range(range_text, sheet_name):
    """Return an ODF print range with the sheet name on both endpoints.

    LibreOffice stores a print area as ``Sheet1.A1:Sheet1.L61`` (the sheet is
    repeated after the colon); ``Sheet1.A1:L61`` also parses, but repeating the
    sheet is what LibreOffice itself writes.
    """
    text = str(range_text).strip()
    sheet = str(sheet_name)
    if any(ch in sheet for ch in " .'-") or not sheet.replace('_', '').isalnum():
        sheet = "'" + sheet.replace("'", "''") + "'"

    def endpoint(value):
        value = value.strip()
        return value if '.' in value else f'{sheet}.{value}'

    if ':' in text:
        start, end = text.split(':', 1)
        return f'{endpoint(start)}:{endpoint(end)}'
    return endpoint(text)


def _clear_print_areas(root):
    """Remove any stored print area so the plan controls what prints."""
    for table in root.iter(T + 'table'):
        table.attrib.pop(T + 'print-ranges', None)
    for parent in root.iter():
        for child in list(parent):
            if child.tag == T + 'named-range':
                name = (child.get(T + 'name') or '').lower()
                if 'print_area' in name:
                    parent.remove(child)


def _disable_manual_breaks(root):
    """Stop template page breaks from splitting a single print range.

    Each plan range is converted on its own huge sheet and then fitted onto
    one target page, so a leftover ``fo:break-before="page"`` on a row or
    column would produce an extra PDF page for the same range.
    """
    for tag in ('table-row-properties', 'table-column-properties'):
        for props in root.iter(ST + tag):
            for attr in (FO + 'break-before', FO + 'break-after'):
                if attr in props.attrib:
                    props.set(attr, 'auto')




@dataclass
class PageSpec:
    """Print geometry for one template variant.

    ``breaks`` are 0-based logical row indexes that start a new page, matching
    ``_inject_breaks``.  ``ranges`` are optional spreadsheet ranges (for
    example ``A1:J83``) that define one page each; when present they take
    precedence over ``breaks``.  ``paper`` is only a label for the editor
    ("A4", "Custom", ...); width/height are always the source of truth.
    Margins are independent top/right/bottom/left padding in points.
    """
    width: float                    # points
    height: float                   # points
    scale: int | None = None        # print scale percentage
    breaks: list[int] = field(default_factory=list)  # logical row indexes
    center: bool = True
    paper: str = 'custom'
    ranges: list[str] = field(default_factory=list)  # one range per page
    margin_top: float = 0.0
    margin_right: float = 0.0
    margin_bottom: float = 0.0
    margin_left: float = 0.0

    @property
    def margin_x(self):
        """Largest horizontal margin (read-only compatibility helper)."""
        return max(self.margin_left, self.margin_right)

    def to_dict(self):
        return {
            'width': round(float(self.width), 4),
            'height': round(float(self.height), 4),
            'scale': None if self.scale is None else int(self.scale),
            'breaks': [int(b) for b in self.breaks],
            'ranges': [str(r) for r in self.ranges],
            'center': bool(self.center),
            'paper': self.paper or 'custom',
            'margin_top': round(float(self.margin_top), 4),
            'margin_right': round(float(self.margin_right), 4),
            'margin_bottom': round(float(self.margin_bottom), 4),
            'margin_left': round(float(self.margin_left), 4),
        }

    @classmethod
    def from_dict(cls, data):
        width, height = A4
        if isinstance(data, dict):
            width = float(data.get('width', width))
            height = float(data.get('height', height))
        scale = data.get('scale') if isinstance(data, dict) else None
        if isinstance(scale, str):
            scale = scale.strip().rstrip('%')
        if scale in (None, '', 'auto', 'Auto', 0, '0'):
            scale = None
        else:
            try:
                scale = int(float(scale))
            except (TypeError, ValueError):
                scale = None
        raw_breaks = data.get('breaks', []) if isinstance(data, dict) else []
        breaks = set()
        for value in raw_breaks:
            try:
                number = int(value)
            except (TypeError, ValueError):
                continue
            if number > 0:
                breaks.add(number)
        breaks = sorted(breaks)
        ranges = []
        if isinstance(data, dict):
            ranges = normalize_ranges(data.get('ranges') or [])
        # Legacy plans only had one symmetric side padding.  New plans store
        # each side independently; missing sides fall back to the old value so
        # old layouts keep their look.
        legacy = 0.0
        if isinstance(data, dict):
            legacy = data.get('margin_x', data.get('side_padding', 0.0))
        all_sides = data.get('margin') if isinstance(data, dict) else None

        def _margin(side, fallback):
            value = data.get(side) if isinstance(data, dict) else None
            if value is None:
                value = fallback
            try:
                return max(0.0, float(value))
            except (TypeError, ValueError):
                return 0.0

        try:
            legacy_value = max(0.0, float(legacy))
        except (TypeError, ValueError):
            legacy_value = 0.0
        if all_sides is not None:
            try:
                legacy_value = max(0.0, float(all_sides))
            except (TypeError, ValueError):
                pass
        margin_top = _margin('margin_top', legacy_value if all_sides is not None
                             else 0.0)
        margin_bottom = _margin('margin_bottom', legacy_value
                                if all_sides is not None else 0.0)
        margin_left = _margin('margin_left', legacy_value)
        margin_right = _margin('margin_right', legacy_value)
        return cls(width=width, height=height, scale=scale, breaks=breaks,
                   center=bool(data.get('center', True))
                   if isinstance(data, dict) else True,
                   paper=str(data.get('paper') or 'custom')
                   if isinstance(data, dict) else 'custom',
                   ranges=ranges,
                   margin_top=margin_top, margin_right=margin_right,
                   margin_bottom=margin_bottom, margin_left=margin_left)

    def copy(self):
        return PageSpec(self.width, self.height, self.scale,
                        list(self.breaks), self.center, self.paper,
                        list(self.ranges), self.margin_top, self.margin_right,
                        self.margin_bottom, self.margin_left)



# Presets offered by the layout editor.  "Custom" means the width/height
# entries are authoritative.
PAPER_SIZES = {
    'A4': A4,
    'A5': (419.53, 595.28),
    'Letter': (612.0, 792.0),
    'Mukuru (594.96 x 841.92)': (594.96, 841.92),
    'GoTyme (438.75 x 631.50)': (438.75, 631.50),
    'Custom': None,
}

SPECS = {
    'GoTyme': PageSpec(438.75, 631.50, scale=60,
                       breaks=[55, 105, 154, 205, 255, 305, 357, 406, 444,
                               505, 556, 604, 654, 700]),
    'ABSA Statement': PageSpec(*A4),
    'Mukuru': PageSpec(594.96, 841.92, breaks=[45, 81, 117]),
    'ABSA POA': PageSpec(*A4),
    'Nedbank POA': PageSpec(*A4),
    'Nedbank': PageSpec(*A4),
    'FNB': PageSpec(595.00, 842.00),
    'Capitec': PageSpec(595.28, 841.88),
    'StandardBank': PageSpec(*A4),
    # Certificate documents print in one piece: a single explicit range per
    # page makes the layout independent of the template's page breaks.
    'Matric Certificate': PageSpec(*LETTER, ranges=['A1:L63']),
    'SARS Tax Number': PageSpec(*LETTER, ranges=['A1:J83']),
}


# ------------------------------------------------------- plans / manifest

def rel_template(path):
    """Canonical forward-slash path of a template relative to the project."""
    if not path:
        return ''
    raw = str(path)
    full = raw if os.path.isabs(raw) else os.path.join(BASE, raw)
    try:
        rel = os.path.relpath(os.path.normpath(full), BASE)
    except ValueError:                       # different drive on Windows
        rel = raw
    return rel.replace('\\', '/')


def _lookup(mapping, key):
    """Case-insensitive lookup that still accepts an exact key."""
    if not key:
        return None
    if key in mapping:
        return mapping[key]
    low = key.lower()
    for candidate, value in mapping.items():
        if candidate.lower() == low:
            return value
    return None


def _read_json(path, default):
    try:
        with open(path, encoding='utf-8') as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return default


def load_layouts():
    """Return ``{relative template path: PageSpec}`` from pdf_layouts.json."""
    data = _read_json(LAYOUTS_PATH, {})
    plans = data.get('plans', data) if isinstance(data, dict) else {}
    out = {}
    if isinstance(plans, dict):
        for key, value in plans.items():
            if isinstance(value, dict) and 'width' in value and 'height' in value:
                out[rel_template(key)] = PageSpec.from_dict(value)
    return out


def save_layouts(plans):
    """Atomically write the plan store, keeping a .bak of the previous file."""
    payload = {
        'version': 1,
        'plans': {rel_template(k): v.to_dict() for k, v in plans.items()},
    }
    folder = os.path.dirname(LAYOUTS_PATH) or '.'
    os.makedirs(folder, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix='pdf_layouts_', suffix='.json',
                               dir=folder)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as fh:
            json.dump(payload, fh, indent=2, sort_keys=True)
            fh.write('\n')
        if os.path.exists(LAYOUTS_PATH):
            shutil.copy2(LAYOUTS_PATH, LAYOUTS_PATH + '.bak')
        os.replace(tmp, LAYOUTS_PATH)
    except Exception:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise


def plan_for_template(template):
    """Saved plan for a template variant, or None if it still uses defaults."""
    if not template:
        return None
    plans = load_layouts()
    return _lookup(plans, rel_template(template))


def save_plan(template, spec):
    """Store *spec* for one template variant and return the saved copy."""
    key = rel_template(template)
    plans = load_layouts()
    plans[key] = spec
    save_layouts(plans)
    return plans[key]


def delete_plan(template):
    """Remove a template's saved plan (falls back to family defaults)."""
    plans = load_layouts()
    key = rel_template(template)
    existing = None
    for candidate in list(plans):
        if candidate.lower() == key.lower():
            existing = candidate
            break
    if existing is None:
        return False
    del plans[existing]
    save_layouts(plans)
    return True


def default_spec_for_template(template):
    """Family defaults for a template that has no saved plan yet."""
    rel = rel_template(template)
    kind = bankspec.family_for(rel)
    spec = SPECS.get(kind) if kind else None
    if spec is None:
        # Standalone documents (certificates, SARS notice) are keyed by their
        # file stem in SPECS.
        spec = SPECS.get(bankspec.base_name(rel))
    if spec is None:
        spec = SPECS['StandardBank']
    return spec.copy()


def load_manifest():
    """Return ``{output basename: relative template path}``."""
    data = _read_json(MANIFEST_PATH, {})
    if isinstance(data, dict) and isinstance(data.get('files'), dict):
        data = data['files']
    if not isinstance(data, dict):
        return {}
    return {str(k): rel_template(v) for k, v in data.items()
            if isinstance(v, str) and v}


def save_manifest(files):
    """Atomically write the output -> template manifest."""
    payload = {
        'version': 1,
        'files': {str(k): rel_template(v) for k, v in files.items()},
    }
    folder = os.path.dirname(MANIFEST_PATH) or '.'
    os.makedirs(folder, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix='_manifest_', suffix='.json', dir=folder)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as fh:
            json.dump(payload, fh, indent=2, sort_keys=True)
            fh.write('\n')
        os.replace(tmp, MANIFEST_PATH)
    except Exception:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise


def update_manifest(entries, outdir=None):
    """Merge new output->template entries, pruning files that no longer exist.

    *entries* maps an output path (or basename) to the template path used to
    render it.  Existing entries are kept so a filtered run never forgets the
    other statements in the folder.
    """
    outdir = outdir or OUT
    manifest = load_manifest()
    for output, template in entries.items():
        if template:
            manifest[os.path.basename(str(output))] = rel_template(template)
    manifest = {name: tpl for name, tpl in manifest.items()
                if os.path.exists(os.path.join(outdir, name))}
    save_manifest(manifest)
    return manifest


def _family_spec(name):
    """Fallback plan based on the output file name (pre-manifest exports)."""
    if name.startswith('ABSA POA'):
        return SPECS['ABSA POA']
    if name.startswith('Nedbank POA'):
        return SPECS['Nedbank POA']
    key = name.split(' - ')[0]
    return SPECS.get(key, SPECS['StandardBank'])


def spec_for(path):
    """Pick the page plan for an output file.

    The manifest records exactly which template variant rendered the file, so
    a saved per-variant plan always wins.  Files generated before the manifest
    existed fall back to the family defaults.
    """
    name = os.path.basename(path)
    template = _lookup(load_manifest(), name)
    if template:
        plan = plan_for_template(template)
        if plan is not None:
            return plan
    return _family_spec(name)


# ------------------------------------------------- auto-fit / sample helpers

_LENGTH_RE = re.compile(r'^\s*(-?[\d.]+)\s*([a-zA-Z]*)\s*$')


def _length_to_pt(value, default=0.0):
    """Convert an ODF length (``0.178in``, ``2cm`` ...) to points."""
    if value is None:
        return default
    match = _LENGTH_RE.match(str(value))
    if match is None:
        return default
    number = float(match.group(1))
    unit = match.group(2).lower()
    if unit == '':
        # ODF treats a unitless length as 1/100 mm.
        return number / 100.0 * 72.0 / 25.4
    if unit == 'in':
        return number * 72.0
    if unit == 'cm':
        return number * 72.0 / 2.54
    if unit == 'mm':
        return number * 72.0 / 25.4
    if unit == 'pt':
        return number
    if unit == 'pc':
        return number * 12.0
    if unit == 'px':
        return number * 0.75
    return default


def _row_style_props(root):
    props = {}
    for style in root.iter(ST + 'style'):
        if style.get(ST + 'family') not in (None, 'table-row'):
            continue
        row_props = style.find(ST + 'table-row-properties')
        if row_props is not None:
            props[style.get(ST + 'name')] = row_props
    return props


def row_heights(template_path):
    """Logical row heights (points), aligned with ``bankspec._read_rows``.

    Hidden rows become 0.  The trailing padding row (repeated to the sheet
    limit) stops the scan, exactly like the row reader used by the editor.
    """
    resolved = bankspec.resolve_path(template_path)
    if resolved is None or not os.path.exists(resolved):
        return []
    with zipfile.ZipFile(resolved) as z:
        content = ET.fromstring(z.read('content.xml'))
        try:
            styles_root = ET.fromstring(z.read('styles.xml'))
        except KeyError:
            styles_root = None
    props = {}
    if styles_root is not None:
        props.update(_row_style_props(styles_root))
    props.update(_row_style_props(content))
    table = content.find('.//' + T + 'table')
    if table is None:
        return []
    default = 0.178 * 72.0                 # LibreOffice's usual default row
    heights = []
    for row in table.findall(T + 'table-row'):
        repeat = int(row.get(T + 'number-rows-repeated') or 1)
        if repeat > 1000:                  # padding row
            break
        height = default
        hidden = row.get(T + 'visibility') == 'collapse'
        row_props = props.get(row.get(T + 'style-name'))
        if row_props is not None:
            height = _length_to_pt(row_props.get(ST + 'row-height'), default)
            if row_props.get(T + 'display') == 'false':
                hidden = True
        if hidden:
            height = 0.0
        heights.extend([height] * repeat)
        if len(heights) > 5000:
            break
    return heights


def template_scale(template_path):
    """Print scale declared by a template's default page style (percent)."""
    resolved = bankspec.resolve_path(template_path)
    if resolved is None or not os.path.exists(resolved):
        return 100.0
    try:
        with zipfile.ZipFile(resolved) as z:
            root = ET.fromstring(z.read('styles.xml'))
    except (KeyError, OSError, ET.ParseError):
        return 100.0
    for layout in root.iter(ST + 'page-layout-properties'):
        value = layout.get(ST + 'scale-to')
        if value:
            match = re.match(r'([\d.]+)', value)
            if match:
                return float(match.group(1))
    return 100.0


def _row_has_content(row):
    return any(str(cell).strip() for cell in row)


def auto_breaks(template_path, width, height, scale=None, row_count=None,
                fill=0.94):
    """Suggest page breaks from the template's row heights.

    This is a fast estimate (OpenDocument row heights are often only minimums
    because rows use "optimal height").  The live preview and save-time
    validation show whether LibreOffice needed an extra page.

    A break is moved forward past blank spacer rows: starting a page with
    empty rows makes LibreOffice emit a blank page in some templates.
    """
    heights = row_heights(template_path)
    if row_count is not None:
        heights = heights[:max(0, int(row_count))]
    try:
        text_rows = bankspec._read_rows(bankspec.resolve_path(template_path))
    except Exception:
        text_rows = []
    text_rows = text_rows[:len(heights)]
    factor = float(scale) if scale is not None else template_scale(template_path)
    if factor <= 0:
        factor = 100.0
    usable = max(1.0, float(height) / (factor / 100.0) * float(fill))
    breaks = []
    used = 0.0
    index = 0
    count = len(heights)
    while index < count:
        current = max(0.0, float(heights[index]))
        if index and current and used + current > usable:
            start = index
            if text_rows:
                while start < count and not _row_has_content(text_rows[start]):
                    start += 1
            if start >= count:
                break                 # only spacer rows remain
            breaks.append(start)
            # Spacer rows before *start* trail the previous page.
            used = 0.0
            index = start
            continue
        used += current
        index += 1
    return breaks


def anchor_for_template(template_path):
    """A likely last-page anchor string (e.g. 'Closing Balance')."""
    resolved = bankspec.resolve_path(template_path)
    if resolved is None:
        return None
    try:
        rows = bankspec._read_rows(resolved)
    except Exception:
        return None
    for candidate in ('Closing Balance', 'Closing balance', 'Balance',
                      'Total'):
        needle = candidate.lower()
        for row in reversed(rows):
            if any(needle in str(cell).lower() for cell in row):
                return candidate
    return None


def sample_files(template_path):
    """Generated statements for a variant, then the template itself."""
    target = rel_template(template_path).lower()
    found = []
    for name, template in load_manifest().items():
        if rel_template(template).lower() != target:
            continue
        path = os.path.join(OUT, name)
        if os.path.exists(path):
            found.append(path)
    found.sort(key=lambda p: os.path.basename(p).lower())
    resolved = bankspec.resolve_path(template_path)
    if resolved is not None and str(resolved) not in found:
        found.append(str(resolved))
    return found


# ------------------------------------------------------------------ ODS prep

def _register_namespaces(blob):
    for _, pair in ET.iterparse(_BytesIO(blob), events=('start-ns',)):
        prefix, uri = pair
        if prefix:
            try:
                ET.register_namespace(prefix, uri)
            except ValueError:
                pass


def _BytesIO(data):
    import io
    return io.BytesIO(data)


def _row_style_with_break(root, style_name, logical):
    """Return a row style name equal to *style_name* plus a page break."""
    auto = root.find(OF + 'automatic-styles')
    if auto is None:
        auto = ET.SubElement(root, OF + 'automatic-styles')
    styles = {s.get(ST + 'name'): s for s in auto.findall(ST + 'style')}
    base = styles.get(style_name)
    newname = f'{style_name or "ro"}_pb{logical}'
    if newname in styles:
        return newname
    if base is not None:
        new = copy.deepcopy(base)
    else:
        new = ET.Element(ST + 'style')
        new.set(ST + 'family', 'table-row')
    new.set(ST + 'name', newname)
    props = new.find(ST + 'table-row-properties')
    if props is None:
        props = ET.SubElement(new, ST + 'table-row-properties')
    props.set(FO + 'break-before', 'page')
    auto.append(new)
    return newname


def _row_has_visual(row):
    """True when a table row contains text, a drawing or an embedded object."""
    for cell in row:
        if cell.tag not in (T + 'table-cell', T + 'covered-table-cell'):
            continue
        for node in cell.iter():
            if node.tag == X + 'p' and ''.join(node.itertext()).strip():
                return True
            if node.tag.startswith(DR):
                return True
    return False


def _row_has_text(row):
    for cell in row:
        if cell.tag not in (T + 'table-cell', T + 'covered-table-cell'):
            continue
        for paragraph in cell.findall(X + 'p'):
            if ''.join(paragraph.itertext()).strip():
                return True
    return False


def _collapse_trailing_blanks(root):
    """Hide blank rows after the last row that contains text.

    Templates often end with a padded footer or watermark row preceded by a
    few empty spacer rows.  Leaving those spacers visible can overflow the
    last content page and produce a nearly blank extra page.
    """
    table = root.find('.//' + T + 'table')
    if table is None:
        return
    real = []
    for row in table.findall(T + 'table-row'):
        try:
            repeat = int(row.get(T + 'number-rows-repeated') or 1)
        except ValueError:
            repeat = 1
        if repeat <= 1000:                 # skip the sheet-limit padding row
            real.append(row)
    last_text = -1
    for index, row in enumerate(real):
        if _row_has_text(row):
            last_text = index
    if last_text < 0:
        return
    for row in real[last_text + 1:]:
        # Keep trailing drawings (watermarks, logos) but drop empty spacers.
        if not _row_has_visual(row):
            row.set(T + 'visibility', 'collapse')


def _inject_breaks(root, starts):
    """Add page breaks at logical row indexes, splitting repeated row groups."""
    starts = sorted(set(int(x) for x in starts))
    if not starts:
        return
    table = root.find('.//' + T + 'table')
    if table is None:
        return
    rows = [ch for ch in table if ch.tag == T + 'table-row']
    out = []
    logical = 0
    for row in rows:
        rep = int(row.get(T + 'number-rows-repeated') or 1)
        cuts = [b for b in starts if logical < b < logical + rep]
        if cuts:
            cut = cuts[0]
            first = cut - logical
            second = rep - first
            tail = copy.deepcopy(row)
            if first == 1:
                row.attrib.pop(T + 'number-rows-repeated', None)
            else:
                row.set(T + 'number-rows-repeated', str(first))
            if second == 1:
                tail.attrib.pop(T + 'number-rows-repeated', None)
            else:
                tail.set(T + 'number-rows-repeated', str(second))
            old = tail.get(T + 'style-name')
            tail.set(T + 'style-name', _row_style_with_break(root, old, cut))
            out.extend([row, tail])
        else:
            if logical in starts and logical:
                old = row.get(T + 'style-name')
                row.set(T + 'style-name', _row_style_with_break(root, old,
                                                                logical))
            out.append(row)
        logical += rep

    for row in rows:
        table.remove(row)
    # keep non-row children (columns/shapes) first, then the row block
    anchor = 0
    for i, ch in enumerate(table):
        if ch.tag == T + 'table-row':
            anchor = i
            break
        anchor = i + 1
    for i, row in enumerate(out):
        table.insert(anchor + i, row)


def _prepare_styles(blob, spec, print_range=None):
    _register_namespaces(blob)
    root = ET.fromstring(blob)
    for layout in root.iter(ST + 'page-layout-properties'):
        if print_range:
            # A deliberately huge page guarantees LibreOffice emits the whole
            # print range on one PDF page.  _fit_pdf then scales that page to
            # the real paper size.
            layout.set(FO + 'page-width', '100in')
            layout.set(FO + 'page-height', '100in')
            layout.set(ST + 'scale-to', '100%')
            if layout.get(ST + 'scale-to-pages') is not None:
                del layout.attrib[ST + 'scale-to-pages']
        else:
            if spec.scale is not None:
                layout.set(ST + 'scale-to', f'{spec.scale}%')
            layout.set(FO + 'page-width', f'{spec.width / 72:.5f}in')
            layout.set(FO + 'page-height', f'{spec.height / 72:.5f}in')
        layout.set(FO + 'margin-top', '0in')
        layout.set(FO + 'margin-bottom', '0in')
        # Margins are applied by _fit_pdf, not here: a narrow printable width
        # makes LibreOffice split columns onto extra pages.
        layout.set(FO + 'margin-left', '0in')
        layout.set(FO + 'margin-right', '0in')
        layout.set(ST + 'print-orientation', 'portrait')
        if spec.center:
            layout.set(ST + 'table-centering', 'center')
    for page_layout in root.iter(ST + 'page-layout'):
        for tag in ('header-style', 'footer-style'):
            for el in page_layout.findall(ST + tag):
                page_layout.remove(el)
    for master in root.iter(ST + 'master-page'):
        for tag in ('header', 'footer'):
            for el in master.findall(ST + tag):
                master.remove(el)
    return ET.tostring(root, encoding='utf-8', xml_declaration=True)


def prepare_ods(src, dst, spec, ranges=None):
    """Write a print-ready copy of *src* to *dst*.

    Pass *ranges* (a list with one spreadsheet range) to print only that
    range on a huge page; the caller fits the resulting page onto the target
    paper with :func:`_fit_pdf`.  Without a range the plan's page breaks are
    injected instead.
    """
    with zipfile.ZipFile(src) as z:
        names = z.namelist()
        blobs = {n: z.read(n) for n in names}
    _register_namespaces(blobs['content.xml'])
    root = ET.fromstring(blobs['content.xml'])
    table = root.find('.//' + T + 'table')
    sheet_name = table.get(T + 'name') if table is not None else 'Sheet1'
    active = normalize_ranges(ranges) if ranges is not None else []
    _clear_print_areas(root)
    print_range = None
    if active:
        print_range = _qualified_range(active[0], sheet_name)
        # LibreOffice reads a per-sheet print area from ``table:print-ranges``
        # on the table itself.  ``style:print-ranges`` on the page layout is
        # ignored, which used to print the whole sheet on every page.
        table.set(T + 'print-ranges', print_range)
        _disable_manual_breaks(root)
    blobs['styles.xml'] = _prepare_styles(blobs['styles.xml'], spec,
                                          print_range=print_range)
    if not active:
        _inject_breaks(root, spec.breaks)
        _collapse_trailing_blanks(root)
    blobs['content.xml'] = ET.tostring(root, encoding='utf-8',
                                       xml_declaration=True)
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, blobs[n])


# ------------------------------------------------------------------ convert

def _convert(ods_paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    soffice = require_soffice()
    profile = tempfile.mkdtemp(prefix='monsu_loprof_').replace('\\', '/')
    try:
        cmd = [soffice, f'-env:UserInstallation=file:///{profile}',
               '--headless', '--convert-to', 'pdf', '--outdir', outdir]
        cmd += list(ods_paths)
        res = subprocess.run(cmd, capture_output=True, text=True,
                             timeout=TIMEOUT)
        if res.returncode != 0:
            raise RuntimeError(f'LibreOffice rc={res.returncode}: '
                               f'{res.stderr[-400:]}')
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    return [os.path.join(outdir,
                         os.path.splitext(os.path.basename(p))[0] + '.pdf')
            for p in ods_paths]


# ------------------------------------------------------------------ centre

def _content_bbox(page, pad=6.0):
    """Bounding box of the printed content on a page (text, images, rules).

    Text-only bounds crop logos and rules, which is especially visible on
    certificate templates.  Drawings are included only where they overlap the
    text area: templates often carry decorative panels anchored to the full
    sheet, and a saved print range does not clip floating shapes.  Counting
    those panels made a 15-page GoTyme statement render at 3.9pt instead of
    the 5.25pt used by the real document.
    """
    text_boxes = []
    for block in page.get_text('blocks') or []:
        if len(block) >= 4 and block[2] > block[0] and block[3] > block[1]:
            text_boxes.append(tuple(block[:4]))
    image_boxes = []
    try:
        image_boxes = [tuple(info['bbox']) for info in page.get_image_info()
                       if info['bbox'][2] > info['bbox'][0]
                       and info['bbox'][3] > info['bbox'][1]]
    except Exception:
        pass

    boxes = text_boxes + image_boxes
    if text_boxes:
        tx0 = min(b[0] for b in text_boxes)
        ty0 = min(b[1] for b in text_boxes)
        tx1 = max(b[2] for b in text_boxes)
        ty1 = max(b[3] for b in text_boxes)
        text_area = (tx0, ty0, tx1, ty1)
        margin = max(pad, min(24.0, 0.02 * max(tx1 - tx0, ty1 - ty0)))
        limit = (tx0 - margin, ty0 - margin, tx1 + margin, ty1 + margin)
        try:
            for drawing in page.get_drawings():
                rect = tuple(drawing['rect'])
                if rect[2] <= rect[0] or rect[3] <= rect[1]:
                    continue
                # Only keep rules/borders that belong to the printed block.
                if (rect[2] <= text_area[0] or rect[0] >= text_area[2]
                        or rect[3] <= text_area[1] or rect[1] >= text_area[3]):
                    continue
                boxes.append((max(rect[0], limit[0]), max(rect[1], limit[1]),
                              min(rect[2], limit[2]), min(rect[3], limit[3])))
        except Exception:
            pass
    elif not boxes:
        try:
            boxes += [tuple(d['rect']) for d in page.get_drawings()]
        except Exception:
            pass
    boxes = [b for b in boxes if b[2] > b[0] and b[3] > b[1]]
    if not boxes:
        return page.rect
    return (min(b[0] for b in boxes), min(b[1] for b in boxes),
            max(b[2] for b in boxes), max(b[3] for b in boxes))


def _fit_pdf(src, dst, spec, fit_content=False):
    """Map the source PDF onto the planned paper size and margins.

    ``fit_content`` scales the visible bounding box to the printable area
    (used for one-range pages converted on a deliberately huge sheet);
    otherwise the source page itself is fitted, preserving the template's own
    scale.  In both cases the content is centred inside the four margins.
    """
    try:
        import fitz
    except ImportError as exc:  # pragma: no cover - dependency check
        raise RuntimeError('PyMuPDF (fitz) is required for PDF export') from exc
    doc = fitz.open(src)
    out = fitz.open()
    left = max(0.0, min(float(getattr(spec, 'margin_left', 0.0) or 0.0),
                        spec.width - 1.0))
    right = max(0.0, min(float(getattr(spec, 'margin_right', 0.0) or 0.0),
                         spec.width - left - 1.0))
    top = max(0.0, min(float(getattr(spec, 'margin_top', 0.0) or 0.0),
                       spec.height - 1.0))
    bottom = max(0.0, min(float(getattr(spec, 'margin_bottom', 0.0) or 0.0),
                          spec.height - top - 1.0))
    usable_w = max(1.0, spec.width - left - right)
    usable_h = max(1.0, spec.height - top - bottom)
    try:
        for page in doc:
            source = _content_bbox(page) if fit_content else tuple(page.rect)
            x0, y0, x1, y1 = source
            bw = max(1.0, x1 - x0)
            bh = max(1.0, y1 - y0)
            if fit_content:
                s = min(usable_w / bw, usable_h / bh)
            else:
                s = min(usable_w / page.rect.width,
                        usable_h / page.rect.height)
            scaled_w = bw * s
            scaled_h = bh * s
            new = out.new_page(width=spec.width, height=spec.height)
            # Clip to the measured content, not the whole source page: the
            # source is a deliberately huge sheet, so anything outside the
            # content box is template decoration that must not bleed in.
            dest = fitz.Rect(
                left + (usable_w - scaled_w) / 2,
                top + (usable_h - scaled_h) / 2,
                left + (usable_w + scaled_w) / 2,
                top + (usable_h + scaled_h) / 2,
            )
            new.show_pdf_page(dest, doc, page.number, clip=fitz.Rect(source))
        out.save(dst, deflate=True, garbage=3)
    finally:
        doc.close()
        out.close()


def _combine_pdfs(paths, dst):
    """Concatenate fitted PDFs (one per range page) into *dst*."""
    try:
        import fitz
    except ImportError as exc:  # pragma: no cover - dependency check
        raise RuntimeError('PyMuPDF (fitz) is required for PDF export') from exc
    out = fitz.open()
    try:
        for path in paths:
            part = fitz.open(path)
            try:
                out.insert_pdf(part)
            finally:
                part.close()
        out.save(dst, deflate=True, garbage=3)
    finally:
        out.close()


def _render_with_spec(ods_path, spec, tmp, out_pdf):
    """Prepare, convert and fit one document, honouring per-page ranges."""
    ranges = normalize_ranges(spec.ranges)
    if not ranges:
        prepared = os.path.join(tmp, os.path.basename(ods_path))
        prepare_ods(ods_path, prepared, spec)
        with CONVERT_LOCK:
            raw = _convert([prepared], tmp)[0]
        if not os.path.exists(raw):
            raise RuntimeError(f'no PDF produced for {ods_path}')
        _fit_pdf(raw, out_pdf, spec)
        return out_pdf
    parts = []
    stem = os.path.splitext(os.path.basename(ods_path))[0]
    prepared = []
    for index, rng in enumerate(ranges, 1):
        path = os.path.join(tmp, f'{stem}__range{index}.ods')
        prepare_ods(ods_path, path, spec, ranges=[rng])
        prepared.append(path)
    # One LibreOffice invocation for every page: a fresh process per range made
    # a 15-page statement take as long as 15 separate exports.
    with CONVERT_LOCK:
        raws = _convert(prepared, tmp)
    for index, (rng, raw) in enumerate(zip(ranges, raws), 1):
        if not os.path.exists(raw):
            raise RuntimeError(f'no PDF produced for {ods_path} ({rng})')
        fitted = os.path.join(tmp, f'{stem}__page{index}.pdf')
        _fit_pdf(raw, fitted, spec, fit_content=True)
        parts.append(fitted)
    _combine_pdfs(parts, out_pdf)
    return out_pdf


# ------------------------------------------------------- preview / validate

CONVERT_LOCK = threading.Lock()
PREVIEW_LOCK = threading.Lock()
PREVIEW_CACHE = OrderedDict()
PREVIEW_CACHE_LIMIT = 8


def _import_fitz():
    try:
        import fitz
    except ImportError as exc:  # pragma: no cover - dependency check
        raise RuntimeError('PyMuPDF (fitz) is required for PDF preview') from exc
    return fitz


def _preview_key(ods_path, spec, dpi):
    return (os.path.abspath(ods_path),
            json.dumps(spec.to_dict(), sort_keys=True), int(dpi))


def render_preview(ods_path, spec, dpi=72):
    """Render every planned page to PNG; results are cached per plan + dpi.

    Returns a list of ``{number, width, height, png}`` dicts.  Safe to call
    from a worker thread; only the dialog touches Tk.
    """
    key = _preview_key(ods_path, spec, dpi)
    with PREVIEW_LOCK:
        cached = PREVIEW_CACHE.get(key)
        if cached is not None:
            PREVIEW_CACHE.move_to_end(key)
            return cached
    fitz = _import_fitz()
    tmp = tempfile.mkdtemp(prefix='monsu_preview_')
    try:
        fitted = os.path.join(tmp, 'preview_fitted.pdf')
        _render_with_spec(ods_path, spec, tmp, fitted)
        doc = fitz.open(fitted)
        try:
            pages = []
            for number, page in enumerate(doc, 1):
                pixmap = page.get_pixmap(dpi=int(dpi), alpha=False)
                pages.append({
                    'number': number,
                    'width': page.rect.width,
                    'height': page.rect.height,
                    'png': pixmap.tobytes('png'),
                })
        finally:
            doc.close()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    with PREVIEW_LOCK:
        PREVIEW_CACHE[key] = pages
        while len(PREVIEW_CACHE) > PREVIEW_CACHE_LIMIT:
            PREVIEW_CACHE.popitem(last=False)
    return pages


def validate_plan(ods_path, spec, anchor=None, tolerance=2.0):
    """Convert one sample and check the plan against the produced PDF.

    Returns ``{ok, page_count, expected, sizes, errors, warnings}``.  Errors
    mean the saved plan will not produce the intended document; warnings are
    advisory (for example a missing anchor string).
    """
    fitz = _import_fitz()
    page_ranges = normalize_ranges(spec.ranges)
    expected = (len(page_ranges) if page_ranges
                else len({int(b) for b in spec.breaks if int(b) > 0}) + 1)
    tmp = tempfile.mkdtemp(prefix='monsu_validate_')
    try:
        fitted = os.path.join(tmp, 'validate_fitted.pdf')
        _render_with_spec(ods_path, spec, tmp, fitted)
        doc = fitz.open(fitted)
        try:
            sizes = [(page.rect.width, page.rect.height) for page in doc]
            texts = [page.get_text() for page in doc]
        finally:
            doc.close()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    errors = []
    warnings = []
    actual = len(sizes)
    if actual > expected:
        errors.append(f'Layout produced {actual} pages but the plan expects '
                      f'{expected}; a page overflowed. Add a break earlier on '
                      f'the overflowing page or reduce the scale.')
    elif actual < expected:
        errors.append(f'Layout produced {actual} pages but the plan expects '
                      f'{expected}; a break is past the end of the sheet.')
    for number, (width, height) in enumerate(sizes, 1):
        if (abs(width - spec.width) > tolerance
                or abs(height - spec.height) > tolerance):
            errors.append(f'Page {number} is {width:.2f} x {height:.2f} pt, '
                          f'expected {spec.width:.2f} x {spec.height:.2f} pt.')
    empty = [number for number, text in enumerate(texts, 1)
             if not text.strip()]
    if empty:
        errors.append('Blank page(s): ' + ', '.join(map(str, empty)) + '.')
    if anchor and texts:
        if anchor.lower() not in texts[-1].lower():
            warnings.append(f'Anchor {anchor!r} was not found on the last '
                            f'page; check the final page rows.')
    return {
        'ok': not errors,
        'page_count': actual,
        'expected': expected,
        'sizes': sizes,
        'errors': errors,
        'warnings': warnings,
    }


# ------------------------------------------------------------------ public

def export_pdf(ods_path, pdf_path=None, outdir=None):
    """Export one `.ods` to PDF; returns the PDF path."""
    ods_path = os.path.abspath(ods_path)
    spec = spec_for(ods_path)
    if pdf_path is None:
        outdir = outdir or PDF_DIR
        pdf_path = os.path.join(outdir,
                                os.path.splitext(os.path.basename(ods_path))[0]
                                + '.pdf')
    os.makedirs(os.path.dirname(pdf_path) or '.', exist_ok=True)
    tmp = tempfile.mkdtemp(prefix='monsu_ods_')
    try:
        _render_with_spec(ods_path, spec, tmp, pdf_path)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return pdf_path


def export_all(files=None, outdir=PDF_DIR):
    files = files or sorted(os.path.join(OUT, f) for f in os.listdir(OUT)
                            if f.endswith('.ods'))
    written = []
    for f in files:
        written.append(export_pdf(f, outdir=outdir))
        print(f'{os.path.basename(written[-1])}')
    return written


# Output filename prefix -> UI checkbox family.  Documents are named
# "<prefix> - <name> (<id>).ods" by render_statements, so a family is a set of
# prefixes (ABSA also covers ABSA Statement, Capitec covers POP/Instant, ...).
OUTPUT_FAMILIES = {
    'FNB': ('FNB',),
    'Nedbank': ('Nedbank', 'Nedbank POA'),
    'Capitec': ('Capitec', 'Capitec POP', 'Capitec Instant'),
    'ABSA': ('ABSA', 'ABSA Statement'),
    'GoTyme': ('GoTyme',),
    'StandardBank': ('StandardBank',),
    'Mukuru': ('Mukuru',),
    'Sicknote': ('Sicknote',),
    'Payslip': ('Payslip',),
    'Matric Certificate': ('Matric Certificate',),
    'SARS Tax Number': ('SARS Tax Number',),
}


def documents_for_prefixes(prefixes=None, outdir=None):
    """Return the `.ods` files in ``Statements`` for the given bank prefixes.

    ``None`` or an empty list means every rendered document.
    """
    directory = outdir or OUT
    if not os.path.isdir(directory):
        return []
    names = sorted(name for name in os.listdir(directory)
                   if name.lower().endswith('.ods'))
    if prefixes:
        # Match "<prefix> - " so "ABSA" never picks up "ABSA Statement".
        wanted = tuple(f'{prefix} - '.lower() for prefix in prefixes)
        names = [name for name in names if name.lower().startswith(wanted)]
    return [os.path.join(directory, name) for name in names]


def documents_for_families(families=None, outdir=None):
    """Return the `.ods` files for the given UI bank families."""
    if not families:
        return documents_for_prefixes(None, outdir=outdir)
    prefixes = []
    for family in families:
        prefixes.extend(OUTPUT_FAMILIES.get(family, (family,)))
    return documents_for_prefixes(prefixes, outdir=outdir)


def export_batch(files, outdir=PDF_DIR, progress=None, should_stop=None):
    """Export many files, isolating failures.

    ``progress(index, total, ods_path, pdf_path, error)`` is called once per
    file, so a GUI can show live progress.  Returns a list of
    ``(ods_path, pdf_path, error)`` tuples; ``error`` is None on success.
    """
    results = []
    total = len(files)
    for index, ods_path in enumerate(files, 1):
        if should_stop is not None and should_stop():
            break
        pdf_path = None
        error = None
        try:
            pdf_path = export_pdf(ods_path, outdir=outdir)
        except Exception as exc:      # one bad document must not stop the batch
            error = f'{type(exc).__name__}: {exc}'
        results.append((ods_path, pdf_path, error))
        if progress is not None:
            try:
                progress(index, total, ods_path, pdf_path, error)
            except Exception:
                pass
    return results


def main(argv):
    files = argv or None
    return export_all(files)


if __name__ == '__main__':
    import sys
    main(sys.argv[1:])
    # Do NOT raise SystemExit(list): main() returns the list of PDF paths,
    # and SystemExit with a non-int argument prints it and exits with code 1,
    # so a perfectly successful export reported failure to every caller.
    sys.exit(0)
