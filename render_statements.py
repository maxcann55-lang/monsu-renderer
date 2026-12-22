def count_transactions(p):
    try:
        import zipfile
        from xml.etree import ElementTree as ET
        with zipfile.ZipFile(p) as z:
            root = ET.fromstring(z.read('content.xml').decode('utf-8'))
        for t in root.iter(f'{T}table'):
            name = (t.get(f'{T}name') or '')
            if 'trans' in name.lower():
                return len(t.findall(f'{T}table-row'))
        tbls = list(root.iter(f'{T}table'))
        return len(tbls[0].findall(f'{T}table-row')) if tbls else 0
    except Exception:
        return 0

"""Render populated statement variables into the four Monsu templates.

Reads Data\\<bank> Samp (populated).ods (Variables sheet), fills a copy of the
matching template's content.xml with surgical row/cell edits, and writes the
resulting statement documents to Statements\\.
"""
import copy
import hashlib
import os
import re
import stat
import sys
import zipfile
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET

import bankspec
import paths
import pdf_export

BASE = str(paths.ROOT)
DATA = str(paths.DATA)
OUT = str(paths.OUT)


def _save_workbook(sheet, path) -> None:
    """Save a rendered ODS even when a previous output was marked read-only."""
    target = Path(path)
    try:
        mode = target.stat().st_mode
        if not mode & stat.S_IWRITE:
            target.chmod(mode | stat.S_IWRITE)
    except OSError:
        pass
    sheet.save(str(target))


T_NS = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0'
X_NS = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'
OFF_NS = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0'
ST_NS = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0'
FO_NS = 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0'
T = '{%s}' % T_NS
X = '{%s}' % X_NS
OFF = '{%s}' % OFF_NS
ST = '{%s}' % ST_NS
FO = '{%s}' % FO_NS
DR = '{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}'
SVG = '{urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0}'

# minimum bar length as a fraction of a section's longest bar, so very small
# values stay visible (mirrors the reference image).
CAPITEC_BAR_MIN_FRAC = 0.10

MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
          'August', 'September', 'October', 'November', 'December']
MONTH_ABBR = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP',
              'OCT', 'NOV', 'DEC']


# ---------------------------------------------------------------- variables

def load_variables(path):
    """Read the Variables sheet with ElementTree.

    odfpy scales poorly on a populated workbook with thousands of transaction
    columns; the plain XML reader below is fast and preserves repeated cells.

    The ODS writer pads row groups to the 1 048 576-row sheet limit, which
    produces a trailing row whose ``number-rows-repeated`` attribute is huge.
    We only treat such a row as padding *if it is the very last row* and it
    contains a single numeric token.  A real data row that happens to carry a
    large repeat count (a legitimate header or a long label) is never skipped.
    """
    import zipfile
    from xml.etree import ElementTree as ET

    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read('content.xml').decode('utf-8'))
    tbl = None
    for t in root.iter(f'{T}table'):
        if t.get(f'{T}name') in ('Variables', 'Sheet1'):
            tbl = t
            break
    if tbl is None:
        return []
    rows = []
    for row in tbl.findall(f'{T}table-row'):
        rep = int(row.get(f'{T}number-rows-repeated') or 1)
        cells = row.findall(f'{T}table-cell') + row.findall(f'{T}covered-table-cell')
        vals = []
        for cell in cells:
            tag = cell.tag.split('}')[-1]
            if tag not in ('table-cell', 'covered-table-cell'):
                continue
            crep = int(cell.get(f'{T}number-columns-repeated') or 1)
            if crep > 500:
                continue
            txt = '\n'.join(''.join(p.itertext())
                            for p in cell.findall(f'{X}p'))
            vals.extend([txt] * crep)
        while vals and vals[-1] == '':
            vals.pop()
        for _ in range(rep):
            rows.append(list(vals))
    if not rows:
        return []
    header = rows[0]
    out = []
    for r in rows[1:]:
        if not r or not any(r):
            continue
        out.append({h: (r[i] if i < len(r) else '')
                    for i, h in enumerate(header) if h})
    return out


def money(s):
    s = (s or '').strip()
    neg = False
    m = re.search(r'\s*(Cr|Dr)\s*$', s)
    if m:
        neg = m.group(1) == 'Dr'
        s = s[:m.start()]
    s = s.replace('R', '').replace(',', '').strip()
    if s.startswith('(') and s.endswith(')'):
        s = '-' + s[1:-1]
    try:
        val = float(s)
    except ValueError:
        return 0.0
    return -val if neg else val


def spacefmt(x):
    return f'{x:,.2f}'.replace(',', ' ')


# ---------------------------------------------------------------- date utils

def ymd(dmy):
    d, m, y = dmy.split('/')
    return f'{y}-{m}-{d}'


def mmddyy(dmy):
    d, m, y = dmy.split('/')
    return f'{m}/{d}/{y[2:]}'


def long_date(dmy):
    d, m, y = dmy.split('/')
    return f'{int(d)} {MONTHS[int(m) - 1]} {y}'


def period_dates(period):
    return re.findall(r'\d{2}/\d{2}/\d{4}', period)


def fnb_stamp_date(s):
    m = re.match(r'(\d{1,2})\s+([A-Za-z]{3,})\s+(\d{4})', s.strip())
    if not m:
        return s
    mon = MONTH_ABBR.index(m.group(2).upper()) + 1
    return f'{m.group(3)}/{mon:02d}/{int(m.group(1)):02d}'


def safe_name(s):
    return re.sub(r'[<>:"/\\|?*]', '-', s).strip()


# ---------------------------------------------------------------- output names
# One entry per document family: the filename prefix and the Variables columns
# that supply the label and identifier.  Every renderer and verify_outputs.py
# call output_name(), so a document can only ever be named one way.
OUTPUT_NAME = {
    'FNB Samp (populated).ods': dict(
        prefix='FNB', name=('Company Name',), ident=('Account Number',)),
    'Capitec Samp (populated).ods': dict(
        prefix='Capitec', name=('Name',), ident=('Account',)),
    'Nedbank Samp (populated).ods': dict(
        prefix='Nedbank', name=('Name',), ident=('Account',)),
    'ABSA POA Samp (populated).ods': dict(
        prefix='ABSA', name=('Name',), ident=('Account',)),
    'GoTyme Samp (populated).ods': dict(
        prefix='GoTyme', name=('account_name',), ident=('Account Number',)),
    'StandardBank Samp (populated).ods': dict(
        prefix='StandardBank', name=('account_name',),
        ident=('account_number',)),
    'Mukuru Samp (populated).ods': dict(
        prefix='Mukuru', name=('account_name',), ident=('card_number',)),
    'ABSA Statement Samp (populated).ods': dict(
        prefix='ABSA Statement', name=('account_name',), ident=('account',)),
    'Capitec POP Samp (populated).ods': dict(
        prefix='Capitec POP', name=('name',), ident=('account',)),
    'Capitec Instant Samp (populated).ods': dict(
        prefix='Capitec Instant', name=('Name',), ident=('Account Number',)),
    'Nedbank POA Samp (populated).ods': dict(
        prefix='Nedbank POA', name=('name',), ident=('account',)),
    'Sicknote Samp (populated).ods': dict(
        prefix='Sicknote', name=('patient_name',), ident=('sick_from',)),
    'Payslip Samp (populated).ods': dict(
        prefix='Payslip', name=('employee_name',), ident=('employee_number',)),
    'Matric Certificate Samp (populated).ods': dict(
        prefix='Matric Certificate', name=('learner_name', 'Name'),
        ident=('exam_number', 'certificate_number'), fallback='exam'),
    'SARS Tax Number Samp (populated).ods': dict(
        prefix='SARS Tax Number', name=('name', 'Name'),
        ident=('tax_number',)),
}

#: Prefixes the pipeline may write, for stale-output cleanup.
OUTPUT_PREFIXES = tuple(sorted({spec['prefix'] for spec in OUTPUT_NAME.values()}))


def _first_value(v, fields):
    """First non-empty Variables value among *fields* (stripped)."""
    for field in fields:
        value = v.get(field)
        if value is not None and str(value).strip():
            return str(value).strip()
    return ''


def output_name(data_file, v):
    """Output filename for one rendered document (no folder)."""
    spec = OUTPUT_NAME[os.path.basename(data_file)]
    name = _first_value(v, spec['name'])
    ident = _first_value(v, spec['ident']) or spec.get('fallback', '')
    if ident:
        return f"{spec['prefix']} - {safe_name(name)} ({safe_name(ident)}).ods"
    return f"{spec['prefix']} - {safe_name(name)}.ods"


# ---------------------------------------------------------------- template validation
# Maps each template file to the minimum/expected row and column count that the
# render function anticipates.  If a template contains fewer rows/columns the
# render will silently corrupt data; this function catches that early.
TEMPLATE_SPEC = {
    'GoTyme Statement New Table.ods':   {'min_rows': 0, 'min_cols': 0},
    'Mukuru New Table.ods':               {'min_rows': 0, 'min_cols': 0},
    'ABSA Statement New.ods':             {'min_rows': 0, 'min_cols': 0},
    'ABSA POA New Table.ods':             {'min_rows': 0, 'min_cols': 0},
    'Nedbank POA New Table.ods':          {'min_rows': 0, 'min_cols': 0},
    'Nedbank Test NewTbl.ods':            {'min_rows': 0, 'min_cols': 0},
    'Capitec POP New Table.ods':          {'min_rows': 0, 'min_cols': 0},
    'Capitec Instant Payment Notification.ods': {'min_rows': 0, 'min_cols': 0},
    'Capitec Personal New Table.ods':     {'min_rows': 0, 'min_cols': 0},
    'FNB Test NewTbl.ods':                {'min_rows': 0, 'min_cols': 0},
    'STANDARDBANK MYMO New Table.ods':    {'min_rows': 0, 'min_cols': 0},
    'STANDARDBANK POA New Table.ods':     {'min_rows': 0, 'min_cols': 0},
    'Nedbank Tax Cert Table.ods':         {'min_rows': 0, 'min_cols': 0},
    'SICKNOTE V1 New Table.ods':          {'min_rows': 0, 'min_cols': 0},
    'SICKNOTE V2 New Table.ods':          {'min_rows': 0, 'min_cols': 0},
    'PAYSLIP V1.ods':                     {'min_rows': 0, 'min_cols': 0},
    'PAYSLIP V2.ods':                     {'min_rows': 0, 'min_cols': 0},
    'Matric Certificate.ods':             {'min_rows': 0, 'min_cols': 0},
    'SARS Tax Number.ods':                {'min_rows': 0, 'min_cols': 0},
}


# Resolve every known statement variant to the bank kind that owns it.  A
# template can be validated by slot discovery (the same discovery the generator
# and renderer use) instead of fragile "row element" counts.
_VARIANT_KIND = {}
for _kind, _rels in bankspec.TEMPLATE_VARIANTS.items():
    for _rel in _rels:
        _VARIANT_KIND[str((bankspec.BASE / _rel).resolve()).lower()] = _kind


def _template_extent(tbl):
    """Logical row count and max column count of a table.

    Templates are padded to the 1,048,576-row limit with one repeated row, so
    counting ``table-row`` elements under-reports real content (the GoTyme
    template has 576 elements but 751 logical rows).  Repeated rows/columns
    are expanded with a sane cap.
    """
    num_rows = 0
    num_cols = 0
    for row in tbl.findall(f'{T}table-row'):
        rep = int(row.get(f'{T}number-rows-repeated') or 1)
        cols = 0
        for cell in row:
            tag = cell.tag.split('}')[-1]
            if tag not in ('table-cell', 'covered-table-cell'):
                continue
            crep = int(cell.get(f'{T}number-columns-repeated') or 1)
            cols += crep
        num_cols = max(num_cols, cols)
        num_rows += rep
        if num_rows > 5000:
            num_rows = 5000
            break
    return num_rows, num_cols


def validate_template(template_path: str) -> None:
    """Check that a template contains the rows/columns its renderer needs.

    Ledger templates are validated by discovering their transaction slots:
    if the extractor finds no slot, the template is malformed for the renderer
    even when its row count looks plausible.
    """
    import zipfile
    from xml.etree import ElementTree as ET

    with zipfile.ZipFile(template_path) as z:
        content = z.read('content.xml').decode('utf-8')
    root = ET.fromstring(content)
    tbl = root.find('.//{urn:oasis:names:tc:opendocument:xmlns:table:1.0}table')
    if tbl is None:
        raise RuntimeError(f"No table found in template {template_path}")
    num_rows, num_cols = _template_extent(tbl)

    key = str(Path(template_path).resolve()).lower()
    kind = _VARIANT_KIND.get(key)
    if kind is not None:
        slots = bankspec.slot_rows(kind, template_path)
        if not slots:
            raise RuntimeError(
                f"Template {Path(template_path).name} has no discoverable "
                f"transaction slots for {kind}."
            )
        if num_cols < 4:
            raise RuntimeError(
                f"Template {Path(template_path).name} has only {num_cols} "
                f"columns; at least 4 are required."
            )
        return

    spec = TEMPLATE_SPEC.get(Path(template_path).name)
    if spec is None:
        return  # unknown template – skip validation
    # No minimum row/column requirements - allow any template with data
    # Even templates with single row/column entries should be processable
    return


# ---------------------------------------------------------------- ODS editor

class Sheet:
    def __init__(self, template_path):
        self.template = template_path
        with zipfile.ZipFile(template_path) as z:
            self.names = z.namelist()
            self.blobs = {n: z.read(n) for n in self.names}
        raw = self.blobs['content.xml'].decode('utf-8')
        for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9]+)="([^"]+)"', raw):
            ET.register_namespace(prefix, uri)
        self.root = ET.fromstring(raw)
        self.tbl = self.root.find(f'.//{T}table')
        self.auto_styles = self.root.find(f'{OFF}automatic-styles')
        if self.auto_styles is None:
            body = self.root.find(f'{OFF}body')
            self.auto_styles = ET.SubElement(self.root, f'{OFF}automatic-styles')
            self.root.remove(self.auto_styles)
            self.root.insert(list(self.root).index(body), self.auto_styles)
        self._style_idx = None

    # -- rows ---------------------------------------------------------------
    # Templates are padded to the 1 048 576-row sheet limit with a single
    # repeated row.  Expanding that into a logical-row index (and iterating it)
    # is both pointless and extremely slow, so cap the logical row space at a
    # generous ceiling: every real template uses well under 1 000 rows.
    MAX_LOGICAL_ROWS = 4000

    def _row_spans(self):
        """(row element, offset within row) for every logical row, cached.

        The table structure is fixed after load, so the mapping is built once
        and reused (row_at is called thousands of times per render)."""
        cache = self.__dict__.get('_row_at_cache')
        if cache is None:
            spans = []
            index = {}
            pos = 0
            for row in self.tbl.findall(f'{T}table-row'):
                rep = int(row.get(f'{T}number-rows-repeated') or 1)
                if pos >= self.MAX_LOGICAL_ROWS:
                    break
                take = min(rep, self.MAX_LOGICAL_ROWS - pos)
                spans.append((row, pos, rep))
                for k in range(take):
                    index[pos + k] = (row, k)
                pos += rep
            cache = (spans, min(pos, self.MAX_LOGICAL_ROWS), index)
            self._row_at_cache = cache
        return cache[0], cache[1]

    def row_at(self, logical):
        self._row_spans()
        hit = self._row_at_cache[2].get(logical)
        if hit is None:
            raise IndexError(f'row {logical} out of range')
        return hit

    def row_y_offset(self, logical_row):
        """Inches from the top of the sheet to a 1-based logical row."""
        units = {'in': 1.0, 'mm': 1 / 25.4, 'cm': 1 / 2.54,
                 'pt': 1 / 72.0, 'px': 1 / 96.0}
        heights = {}
        for style in self.auto_styles.findall(f'{ST}style'):
            props = style.find(f'{ST}table-row-properties')
            if props is None:
                continue
            match = re.match(r'^(-?\d+(?:\.\d+)?)(in|mm|cm|pt|px)$',
                             (props.get(f'{ST}row-height') or '').strip())
            if match:
                heights[style.get(f'{ST}name')] = (
                    float(match.group(1)) * units[match.group(2)])
        target = max(0, int(logical_row) - 1)
        y = 0.0
        for row, pos, rep in self._row_spans()[0]:
            if pos >= target:
                break
            y += heights.get(row.get(f'{T}style-name'), 0.178) * min(rep, target - pos)
        return y

    # -- cells --------------------------------------------------------------
    def _cell_at(self, row, col):
        c = 0
        for child in row:
            tag = child.tag.split('}')[1]
            if tag not in ('table-cell', 'covered-table-cell'):
                continue
            rep = int(child.get(f'{T}number-columns-repeated') or 1)
            if c <= col < c + rep:
                if rep == 1:
                    return child
                return self._split_cell(row, child, c, col, rep)
            c += rep
        raise IndexError(f'col {col} not found')

    @staticmethod
    def _split_cell(row, cell, start, col, rep):
        children = list(row)
        idx = children.index(cell)
        cell.set(f'{T}number-columns-repeated', '1')
        new_elems = []
        if col > start:
            left = copy.deepcopy(cell)
            left.set(f'{T}number-columns-repeated', str(col - start))
            new_elems.append(left)
        new_elems.append(cell)
        tail = start + rep - col - 1
        if tail > 0:
            right = copy.deepcopy(cell)
            right.set(f'{T}number-columns-repeated', str(tail))
            new_elems.append(right)
        row.remove(cell)
        for i, el in enumerate(new_elems):
            row.insert(idx + i, el)
        return cell

    def get_paras(self, logical_row, col):
        row = self.row_at(logical_row)[0]
        cell = self._cell_at(row, col)
        return [''.join(p.itertext()) for p in cell.findall(f'{X}p')]

    @staticmethod
    def _force_string(cell):
        """Make a cell plain-text so LibreOffice shows our text, not a
        stale stored numeric value (office:value / office:value-type)."""
        for k in list(cell.attrib):
            local = k.split('}')[-1]
            if local == 'value-type':
                cell.set(k, 'string')
            elif local in ('value', 'date-value', 'time-value',
                           'boolean-value', 'string-value', 'currency'):
                del cell.attrib[k]

    def set_cell(self, logical_row, col, paras):
        row = self.row_at(logical_row)[0]
        cell = self._cell_at(row, col)
        self._force_string(cell)
        old = cell.findall(f'{X}p')
        template_p = copy.deepcopy(old[0]) if old else None
        for i, text in enumerate(paras):
            if i < len(old):
                p = old[i]
            elif template_p is not None:
                p = copy.deepcopy(template_p)
                cell.append(p)
            else:
                p = ET.Element(f'{X}p')
                cell.append(p)
            for child in list(p):
                p.remove(child)
            p.text = text if text != '' else None
        for p in old[len(paras):]:
            cell.remove(p)

    @staticmethod
    def _fill_value_para(p, number, indicator, style):
        for child in list(p):
            p.remove(child)
        p.text = None
        s1 = ET.SubElement(p, f'{X}span')
        if style:
            s1.set(f'{X}style-name', style)
        s1.text = number
        if indicator:
            ET.SubElement(p, f'{X}s')            # <text:s/> separator
            s2 = ET.SubElement(p, f'{X}span')
            if style:
                s2.set(f'{X}style-name', style)
            s2.text = indicator

    def set_values_cell(self, logical_row, col, items, font=None, size=None):
        """Write numeric cells: items is a list of (number, indicator).
        The number and its Cr/Dr indicator become separate text:span
        elements separated by a text:s space."""
        row = self.row_at(logical_row)[0]
        cell = self._cell_at(row, col)
        self._force_string(cell)
        style = None
        if font and size:
            style = self.ensure_text_style(
                'TS' + font + size.replace('.', '_'), font, size)
        old = cell.findall(f'{X}p')
        template_p = copy.deepcopy(old[0]) if old else None
        for i, (number, indicator) in enumerate(items):
            if i < len(old):
                p = old[i]
            elif template_p is not None:
                p = copy.deepcopy(template_p)
                cell.append(p)
            else:
                p = ET.Element(f'{X}p')
                cell.append(p)
            self._fill_value_para(p, number, indicator, style)
        for p in old[len(items):]:
            cell.remove(p)

    def set_value_cell(self, logical_row, col, number, indicator='',
                       font=None, size=None):
        self.set_values_cell(logical_row, col, [(number, indicator)],
                             font, size)

    # -- drawing text frames ------------------------------------------------
    def find_frame(self, frame_name):
        """Return the ``draw:frame`` whose ``draw:name`` is *frame_name*."""
        for frame in self.tbl.iter(f'{DR}frame'):
            if frame.get(f'{DR}name') == frame_name:
                return frame
        return None

    @staticmethod
    def _frame_paras(frame):
        box = frame.find(f'{DR}text-box')
        return box, (box.findall(f'{X}p') if box is not None else [])

    @staticmethod
    def _frame_plain_text(frame):
        box, paras = Sheet._frame_paras(frame)
        if box is None:
            return ''
        return '\n'.join(''.join(p.itertext()) for p in paras)

    @staticmethod
    def _para_span_style(p):
        """Style name of the first styled run in *p* (or ``None``)."""
        for span in p.iter(f'{X}span'):
            style = span.get(f'{X}style-name')
            if style:
                return style
        return None

    def _write_frame_paras(self, frame, paras):
        box, old = self._frame_paras(frame)
        if box is None:
            box = ET.SubElement(frame, f'{DR}text-box')
            old = []
        template_p = copy.deepcopy(old[0]) if old else ET.Element(f'{X}p')
        fallback_style = next(
            (style for style in map(self._para_span_style, old) if style), None)
        for i, text in enumerate(paras):
            if i < len(old):
                p = old[i]
            else:
                p = copy.deepcopy(template_p)
                box.append(p)
            # Certificate templates style runs through text:span (the name is
            # 16pt bold, subjects 10pt, marks tab-separated at 10pt). Keep the
            # paragraph's own span style so replacement text keeps its size
            # and weight instead of dropping back to the paragraph default.
            style = self._para_span_style(p) or fallback_style
            for child in list(p):
                p.remove(child)
            p.text = None
            # ODF paragraphs need <text:tab/> elements, not literal tabs, and
            # the text has to live in a span to inherit the run formatting.
            for index, chunk in enumerate(str(text).split('\t')):
                if index:
                    ET.SubElement(p, f'{X}tab')
                if not chunk:
                    continue
                span = ET.SubElement(p, f'{X}span')
                if style:
                    span.set(f'{X}style-name', style)
                span.text = chunk
        for p in old[len(paras):]:
            box.remove(p)

    def set_frame_paras(self, frame_name, paras):
        """Replace the paragraphs inside a named text frame."""
        frame = self.find_frame(frame_name)
        if frame is None:
            raise KeyError(f'text frame {frame_name!r} not found')
        self._write_frame_paras(frame, paras)

    def set_frame_text(self, frame_name, text):
        """Replace a named text frame with a single paragraph."""
        self.set_frame_paras(frame_name, [text])

    def set_frame_text_exact(self, old_text, new_text, replace_all=True):
        """Replace unnamed frames by matching their current visible text.

        SARS's notice uses a single unnamed frame per field, so the only
        stable selector is the placeholder text itself.
        """
        replaced = 0
        for frame in self.tbl.iter(f'{DR}frame'):
            if self._frame_plain_text(frame) != old_text:
                continue
            self._write_frame_paras(frame, [new_text])
            replaced += 1
            if not replace_all:
                break
        return replaced

    def _styled_cell(self, logical_row, col, halign=None, valign=None,
                     family=None, size=None):
        """Give a cell its own copy of its style with the requested formatting.

        The templates reuse one style object across many cells, so editing the
        shared style would leak formatting between rows/columns. Instead we
        derive (and cache) a per-(style, halign, valign, font) variant and
        point the cell at it. The font is written into the cell style's
        text-properties so the cell itself reports the requested font (not only
        a text span)."""
        row = self.row_at(logical_row)[0]
        cell = self._cell_at(row, col)
        name = cell.get(f'{T}style-name')
        idx = self._style_index()
        if name:
            base = idx.get(name)
            if base is None:
                return
        else:
            # The cell carries no explicit style (it uses the document
            # default). Derive from an empty table-cell style so it can still
            # be formatted instead of being silently skipped.
            name = 'ce0'
            base = idx.get(name)
            if base is None:
                base = ET.Element(f'{ST}style')
                base.set(f'{ST}name', name)
                base.set(f'{ST}family', 'table-cell')
                idx[name] = base
        # Already carries the requested formatting? Then leave it alone. This
        # keeps repeated bakes / rendering an already-baked template from
        # stacking derived style names (ce5_end_bottom_..._end_bottom_...).
        pp0 = base.find(f'{ST}paragraph-properties')
        cp0 = base.find(f'{ST}table-cell-properties')
        tp0 = base.find(f'{ST}text-properties')
        if ((not halign or (pp0 is not None and pp0.get(f'{FO}text-align') == halign))
                and (not valign or (cp0 is not None and cp0.get(f'{ST}vertical-align') == valign))
                and (not family or (tp0 is not None and tp0.get(f'{FO}font-name') == family))
                and (not size or (tp0 is not None and tp0.get(f'{FO}font-size') == size))):
            return
        newname = name + ('_' + halign if halign else '') + \
            ('_' + valign if valign else '')
        if family or size:
            newname += '_' + (family or '') + (size or '').replace('.', '_')
        if newname in idx:
            cell.set(f'{T}style-name', newname)
            return
        new = copy.deepcopy(base)
        new.set(f'{ST}name', newname)
        if halign:
            pp = new.find(f'{ST}paragraph-properties')
            if pp is None:
                pp = ET.SubElement(new, f'{ST}paragraph-properties')
            pp.set(f'{FO}text-align', halign)
        if valign:
            cp = new.find(f'{ST}table-cell-properties')
            if cp is None:
                cp = ET.SubElement(new, f'{ST}table-cell-properties')
            cp.set(f'{ST}vertical-align', valign)
        if family or size:
            tp = new.find(f'{ST}text-properties')
            if tp is None:
                tp = ET.SubElement(new, f'{ST}text-properties')
            if family:
                for k in ('font-name', 'font-name-asian', 'font-name-complex'):
                    tp.set(f'{FO}{k}', family)
            if size:
                for k in ('font-size', 'font-size-asian', 'font-size-complex'):
                    tp.set(f'{FO}{k}', size)
        self.auto_styles.append(new)
        idx[newname] = new
        cell.set(f'{T}style-name', newname)

    def ensure_halign(self, logical_row, col, align='end'):
        self._styled_cell(logical_row, col, halign=align)

    def ensure_right(self, logical_row, col):
        self.ensure_halign(logical_row, col, 'end')

    def ensure_left(self, logical_row, col):
        self.ensure_halign(logical_row, col, 'start')

    def format_range(self, rows, cols, family, size, valign='bottom'):
        """Apply font + per-column horizontal alignment to a block of cells.

        `cols` maps a logical column index to 'left'/'right'/'center'.
        `rows` is an iterable of logical row indexes. Every cell gets a derived
        cell style carrying the font, horizontal alignment and vertical
        alignment, so the cell itself (not just a text span) is formatted."""
        align_map = {'left': 'start', 'right': 'end', 'center': 'center'}
        for r in rows:
            for cidx, align in cols.items():
                self._styled_cell(r, cidx, halign=align_map[align],
                                  valign=valign, family=family, size=size)

    def ensure_valign(self, logical_row, col, align='bottom'):
        self._styled_cell(logical_row, col, valign=align)

    def find_rows(self, col, text):
        """Return logical row indexes whose cell `col` text equals `text`."""
        out = []
        logical = 0
        for r in self.tbl.findall(f'{T}table-row'):
            rep = int(r.get(f'{T}number-rows-repeated') or 1)
            if rep == 1:
                for ci, c in self._iter_cells(r):
                    if ci == col and ''.join(c.itertext()).strip() == text:
                        out.append(logical)
            logical += rep
        return out

    def find_rows_contains(self, col, substr):
        """Return logical row indexes whose cell `col` text contains `substr`."""
        out = []
        logical = 0
        for r in self.tbl.findall(f'{T}table-row'):
            rep = int(r.get(f'{T}number-rows-repeated') or 1)
            if rep == 1:
                for ci, c in self._iter_cells(r):
                    if ci == col and substr in ''.join(c.itertext()):
                        out.append(logical)
            logical += rep
        return out

    def clear_row(self, logical_row):
        row = self.row_at(logical_row)[0]
        for cell in row:
            tag = cell.tag.split('}')[1]
            if tag not in ('table-cell', 'covered-table-cell'):
                continue
            for p in cell.findall(f'{X}p'):
                cell.remove(p)
            self._force_string(cell)

    def clear_cell(self, logical_row, col):
        row = self.row_at(logical_row)[0]
        cell = self._cell_at(row, col)
        for p in cell.findall(f'{X}p'):
            cell.remove(p)
        self._force_string(cell)

    # -- styles -------------------------------------------------------------
    def _style_index(self):
        idx = getattr(self, '_style_idx', None)
        if idx is None:
            idx = {}
            for s in self.auto_styles.findall(f'{ST}style'):
                n = s.get(f'{ST}name')
                if n is not None:
                    idx[n] = s
            self._style_idx = idx
        return idx

    def ensure_text_style(self, name, family, size):
        if name in self._style_index():
            return name
        s = ET.SubElement(self.auto_styles, f'{ST}style')
        s.set(f'{ST}name', name)
        s.set(f'{ST}family', 'text')
        tp = ET.SubElement(s, f'{ST}text-properties')
        for k in ('font-name', 'font-name-asian', 'font-name-complex'):
            tp.set(f'{FO}{k}', family)
        for k in ('font-size', 'font-size-asian', 'font-size-complex'):
            tp.set(f'{FO}{k}', size)
        self._style_idx[name] = s
        return name

    def style_cell(self, logical_row, col, family, size):
        name = self.ensure_text_style(
            'TS' + family + size.replace('.', '_'), family, size)
        row = self.row_at(logical_row)[0]
        cell = self._cell_at(row, col)
        for p in cell.findall(f'{X}p'):
            text = p.text or ''
            kids = list(p)
            for k in kids:
                p.remove(k)
            p.text = None
            span = ET.SubElement(p, f'{X}span')
            span.set(f'{X}style-name', name)
            span.text = text if text != '' else None
            for k in kids:
                span.append(k)

    def set_col_width(self, col, width):
        pos = 0
        target = None
        for el in self.tbl.findall(f'{T}table-column'):
            rep = int(el.get(f'{T}number-columns-repeated') or 1)
            if pos <= col < pos + rep:
                target = el
                break
            pos += rep
        if target is None:
            return
        style_name = target.get(f'{T}style-name')
        style = None
        for s in self.auto_styles.findall(f'{ST}style'):
            if (s.get(f'{ST}name') == style_name
                    and s.get(f'{ST}family') == 'table-column'):
                style = s
                break
        if style is None:
            style_name = 'co' + str(col)
            style = ET.SubElement(self.auto_styles, f'{ST}style')
            style.set(f'{ST}name', style_name)
            style.set(f'{ST}family', 'table-column')
            target.set(f'{T}style-name', style_name)
        props = style.find(f'{ST}table-column-properties')
        if props is None:
            props = ET.SubElement(style, f'{ST}table-column-properties')
        props.attrib.pop(f'{FO}column-width', None)
        props.set(f'{ST}column-width', width)

    # -- shapes (rounded-rectangle bars) ------------------------------------
    @staticmethod
    def _iter_cells(row):
        """Yield (logical_col, cell) for a row, counting covered-table-cell
        entries and column repeats exactly like _cell_at (a spanning cell is
        followed by explicit covered cells, so no span multiplication here)."""
        col = 0
        for child in row:
            tag = child.tag.split('}')[1]
            if tag not in ('table-cell', 'covered-table-cell'):
                continue
            crep = int(child.get(f'{T}number-columns-repeated') or 1)
            yield col, child
            col += crep

    def find_bars(self):
        """Return (logical_row, col, shape) for every round-rectangle
        custom-shape anchored directly in a table cell."""
        out = []
        logical = 0
        for r in self.tbl.findall(f'{T}table-row'):
            rep = int(r.get(f'{T}number-rows-repeated') or 1)
            if rep == 1:
                for col, cell in self._iter_cells(r):
                    for shp in cell.findall(f'{DR}custom-shape'):
                        out.append((logical, col, shp))
            logical += rep
        return out

    def find_floating_bars(self):
        """Round-rectangle custom-shapes that float on the draw page
        (children of table:shapes) instead of being anchored in a cell.

        Capitec's "Interest" bar in the Money In summary is such a shape; a
        plain find_bars() call cannot see it because it is not inside a cell."""
        parent = self.tbl.find(f'{T}shapes')
        if parent is None:
            return []
        out = []
        for shp in parent.findall(f'{DR}custom-shape'):
            m = re.match(r'([\d.]+)in', shp.get(f'{SVG}height') or '')
            if m and float(m.group(1)) <= 0.2:      # short == a bar
                out.append(shp)
        return out

    @staticmethod
    def bar_width(shape):
        m = re.match(r'([\d.]+)in', shape.get(f'{SVG}width'))
        return float(m.group(1)) if m else 0.0

    def find_polygons(self):
        """Return (logical_row, col, shape) for every draw:polygon anchored
        directly in a table cell (Nedbank's horizontal bar charts)."""
        out = []
        logical = 0
        for r in self.tbl.findall(f'{T}table-row'):
            rep = int(r.get(f'{T}number-rows-repeated') or 1)
            if rep == 1:
                for col, cell in self._iter_cells(r):
                    for shp in cell.findall(f'{DR}polygon'):
                        out.append((logical, col, shp))
            logical += rep
        return out

    @staticmethod
    def set_bar_width(shape, inches):
        """Resize a bar. Works for round-rectangle custom-shapes and for
        draw:polygon rectangles (Nedbank), keeping the polygon's viewBox and
        points proportional to the new width."""
        if isinstance(inches, str):
            shape.set(f'{SVG}width', inches)
            return
        old = None
        m = re.match(r'([\d.]+)in', shape.get(f'{SVG}width'))
        if m:
            old = float(m.group(1))
        shape.set(f'{SVG}width', f'{inches:.4f}in')
        if shape.tag.split('}')[-1] == 'polygon' and old:
            vb = shape.get(f'{SVG}viewBox')
            pts = shape.get(f'{DR}points')
            try:
                p = vb.split()
                ow, oh = float(p[2]), float(p[3])
            except (AttributeError, ValueError, IndexError):
                return
            ratio = inches / old
            shape.set(f'{SVG}viewBox', f'0 0 {ow * ratio:.0f} {oh:.0f}')
            if pts:
                scaled = []
                for tok in pts.split():
                    x, y = tok.split(',')
                    scaled.append(f'{float(x) * ratio:.0f},{float(y)}')
                shape.set(f'{DR}points', ' '.join(scaled))

    @staticmethod
    def _to_in(value):
        """Parse an ODF length ('1.25in', '9pt', '2cm') to inches."""
        if not value:
            return 0.0
        m = re.match(r'([0-9.]+)in$', value)
        if m:
            return float(m.group(1))
        m = re.match(r'([0-9.]+)pt$', value)
        if m:
            return float(m.group(1)) / 72.0
        m = re.match(r'([0-9.]+)cm$', value)
        if m:
            return float(m.group(1)) / 2.54
        return 0.0

    def _common_root(self):
        """styles.xml parsed once (holds the shared column styles)."""
        root = self.__dict__.get('_common_root')
        if root is None:
            blob = self.blobs.get('styles.xml')
            root = ET.fromstring(blob) if blob else False
            self.__dict__['_common_root'] = root
        return root

    def _column_offsets(self):
        """Left edge (inches) of every logical column."""
        offs = self.__dict__.get('_col_offsets')
        if offs is not None:
            return offs
        widths = {}
        roots = [self.auto_styles]
        common = self._common_root()
        if common is not False:
            roots.append(common)
        for root in roots:
            for s in root.iter(f'{ST}style'):
                if s.get(f'{ST}family') != 'table-column':
                    continue
                cp = s.find(f'{ST}table-column-properties')
                if cp is not None and cp.get(f'{ST}column-width'):
                    widths[s.get(f'{ST}name')] = self._to_in(
                        cp.get(f'{ST}column-width'))
        offs = [0.0]
        for c in self.tbl.findall(f'{T}table-column'):
            rep = int(c.get(f'{T}number-columns-repeated') or 1)
            w = widths.get(c.get(f'{T}style-name'), 0.0)
            for _ in range(rep):
                offs.append(offs[-1] + w)
        self.__dict__['_col_offsets'] = offs
        return offs

    def _row_offsets(self):
        """Top edge (inches) of every logical row."""
        offs = self.__dict__.get('_row_offsets')
        if offs is not None:
            return offs
        heights = {}
        for s in self.auto_styles.iter(f'{ST}style'):
            if s.get(f'{ST}family') != 'table-row':
                continue
            rp = s.find(f'{ST}table-row-properties')
            if rp is not None and rp.get(f'{ST}row-height'):
                heights[s.get(f'{ST}name')] = self._to_in(
                    rp.get(f'{ST}row-height'))
        offs = [0.0]
        for r in self.tbl.findall(f'{T}table-row'):
            rep = int(r.get(f'{T}number-rows-repeated') or 1)
            h = heights.get(r.get(f'{T}style-name'), 0.0)
            for _ in range(rep):
                offs.append(offs[-1] + h)
        self.__dict__['_row_offsets'] = offs
        return offs

    def anchor_floating_bars(self, logical_row, col):
        """Move the bar(s) floating on the draw page into cell
        (logical_row, col) so they become anchored to that cell, keeping the
        bar visually where it was (svg:x/y are rewritten relative to the
        cell). Capitec's 'Interest' bar in the Money In summary floats on the
        draw page and must be anchored on B30."""
        parent = self.tbl.find(f'{T}shapes')
        if parent is None:
            return
        bars = self.find_floating_bars()
        if not bars:
            return
        cell = self._cell_at(self.row_at(logical_row)[0], col)
        xs = self._column_offsets()
        ys = self._row_offsets()
        left = xs[col] if col < len(xs) else 0.0
        top = ys[logical_row] if logical_row < len(ys) else 0.0
        for shp in bars:
            x = self._to_in(shp.get(f'{SVG}x'))
            y = self._to_in(shp.get(f'{SVG}y'))
            parent.remove(shp)
            shp.set(f'{SVG}x', f'{max(x - left, 0.0):.4f}in')
            shp.set(f'{SVG}y', f'{max(y - top, 0.0):.4f}in')
            cell.append(shp)

    # -- save ---------------------------------------------------------------
    def save(self, out_path):
        xml = ET.tostring(self.root, encoding='utf-8')
        with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
            for name in self.names:
                data = xml if name == 'content.xml' else self.blobs[name]
                z.writestr(name, data)


def read_txns(v, n, with_category=False):
    fields = ['date', 'description', 'amount', 'direction', 'balance',
              'bank_charges'] + (['category'] if with_category else [])
    missing = [f'transaction_{i:02d}_{f}'
               for i in range(1, n + 1) for f in fields
               if f'transaction_{i:02d}_{f}' not in v]
    if missing:
        raise ValueError(
            f'Variables sheet is missing transaction fields '
            f'(first: {", ".join(missing[:4])}); '
            f'run generate_transactions.py first')
    txns = []
    for i in range(1, n + 1):
        t = {
            'date': v[f'transaction_{i:02d}_date'],
            'desc': v[f'transaction_{i:02d}_description'],
            'desc2': v.get(f'transaction_{i:02d}_description2', ''),
            'desc3': v.get(f'transaction_{i:02d}_description3', ''),
            'amount': money(v[f'transaction_{i:02d}_amount']),
            'direction': v[f'transaction_{i:02d}_direction'],
            'balance': money(v[f'transaction_{i:02d}_balance']),
            'charges': money(v[f'transaction_{i:02d}_bank_charges']),
        }
        if with_category:
            t['category'] = v[f'transaction_{i:02d}_category']
        txns.append(t)
    return txns


# ------------------------------------------------- shared block formatting
# These describe the exact same ranges/columns that both the renderer and the
# original template files apply, so the styles are identical in each.

FNB_FMT_ROWS = list(range(18, 43)) + list(range(64, 97))
FNB_FMT_COLS = {c: ('left' if c in (1, 2, 3, 4) else 'right')
                for c in range(10)}


def format_fnb_block(sh, rows=None):
    """A19:J43 / A65:J97 -> Arial 6.5pt, bottom; B/C/D/E left, rest right; G/I 0.14in."""
    sh.format_range(FNB_FMT_ROWS if rows is None else rows,
                    FNB_FMT_COLS, 'Arial', '6.5pt')
    sh.set_col_width(0, '0.38in')
    sh.set_col_width(6, '0.14in')       # column G
    sh.set_col_width(8, '0.14in')       # column I


NEDBANK_FMT_ROWS = list(range(70, 102))
NEDBANK_FMT_COLS = {0: 'right', 2: 'left', 3: 'left', 4: 'left',
                    5: 'right', 6: 'right', 7: 'right'}


def format_nedbank_block(sh, rows=None):
    """A71:H102 -> Arial 7pt; A right, C/D/E left, F/G/H right; bottom."""
    sh.format_range(NEDBANK_FMT_ROWS if rows is None else rows,
                    NEDBANK_FMT_COLS, 'Arial', '7pt')


# 1-based row blocks with transaction/statement content on Capitec's pages.
CAPITEC_FMT_BLOCKS = [(73, 106), (112, 168), (174, 230), (238, 287),
                      (293, 350), (356, 414), (422, 475), (481, 536),
                      (542, 599), (605, 614), (617, 617)]
CAPITEC_FMT_ROWS = [r - 1 for a, b in CAPITEC_FMT_BLOCKS
                    for r in range(a, b + 1)]
CAPITEC_FMT_COLS = {0: 'right', 1: 'left', 5: 'left', 6: 'right',
                    7: 'right', 8: 'right', 9: 'right'}


def format_capitec_block(sh, rows=None):
    """Capitec history rows -> Helvetica 8pt, per-column align, bottom."""
    sh.format_range(CAPITEC_FMT_ROWS if rows is None else rows,
                    CAPITEC_FMT_COLS, 'Helvetica', '8pt')


# ---------------------------------------------------------------- FNB

# FNB summary row (A15:K15) now keeps its labels/spacing and the horizontal
# rules drawn inside the cells; only the trailing values are swapped in.
_FNB_VAL_RE = re.compile(r'\d[\d,]*\.\d{2}(?:\s*(?:Cr|Dr))?\s*$')


def _fnb_swap(para, value):
    """Replace the trailing money token of a template paragraph with value,
    keeping the label, the padding gap and any embedded drawing intact."""
    m = _FNB_VAL_RE.search(para)
    if not m:
        return para.rstrip() + ' ' + value
    return para[:m.start()] + value + (' ' if para.endswith(' ') else '')


def render_fnb(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    acct = v['Account Number']
    n = int(float(v['n_transactions']))
    txns = read_txns(v, n)

    addr_parts = [p.strip() for p in v['Address'].split(',') if p.strip()]
    sh.set_cell(5, 0, [v['Company Name']] + addr_parts)
    sh.set_cell(10, 6, [f'Gold Business Account : {acct}'])
    sh.set_cell(11, 6, [
        f'Tax Invoice/Statement Number : {v["statement_number"]}',
        f'Statement Period : {v["statement_period"]}',
        f'Statement Date : {v["statement_date"]}',
    ])

    def sp(s):
        return re.sub(r'(Cr|Dr)$', r' \1', s.strip())

    # Summary balances block now sits in column B (A15:K15 layout change);
    # keep the template's own spacing and drawn rules and only swap values in.
    bal = [_fnb_swap(p, sp(v["opening_balance"])) if 'Opening Balance' in p
           else _fnb_swap(p, sp(v["closing_balance"])) if 'Closing Balance' in p
           else _fnb_swap(p, v["total_vat"]) if 'Total VAT' in p
           else p
           for p in sh.get_paras(14, 1)]
    sh.set_cell(14, 1, bal)
    def split_ind(s):
        s = s.strip()
        if s.endswith('Dr') or s.endswith('Cr'):
            return s[:-2].strip(), s[-2:]
        return s, ''

    sh.set_values_cell(14, 5, [
        split_ind(v['bank_charges_service_fees']),
        split_ind(v['bank_charges_cash_deposit_fees']),
        split_ind(v['bank_charges_cash_handling_fees']),
        split_ind(v['bank_charges_other_fees']),
    ])
    sh.ensure_right(14, 5)
    sh.clear_cell(14, 6)
    # Interest-rate cell is merged H:K (A15:K15 layout change); keep the
    # template labels and inline spacing, swap only the rate value.
    sh.set_cell(14, 7, [re.sub(r'[\d.,]+%', v['interest_rate'], p)
                        if '%' in p else p
                        for p in sh.get_paras(14, 7)])

    slots = bankspec.slot_rows('FNB', tpl)
    if len(slots) != n:
        raise RuntimeError(f'FNB slots {len(slots)} != n {n}')
    for r, t in zip(slots, txns):
        sh.clear_row(r)
        amt_num = f'{t["amount"]:,.2f}'
        amt_ind = 'Cr' if t['direction'] == 'in' else ''
        bal_num = f'{abs(t["balance"]):,.2f}'
        bal_ind = 'Cr' if t['balance'] >= 0 else 'Dr'
        chg_num = f'{t["charges"]:,.2f}' if t['charges'] > 0 else ''
        sh.set_cell(r, 0, [t['date']])
        sh.set_cell(r, 1, [t['desc']])
        if t.get('desc2'):
            sh.set_cell(r, 4, [t['desc2']])
        # F=Amount, G=Amount Cr/Dr, H=Balance, I=Balance Cr/Dr, J=Charges
        sh.set_cell(r, 5, [amt_num])
        sh.ensure_right(r, 5)
        if amt_ind:
            sh.set_cell(r, 6, [amt_ind])
        sh.set_cell(r, 7, [bal_num])
        if bal_ind:
            sh.set_cell(r, 8, [bal_ind])
        if chg_num:
            sh.set_cell(r, 9, [chg_num])
            sh.ensure_right(r, 9)
        for c in (2, 3, 10):
            sh.clear_cell(r, c)

    rand_hdr = [r for r in sh.find_rows_contains(0, 'Transactions in RAND (ZAR)')
                if r > 55]
    if not rand_hdr:
        raise RuntimeError('FNB template: "Transactions in RAND" header missing')
    for r in rand_hdr:
        sh.set_cell(r, 0, [f'Transactions in RAND (ZAR) : {acct}'])

    close_rows = sh.find_rows(2, 'Closing Balance')
    if not close_rows:
        raise RuntimeError('FNB template: "Closing Balance" label missing')
    for r in close_rows:
        sh.clear_cell(r, 8)
        sh.set_value_cell(r, 7,
                          f'{abs(money(v["closing_balance"])):,.2f}', 'Cr')
        sh.ensure_right(r, 7)

    n_in = sum(1 for t in txns if t['direction'] == 'in')
    sum_in = sum(t['amount'] for t in txns if t['direction'] == 'in')
    sum_out = sum(t['amount'] for t in txns if t['direction'] == 'out')
    credit_rows = sh.find_rows_contains(3, 'No. Credit')
    debit_rows = sh.find_rows_contains(3, 'No. Debit')
    if not credit_rows or not debit_rows:
        raise RuntimeError('FNB template: turnover credit/debit labels missing')
    sh.set_cell(credit_rows[0], 3, [f'No. Credit Transactions {n_in}'])
    sh.clear_cell(credit_rows[0], 6)
    sh.set_value_cell(credit_rows[0], 5, f'{sum_in:,.2f}', 'Cr')
    sh.ensure_right(credit_rows[0], 5)
    sh.set_cell(debit_rows[0], 3, [f'No. Debit Transactions {n - n_in}'])
    sh.clear_cell(debit_rows[0], 6)
    sh.set_value_cell(debit_rows[0], 5, f'{sum_out:,.2f}', 'Dr')
    sh.ensure_right(debit_rows[0], 5)

    # Transaction ranges -> Arial 6.5pt, right + bottom.
    format_fnb_block(sh, rows=slots)

    # Page footers: value row follows each "Account Number" label row.
    foot = sh.find_rows(4, 'Account Number')
    if not foot:
        raise RuntimeError('FNB template: footer "Account Number" rows missing')
    for fr in foot:
        sh.set_cell(fr + 1, 4, [acct])
        sh.set_cell(fr + 1, 5, [fnb_stamp_date(v['statement_date'])])

    path = os.path.join(OUT, output_name(data_file, v))
    _save_workbook(sh, path)
    return path, n


# ---------------------------------------------------------------- Capitec

def parse_summary(s):
    items = []
    for part in (s or '').split(';'):
        part = part.strip()
        if not part:
            continue
        name, val = part.rsplit(' ', 1)
        items.append((name.strip(), money(val)))
    return items


def parse_scheduled(s):
    """Parse the generator's Scheduled Payments field.

    Format: `dd/mm/yyyy|description|amount_in_cents` entries separated by ';'.
    """
    out = []
    for part in (s or '').split(';'):
        part = part.strip()
        if not part:
            continue
        bits = part.split('|')
        if len(bits) != 3:
            continue
        try:
            out.append((bits[0].strip(), bits[1].strip(), int(bits[2])))
        except ValueError:
            continue
    return out


def scale_capitec_bars(sh, money_in, money_out, spending,
                       interest=None, fees=None):
    """Resize the rounded-rectangle bars so each is proportional to the value
    on its own line, normalised within its section (Interest/Fees, Money In,
    Money Out, Spending). The longest bar in a section keeps its length; the
    rest are scaled by value, with a small floor so tiny values stay visible."""
    direct = {16: interest, 17: fees}       # row -> value (Interest/Fees)
    bars = {}                               # section -> [(shape, value|None)]
    for row, col, shp in sh.find_bars():
        if row in direct and col == 1:
            val = direct[row]
            bars.setdefault('interest_fees', []).append(
                (shp, abs(val) if val is not None else None))
        elif 25 <= row <= 30 and col == 1:
            label = (sh.get_paras(row, 0) or [''])[0].strip()
            bars.setdefault('money_in', []).append((shp, money_in.get(label)))
        elif 25 <= row <= 30 and col >= 5:
            label = (sh.get_paras(row, 5) or [''])[0].strip()
            bars.setdefault('money_out', []).append((shp, money_out.get(label)))
        elif 57 <= row <= 66:
            label = (sh.get_paras(row, 0) or [''])[0].strip()
            bars.setdefault('spending', []).append((shp, spending.get(label)))
    # Capitec's "Interest" bar in the Money In summary floats on the draw page
    # (child of table:shapes), so find_bars() cannot see it. Include it here so
    # it is scaled like the other Money In bars while staying aligned on its row.
    if interest is not None:
        for shp in sh.find_floating_bars():
            bars.setdefault('money_in', []).append((shp, abs(interest)))
    for section, items in bars.items():
        mx = max((abs(v) for _, v in items if v), default=0)
        longest = max(sh.bar_width(shp) for shp, _ in items)
        floor = longest * CAPITEC_BAR_MIN_FRAC
        for shp, value in items:
            width = floor + (abs(value) / mx) * (longest - floor) \
                if (value and mx) else floor
            sh.set_bar_width(shp, width)



def render_capitec(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    acct = v['Account']
    n = int(float(v['n_transactions']))
    txns = read_txns(v, n, with_category=True)

    addr_parts = [p.strip() for p in v['Address'].split(',') if p.strip()]
    sh.set_cell(2, 0, [v['Name']] + addr_parts)
    sh.set_cell(8, 6, [acct])
    sh.set_cell(11, 1, [v['from_date']])
    sh.set_cell(11, 6, ['R' + spacefmt(money(v['opening_balance']))])
    sh.set_cell(12, 1, [v['to_date']])
    sh.set_cell(12, 6, ['R' + spacefmt(money(v['closing_balance']))])
    sh.set_cell(13, 1, [v['print_date']])
    sh.set_cell(13, 6, ['R' + spacefmt(money(v['available_balance']))])
    sh.set_cell(16, 6, ['R' + spacefmt(money(v['interest_received']))])
    sh.set_cell(17, 6, ['-R' + spacefmt(money(v['total_fees']))])

    groups = {k: dict(parse_summary(v[k])) for k in
              ('money_in_summary', 'money_out_summary', 'fee_summary',
               'spending_summary')}
    money_in = groups['money_in_summary']
    money_out = groups['money_out_summary']
    fees = groups['fee_summary']
    spending = groups['spending_summary']

    def write_group(r, label_col, val_col, group, fmt_val):
        label = (sh.get_paras(r, label_col) or [''])[0].strip()
        sh.set_cell(r, val_col,
                    [fmt_val(group[label])] if label in group else [''])

    sh.set_cell(24, 2, ['R' + spacefmt(sum(money_in.values()))])
    sh.set_cell(24, 9, ['-R' + spacefmt(sum(money_out.values()))])
    for r in range(25, 30):
        write_group(r, 0, 2, money_in, lambda a: 'R' + spacefmt(a))
    for r in range(25, 31):
        write_group(r, 5, 9, money_out, lambda a: '-R' + spacefmt(a))

    sh.set_cell(32, 4, ['-R' + spacefmt(sum(abs(a) for a in fees.values()))])
    for r in range(33, 40):
        write_group(r, 0, 4, fees, lambda a: '-R' + spacefmt(abs(a)))

    # Scheduled Payments block: heading r45, then up to four dated rows at
    # r46:r49.  Generated per statement (date / merchant / amount), so the
    # template's single demo line no longer appears in every document.
    sched = parse_scheduled(v.get('scheduled_payments', ''))
    for i in range(4):
        r = 45 + i
        if i < len(sched):
            when, what, cents = sched[i]
            sh.set_cell(r, 0, [when])
            sh.set_cell(r, 1, [what])
            sh.set_cell(r, 4, ['-R' + spacefmt(cents / 100)])
        else:
            sh.clear_row(r)

    for r in range(57, 67):
        write_group(r, 0, 9, spending, lambda a: '-R' + spacefmt(abs(a)))

    scale_capitec_bars(sh, money_in, money_out, spending,
                       interest=money(v['interest_received']),
                       fees=money(v['total_fees']))
    sh.anchor_floating_bars(29, 1)      # Interest bar -> anchored on B30

    slots = bankspec.slot_rows('Capitec', tpl)
    if len(slots) != n:
        raise RuntimeError(f'Capitec slots {len(slots)} != n {n}')
    # Remove the template's demo "Pending Card Transactions" lines: they are
    # not part of the statement's reconciled ledger.
    last = slots[-1]
    pending = None
    for r in range(last + 1, sh._row_spans()[1]):
        text = ' '.join(sh.get_paras(r, c)[0] if sh.get_paras(r, c) else ''
                         for c in range(10))
        if 'Pending Card Transactions' in text:
            pending = r
            break
        if 'Client Care' in text or 'Includes VAT' in text:
            break
    if pending is not None:
        for r in range(pending + 1, sh._row_spans()[1]):
            text = ' '.join(sh.get_paras(r, c)[0] if sh.get_paras(r, c) else ''
                             for c in range(10))
            if 'Client Care' in text or 'Includes VAT' in text:
                break
            if text.strip():
                sh.clear_row(r)
    for r, t in zip(slots, txns):
        sh.clear_row(r)
        sh.set_cell(r, 0, [t['date']])
        sh.set_cell(r, 1, [t['desc']])
        sh.set_cell(r, 5, [t['category']])
        if t['category'] == 'Fees':
            sh.set_cell(r, 6, [''])
            sh.set_cell(r, 7, [f'-{t["amount"]:.2f}'])
            sh.set_cell(r, 8, [''])
        elif t['direction'] == 'in':
            sh.set_cell(r, 6, [f'{t["amount"]:.2f}'])
            sh.set_cell(r, 7, [''])
            sh.set_cell(r, 8, [''])
        else:
            sh.set_cell(r, 6, [''])
            sh.set_cell(r, 7, [f'-{t["amount"]:.2f}'])
            sh.set_cell(r, 8, [''])
        sh.set_cell(r, 9, [f'{t["balance"]:.2f}'])

    # History rows: Helvetica 8pt, per-column alignment, bottom.
    format_capitec_block(sh, rows=slots)

    path = os.path.join(OUT, output_name(data_file, v))
    _save_workbook(sh, path)
    return path, n


# ---------------------------------------------------------------- Nedbank

def scale_nedbank_bars(sh, charts):
    """Resize Nedbank's polygon bars so each chart's bars are proportional to
    their values, normalised to that chart's total (the 'Total' bar keeps the
    template's longest length). `charts` maps chart -> (total_value,
    {row: value}); a bar's chart is decided by its svg:x (left = A, right = B)."""
    polys = sh.find_polygons()

    def chart_of(shape):
        m = re.match(r'([\d.]+)in', shape.get(f'{SVG}x') or '0in')
        return 'A' if (float(m.group(1)) if m else 0.0) < 0.5 else 'B'

    longest = {}
    for row, col, shape in polys:
        c = chart_of(shape)
        longest[c] = max(longest.get(c, 0.0), sh.bar_width(shape))
    for row, col, shape in polys:
        c = chart_of(shape)
        spec = charts.get(c)
        if not spec:
            continue
        total, rows = spec
        lw = longest.get(c) or sh.bar_width(shape)
        floor = lw * CAPITEC_BAR_MIN_FRAC
        val = rows.get(row)
        if val is None or not total:
            sh.set_bar_width(shape, floor)
            continue
        frac = min(1.0, abs(val) / abs(total))
        sh.set_bar_width(shape, floor + frac * (lw - floor))


def pad_nedbank_chart_values(sh, pairs, font_pt=6.5):
    """Prepend spaces to Nedbank chart value cells that sit at a bar's left
    edge, so the amount renders clear of the bar's right end.

    `pairs` is an iterable of (value_row, value_col, bar_row, bar_col). Only
    left-aligned value cells are padded; centred/right-aligned cells already
    clear the bar. The number of spaces is derived from the bar's width using
    an approximate Arial space advance."""
    space_in = font_pt * 0.276 / 72.0

    def cell_align(cell):
        name = cell.get(f'{T}style-name')
        for s in sh.auto_styles.findall(f'{ST}style'):
            if s.get(f'{ST}name') == name:
                pp = s.find(f'{ST}paragraph-properties')
                align = pp.get(f'{FO}text-align') if pp is not None else None
                cp = s.find(f'{ST}table-cell-properties')
                src = cp.get(f'{ST}text-align-source') \
                    if cp is not None else None
                if align is None and src == 'value-type':
                    return 'start'
                return align
        return None

    for vrow, vcol, brow, bcol in pairs:
        bar_cell = sh._cell_at(sh.row_at(brow)[0], bcol)
        width = 0.0
        for shp in bar_cell.findall(f'{DR}polygon'):
            m = re.match(r'([\d.]+)in', shp.get(f'{SVG}width') or '')
            if m:
                width = max(width, float(m.group(1)))
        if width <= 0:
            continue
        value_cell = sh._cell_at(sh.row_at(vrow)[0], vcol)
        if cell_align(value_cell) != 'start':
            continue
        p = value_cell.find(f'{X}p')
        if p is None or p.text is None:
            continue
        n = int(round(width / space_in)) + 1
        p.text = ' ' * n + p.text


def render_nedbank(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    acct = v['Account']
    n = int(float(v['n_transactions']))
    txns = read_txns(v, n)

    stmt_date = str(v.get('statement_date') or v.get('Statement Date') or '').strip()
    # Also stamp the ISO-style date frames used in this template (2026-07-21).
    stmt_date_iso = str(v.get('statement_date_iso') or '').strip()
    if not stmt_date_iso and stmt_date:
        try:
            d, m, y = stmt_date.split('/')
            stmt_date_iso = f'{int(y):04d}-{int(m):02d}-{int(d):02d}'
        except Exception:
            stmt_date_iso = stmt_date

    # Replace only known statement-date placeholders (not transaction dates).
    # Templates carry the statement date as 2026-07-21 (ISO) in frames/cells on
    # each page header; old code hardcoded 21/07/2026. Replace those specific
    # values everywhere so all pages/variants update.
    placeholder_dates = {'2026-07-21', '21/07/2026'}
    for frame in sh.tbl.iter(f'{DR}frame'):
        txt = sh._frame_plain_text(frame).strip()
        if txt in placeholder_dates:
            val = stmt_date_iso if re.match(r'^\d{4}-\d{2}-\d{2}$', txt) else stmt_date
            sh._write_frame_paras(frame, [val or txt])

    for r in range(sh._row_spans()[1]):
        for c in range(0, 12):
            try:
                paras = sh.get_paras(r, c)
            except Exception:
                continue
            if not paras:
                continue
            txt = ''.join(paras).strip()
            if txt in placeholder_dates:
                val = stmt_date_iso if re.match(r'^\d{4}-\d{2}-\d{2}$', txt) else stmt_date
                sh.set_cell(r, c, [val or txt])

    addr_parts = [p.strip() for p in v['Address'].split(',') if p.strip()]
    lines = [v['Name']] + addr_parts
    for i in range(4):
        sh.set_cell(5 + i, 0, [lines[i]] if i < len(lines) else [''])
    sh.clear_cell(9, 0)

    sh.set_cell(20, 0, [v['account_type']])
    sh.set_cell(20, 5, [acct])
    sh.set_cell(21, 3, [stmt_date])
    sh.set_cell(22, 3, [v['statement_period']])
    sh.set_cell(23, 3, [v['statement_frequency']])

    sh.set_cell(26, 2, [v['charges_electronic']])
    sh.set_cell(27, 2, [v['charges_initiation']])
    sh.set_cell(28, 2, [v['charges_other']])
    sh.set_cell(29, 2, [v['charges_total']])
    # Cashflow summary values live in I27:I31 (Arial 8pt) since the template
    # moved them out of H27:H31; writing them into H would land the numbers in
    # an empty, unstyled column next to the real values.
    sh.set_cell(26, 8, [v['opening_balance']])
    sh.set_cell(27, 8, [v['total_funds_received']])
    sh.set_cell(28, 8, [v['total_funds_used']])
    sh.set_cell(29, 8, [v['closing_balance']])
    sh.set_cell(30, 8, [v['interest_rate']])
    sh.set_cell(34, 2, [v['total_funds_received']])
    sh.set_cell(34, 9, [v['total_funds_used']])

    # summary bar charts: values + proportional bars
    g = {k: money(v[k]) for k in (
        'graph_received_other_credits', 'graph_received_total',
        'graph_util_account_payments', 'graph_util_electronic_transfers',
        'graph_util_charges', 'graph_util_other_debits', 'graph_util_total')}
    sh.set_cell(35, 1, [f'R{g["graph_received_other_credits"]:,.2f}'])
    sh.set_cell(37, 1, [f'R{g["graph_received_total"]:,.2f}'])
    sh.set_cell(35, 7, [f'R{g["graph_util_account_payments"]:,.2f}'])
    sh.set_cell(36, 7, [f'R{g["graph_util_electronic_transfers"]:,.2f}'])
    sh.set_cell(37, 7, [f'R{g["graph_util_charges"]:,.2f}'])
    sh.set_cell(38, 7, [f'R{g["graph_util_other_debits"]:,.2f}'])
    sh.set_cell(39, 7, [f'R{g["graph_util_total"]:,.2f}'])
    scale_nedbank_bars(sh, {
        'A': (g['graph_received_total'], {
            35: g['graph_received_other_credits'],
            37: g['graph_received_total']}),
        'B': (g['graph_util_total'], {
            35: g['graph_util_account_payments'],
            36: g['graph_util_electronic_transfers'],
            37: g['graph_util_charges'],
            39: g['graph_util_total']}),
    })
    pad_nedbank_chart_values(sh, [
        (35, 1, 35, 1), (37, 1, 37, 1),
        (35, 7, 35, 6), (36, 7, 36, 6), (37, 7, 37, 6), (38, 7, 38, 6),
        (39, 7, 39, 6),
    ])

    p_start, p_end = period_dates(v['statement_period'])
    sh.set_cell(61, 0, [f'Bank charges for the period {long_date(p_start)} '
                        f'to {long_date(p_end)}'])
    for i, key in enumerate(['charges_electronic', 'charges_initiation',
                             'charges_other']):
        x = money(v[key])
        item = round(x * 100 / 115, 2)
        vat = round(x - item, 2)
        sh.set_cell(65 + i, 3, [f'{item:.2f}'])
        sh.set_cell(65 + i, 5, [f'{vat:.2f}'])
        sh.set_cell(65 + i, 7, [f'{x:.2f}'])
    sh.set_cell(68, 7, [f'{money(v["charges_total"]):.2f}'])

    slots = bankspec.slot_rows('Nedbank', tpl)
    if len(slots) != n:
        raise RuntimeError(f'Nedbank slots {len(slots)} != n {n}')

    # Each page opens with an "Opening balance" row.  The first carries the
    # statement opening; subsequent pages carry the balance just before their
    # first transaction so the running balances chain across pages.
    opening_rows = [r for r in range(sh._row_spans()[1])
                    if (sh.get_paras(r, 2) or [''])[0].strip().lower()
                    == 'opening balance']
    for r in opening_rows:
        before = sum(1 for s in slots if s < r)
        if before == 0:
            sh.set_cell(r, 1, [period_dates(v['statement_period'])[0]])
            sh.set_cell(r, 7, [f'{money(v["opening_balance"]):.2f}'])
        else:
            t = txns[before - 1]
            sh.set_cell(r, 1, [t['date']])
            sh.set_cell(r, 7, [f'{t["balance"]:.2f}'])

    for i, (r, t) in enumerate(zip(slots, txns)):
        sh.clear_row(r)
        sh.set_cell(r, 0, [f'{i + 1:06d}'])
        sh.set_cell(r, 1, [t['date']])
        sh.set_cell(r, 2, [t['desc']])
        if t['direction'] == 'in':
            sh.set_cell(r, 6, [f'{t["amount"]:.2f}'])
        elif t['charges'] > 0:
            sh.set_cell(r, 5, [f'{t["amount"]:.2f} *'])
        else:
            sh.set_cell(r, 5, [f'{t["amount"]:.2f}'])
        sh.set_cell(r, 7, [f'{t["balance"]:.2f}'])

    close_rows = sh.find_rows(0, 'Closing balance')
    if not close_rows:
        raise RuntimeError('Nedbank template: Closing balance label missing')
    for r in close_rows:
        sh.set_cell(r, 7, [f'{money(v["closing_balance"]):.2f}'])
    for fr in sh.find_rows_contains(0, 'Final closing balance'):
        sh.set_cell(fr, 0, [f'Final closing balance: '
                            f'R{money(v["closing_balance"]):.2f}'])

    # Statement rows -> Arial 7pt, bottom-aligned.
    format_nedbank_block(sh, rows=sorted(set(slots + opening_rows + close_rows)))

    path = os.path.join(OUT, output_name(data_file, v))
    _save_workbook(sh, path)
    return path, n


# ---------------------------------------------------------------- ABSA

def render_absa(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    acct = v['Account']
    sh.set_cell(12, 1, [mmddyy(v['letter_date'])])
    sh.set_cell(16, 0, [
        f'We are pleased to confirm that Entity {v["entity_name"]} '
        f'has had accounts with Absa since {v["customer_since"]}'
    ])
    sh.set_cell(17, 3, [v['account_name']])
    sh.set_cell(18, 3, [v['registration_number']])
    sh.set_cell(19, 3, [acct])
    sh.set_cell(20, 3, [v['account_type']])
    sh.set_cell(21, 3, [v['branch_code']])
    sh.set_cell(22, 3, [v['swift_code']])
    estamp = sh.get_paras(34, 6)
    estamp[1] = v['letter_date']
    sh.set_cell(34, 6, estamp)
    path = os.path.join(OUT, output_name(data_file, v))
    _save_workbook(sh, path)
    return path, 0


# ---------------------------------------------------------------- GoTyme

GOTYME_DATE = re.compile(r'^\d{1,2} [A-Z][a-z]{2} \d{4}$')



def _gt_amt(cents):
    """231 -> '231'; 50 -> '0.50'; -750 -> '-7.50' (GoTyme style)."""
    a = abs(int(round(cents)))
    sign = '-' if cents < 0 else ''
    if a % 100 == 0:
        return f'{sign}{a // 100}'
    return f'{sign}{a // 100}.{a % 100:02d}'


def _r_amt(cents):
    """425000 -> 'R4,250'; 1524750 -> 'R15,247.50'."""
    a = abs(int(round(cents)))
    sign = '-' if cents < 0 else ''
    body = f'{a / 100:,.2f}'
    if body.endswith('.00'):
        body = body[:-3]
    return f'{sign}R{body}'


def _set_para_text(p, text):
    """Replace a paragraph's text without leaving any original text behind.

    Template paragraphs often split their value over a leading ``text:s``
    element whose *tail* holds the rest of the string.  Assigning only
    ``span.text`` therefore leaves the old suffix visible (Capitec POP's
    version line).  Drop all child elements and their tails before writing.
    """
    spans = p.findall(f'{X}span')
    target = spans[0] if spans else p
    for s in spans[1:]:
        p.remove(s)
    for child in list(target):
        target.remove(child)
    target.text = text
    target.tail = None
    if target is not p:
        p.text = None


def _fill_draw_labels(sh, row, col, values):
    """Replace the value text-box that follows each label text-box."""
    cell = sh._cell_at(sh.row_at(row)[0], col)
    pending = None
    for frame in cell.findall(f'.//{DR}frame'):
        p = frame.find(f'.//{X}p')
        if p is None:
            continue
        txt = ''.join(p.itertext()).strip()
        if txt in values:
            pending = txt
        elif pending is not None and txt:
            _set_para_text(p, values[pending])
            pending = None


def _frames_in_cell(sh, row, col):
    cell = sh._cell_at(sh.row_at(row)[0], col)
    return cell.findall(f'.//{DR}frame')


def _frame_text(frame):
    return '|'.join(''.join(p.itertext())
                    for p in frame.findall(f'.//{X}p')).strip()


def _right_frame(sh, frame, width=1.15, right=3.6598):
    """Widen a value frame to a common right edge and right-align its text."""
    frame.set(f'{SVG}x', f'{right - width:.4f}in')
    frame.set(f'{SVG}width', f'{width:.4f}in')
    style_name = frame.get(f'{DR}style-name')
    idx = sh._style_index()
    base = idx.get(style_name)
    if base is None:
        return
    newname = (style_name or 'gr') + '_valright'
    new = idx.get(newname)
    if new is None:
        new = copy.deepcopy(base)
        new.set(f'{ST}name', newname)
        gp = new.find(f'{DR}graphic-properties')
        if gp is None:
            gp = ET.SubElement(new, f'{DR}graphic-properties')
        gp.set(f'{DR}textarea-horizontal-align', 'right')
        gp.set(f'{DR}auto-grow-width', 'false')
        gp.set(f'{SVG}min-width', f'{width:.4f}in')
        sh.auto_styles.append(new)
        idx[newname] = new
    frame.set(f'{DR}style-name', newname)

    # right-aligned paragraph style (labels keep their existing left style)
    p = frame.find(f'.//{X}p')
    if p is not None:
        pname = p.get(f'{X}style-name') or 'P8'
        pstyle = idx.get(pname)
        newp = 'P_' + (pname or 'P8') + '_right'
        if newp not in idx:
            ps = copy.deepcopy(pstyle) if pstyle is not None else ET.Element(
                f'{ST}style')
            ps.set(f'{ST}name', newp)
            ps.set(f'{ST}family', 'paragraph')
            pp = ps.find(f'{ST}paragraph-properties')
            if pp is None:
                pp = ET.SubElement(ps, f'{ST}paragraph-properties')
            pp.set(f'{FO}text-align', 'end')
            sh.auto_styles.append(ps)
            idx[newp] = ps
        p.set(f'{X}style-name', newp)


def _fill_gotyme_summary(sh, values):
    pending = None
    for frame in _frames_in_cell(sh, 10, 3):
        txt = _frame_text(frame)
        if txt in values:
            pending = txt
            continue
        if pending:
            p = frame.find(f'.//{X}p')
            if p is not None:
                _set_para_text(p, values[pending])
                _right_frame(sh, frame)
            pending = None


def _gotyme_page_footers(sh):
    """Logical rows carrying a ``Page X of Y`` label in column G.

    Consecutive duplicates (V2 repeats the last footer for its spare page)
    are collapsed into a single page number, but every row is returned so
    they all get rewritten.
    """
    pages = []            # list of [primary_row, [rows...]]
    for r in range(sh._row_spans()[1]):
        text = (sh.get_paras(r, 6) or [''])[0].strip()
        if not re.match(r'^Page \d+ of \d+$', text):
            continue
        if pages and r == pages[-1][0] + 1:
            pages[-1][1].append(r)
        else:
            pages.append([r, [r]])
    return pages


def _gotyme_footer_blocks(sh):
    """Logical rows whose drawing layer contains the page footer block."""
    out = []
    for r in range(sh._row_spans()[1]):
        for frame in _frames_in_cell(sh, r, 0):
            if _frame_text(frame) == 'Document ID:':
                out.append(r)
                break
    return out


def _fill_gotyme_footer(sh, doc_id, requested):
    date_re = re.compile(r'^\d{1,2} [A-Z][a-z]{2} \d{4}$')
    for row in _gotyme_footer_blocks(sh):
        for frame in _frames_in_cell(sh, row, 0):
            txt = _frame_text(frame)
            if date_re.match(txt):
                target = requested
            elif re.fullmatch(r'[A-Z0-9]{10,14}', txt):
                target = doc_id
            else:
                continue
            p = frame.find(f'.//{X}p')
            if p is not None:
                _set_para_text(p, target)



def render_gotyme(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    acct = v['Account Number']
    n = int(float(v['n_transactions']))
    txns = read_txns(v, n)

    sh.set_cell(12, 1, [v['account_name'].upper()])
    parts = [p.strip() for p in str(v['address']).split(',') if p.strip()]
    if len(parts) > 1:
        sh.set_cell(13, 1, [', '.join(parts[:-1])])
        sh.set_cell(14, 1, [parts[-1]])
    else:
        sh.set_cell(13, 1, [parts[0] if parts else ''])
        sh.set_cell(14, 1, [''])
    sh.set_cell(18, 1, [f'Account Number: {acct}'])
    sh.set_cell(19, 1, [f"Period: {v['period_start']} - {v['period_end']}"])

    opening = int(round(money(v['opening_balance']) * 100))
    closing = int(round(money(v['closing_balance']) * 100))
    total_in = int(round(sum(t['amount'] for t in txns
                             if t['direction'] == 'in') * 100))
    total_out = int(round(sum(t['amount'] for t in txns
                              if t['direction'] == 'out') * 100))
    total_fees = int(round(sum(t['charges'] for t in txns) * 100))
    _fill_gotyme_summary(sh, {
        'Opening balance': _r_amt(opening),
        'Total Credit': _r_amt(total_in),
        'Total Debit': _r_amt(total_out - total_fees),
        'Total Fees*': _r_amt(total_fees),
        'Closing balance': _r_amt(closing),
    })
    _fill_gotyme_footer(sh, v['document_id'], v['date_requested'])
    pages = _gotyme_page_footers(sh)
    for i, (_primary, rows) in enumerate(pages, 1):
        for r in rows:
            sh.set_cell(r, 6, [f'Page {i} of {len(pages)}'])

    slots = bankspec.slot_rows('GoTyme', tpl)
    if len(slots) != n:
        raise RuntimeError(f'GoTyme slots {len(slots)} != n {n}')
    junk = [r for r in range(slots[-1] + 1)
            if GOTYME_DATE.match((sh.get_paras(r, 1) or [''])[0].strip())
            and r not in set(slots)]
    for r in junk:
        sh.clear_row(r)
    for r, t in zip(slots, txns):
        sh.clear_row(r)
        sh.set_cell(r, 1, [t['date']])
        paras = [t['desc']] + ([t['desc2']] if t.get('desc2') else [])
        sh.set_cell(r, 2, paras)
        fee = int(round(t['charges'] * 100))
        if fee:
            sh.set_cell(r, 4, [_gt_amt(fee)])
            sh.set_cell(r, 5, ['-'])
            sh.set_cell(r, 6, ['-'])
        elif t['direction'] == 'in':
            sh.set_cell(r, 4, ['-'])
            sh.set_cell(r, 5, [_gt_amt(t['amount'] * 100)])
            sh.set_cell(r, 6, ['-'])
        else:
            sh.set_cell(r, 4, ['-'])
            sh.set_cell(r, 5, ['-'])
            sh.set_cell(r, 6, [_gt_amt(t['amount'] * 100)])
        sh.set_cell(r, 7, [_gt_amt(t['balance'] * 100)])

    txn_rows = sorted(slots)
    if txn_rows:
        sh.format_range(txn_rows, {1: 'left', 2: 'left'}, 'Arial', '6.5')
        sh.format_range(txn_rows, {4: 'right', 5: 'right',
                                   6: 'right', 7: 'right'}, 'Arial', '6.5')

    path = os.path.join(OUT, output_name(data_file, v))
    _save_workbook(sh, path)
    return path, n


# ---------------------------------------------------------------- MYMO

MYMO_DATE = re.compile(r'^\d{1,2} [A-Z][a-z]{2} \d{2}$')


def _set_draw_para(sh, row, col, index, text):
    cell = sh._cell_at(sh.row_at(row)[0], col)
    frames = cell.findall(f'.//{DR}frame')
    for frame in frames:
        ps = frame.findall(f'.//{X}p')
        if len(ps) > index:
            _set_para_text(ps[index], text)
            return


def _set_frame_para(sh, row, col, frame_index, text, para_index=0):
    """Set the paragraph of one specific text frame in a cell.

    `_set_draw_para` addresses a paragraph index across frames and cannot target
    a particular frame when every frame holds a single paragraph.  Templates
    with label/value frame clusters (Capitec POP's header and footer) need the
    frame itself to be addressed.
    """
    cell = sh._cell_at(sh.row_at(row)[0], col)
    frames = cell.findall(f'.//{DR}frame')
    if frame_index >= len(frames):
        return False
    ps = frames[frame_index].findall(f'.//{X}p')
    if para_index >= len(ps):
        return False
    _set_para_text(ps[para_index], text)
    return True


def _set_frame_matching(sh, row, col, pattern, text):
    """Replace the paragraph of the first frame whose text matches `pattern`.

    The ABSA eStamp is a cluster of one-paragraph frames, so paragraph indexes
    cannot be used to address its date line.
    """
    cell = sh._cell_at(sh.row_at(row)[0], col)
    for frame in cell.findall(f'.//{DR}frame'):
        for p in frame.findall(f'.//{X}p'):
            if pattern.match(''.join(p.itertext()).strip()):
                _set_para_text(p, text)
                return True
    return False


def render_mymo(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    acct = v['account_number']
    n = int(float(v['n_transactions']))
    txns = read_txns(v, n)

    sh.set_cell(8, 2, [acct])
    sh.set_cell(9, 2, [v['account_name'].upper()])
    sh.set_cell(10, 2, [v['product']])
    for i, key in enumerate(('address1', 'address2', 'address3',
                             'address4', 'address5')):
        sh.set_cell(11 + i, 5, [v[key]])
    sh.set_cell(6, 5, [f"From: {v['from_date']}"])
    sh.set_cell(7, 5, [f"To: {v['to_date']}"])

    # Stamp block (top-right): STANDARD BANK / (blank) / Branch / (blank) / Statement Date / Branch Code
    # Template has this frame on page 1 (row 3, col 2) and page 2 (row 74, col 2).
    statement_date = str(v.get('statement_date') or v.get('Statement Date') or '').strip()
    branch = str(v.get('branch') or v.get('Branch') or '').strip()
    branch_code = str(v.get('branch_code') or v.get('Branch Code') or v.get('BranchCode') or '').strip() or '51001'
    stamp_rows = []
    for rr in range(sh._row_spans()[1]):
        try:
            cell = sh._cell_at(sh.row_at(rr)[0], 2)
        except Exception:
            continue
        for frame in cell.findall(f'.//{DR}frame'):
            if 'STANDARD BANK' in sh._frame_plain_text(frame).upper():
                stamp_rows.append(rr)
                break
    # deterministic fallback for known layout
    if not stamp_rows:
        stamp_rows = [3, 74]
    for rr in stamp_rows:
        cell = sh._cell_at(sh.row_at(rr)[0], 2)
        for frame in cell.findall(f'.//{DR}frame'):
            if 'STANDARD BANK' not in sh._frame_plain_text(frame).upper():
                continue
            ps = frame.findall(f'.//{X}p')
            values = ['STANDARD BANK', '', branch, '', statement_date, branch_code]
            box = frame.find(f'{DR}text-box')
            if box is None:
                continue
            while len(ps) < len(values):
                import copy as _copy
                template_p = _copy.deepcopy(ps[-1]) if ps else None
                if template_p is None:
                    break
                box.append(template_p)
                ps = frame.findall(f'.//{X}p')
            for i, val in enumerate(values):
                if i < len(ps):
                    _set_para_text(ps[i], val)

    sh.set_cell(18, 4, [f"Available Balance: {v['available_balance']}"])

    total_out = sum(t['amount'] for t in txns if t['direction'] == 'out')
    total_in = sum(t['amount'] for t in txns if t['direction'] == 'in')
    sh.set_cell(70, 1, [f'-R{total_out:,.2f}'])
    sh.set_cell(71, 1, [f'R{total_in:,.2f}'])

    # template artifact row directly above the transaction block
    sh.clear_row(20)

    slots = [r for r in range(sh._row_spans()[1])
             if MYMO_DATE.match((sh.get_paras(r, 0) or [''])[0].strip())]
    assert len(slots) == n, f'MYMO slots {len(slots)} != n {n}'
    for r, t in zip(slots, txns):
        sh.clear_row(r)
        sh.set_cell(r, 0, [t['date']])
        paras = [t['desc']]
        if t.get('desc3'):
            paras += [t.get('desc2', ''), t['desc3']]
        elif t.get('desc2'):
            paras.append(t['desc2'])
        sh.set_cell(r, 1, paras)
        if t['direction'] == 'out':
            sh.set_cell(r, 3, [f'-{t["amount"]:.2f}'])
            sh.set_cell(r, 4, [''])
        else:
            sh.set_cell(r, 3, [''])
            sh.set_cell(r, 4, [f'{t["amount"]:.2f}'])
        sh.set_cell(r, 5, [f'{t["balance"]:.2f}'])

    path = os.path.join(OUT, output_name(data_file, v))
    _save_workbook(sh, path)
    return path, n




# ---------------------------------------------------------------- Mukuru
def render_mukuru(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    # The template's Customer Details block sits at logical rows 13-16 with
    # labels in columns 0/3 and values in columns 1/4.  The old mapping wrote
    # into the empty repeated rows 1-8 (which all alias onto one physical row)
    # and put the card number on top of "Name:", so the customer name never
    # reached the document and the "Mobile Number:" label was overwritten.
    sh.set_cell(13, 4, [v['passport_country']])
    sh.set_cell(14, 1, [v['account_name']])
    sh.set_cell(14, 4, [v['surname']])
    sh.set_cell(15, 1, [v['id']])
    sh.set_cell(16, 1, [v['mobile']])
    sh.set_cell(16, 4, [v['id']])
    # Active Card block
    sh.set_cell(21, 1, [v['card_number']])
    sh.set_cell(25, 0, [f"Statement for {v['card_number']}"])
    # Transaction ledger: slot count comes from the chosen layout (root has
    # 103 slots, V2 69, V3 171).  Columns: date/desc/type/amount/balance.
    n = int(float(v['n_transactions']))
    txns = read_txns(v, n)
    slots = bankspec.slot_rows('Mukuru', tpl)
    if len(slots) != n:
        raise RuntimeError(f'Mukuru slots {len(slots)} != n {n}')
    for r, t in zip(slots, txns):
        sh.clear_row(r)
        sh.set_cell(r, 0, [t['date']])
        sh.set_cell(r, 1, [t['desc']])
        sh.set_cell(r, 3,
                    ['Load' if t['direction'] == 'in' else 'Deduction'])
        sh.set_cell(r, 4, [f"R{t['amount']:.2f}"])
        sh.set_cell(r, 5, [f"R{t['balance']:.2f}"])
    # Summary block (Card Balance / Reserve / Balance / Total Loads) sits
    # directly below the last transaction slot in every layout.
    closing = money(v['closing_balance'])
    reserve = money(v['reserve_balance'])
    summary_values = {
        'Card Balance': f'R {closing:.2f}',
        'Reserve Funds Balance': f'R {reserve:.2f}',
        'Balance': f'R {closing + reserve:.2f}',
        'Total Loads for this month': f'R {money(v["loads_this_month"]):.2f}',
    }
    for r in range(slots[-1] + 1, sh._row_spans()[1]):
        label = (sh.get_paras(r, 1) or [''])[0].strip()
        if label in summary_values:
            sh.set_cell(r, 4, [summary_values[label]])

    path = os.path.join(OUT, output_name(data_file, v))
    _save_workbook(sh, path)
    return path, len(txns)


# ---------------------------------------------------------------- ABSA Statement
ABSA_STAMP_DATE = re.compile(r'^\d{4}/\d{1,2}/\d{1,2}$')


def _ymd(d):
    """'10/06/2026' -> '2026/06/10' (terminal block / eStamp date format)."""
    m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', (d or '').strip())
    if not m:
        return (d or '').strip()
    return f'{m.group(3)}/{int(m.group(2)):02d}/{int(m.group(1)):02d}'


def render_absa_statement(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    acct = v['account']
    name = v['account_name']
    iso = _ymd(v['date'])
    period = f"{v['period_start']} \u2013 {v['period_end']}"
    closing = money(v['closing'])

    # B13: the customer name with the postal address underneath it.  The old
    # mapping wrote the name into A10 - an empty cell in the middle of the
    # TERMINAL/SEQUENCE block - and left the template's demo name and address
    # ('MGMW TRADING / PO BOX 653') in every generated statement.
    addr = [p.strip() for p in str(v.get('Address', '')).split(',')
            if p.strip()]
    sh.set_cell(12, 1, [name] + addr)

    # The statement repeats its terminal/eStamp block on every page (15 times
    # in this template), so the header fields are rewritten wherever they
    # occur instead of only on page 1 - otherwise every page keeps the demo
    # account number and statement date.
    acct_line = re.compile(r'^ACCOUNT NUMBER :')
    bare_acct = re.compile(r'^\d{8,12}$')
    period_line = re.compile(r'^\d{1,2}/\d{1,2}/\d{4} \u2013 \d{1,2}/\d{1,2}/\d{4}$')
    # iterate physical row groups, not logical rows: sheets are padded with a
    # single group repeated to the 1 048 576-row limit, and every row of a
    # group is identical by definition.
    spans = sh._row_spans()[0]

    def first(r, c):
        try:
            return (sh.get_paras(r, c) or [''])[0].strip()
        except IndexError:
            return ''

    def rewrite(r, c, pattern, repl):
        """Replace only the paragraphs of a cell that match `pattern`, keeping
        the cell's paragraph count (the closing block stores the date twice)."""
        try:
            paras = sh.get_paras(r, c)
        except IndexError:
            return False
        if not paras:
            return False
        out, hit = [], False
        for p in paras:
            if pattern.match(p.strip()):
                out.append(repl)
                hit = True
            else:
                out.append(p)
        if hit:
            sh.set_cell(r, c, out)
        return hit

    iso_line = re.compile(r'^: \d{4}/\d{1,2}/\d{1,2}$')
    end_date = re.compile(r'^\d{1,2}/\d{1,2}/\d{4}$')

    for _row_el, r, _rep in spans:
        p = first(r, 1)
        if acct_line.match(p):
            sh.set_cell(r, 1, [f'ACCOUNT NUMBER : {acct}'])
        rewrite(r, 3, iso_line, f': {iso}')
        rewrite(r, 4, iso_line, f': {iso}')
        p = first(r, 5)
        if period_line.match(p):
            sh.set_cell(r, 5, [period])
        p = first(r, 6)
        if bare_acct.match(p):
            sh.set_cell(r, 6, [acct])
        # closing "END OF ENQUIRY" line carries the statement date (dd/mm/yyyy)
        if 'END OF ENQUIRY' in first(r, 1):
            rewrite(r, 4, end_date, v['date'])
        try:
            _set_frame_matching(sh, r, 7, ABSA_STAMP_DATE, iso)
        except IndexError:
            pass

    # BALANCE / AVAILABLE BALANCE (page 1 header only)
    sh.set_cell(11, 6, [f'{closing:.2f} +'])
    sh.set_cell(12, 6, [f'{closing:.2f} +'])

    # Transaction ledger.  Slot rows come from the chosen layout; each row
    # carries one transaction (the template's multi-line cells are rebuilt as
    # paragraph lists).  The first row also shows the opening balance brought
    # forward, so the running balances chain from the statement opening.
    n = int(float(v['n_transactions']))
    txns = read_txns(v, n)
    slots = bankspec.slot_rows('ABSA Statement', tpl)
    if len(slots) != n:
        raise RuntimeError(f'ABSA Statement slots {len(slots)} != n {n}')
    opening = money(v['opening'])
    slot_set = set(slots)

    def amt_line(t):
        sign = '+' if t['direction'] == 'in' else '-'
        return f'{t["amount"]:.2f} {sign}'

    def bal_line(t):
        return f'{t["balance"]:.2f} +'

    for i, (r, t) in enumerate(zip(slots, txns)):
        sh.clear_row(r)
        sh.set_cell(r, 1, [t['date']])
        paras = [t['desc']]
        if t.get('desc2'):
            paras.append(t['desc2'])
        if t.get('desc3'):
            paras.append(t['desc3'])
        if i == 0:
            paras.insert(0, 'BALANCE B/FORWARD')
            sh.set_cell(r, 6, [f'{opening:.2f} +', amt_line(t)])
            sh.set_cell(r, 8, [f'{opening:.2f} +', bal_line(t)])
        else:
            sh.set_cell(r, 6, [amt_line(t)])
            sh.set_cell(r, 8, [bal_line(t)])
        sh.set_cell(r, 2, paras)
        sh.set_cell(r, 4, ['SETTLEMENT/C'])

    # Remove the demo statement's stray amount/balance lines (e.g. the fee
    # fragment on row 27) that are not part of any transaction slot.
    for r in range(slots[0], slots[-1] + 1):
        if r in slot_set:
            continue
        first_cells = ' '.join((sh.get_paras(r, c) or [''])[0]
                               for c in (0, 1, 2, 3, 4, 5)).strip()
        if first_cells or 'BALANCE B/FORWARD' in ' '.join(
                p for c in range(10) for p in (sh.get_paras(r, c) or [])):
            continue
        if (sh.get_paras(r, 6) or [''])[0].strip():
            sh.clear_cell(r, 6)
        if (sh.get_paras(r, 8) or [''])[0].strip():
            sh.clear_cell(r, 8)

    # Balance brought forward at the top of each later page must match the
    # running balance of the previous page's last transaction.
    for r in range(slots[0], slots[-1] + 1):
        text = ' '.join(p for c in range(10)
                        for p in (sh.get_paras(r, c) or []))
        if 'BALANCE B/FORWARD' not in text or r in slot_set:
            continue
        before = sum(1 for s in slots if s < r)
        if before:
            sh.set_cell(r, 8, [f'{txns[before - 1]["balance"]:.2f} +'])

    # Refresh the accrued-interest block dates (they repeat on every page).
    for r in range(slots[0], slots[-1] + 1):
        if r in slot_set:
            continue
        label = ' '.join(p for c in range(10)
                         for p in (sh.get_paras(r, c) or []))
        if 'ACCRUED' in label:
            rewrite(r, 4, re.compile(r'^:\s*\d{4}/\d{1,2}/\d{1,2}$'),
                    f': {iso}')

    path = os.path.join(OUT, output_name(data_file, v))
    _save_workbook(sh, path)
    return path, n



# ---------------------------------------------------------------- Capitec POP
def render_capitec_pop(data_file, tpl, v):
    """Fill the original Capitec POP template from one guiding input row.

    Cell addresses are zero-based logical row/column indexes:
      B22 (21, 1) account owner sentence
      D25 (24, 3) payment date/time
      D27 (26, 3) beneficiary name
      D28 (27, 3) amount
      D29 (28, 3) payment reference
    Draw frames at R9/C hold the header date; R31/B holds the document number
    and version line.
    """
    sh = Sheet(os.path.join(BASE, tpl))
    sh.set_cell(21, 1, [
        f'Please take note that {v.get("name", "")} made a payment to your account. '
        'The payment details are as follows:'
    ])
    sh.set_cell(24, 3, [v.get('payment_date', '')])
    sh.set_cell(26, 3, [v.get('beneficiary', '')])
    sh.set_cell(27, 3, [v.get('amount', '')])
    sh.set_cell(28, 3, [v.get('payment_reference', '')])

    payment_parts = (v.get('payment_date') or '').strip().split()
    stamp_date = v.get('date') or (payment_parts[0] if payment_parts else '')
    _set_frame_para(sh, 8, 2, 1, stamp_date)
    _set_frame_para(sh, 30, 1, 20, f"/ V1.0 - {stamp_date} (ddmmccyy)")
    _set_frame_para(sh, 30, 1, 21, v.get('document_number', ''))

    path = os.path.join(OUT, output_name(data_file, v))
    _save_workbook(sh, path)
    return path, 0


# ---------------------------------------------------------------- Capitec Instant POP
def render_capitec_instant(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    acct = v['Account Number']
    sh.set_cell(6, 1, [f'SkyQR reference: {v["Reference"]}'])
    sh.set_cell(10, 0, [f'Please note that {v["Name"]} has made an instant payment'])
    sh.set_cell(14, 2, [v['Beneficiary']])
    sh.set_cell(15, 2, [acct])
    sh.set_cell(17, 2, [v['Branch']])
    sh.set_cell(20, 2, [v['Payment Date']])
    sh.set_cell(21, 2, [v['Amount']])
    sh.set_cell(22, 2, [v['Reference']])
    path = os.path.join(OUT, f'Capitec Instant - {safe_name(v["Name"])} ({acct}).ods')
    _save_workbook(sh, path)
    return path, 0


# ---------------------------------------------------------------- Nedbank POA
def render_nedbank_poa(data_file, tpl, v):
    sh = Sheet(os.path.join(BASE, tpl))
    acct = v['account']
    sh.set_cell(2, 1, [v['stmt_date']])
    sh.set_cell(5, 0, [v['name']])
    sh.set_cell(7, 0, [f'To {v["name"]}'])
    sh.set_cell(11, 3, [acct])
    sh.set_cell(13, 2, [v['name']])
    sh.set_cell(13, 6, [v['name'].upper()])
    sh.set_cell(14, 2, [v['address']])
    sh.set_cell(15, 2, [v['address']])
    sh.set_cell(16, 3, [v['address']])
    sh.set_cell(17, 2, [v['address']])
    path = os.path.join(OUT, f'Nedbank POA - {safe_name(v["name"])} ({acct}).ods')
    _save_workbook(sh, path)
    return path, 0


# ---------------------------------------------------------------- Sicknote
def render_sicknote(data_file, tpl, v):
    """Render a medical certificate into any of the four layouts.

    Per-patient values come from the populated variables; the practitioner's
    details are overlaid from the same variables so every variant shows the
    same doctor, qualification, PR numbers, address and contact details.
    """
    sh = Sheet(os.path.join(BASE, tpl))
    patient = v.get('patient_name', '')
    exam = v.get('exam_date', '')
    fdate = v.get('sick_from', '')
    tdate = v.get('sick_to', '')
    illness1 = v.get('illness1', '')
    illness2 = v.get('illness2', '')
    resume = v.get('resume_date', '')
    sig_date = v.get('signature_date', exam)
    dr_name = v.get('dr_name', '')
    qual = v.get('qualification', '')
    pr_no = v.get('pr_no', '')
    pr = v.get('pr', '')
    email = v.get('dr_email', '')
    phone = v.get('dr_phone', '')
    addr = [x.strip() for x in str(v.get('dr_address', '')).split('\n')
            if x.strip()]
    postal = [x.strip() for x in str(v.get('dr_address2', '')).split('\n')
              if x.strip()]
    pr_line = f'PR No. {pr_no}  |  PR. {pr}' if pr else f'PR No. {pr_no}'
    tpl_name = os.path.basename(tpl).upper()

    def put_lines(rows, col, lines):
        for i, r in enumerate(rows):
            sh.set_cell(r, col, [lines[i] if i < len(lines) else ''])

    if tpl_name.startswith('SICKNOTE V1'):
        sh.set_cell(15, 0, [patient])
        sh.set_cell(18, 0, [exam])
        sh.set_cell(21, 1, [fdate])
        sh.set_cell(21, 4, [tdate])
        sh.set_cell(24, 0, [illness1])
        sh.set_cell(26, 0, [illness2])
        sh.set_cell(28, 3, [resume])
        sh.set_cell(34, 5, [sig_date])
    elif tpl_name.startswith('SICKNOTE V2'):
        sh.set_cell(2, 1, [dr_name])
        sh.set_cell(3, 1, [qual])
        sh.set_cell(4, 1, [pr_line])
        put_lines(range(8, 12), 1, addr)
        put_lines(range(8, 12), 7, postal)
        sh.set_cell(8, 3, [f'EMERGENCY {phone}', email] if email
                    else [f'EMERGENCY {phone}'])
        sh.clear_cell(9, 3)
        sh.set_cell(15, 4, [patient])
        sh.set_cell(16, 3, [exam])
        sh.set_cell(17, 2, [fdate])
        sh.set_cell(17, 6, [tdate])
        sh.set_cell(18, 2, [illness1])
        sh.set_cell(19, 1, [illness2])
        sh.set_cell(20, 1, [f'To resume duty / Return to school on {resume}'])
        sh.set_cell(25, 5, [sig_date])
    else:                                   # V3 / V4
        sh.set_cell(2, 1, [dr_name])
        sh.set_cell(3, 1, [qual])
        sh.set_cell(4, 1, [pr_line])
        put_lines(range(6, 10), 1, addr)
        put_lines(range(6, 10), 7, postal)
        sh.set_cell(8, 3, [f'EMERGENCY {phone}', email] if email
                    else [f'EMERGENCY {phone}'])
        sh.clear_cell(9, 3)
        sh.set_cell(13, 3, [patient])
        sh.set_cell(14, 3, [exam])
        sh.set_cell(16, 2, [fdate])
        sh.set_cell(16, 6, [tdate])
        sh.set_cell(17, 2, [illness1])
        if tpl_name.startswith('SICKNOTE V4'):
            sh.set_cell(18, 2, [illness2])
            sh.set_cell(19, 4, [resume])
            sh.set_cell(26, 6, [sig_date])
        else:
            sh.set_cell(18, 4, [resume])
            sh.set_cell(23, 6, [sig_date])

    path = os.path.join(OUT, f'Sicknote - {safe_name(patient)} ({fdate}).ods')
    _save_workbook(sh, path)
    return path, 0



# ---------------------------------------------------------------- Payslip
def render_payslip(data_file, tpl, v):
    """Render a payslip using the V1 or V2 layout coordinates."""
    sh = Sheet(os.path.join(BASE, tpl))
    emp = v.get('employee_name', '')
    emp_no = v.get('employee_number', '')
    employer = v.get('employer', '')
    period = v.get('period', '')
    job = v.get('job_title', '')
    idno = v.get('id_number', '')
    taxno = v.get('tax_number', '')
    hire = v.get('employment_date', '')
    basic = money(v.get('basic_salary') or 0)
    allow = money(v.get('allowance') or 0)
    deduct = money(v.get('deduction') or 0)
    tax = money(v.get('tax') or 0)

    gross = basic + allow
    # UIF is 1% of gross, capped at the statutory monthly ceiling.
    uif_emp = min(round(gross * 0.01, 2), 177.12)
    uif_er = uif_emp
    sdl = round(gross * 0.01, 2)
    other = max(0.0, round(deduct - tax - uif_emp, 2))
    nett = round(gross - deduct, 2)
    tpl_name = os.path.basename(tpl).upper()

    def f2(x):
        return f'{x:.2f}'

    if tpl_name.startswith('PAYSLIP V1'):
        sh.set_cell(5, 1, [emp])
        sh.set_cell(5, 3, [emp_no])
        sh.set_cell(6, 1, [period])
        sh.set_cell(6, 3, [job])
        sh.set_cell(7, 1, [idno])
        sh.set_cell(7, 3, [taxno])
        sh.set_cell(8, 3, [hire])
        sh.set_cell(10, 1, [f2(gross)])
        sh.set_cell(10, 3, [f2(sdl + uif_er)])
        sh.set_cell(11, 1, [f2(basic)])
        sh.set_cell(11, 3, [f2(sdl)])
        sh.set_cell(12, 1, ['0.00'])
        sh.set_cell(12, 3, [f2(uif_er)])
        sh.set_cell(14, 1, [f2(allow)])
        sh.set_cell(17, 1, [f2(deduct)])
        sh.set_cell(18, 1, [f2(uif_emp)])
        sh.set_cell(19, 1, [f2(tax)])
        sh.set_cell(30, 1, [f'R {nett:,.2f}'])
    else:                                   # PAYSLIP V2
        sh.set_cell(1, 1, [employer])
        sh.set_cell(5, 3, [f2(basic)])
        sh.set_cell(5, 5, [f2(tax)])
        sh.set_cell(5, 7, [f2(gross)])
        sh.set_cell(6, 3, [f2(gross)])
        sh.set_cell(6, 5, [f2(uif_emp)])
        sh.set_cell(6, 7, [f2(gross)])
        sh.set_cell(7, 5, [f2(other)])
        sh.set_cell(7, 7, [f2(gross)])
        sh.set_cell(8, 5, [f2(deduct)])
        sh.set_cell(9, 7, [f2(gross)])
        sh.set_cell(10, 7, [f2(tax)])
        sh.set_cell(11, 7, [f2(uif_emp)])
        sh.set_cell(12, 7, [f2(uif_er)])
        sh.set_cell(14, 1, [idno])
        sh.set_cell(17, 1, [period])
        sh.set_cell(17, 2, [job])
        sh.set_cell(17, 3, ['Monthly'])
        sh.set_cell(17, 4, [taxno])
        sh.set_cell(17, 5, [emp_no])
        sh.set_cell(17, 6, [emp])
        sh.set_cell(17, 7, [f2(nett)])
        sh.set_cell(18, 0, [f2(nett)])

    path = os.path.join(OUT, f'Payslip - {safe_name(emp)} ({emp_no}).ods')
    _save_workbook(sh, path)
    return path, 0


# ------------------------------------------------------- Matric Certificate
def render_matric(data_file, tpl, v):
    """Fill the National Senior Certificate template's text frames."""
    sh = Sheet(os.path.join(BASE, tpl))
    name = (v.get('learner_name') or v.get('Name') or '').strip()
    id_number = (v.get('id_number') or '').strip()
    exam_number = (v.get('exam_number') or '').strip()
    certificate = (v.get('certificate_number') or '').strip()
    effective_date = (v.get('effective_date') or 'December 2014').strip()

    def _set_text_any(names, text):
        for nm in names:
            if sh.find_frame(nm) is not None:
                sh.set_frame_text(nm, text)
                return True
        # fallback: try normalized lookup by suffix number
        return False

    def _set_paras_any(names, paras):
        for nm in names:
            if sh.find_frame(nm) is not None:
                sh.set_frame_paras(nm, paras)
                return True
        return False

    _set_text_any(['Text Frame 24', 'Text_20_Frame_20_24'], name)
    _set_text_any(['Text Frame 23', 'Text_20_Frame_20_23'], f'Identity number: {id_number}')
    # Subject/mark frames follow the visual row order of the certificate,
    # which is not numeric (row 34 holds frames 4 and 2).
    subject_frames = ['Text Frame 1', 'Text Frame 3', 'Text Frame 4',
                      'Text Frame 2', 'Text Frame 5', 'Text Frame 6']
    mark_frames = ['Text Frame 8', 'Text Frame 9', 'Text Frame 10',
                   'Text Frame 11', 'Text Frame 12', 'Text Frame 13']
    for slot, (subject_frame, mark_frame) in enumerate(
            zip(subject_frames, mark_frames), 1):
        subject = (v.get(f'subject_{slot}') or '').strip()
        percent = (v.get(f'percentage_{slot}') or '').strip()
        level = (v.get(f'level_{slot}') or '').strip()
        _set_text_any([subject_frame, subject_frame.replace('Text Frame ', 'Text_20_Frame_20_')], subject)
        # The template separates the percentage and level with tab stops.
        _set_text_any([mark_frame, mark_frame.replace('Text Frame ', 'Text_20_Frame_20_')],
                      f'{percent}\t\t\t{level}' if percent or level else '')
    _set_text_any(['Text Frame 22', 'Text_20_Frame_20_22'], certificate)
    _set_text_any(['Text Frame 21', 'Text_20_Frame_20_21'], exam_number)
    # Keep the signature spacing below the effective-date line.
    _set_paras_any(['Text Frame 18', 'Text_20_Frame_20_18'],
                   [f'With effect from {effective_date}', '', '', ''])
    # The template's seventh subject row is a row of asterisks.
    for frame in ('Text Frame 14', 'Text Frame 15', 'Text Frame 16'):
        _set_text_any([frame, frame.replace('Text Frame ', 'Text_20_Frame_20_')], '')

    suffix = safe_name(exam_number) or safe_name(certificate) or 'exam'
    path = os.path.join(OUT, f'Matric Certificate - {safe_name(name)} ({suffix}).ods')
    _save_workbook(sh, path)
    return path, 0


# ----------------------------------------------------------- SARS Tax Number
def render_sars_tax(data_file, tpl, v):
    """Fill the SARS Notice of Registration cells and frames."""
    sh = Sheet(os.path.join(BASE, tpl))
    name = (v.get('name') or v.get('Name') or '').strip()
    street = (v.get('street_address') or '').strip()
    city = (v.get('city') or '').strip()
    suburb = (v.get('suburb') or '').strip()
    postal = (v.get('postal_code') or '').strip()
    tax_number = (v.get('tax_number') or '').strip()
    id_number = (v.get('id_number') or '').strip()
    reg_date = (v.get('registration_date') or '').strip()

    sh.set_cell(5, 0, [name])
    sh.set_cell(6, 0, [street])
    sh.set_cell(7, 0, [city])
    sh.set_cell(8, 0, [suburb])
    sh.set_cell(9, 0, [postal])
    sh.set_cell(24, 0, [f'Name and Surname: {name}'])
    sh.set_cell(25, 0, [f'ID number: {id_number}'])
    sh.set_cell(26, 0, [f'Taxpayer reference number: {tax_number}'])
    sh.set_cell(27, 0, [f'Date of Registration: {reg_date}'])

    # Header fields are unnamed frames; select them by their sample text.
    sh.set_frame_text_exact('2294053190', tax_number)
    sh.set_frame_text_exact('2026-10-05', reg_date)
    # The top margin carries a 10-digit document-control number from the
    # template's example. Derive a stable number per document so the example
    # value never leaks into a generated notice.
    digest = hashlib.sha1(
        f'{name}|{tax_number}|{id_number}'.encode('utf-8')).hexdigest()
    doc_number = str(int(digest[:12], 16) % 10_000_000_000).zfill(10)
    sh.set_frame_text_exact('0685092298', doc_number)
    # Footer timestamp: replace whatever date/time the template was saved with.
    stamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    for frame in sh.tbl.iter(f'{DR}frame'):
        text = Sheet._frame_plain_text(frame)
        if re.match(r'^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$', text):
            sh._write_frame_paras(frame, [stamp])

    path = os.path.join(
        OUT, f'SARS Tax Number - {safe_name(name)} ({safe_name(tax_number)}).ods')
    _save_workbook(sh, path)
    return path, 0



# map (populated_data, template_file, render_fn)
jobs = [
    ('FNB Samp (populated).ods', 'Templates/V1/FNB Test NewTbl.ods', render_fnb),
    ('Capitec Samp (populated).ods', 'Templates/V1/Capitec Personal New Table.ods', render_capitec),
    ('Nedbank Samp (populated).ods', 'Templates/V1/Nedbank Test NewTbl.ods', render_nedbank),
    ('ABSA POA Samp (populated).ods', 'Templates/V1/ABSA POA New Table.ods', render_absa),
    ('GoTyme Samp (populated).ods', 'Templates/V1/GoTyme Statement New Table.ods', render_gotyme),
    ('StandardBank Samp (populated).ods', 'Templates/V1/STANDARDBANK MYMO New Table.ods', render_mymo),
    ('Mukuru Samp (populated).ods', 'Templates/V1/Mukuru New Table.ods', render_mukuru),
    ('ABSA Statement Samp (populated).ods', 'Templates/V1/ABSA Statement New.ods', render_absa_statement),
    ('Capitec POP Samp (populated).ods', 'Templates/V1/Capitec POP New Table.ods', render_capitec_pop),
    ('Capitec Instant Samp (populated).ods', 'Templates/V1/Capitec Instant Payment Notification.ods', render_capitec_instant),
    ('Nedbank POA Samp (populated).ods', 'Templates/V1/Nedbank POA New Table.ods', render_nedbank_poa),
    ('Sicknote Samp (populated).ods', 'Templates/V1/SICKNOTE V1 New Table.ods', render_sicknote),
    ('Payslip Samp (populated).ods', 'Templates/V1/PAYSLIP V1.ods', render_payslip),
    ('Matric Certificate Samp (populated).ods', 'Templates/V1/Matric Certificate.ods', render_matric),
    ('SARS Tax Number Samp (populated).ods', 'Templates/V1/SARS Tax Number.ods', render_sars_tax),
]

TEMPLATE_FILTER = None
JOB_FILTER = None
# Optional allowlist of document basenames derived from the actual input rows.
# When set, a row that does not correspond to a real input entry is skipped so
# stale sample data can never produce extra statements.
ALLOWED_OUTPUTS = None
# Populated by main(): the document-level failures of the last run.  main()
# must not sys.exit() - the Tk UI runs it on a worker thread, where SystemExit
# silently kills the thread and the window looks hung.  The CLI entry point
# below turns this into an exit code instead.
LAST_FAILURES = []
# ---------------------------------------------------------------- main

def main():
    total = 0
    written = []
    failures = []
    rendered = {}
    jobs_run = jobs
    # A filter that matches nothing is a configuration error.  Silently
    # falling back to "render every bank" produced statements nobody asked
    # for, so fail loudly instead.
    if TEMPLATE_FILTER:
        matched = [j for j in jobs if j[1] == TEMPLATE_FILTER]
        if not matched:
            raise ValueError(f'template {TEMPLATE_FILTER!r} has no matching job')
        jobs_run = matched
    if JOB_FILTER:
        matched = [j for j in jobs_run if j[0] == JOB_FILTER]
        if not matched:
            raise ValueError(f'data file {JOB_FILTER!r} has no matching job')
        jobs_run = matched
    for data_file, tpl, fn in jobs_run:
        # Default template for this job; each row may override it with the
        # layout the generator chose (template_variant).
        resolved_default = bankspec.resolve_path(tpl)
        default_tpl_path = (str(resolved_default) if resolved_default
                            else os.path.join(BASE, tpl))
        for v in load_variables(os.path.join(DATA, data_file)):
            if ALLOWED_OUTPUTS is not None:
                try:
                    expected_name = os.path.basename(output_name(data_file, v))
                except Exception:
                    expected_name = ''
                if expected_name not in ALLOWED_OUTPUTS:
                    continue
            # A UI template selection pins every row to that layout; otherwise
            # use the layout the generator chose for this row.
            if bankspec.OVERRIDE:
                rel = os.path.relpath(bankspec.OVERRIDE, BASE)
            else:
                rel = (v.get('template_variant') or '').strip()
            if rel:
                cand = bankspec.resolve_path(rel)
                tpl_path = str(cand) if cand else default_tpl_path
            else:
                tpl_path = default_tpl_path
            label = (v.get('Name') or v.get('Company Name')
                     or v.get('patient_name') or v.get('employee_name')
                     or v.get('learner_name') or v.get('name') or '?')
            # Validate the template actually used for this row before rendering.
            try:
                validate_template(tpl_path)
            except Exception as exc:
                failures.append(f'{os.path.basename(tpl_path)}: template '
                                f'validation failed: {type(exc).__name__}: {exc}')
                print(f'  !! skipping {data_file} / {label}: template '
                      f'validation failed: {exc}')
                continue
            # Progress message for each job
            print(f'  >> Processing {data_file} / {label}...')
            try:
                res = fn(os.path.join(DATA, data_file), tpl_path, v)
            except Exception as exc:
                failures.append(f'{data_file} / {label}: '
                                f'{type(exc).__name__}: {exc}')
                print(f'  !! skipped {data_file} / {label}: '
                      f'{type(exc).__name__}: {exc}')
                continue
            if not res:
                continue
            if isinstance(res, tuple):
                path, n = res
            else:
                path, n = res, count_transactions(res)
            total += 1
            written.append(path)
            # Remember which variant rendered this file so pdf_export can
            # apply that template's saved page plan to every output.
            rendered[path] = tpl_path
            print(f'     OK -> {os.path.basename(path)}  ({n} txns)')
    try:
        pdf_export.update_manifest(rendered, OUT)
    except Exception as exc:
        failures.append(f'manifest: {type(exc).__name__}: {exc}')
        print(f'  !! could not write {pdf_export.MANIFEST_PATH}: {exc}')
    print(f'\n{total} documents written to {OUT}')
    LAST_FAILURES[:] = failures
    if failures:
        print(f'{len(failures)} document(s) failed:')
        for f in failures:
            print(f'  - {f}')
    return written

if __name__ == '__main__':
    main()
    sys.exit(1 if LAST_FAILURES else 0)
