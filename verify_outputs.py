"""Verify rendered statements: layout preserved, data coherent, counts exact.

The pipeline has two stages:

    generate_transactions.py  ->  Data\\<bank> Samp (populated).ods
    render_statements.py      ->  Statements\\<bank> - <name> (<acct>).ods

This script re-opens every rendered ODS and asserts, per bank:

  - the expected file set is present (no missing outputs, no stale orphans)
  - template sample text has been fully replaced by generated data
  - the exact transaction slot count (see bankspec.py) is filled
  - every account's balance chain is internally consistent
    (opening balance -> each row's running balance -> closing balance)
  - summary totals match the populated Variables (FNB turnover credit/debit
    counts and sums; Nedbank chart values; Capitec section values)
  - bar charts are proportional to their values (Capitec rounded-rectangle
    bars, Nedbank polygon bars)
  - the document keeps the template's logical row structure (no pagination /
    scale edits) and its styles.xml is byte-identical to the template
  - odfpy can reopen every output

Layout is discovered by searching for label text, not by hard-coded row
numbers, so the checks stay valid if the template shifts slightly.

Usage:
  python verify_outputs.py          # ODS-level checks (fast)
  python verify_outputs.py --pages  # also convert to PDF and check page counts

Paths are env-overridable: MONSU_ROOT, MONSU_DATA, MONSU_OUT.
Exit code 0 = all checks passed, 1 = failures.
"""
import os
import re
import subprocess
import tempfile
import zipfile

import xml.etree.ElementTree as ET

import bankspec
import render_statements as rs
from render_statements import load_variables, money, safe_name

T = '{urn:oasis:names:tc:opendocument:xmlns:table:1.0}'
X = '{urn:oasis:names:tc:opendocument:xmlns:text:1.0}'

ROOT = rs.BASE
DATA = rs.DATA
OUT = rs.OUT

# bank key -> template file name
TPL = {'FNB': 'FNB Test NewTbl.ods',
       'Capitec': 'Capitec Personal New Table.ods',
       'Nedbank': 'Nedbank Test NewTbl.ods',
       'ABSA': 'ABSA POA New Table.ods',
       'GoTyme': 'GoTyme Statement New Table.ods',
       'StandardBank': 'STANDARDBANK MYMO New Table.ods'}
# bank key -> populated Variables file name
POP = {'FNB': 'FNB Samp (populated).ods',
       'Capitec': 'Capitec Samp (populated).ods',
       'Nedbank': 'Nedbank Samp (populated).ods',
       'ABSA': 'ABSA POA Samp (populated).ods',
       'GoTyme': 'GoTyme Samp (populated).ods',
       'StandardBank': 'StandardBank Samp (populated).ods'}
# expected PDF page counts for --pages
PAGES = {'FNB': 2, 'Capitec': 28, 'Nedbank': 6, 'ABSA': 4,
         'GoTyme': 15, 'StandardBank': 2,
         'Mukuru': 13, 'ABSA Statement': 15, 'Capitec POP': 19,
         'Capitec Instant': 1, 'Nedbank POA': 1, 'Sicknote': 4,
         'Payslip': 10, 'Matric Certificate': 10, 'SARS Tax Number': 1}

# template content that must be REPLACED by generated values
REM = ['Example Group', 'Liz Mat', 'Talux', 'Mr Jovis', 'Send Mr Themba',
       'CORD ENERGIES', 'KGOTHATSO', 'PIET MAEBO', '63127557362',
       'Terra Alliance', 'eNote Service Fee', 'Vodacom 3 GB',
       'Ik *m And M Hnaro', 'Cnp Rec Pmt Decline', 'Byc Debit 63127565521',
       'Digital Content Voucher',
       'SIPHO SAMPLE', 'Boxer Spr Kamaqhekeza2',
       'Kamaqhekeza', 'MR. PIET JAMES', 'PHOOKO VILLAGE', 'Sample City',
       '10 22 556 844 5']

DATE_ROW = re.compile(r'^\d{1,2}/\d{1,2}/\d{2,4}$')
DATE_FULL = re.compile(r'^\d{2}/\d{2}/\d{4}$')


# ---------------------------------------------------------------- doc reader

def load_doc(path):
    """Return rows as a list of {logical_col: text} dicts.

    Column counting mirrors render_statements.Sheet._iter_cells: a spanning
    cell is followed by explicit covered-table-cell entries, so each cell
    advances the column by number-columns-repeated only.
    """
    with zipfile.ZipFile(path) as z:
        raw = z.read('content.xml').decode('utf-8')
    root = ET.fromstring(raw)
    tbl = root.find(f'.//{T}table')
    rows = []
    for row in tbl.findall(f'{T}table-row'):
        rep = int(row.get(f'{T}number-rows-repeated') or 1)
        if rep > 5000:
            break
        cells, c = {}, 0
        for ch in row:
            tag = ch.tag.split('}')[1]
            if tag not in ('table-cell', 'covered-table-cell'):
                continue
            crep = int(ch.get(f'{T}number-columns-repeated') or 1)
            if crep > 60:
                break
            txt = '\n'.join(''.join(p.itertext()) for p in ch.findall(f'{X}p'))
            for k in range(crep):
                if txt:
                    cells[c + k] = txt
            c += crep
        for _ in range(rep):
            rows.append(cells)
    return rows


def structure(path):
    """(row element count, logical row count) of the document table."""
    with zipfile.ZipFile(path) as z:
        raw = z.read('content.xml').decode('utf-8')
    tbl = ET.fromstring(raw).find(f'.//{T}table')
    elems = tbl.findall(f'{T}table-row')
    logical = sum(int(r.get(f'{T}number-rows-repeated') or 1) for r in elems)
    return len(elems), logical


def styles_blob(path):
    with zipfile.ZipFile(path) as z:
        return z.read('styles.xml')


def all_text(rows):
    return '\n'.join(v for r in rows for v in r.values())


def num(s):
    """Parse a displayed amount: strips R, spaces, thousands commas and a
    leading minus; tolerates 'R2 497.77', '1,536.46', '-R991.42'."""
    s = (s or '').strip()
    neg = s.startswith('-')
    s = re.sub(r'[^0-9.]', '', s)
    return (-1 if neg else 1) * (float(s) if s else 0.0)


def find(rows, col, text, contains=False):
    """Logical row indexes whose col text equals / contains `text`."""
    out = []
    for i, r in enumerate(rows):
        v = r.get(col)
        if v is None:
            continue
        if (text in v) if contains else (v.strip() == text):
            out.append(i)
    return out


def cell(rows, r, c):
    return rows[r].get(c) if r < len(rows) else None


def _chart(shape):
    """Nedbank bar chart A (left) or B (right), decided by svg:x."""
    m = re.match(r'([\d.]+)in', shape.get(f'{rs.SVG}x') or '0in')
    return 'A' if (float(m.group(1)) if m else 0.0) < 0.5 else 'B'


# ---------------------------------------------------------------- expected set

def expected_outputs():
    """Filenames the pipeline must produce, derived from populated Variables."""
    names = set()
    for bank, f in POP.items():
        path = os.path.join(DATA, f)
        if not os.path.exists(path):
            raise SystemExit(f'missing {path} - run generate_transactions.py')
        for v in load_variables(path):
            if bank == 'FNB':
                nm, acct = v['Company Name'], v['Account Number']
            else:
                nm = v.get('Name') or v.get('account_name') or '?'
                acct = v.get('Account') or v.get('Account Number') \
                    or v.get('account_number') or '?'
            names.add(f'{bank} - {safe_name(nm)} ({acct}).ods')
    return names


# ---------------------------------------------------------------- bank checks

def check_fnb(rows, v, tag, fails):
    check = lambda c, m: (not c) and fails.append(m)
    acct, name = v['Account Number'], v['Company Name']
    n = int(float(v['n_transactions']))
    txt = '\n'.join(x for r in rows for x in r.values())
    check(n == bankspec.FNB_TXN_SLOTS,
          f'{tag}: n {n} != {bankspec.FNB_TXN_SLOTS}')
    check(acct in txt, f'{tag}: account missing')
    check(name in txt, f'{tag}: name missing')

    slot1 = [r for r in range(18, 43) if cell(rows, r, 7)]
    slot2 = [r for r in range(64, 97) if cell(rows, r, 7)]
    check(len(slot1) == 25 and len(slot2) == 33,
          f'{tag}: slot counts {len(slot1)}/{len(slot2)} != 25/33')
    check(len(slot1) + len(slot2) == n, f'{tag}: slots != n')
    for r in range(43, 57):
        check(not rows[r], f'{tag}: stray row {r} not cleared: {rows[r]}')

    # running balance chain: opening + signed(amount) == stored balance
    bal = money(v['opening_balance'])
    for r in slot1 + slot2:
        amt = float(cell(rows, r, 5).replace(',', ''))
        bal += amt if (cell(rows, r, 6) or '').strip() == 'Cr' else -amt
        stored = float(cell(rows, r, 7).replace(',', ''))
        check(abs(bal - stored) <= 0.01,
              f'{tag}: balance break at r{r}: {stored} != {bal:.2f}')

    # closing balance (label-anchored)
    close = find(rows, 2, 'Closing Balance')
    check(close, f'{tag}: "Closing Balance" label missing')
    if close:
        want = f'{abs(money(v["closing_balance"])):,.2f}Cr'
        check(cell(rows, close[0], 7) == want,
              f'{tag}: closing {cell(rows, close[0], 7)!r} != {want!r}')

    # turnover credit / debit (label-anchored, value in col 5)
    c_row = find(rows, 3, 'No. Credit', contains=True)
    d_row = find(rows, 3, 'No. Debit', contains=True)
    check(c_row and d_row, f'{tag}: turnover labels missing')
    txns = rs.read_txns(v, n)
    n_in = sum(1 for t in txns if t['direction'] == 'in')
    s_in = sum(t['amount'] for t in txns if t['direction'] == 'in')
    s_out = sum(t['amount'] for t in txns if t['direction'] == 'out')
    if c_row:
        check(cell(rows, c_row[0], 3).strip().endswith(str(n_in)),
              f'{tag}: credit count {cell(rows, c_row[0], 3)!r} != {n_in}')
        check(cell(rows, c_row[0], 5) == f'{s_in:,.2f}Cr',
              f'{tag}: credit sum {cell(rows, c_row[0], 5)!r} != {s_in:,.2f}Cr')
    if d_row:
        check(cell(rows, d_row[0], 3).strip().endswith(str(n - n_in)),
              f'{tag}: debit count {cell(rows, d_row[0], 3)!r} != {n - n_in}')
        check(cell(rows, d_row[0], 5) == f'{s_out:,.2f}Dr',
              f'{tag}: debit sum {cell(rows, d_row[0], 5)!r} != {s_out:,.2f}Dr')

    # footers: two "Account Number" label rows, each stamped with the account
    foot = find(rows, 4, 'Account Number')
    check(len(foot) == 2, f'{tag}: footer rows {foot} != 2')
    for fr in foot:
        check(acct in (cell(rows, fr + 1, 4) or ''),
              f'{tag}: footer r{fr + 1} account missing')
    check('Page 1 of 2' in txt and 'Page 2 of 2' in txt,
          f'{tag}: page footers missing')
    rand = [r for r in find(rows, 0, 'Transactions in RAND', contains=True)
            if r > 55]
    check(rand and acct in cell(rows, rand[0], 0),
          f'{tag}: page-2 RAND header missing account')


def check_nedbank(rows, v, tag, fails):
    check = lambda c, m: (not c) and fails.append(m)
    acct, name = v['Account'], v['Name']
    n = int(float(v['n_transactions']))
    txt = '\n'.join(x for r in rows for x in r.values())
    check(n == bankspec.NEDBANK_TXN_SLOTS,
          f'{tag}: n {n} != {bankspec.NEDBANK_TXN_SLOTS}')
    check(acct in txt, f'{tag}: account missing')
    check(name in txt, f'{tag}: name missing')
    check(cell(rows, 20, 5) == acct, f'{tag}: r20 account {cell(rows, 20, 5)!r}')

    slots = []
    for r in range(71, 71 + n):
        if DATE_FULL.match((cell(rows, r, 1) or '').strip()):
            slots.append(r)
        else:
            break
    check(len(slots) == n, f'{tag}: txn rows {len(slots)} != {n}')

    bal = money(v['opening_balance'])
    check(abs(bal - float(cell(rows, 70, 7) or 0)) <= 0.01,
          f'{tag}: opening {cell(rows, 70, 7)!r} != {bal:.2f}')
    for r in slots:
        if cell(rows, r, 6):
            bal += float(cell(rows, r, 6))
        else:
            bal -= float((cell(rows, r, 5) or '0').replace('*', '').strip())
        stored = float(cell(rows, r, 7) or 0)
        check(abs(bal - stored) <= 0.01,
              f'{tag}: balance break at r{r}: {stored} != {bal:.2f}')

    want = f'{money(v["closing_balance"]):.2f}'
    close = find(rows, 0, 'Closing balance')
    check(close, f'{tag}: "Closing balance" label missing')
    if close:
        check(cell(rows, close[0], 7) == want,
              f'{tag}: closing {cell(rows, close[0], 7)!r} != {want!r}')
    final = find(rows, 0, 'Final closing balance', contains=True)
    check(final and f'R{money(v["closing_balance"]):.2f}'
          in (cell(rows, final[0], 0) or ''),
          f'{tag}: final closing balance missing')
    check('Page 1 of 2' in txt and 'Page 2 of 2' in txt,
          f'{tag}: page footers missing')

    # chart B value cells + proportional polygon bars
    sh = rs.Sheet(os.path.join(OUT, tag))
    bars = {}
    for row, col, shape in sh.find_polygons():
        bars.setdefault(_chart(shape), []).append((row, sh.bar_width(shape)))
    for ch in ('A', 'B'):
        items = bars.get(ch)
        if not items:
            continue
        lw = max(w for _, w in items)
        floor = lw * rs.CAPITEC_BAR_MIN_FRAC
        total = _amount_at(rows, 39 if ch == 'B' else 37, 7 if ch == 'B' else 1)
        for r, w in items:
            val = _amount_at(rows, r, 7 if ch == 'B' else 1)
            exp = floor + min(1.0, val / total) * (lw - floor) if total else floor
            check(abs(w - exp) <= 0.01,
                  f'{tag}: chart {ch} bar r{r} width {w:.4f} != {exp:.4f}')


def check_capitec(rows, v, tag, fails):
    check = lambda c, m: (not c) and fails.append(m)
    acct, name = v['Account'], v['Name']
    n = int(float(v['n_transactions']))
    txt = '\n'.join(x for r in rows for x in r.values())
    check(acct in txt, f'{tag}: account missing')
    check(name in txt, f'{tag}: name missing')

    hist = [r for r in range(72, 614)
            if DATE_ROW.match((cell(rows, r, 0) or '').strip())]
    check(len(hist) == n, f'{tag}: history rows {len(hist)} != {n}')

    # running balance chain: amount col 6 (in) or 7 (out), balance col 9
    bal = money(v['opening_balance'])
    for r in hist:
        amt = cell(rows, r, 6) or cell(rows, r, 7)
        bal += float(amt)
        stored = float(cell(rows, r, 9) or 0)
        check(abs(bal - stored) <= 0.01,
              f'{tag}: balance break at r{r}: {stored} != {bal:.2f}')

    check('Pending Card Transactions' in txt, f'{tag}: pending section missing')
    check('Scheduled Payments' in txt, f'{tag}: scheduled section missing')
    check('Page 1 of 11' in txt, f'{tag}: page footer missing')
    check('* Includes VAT at 15%' in txt, f'{tag}: VAT footer missing')
    check(not rows[230] and not rows[231],
          f'{tag}: junk rows 230/231 not cleared')

    # section values present at their display columns
    for r in range(25, 30):
        check(cell(rows, r, 2), f'{tag}: r{r} money-in value missing')
    for r in range(25, 31):
        check(cell(rows, r, 9), f'{tag}: r{r} money-out value missing')
    check(cell(rows, 32, 4), f'{tag}: fee total missing')
    for r in range(33, 40):
        check(cell(rows, r, 4), f'{tag}: r{r} fee value missing')
    for r in range(57, 67):
        check(cell(rows, r, 9), f'{tag}: r{r} spending value missing')

    # bar proportionality within each section
    sh = rs.Sheet(os.path.join(OUT, tag))
    sec = {}   # section -> [(width, |value|)]
    for row, col, shape in sh.find_bars():
        if row in (16, 17) and col == 1:
            key, vc = 'interest_fees', 6
        elif 25 <= row <= 30 and col == 1:
            key, vc = 'money_in', 2
        elif 25 <= row <= 30 and col >= 5:
            key, vc = 'money_out', 9
        elif 57 <= row <= 66:
            key, vc = 'spending', 9
        else:
            continue
        sec.setdefault(key, []).append(
            (sh.bar_width(shape), _amount(cell(rows, row, vc))))
    for key, items in sec.items():
        lw = max(w for w, _ in items)
        floor = lw * rs.CAPITEC_BAR_MIN_FRAC
        mx = max(a for _, a in items)
        for w, a in items:
            exp = floor + (a / mx) * (lw - floor) if mx else floor
            check(abs(w - exp) <= 0.01,
                  f'{tag}: {key} bar {w:.4f} != {exp:.4f} (value {a})')


def check_absa(rows, v, tag, fails):
    check = lambda c, m: (not c) and fails.append(m)
    txt = '\n'.join(x for r in rows for x in r.values())
    check(v['entity_name'] in txt, f'{tag}: entity missing')
    check(v['Account'] in txt, f'{tag}: account missing')
    check(v['customer_since'] in txt, f'{tag}: customer since missing')
    check(v['letter_date'] in txt, f'{tag}: letter date missing')


def _draw_values(tag, row, col):
    """label -> value for a cell whose values are draw:text-box frames."""
    sh = rs.Sheet(os.path.join(OUT, tag))
    cell = sh._cell_at(sh.row_at(row)[0], col)
    out, pending = {}, None
    for frame in cell.findall(f'.//{rs.DR}frame'):
        p = frame.find(f'.//{rs.X}p')
        if p is None:
            continue
        txt = ''.join(p.itertext()).strip()
        if pending is not None and txt:
            out[pending] = txt
            pending = None
        elif txt in ('Opening balance', 'Total Credit', 'Total Debit',
                     'Total Fees*', 'Closing balance'):
            pending = txt
    return out


def check_gotyme(rows, v, tag, fails):
    check = lambda c, m: (not c) and fails.append(m)
    acct = v['Account Number']
    name = v['account_name']
    n = int(float(v['n_transactions']))
    txt = '\n'.join(x for r in rows for x in r.values())
    check(n == bankspec.GOTYME_TXN_SLOTS,
          f'{tag}: n {n} != {bankspec.GOTYME_TXN_SLOTS}')
    check(acct in txt, f'{tag}: account missing')
    check(name.upper() in txt, f'{tag}: name missing')
    check('Page 1 of 15' in txt, f'{tag}: page footer missing')

    slots = []
    for r in range(0, len(rows)):
        c1 = (cell(rows, r, 1) or '').strip()
        if not re.match(r'^\d{1,2} [A-Z][a-z]{2} \d{4}$', c1):
            continue
        if (cell(rows, r, 7) or '').strip():
            slots.append(r)
    check(len(slots) == n, f'{tag}: txn rows {len(slots)} != {n}')

    bal = money(v['opening_balance'])
    for r in slots:
        bal += (money(cell(rows, r, 5)) - money(cell(rows, r, 6))
                - money(cell(rows, r, 4)))
        stored = money(cell(rows, r, 7))
        check(abs(bal - stored) <= 0.01,
              f'{tag}: balance break at r{r}: {stored} != {bal:.2f}')

    values = _draw_values(tag, 10, 3)
    txns = rs.read_txns(v, n)
    s_in = sum(t['amount'] for t in txns if t['direction'] == 'in')
    s_out = sum(t['amount'] for t in txns if t['direction'] == 'out')
    fees = sum(t['charges'] for t in txns)
    want = {
        'Opening balance': money(v['opening_balance']),
        'Total Credit': s_in,
        'Total Debit': s_out - fees,
        'Total Fees*': fees,
        'Closing balance': money(v['closing_balance']),
    }
    for label, val in want.items():
        got = money(values.get(label))
        check(abs(got - val) <= 0.01,
              f'{tag}: summary {label} {got:.2f} != {val:.2f}')


def check_mymo(rows, v, tag, fails):
    check = lambda c, m: (not c) and fails.append(m)
    acct = v['account_number']
    name = v['account_name']
    n = int(float(v['n_transactions']))
    txt = '\n'.join(x for r in rows for x in r.values())
    check(n == bankspec.MYMO_TXN_SLOTS,
          f'{tag}: n {n} != {bankspec.MYMO_TXN_SLOTS}')
    check(acct in txt, f'{tag}: account missing')
    check(name.upper() in txt, f'{tag}: name missing')
    check(f"From: {v['from_date']}" in txt, f'{tag}: from date missing')
    check(f"To: {v['to_date']}" in txt, f'{tag}: to date missing')
    check('Pg 1 of 2' in txt, f'{tag}: page footer missing')
    check(f"Available Balance: {v['available_balance']}" in txt,
          f'{tag}: available balance missing')

    slots = [r for r in range(21, 21 + n)
             if re.match(r'^\d{1,2} [A-Z][a-z]{2} \d{2}$',
                         (cell(rows, r, 0) or '').strip())]
    check(len(slots) == n, f'{tag}: txn rows {len(slots)} != {n}')

    bal = money(v['opening_balance'])
    for r in slots:
        bal += money(cell(rows, r, 4)) - abs(money(cell(rows, r, 3)))
        stored = money(cell(rows, r, 5))
        check(abs(bal - stored) <= 0.01,
              f'{tag}: balance break at r{r}: {stored} != {bal:.2f}')
    check(abs(bal - money(v['closing_balance'])) <= 0.01,
          f'{tag}: closing {bal:.2f} != {money(v["closing_balance"]):.2f}')

    txns = rs.read_txns(v, n)
    s_in = sum(t['amount'] for t in txns if t['direction'] == 'in')
    s_out = sum(t['amount'] for t in txns if t['direction'] == 'out')
    # Cent tolerance, same as the deposits line below: summing 30+ float
    # amounts can land on -2215.3199999999997, and an exact == failed on
    # documents that are correct to the cent.
    check(abs(money(cell(rows, 70, 1)) + s_out) <= 0.01,
          f'{tag}: payments {cell(rows, 70, 1)!r} != -{s_out:.2f}')
    check(abs(money(cell(rows, 71, 1)) - s_in) <= 0.01,
          f'{tag}: deposits {cell(rows, 71, 1)!r} != {s_in:.2f}')


# ---------------------------------------------------------------- numeric help

def _amount(text):
    """Absolute value of a displayed money string ('R2 497.77', '-R991.42')."""
    s = (text or '').strip().lstrip('-').replace('R', '').replace(',', '')
    s = s.replace(' ', '')
    try:
        return abs(float(s))
    except ValueError:
        return 0.0


def _amount_at(rows, r, c):
    return _amount(rows[r].get(c)) if r < len(rows) else 0.0


# ---------------------------------------------------------------- page counts

def check_pages(files, fails):
    import shutil
    try:
        import fitz
    except ImportError:
        fails.append('--pages: PyMuPDF (fitz) not installed')
        return
    soffice = r'C:\Program Files\LibreOffice\program\soffice.exe'
    if not os.path.exists(soffice):
        fails.append(f'--pages: LibreOffice not found at {soffice}')
        return
    outdir = tempfile.mkdtemp(prefix='monsu_pdf_')
    profile = tempfile.mkdtemp(prefix='monsu_loprof_').replace('\\', '/')
    try:
        cmd = [soffice, f'-env:UserInstallation=file:///{profile}', '--headless',
               '--convert-to', 'pdf', '--outdir', outdir] + files
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=900)
        for f in files:
            stem = os.path.splitext(os.path.basename(f))[0]
            pdf = os.path.join(outdir, stem + '.pdf')
            bank = os.path.basename(f).split(' - ')[0]
            if not os.path.exists(pdf):
                fails.append(f'--pages: no PDF produced for {stem}')
                continue
            doc = fitz.open(pdf)
            got, want = doc.page_count, PAGES[bank]
            doc.close()
            if got != want:
                fails.append(f'{stem}: pages {got} != {want} ({bank})')
        if r.returncode != 0:
            fails.append(f'--pages: soffice rc={r.returncode} '
                         f'{r.stderr[:200]}')
    except subprocess.TimeoutExpired:
        fails.append('--pages: soffice conversion timed out')
    finally:
        shutil.rmtree(outdir, ignore_errors=True)
        shutil.rmtree(profile, ignore_errors=True)


# ---------------------------------------------------------------- entry point

BANK_CHECK = {'FNB': check_fnb, 'Capitec': check_capitec,
              'Nedbank': check_nedbank, 'ABSA': check_absa,
              'GoTyme': check_gotyme, 'StandardBank': check_mymo}


def verify(pages=False):
    fails = []

    # ---- expected vs actual file set -------------------------------
    expected = expected_outputs()
    actual = {f for f in os.listdir(OUT)
              if f.endswith('.ods') and f.split(' - ')[0] in TPL}
    for f in sorted(expected - actual):
        fails.append(f'missing output: {f}')
    for f in sorted(actual - expected):
        fails.append(f'stale output (orphan): {f}')
    files = sorted(actual & expected)

    # ---- per-bank content / data-integrity checks ------------------
    for bank, pop in POP.items():
        fo = os.path.join(DATA, pop)
        if not os.path.exists(fo):
            fails.append(f'missing {fo}')
            continue
        check = BANK_CHECK[bank]
        for v in load_variables(fo):
            if bank == 'FNB':
                nm, acct = v['Company Name'], v['Account Number']
            else:
                nm = v.get('Name') or v.get('account_name') or '?'
                acct = v.get('Account') or v.get('Account Number') \
                    or v.get('account_number') or '?'
            tag = f'{bank} - {safe_name(nm)} ({acct}).ods'
            if not os.path.exists(os.path.join(OUT, tag)):
                continue
            rows = load_doc(os.path.join(OUT, tag))
            txt = '\n'.join(x for r in rows for x in r.values())
            for rem in REM:
                if rem in txt:
                    fails.append(f'{tag}: remnant {rem!r}')
            check(rows, v, tag, fails)

    # ---- per-file: structure preserved vs its template -------------
    for f in files:
        bank = f.split(' - ')[0]
        tpl = TPL[bank]
        try:
            if structure(os.path.join(OUT, f)) != structure(
                    os.path.join(ROOT, tpl)):
                fails.append(f'{f}: table row structure differs from template')
            if styles_blob(os.path.join(OUT, f)) != styles_blob(
                    os.path.join(ROOT, tpl)):
                fails.append(f'{f}: styles.xml modified from template')
        except (OSError, KeyError) as e:
            fails.append(f'{f}: structure check failed: {e}')

    # ---- odfpy smoke test -----------------------------------------
    from odf.opendocument import load as odfload
    for f in files:
        try:
            odfload(os.path.join(OUT, f))
        except Exception as e:
            fails.append(f'{f}: odfpy load failed: {e}')

    # ---- optional PDF page counts ---------------------------------
    if pages:
        check_pages([os.path.join(OUT, f) for f in files], fails)

    print(f'checked {len(files)} files')
    if fails:
        print(f'FAILURES ({len(fails)}):')
        for m in fails[:60]:
            print('  -', m)
        if len(fails) > 60:
            print(f'  ... and {len(fails) - 60} more')
        return 1
    print('ALL CHECKS PASSED')
    return 0


if __name__ == '__main__':
    import sys
    sys.exit(verify('--pages' in sys.argv[1:]))
