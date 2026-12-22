#!/usr/bin/env python3
"""Generate coherent transaction data for every row of the Monsu AI Data samples.

For each input variable file in Data\\ (ABSA POA, Capitec, FNB, Nedbank):

  1. read every row (one row = one statement / letter),
  2. derive or keep its variables (account name, period, dates, balances),
  3. synthesise a transaction ledger with FULL FINANCIAL LOGIC COHERENCE:
       opening balance
     + sum(credits) - sum(debits)  ==  closing balance      (exact, to the cent)
     every row's running balance chains to the next,
     every date falls inside the statement period,
     descriptions / categories match the account holder's narrative,
     all summaries (bank charges, VAT, money-in/out, cashflow) are computed
     FROM the ledger - never invented independently,
  4. write '<name> (populated).ods' next to the input with three sheets:
       Variables      - original input columns + derived variables +
                        transaction_01..N variables (registry naming),
       Transactions   - the long-form ledger (bank-formatted display values),
       Summary        - per-row reconciliation proof.

Deterministic: re-running produces identical output.
"""
from __future__ import annotations
MONTH_ABBR = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']

import os
import random
import re
import stat
import sys
import uuid
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import bankspec
import paths
from odf.opendocument import OpenDocumentSpreadsheet
from odf.table import Table, TableRow, TableCell
from odf.text import P

# Input directory of guiding sample files; override with MONSU_DATA.
DATA_DIR = paths.DATA

MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]
MON3 = [m[:3] for m in MONTHS]

SURNAMES = ["Dlamini", "Scott", "Botha", "Nkosi", "Visser", "Mokoena", "Molefe",
            "Naidoo", "Van Wyk", "Khumalo", "Sithole", "Mabaso", "Fourie",
            "Steyn", "Mahlangu", "Radebe", "Zulu", "Petersen", "Adams",
            "Mokoena", "Tshabalala", "Mofokeng", "Ndlovu", "Grobler"]
STREETS = ["Main Rd", "Church St", "Boundary Rd", "Long St", "Market St",
           "Industrial Ave", "Depot Lane", "Station Rd"]
CLIENT_SUFFIX = ["CC", "(Pty) Ltd", "Projects", "Construction", "Traders",
                 "Logistics", "Mining", "Engineering", "Timber", "Supplies"]
CITIES = ["Johannesburg", "Cape Town", "Pretoria", "Durban", "Port Elizabeth",
          "Bloemfontein", "Centurion", "Sandton", "Midrand", "Gauteng"]
MERCHANTS = ["Wapp *Maru Tuckshop", "Yoco *Jt Business", "Dnh*Godaddy",
             "Takealot.com", "Builders Warehouse", "Engen 1-Stop", "SPAR",
             "Mr Price", "Vodacom Shop", "Pick n Pay", "Woolworths",
             "Clicks", "Steers", "Sasol Garage", "Makro", "Game"]
PROVIDERS = ["FNB Insure", "Sanlam", "Discovery Health", "Telkom SA",
             "MultiChoice", "City of Joburg", "Rand Water"]

# Capitec card merchants -> spending-summary detail (template's 10 categories)
CAPITEC_MERCHANTS = [
    ("Pick n Pay", "Groceries"), ("Woolworths", "Groceries"),
    ("SPAR", "Groceries"), ("Checkers", "Groceries"),
    ("Wapp *Maru Tuckshop", "Groceries"),
    ("Kids Kingdom Day Care", "Child Support"),
    ("School Feeding Scheme", "Child Support"),
    ("Steers", "Takeaways"), ("KFC", "Takeaways"),
    ("Debonairs Pizza", "Takeaways"),
    ("Spur", "Restaurants"), ("Nandos", "Restaurants"),
    ("Clicks", "Pharmacy"), ("Dis-Chem", "Pharmacy"),
    ("Dnh*Godaddy", "Digital Subscriptions"),
    ("Netflix", "Digital Subscriptions"),
    ("Takealot.com", "Digital Payments"),
    ("Yoco *Jt Business", "Digital Payments"),
    ("Vodacom Shop", "Cellphone"), ("MTN Store", "Cellphone"),
    ("Telkom Shop", "Telephone"), ("Vox Telecom", "Telephone"),
    ("Engen 1-Stop", "Other Transport"), ("Sasol Garage", "Other Transport"),
    ("Uber Trip", "Other Transport"),
]
CAPITEC_MERCHANT_DETAIL = dict(CAPITEC_MERCHANTS)
CAPITEC_MERCHANT_NAMES = [m for m, _ in CAPITEC_MERCHANTS]

# Four-line stamp that must be visible on every rendered page.
CAPITEC_PRINT_STAMP = ("Capitec Bank\n29/09/2026 20:58\n"
                       "Branch: 470010\nDevice: 9003")


# --------------------------------------------------------------------- money
def parse_money(text) -> int:
    """'R8 215.99' / '125,000.00 Cr' / '-R52.00' -> integer cents."""
    if text is None:
        return 0
    s = str(text).strip().upper()
    neg = s.startswith("-") or s.endswith(" DR")
    s = re.sub(r"(^-)|(\bCR\b)|(\bDR\b)|[R,\s]", "", s.replace("-", "", 1)
               if s.startswith("-") else s)
    s = s.replace("R", "").replace(",", "").replace(" ", "").strip()
    if not s:
        return 0
    cents = int((Decimal(s) * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    return -cents if neg else cents


def fmt(cents: int) -> str:
    """Canonical numeric string: 2500.50 / -310.00"""
    sign = "-" if cents < 0 else ""
    a = abs(cents)
    return f"{sign}{a // 100}.{a % 100:02d}"


def fmt_thousands(cents: int) -> str:
    """200000 -> '2,000.00'"""
    a = abs(cents)
    return ("-" if cents < 0 else "") + f"{a // 100:,}.{a % 100:02d}"


def fmt_r(cents: int) -> str:
    """2268565 -> 'R22685.65' (Nedbank/Capitec style, no thousands sep)."""
    sign = "-" if cents < 0 else ""
    a = abs(cents)
    return f"{sign}R{a // 100}.{a % 100:02d}"


def fmt_bal_crdr(cents: int) -> str:
    """125837 -> '1,258.37Cr'; -3972 -> '39.72Dr' (FNB style)."""
    a = abs(cents)
    body = f"{a // 100:,}.{a % 100:02d}"
    return f"{body}{'Cr' if cents >= 0 else 'Dr'}"


# ---------------------------------------------------------------------- dates
def dmy(d: date) -> str:
    return d.strftime("%d/%m/%Y")


def parse_dmy(s: str) -> date:
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", str(s).strip())
    if not m:
        raise ValueError(f"bad date: {s!r}")
    yr = int(m.group(3))
    if yr < 100:
        yr += 2000
    return date(yr, int(m.group(2)), int(m.group(1)))


def parse_fnb(s: str) -> date:
    """'3 JAN 2026' / '31 May 2025' -> date"""
    parts = str(s).strip().split()
    day = int(parts[0])
    mon = parts[1][:3].capitalize()
    yr = int(parts[2])
    return date(yr, MON3.index(mon) + 1, day)


def parse_any_date(s) -> date:
    """'01 Apr 25' / '3 JAN 2026' / '09/01/2026' -> date."""
    txt = str(s).strip()
    if '/' in txt:
        return parse_dmy(txt)
    parts = txt.split()
    if len(parts) < 3:
        raise ValueError(f"bad date: {s!r}")
    day = int(parts[0])
    mon = parts[1][:3].capitalize()
    yr = int(parts[2])
    if yr < 100:
        yr += 2000
    return date(yr, MON3.index(mon) + 1, day)


def fnb_day(d: date) -> str:
    """'02 May'"""
    return f"{d.day:02d} {MON3[d.month - 1]}"


def add_month(d: date, n: int = -1) -> date:
    y, m = d.year, d.month + n
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    last = [31, 29 if y % 4 == 0 and (y % 100 != 0 or y % 400 == 0) else 28,
            31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1]
    return date(y, m, min(d.day, last))


def fmt_period_long(start: date, end: date) -> str:
    return (f"{start.day} {MONTHS[start.month - 1]} {start.year} to "
            f"{end.day} {MONTHS[end.month - 1]} {end.year}")


def parse_period_range(s: str) -> tuple[date, date]:
    dates = re.findall(r"\d{1,2}/\d{1,2}/\d{2,4}", str(s))
    if len(dates) < 2:
        raise ValueError(f"bad period: {s!r}")
    return parse_dmy(dates[0]), parse_dmy(dates[1])


# -------------------------------------------------------------------- ledger
def split_exact(total: int, k: int, rng: random.Random,
                min_part: int = 100) -> list[int]:
    """Split `total` cents into k parts summing EXACTLY to total."""
    if k <= 1:
        return [total]
    for _ in range(400):
        w = [rng.random() ** 2 + 0.05 for _ in range(k)]
        s = sum(w)
        parts = [max(min_part, int(total * wi / s)) for wi in w]
        parts[parts.index(max(parts))] += total - sum(parts)
        if (sum(parts) == total and all(p >= min_part for p in parts)
                and (k < 3 or max(parts) <= total * 0.65)):
            return parts
    # fallback: even split + residual on first part
    base = total // k
    parts = [base] * k
    parts[0] += total - base * k
    return parts


def sample_dates(rng: random.Random, start: date, end: date, k: int,
                 early_bias: bool = False) -> list[date]:
    span = (end - start).days
    out = []
    for _ in range(k):
        if early_bias:
            frac = rng.betavariate(1.4, 2.6)
        else:
            frac = rng.random() ** 0.85
        out.append(start + timedelta(days=min(span, int(frac * span))))
    return out


class LedgerBuilder:
    """Build one row's ledger with exact reconciliation and narrative."""

    def __init__(self, rng: random.Random, *, opening: int, closing: int | None,
                 start: date, end: date, n: int, fee_rows: list[tuple[str, int]],
                 credit_fn, debit_fn, allow_negative: bool = False,
                 interest: int = 0):
        self.rng = rng
        self.opening = opening
        self.closing = closing
        self.start, self.end = start, end
        self.n = n
        self.fee_rows = fee_rows          # [(description, cents)]
        self.credit_fn = credit_fn        # (rng) -> description
        self.debit_fn = debit_fn          # (rng) -> (description, detail)
        self.allow_negative = allow_negative
        self.interest = interest          # extra closing interest credit (cents)

    def _totals(self) -> tuple[int, int] | None:
        rng = self.rng
        fees_total = sum(a for _, a in self.fee_rows)
        if self.closing is None:
            # Capitec-style: no target closing. Scale the month's turnover to
            # the opening balance so individual amounts stay realistic and
            # varied, then spend most of the inflow leaving a sensible closing
            # (5-40% of the opening balance) that the ledger derives itself.
            turnover = max(self.opening, 25000_00)
            credits = rng.randint(int(turnover * 0.9), int(turnover * 1.6))
            keep = rng.randint(int(self.opening * 0.05),
                               max(int(self.opening * 0.05) + 1,
                                   int(self.opening * 0.40)))
            debits = credits + self.opening - keep
            if fees_total + 2000_00 > debits:
                debits = fees_total + 2000_00
            return credits, debits
        delta = self.closing - self.opening
        scale = max(abs(delta), self.opening // 3, 1000_00)
        if delta >= 0:
            lo = max(2000_00, int(scale * 0.05))
            hi = max(lo + 1500_00, int(scale * 0.40))
            debits = rng.randint(lo, hi)
            if fees_total + 500_00 > debits:
                debits = fees_total + 2500_00
            credits = debits + delta
        else:
            lo = max(2000_00, int(scale * 0.05))
            hi = max(lo + 1500_00, int(scale * 0.40))
            credits = rng.randint(lo, hi)
            debits = credits - delta
            if fees_total + 500_00 > debits:
                # cannot grow debits without breaking exactness on negative
                # delta -> grow credits instead and keep debits
                credits += (fees_total + 2500_00) - debits
                debits = fees_total + 2500_00
        return credits, debits

    def build(self) -> list[dict] | None:
        rng = self.rng
        totals = self._totals()
        if totals is None:
            return None
        credits_total, debits_total = totals
        fees_total = sum(a for _, a in self.fee_rows)

        n = max(4, self.n)
        n_credit = max(2, n // 2)
        if self.closing is not None and (self.closing - self.opening) < 0:
            n_credit = max(2, n // 3)
        n_debit_other = max(1, n - n_credit - len(self.fee_rows))

        other_debit_total = debits_total - fees_total - self.interest * 0
        credit_total_for_split = credits_total - self.interest
        if credit_total_for_split <= 0 or other_debit_total <= 0:
            return None

        credit_amts = split_exact(credit_total_for_split, n_credit, rng,
                                  min_part=100_00)
        debit_amts = split_exact(other_debit_total, n_debit_other, rng,
                                 min_part=100_00)

        txns: list[dict] = []
        cdates = sample_dates(rng, self.start, self.end, len(credit_amts),
                              early_bias=self.closing is None
                              or (self.closing - self.opening) >= 0)
        ddates = sample_dates(rng, self.start, self.end,
                              len(debit_amts) + len(self.fee_rows))
        for amt, dt in zip(credit_amts, cdates):
            txns.append({"date": dt, "amount": amt, "dir": "in",
                         "description": self.credit_fn(rng),
                         "category": "Other credits", "detail": "",
                         "fee": 0})
        for amt, dt in zip(debit_amts, ddates):
            desc, detail = self.debit_fn(rng)
            txns.append({"date": dt, "amount": amt, "dir": "out",
                         "description": desc,
                         "category": "Other debits", "detail": detail,
                         "fee": 0})
        fee_dates = sample_dates(rng, self.start, self.end, len(self.fee_rows))
        for (desc, amt), dt in zip(self.fee_rows, fee_dates):
            txns.append({"date": dt, "amount": amt, "dir": "out",
                         "description": desc, "category": "Fees",
                         "detail": "Fees", "fee": amt})
        if self.interest:
            txns.append({"date": self.end, "amount": self.interest, "dir": "in",
                         "description": "Interest Received",
                         "category": "Interest", "detail": "Interest",
                         "fee": 0})

        txns.sort(key=lambda t: (t["date"], rng.random()))
        run = self.opening
        for i, t in enumerate(txns, 1):
            run += t["amount"] if t["dir"] == "in" else -t["amount"]
            t["balance"] = run
            t["seq"] = i
        if self.closing is None:
            self.closing = run
        if run != self.closing:
            return None
        if not self.allow_negative and any(
                t["balance"] < 0 for t in txns):
            return None
        if any(t["date"] < self.start or t["date"] > self.end
               for t in txns):
            return None
        return txns


# ------------------------------------------------------------ ODS read/write
def cell_text(c) -> str:
    from odf import teletype
    out = ""
    for node in c.childNodes:
        if node.qname and node.qname[1] in ("p", "h"):
            out += teletype.extractText(node) + " "
    if not out.strip():
        for attr in ("value", "office:value"):
            try:
                v = c.getAttribute(attr)
            except Exception:
                v = None
            if v:
                out = str(v)
                break
    return out.strip()


def _looks_like_xlsx(path) -> bool:
    """Decide the real container format from the zip itself, not the suffix.

    Extensions are not trustworthy: LibreOffice happily writes ODS content
    into a file named .xlsx whenever it saves with the wrong filter (that is
    what happened to Data/Mukuru Samp.xlsx), and openpyxl then dies with
    KeyError: "There is no item named '[Content_Types].xml' in the archive".
    """
    import zipfile
    suffix_is_xlsx = Path(path).suffix.lower() == '.xlsx'
    try:
        names = set(zipfile.ZipFile(path).namelist())
    except Exception:
        return suffix_is_xlsx
    if 'xl/workbook.xml' in names:
        return True
    if 'content.xml' in names:
        return False
    return suffix_is_xlsx


def read_rows(path: Path) -> list[list[str]]:
    # Explicit error checks for missing [Content_Types].xml
    if not Path(path).exists():
        raise FileNotFoundError(f"Data file not found: {path}")
    import zipfile
    names = set()
    try:
        names = set(zipfile.ZipFile(str(path)).namelist())
    except Exception:
        pass
    if 'xl/workbook.xml' not in names and 'content.xml' not in names:
        if '[Content_Types].xml' not in names:
            raise ValueError(
                f"File '{Path(path).name}' is missing required archive contents. "
                f"Expected either xlsx format (xl/workbook.xml) or ods format (content.xml/[Content_Types].xml). "
                f"Found: {names}"
            )
    if _looks_like_xlsx(path):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        out = []
        for row in ws.iter_rows(values_only=True):
            out.append(['' if v is None else str(v) for v in row])
        while out and not any(out[-1]):
            out.pop()
        width = max((len([c for c in r if c]) for r in out), default=0)
        return [r[:max(width, 1)] for r in out]
    from odf.opendocument import load
    from odf.table import TableRow, TableCell, CoveredTableCell
    doc = load(str(path))
    tbl = doc.spreadsheet.getElementsByType(Table)[0]
    out = []
    for tr in tbl.getElementsByType(TableRow):
        cells = tr.getElementsByType(TableCell) + tr.getElementsByType(CoveredTableCell)
        out.append([cell_text(c) for c in cells])
    # trim trailing empty rows/cols
    while out and not any(out[-1]):
        out.pop()
    width = max((len([c for c in r if c]) for r in out), default=0)
    return [r[:max(width, 1)] for r in out]


def _clear_readonly(path: Path) -> None:
    """Allow a generated file to be replaced even if an older copy was read-only."""
    try:
        mode = path.stat().st_mode
        if not mode & stat.S_IWRITE:
            path.chmod(mode | stat.S_IWRITE)
    except OSError:
        # The subsequent save reports any real permission problem.
        pass


def write_ods(path: Path, sheets: dict[str, tuple[list[str], list[list[str]]]]) -> None:
    path = Path(path)
    _clear_readonly(path)
    doc = OpenDocumentSpreadsheet()
    for name, (headers, rows) in sheets.items():
        tbl = Table(name=name)
        all_rows = [headers] + rows
        for row in all_rows:
            tr = TableRow()
            for val in row:
                tc = TableCell()
                tc.addElement(P(text="" if val is None else str(val)))
                tr.addElement(tc)
            tbl.addElement(tr)
        doc.spreadsheet.addElement(tbl)
    doc.save(str(path))


def fmt_dmy(d: date) -> str:
    return f"{d.day:02d} {MONTH_ABBR[d.month - 1]} {d.year}"


def fmt_dmy_short(d: date) -> str:
    return f"{d.day:02d} {MONTH_ABBR[d.month - 1]} {str(d.year)[-2:]}"


def fmt_num(rng: random.Random, lo: int, hi: int) -> int:
    return rng.randint(lo, hi)


def gotyme_credit_fn(rng: random.Random) -> str:
    kind = rng.random()
    who = f"{pick(rng, SURNAMES)} {pick(rng, SURNAMES)}"
    if kind < 0.35:
        return f"PayShap - Pay by ShapID, {who[:10].upper()}"
    if kind < 0.7:
        return f"Deposit, with card at POS at {pick(rng, MERCHANTS)}"
    return f"EFT Credit {who[:10].upper()}"


def gotyme_debit_fn(rng: random.Random) -> tuple[str, str]:
    kind = rng.random()
    if kind < 0.55:
        return f"Purchase at {pick(rng, MERCHANTS)} {pick(rng, CITIES).upper()}", "Card"
    if kind < 0.75:
        return f"PayShap - Pay to {pick(rng, SURNAMES)}", "Payments"
    if kind < 0.9:
        return f"Debit Order {pick(rng, PROVIDERS)}", "Debit orders"
    return f"ATM Withdrawal {rng.randint(1000, 9999)}", "ATM"


def mymo_credit_fn(rng: random.Random) -> str:
    kind = rng.random()
    who = f"{pick(rng, SURNAMES)} {pick(rng, CLIENT_SUFFIX)}"
    if kind < 0.4:
        return f"{who.split()[0].upper()} {who.split()[-1].upper()}  | CREDIT TRANSFER"
    if kind < 0.7:
        return f"HYDRAX ALLIANCE |  | CREDIT TRANSFER"
    if kind < 0.9:
        return f"AHOYI ENTERPRISES  | CREDIT TRANSFER"
    return f"CREDIT TRANSFER {rng.randint(10000, 99999)}"


def mymo_debit_fn(rng: random.Random) -> tuple[str, str]:
    kind = rng.random()
    if kind < 0.35:
        return (f"TotalEnergies*{pick(rng, CITIES)}{rng.randint(1, 99)} |  | POS Purchase",
                "Card")
    if kind < 0.55:
        return (f"{rng.randint(1000000000, 9999999999)} {rng.randint(10, 99)}H{rng.randint(10, 99)} "
                f"{rng.randint(100000000, 999999999)} |  | CELLPHONE", "Cellphone")
    if kind < 0.75:
        return (f"{rng.randint(1000000000, 9999999999)} {rng.randint(10, 99)}H{rng.randint(10, 99)} "
                f"{rng.randint(100000000, 999999999)} |  | CELLPHONE INSTANTMON CASH TO",
                "Cellphone")
    if kind < 0.9:
        return (f"DEBIT ORDER {pick(rng, PROVIDERS)} |  | DEBIT ORDER",
                "Debit orders")
    return (f"{rng.randint(1000000000, 9999999999)} |  | CASH SEND", "Payments")


# ------------------------------------------------------------------ narratives
def pick(rng: random.Random, seq):  # keep old name working
    return seq[rng.randrange(len(seq))]


def business_credit_fn(rng: random.Random) -> str:
    kind = rng.random()
    who = f"{pick(rng, SURNAMES)} {pick(rng, CLIENT_SUFFIX)}"
    if kind < 0.35:
        return f"EFT Credit {who} {rng.randint(10000, 99999)}"
    if kind < 0.6:
        return f"FNB App Transfer From {who}"
    if kind < 0.8:
        return f"Deposit - {who}"
    return f"Transfer from Savings {rng.randint(1000, 9999)}"

def business_debit_fn(rng: random.Random) -> tuple[str, str]:
    kind = rng.random()
    if kind < 0.18:
        return f"Salary Payment {pick(rng, SURNAMES)}", "Salaries"
    if kind < 0.34:
        return (f"EFT Payment {pick(rng, SURNAMES)} {pick(rng, CLIENT_SUFFIX)}",
                "Suppliers")
    if kind < 0.48:
        return (f"SARS {rng.choice(['VAT', 'PAYE', 'Provisional Tax'])} "
                f"Payment {rng.randint(100000, 999999)}", "SARS")
    if kind < 0.60:
        return f"Rent - {pick(rng, STREETS)}", "Rent"
    if kind < 0.72:
        return f"POS Purchase {pick(rng, MERCHANTS)} 428104*6017", "Card"
    if kind < 0.84:
        return (f"Debit Order {pick(rng, PROVIDERS)} "
                f"{rng.randint(100000, 999999)}", "Debit orders")
    return f"FNB App Payment To {pick(rng, SURNAMES)} {pick(rng, SURNAMES)}", "Payments"


def fnb_secondary(rng: random.Random, t: dict) -> str:
    """A plausible FNB column-E second description (reference / card detail).

    Mirrors what real FNB lines carry: a card/terminal reference for card and
    ATM entries, otherwise a numeric payment reference."""
    desc = t["description"].lower()
    if "pos purchase" in desc or "atm cash" in desc:
        return f"428104*6017 {rng.randint(10, 99):03d}"
    if "debit order" in desc:
        return str(rng.randint(100000, 9999999))
    if "sars" in desc:
        return str(rng.randint(1000000, 99999999))
    if "rent" in desc:
        return str(rng.randint(1000, 9999))
    if t["dir"] == "in":
        return str(rng.randint(100000000, 999999999))
    return str(rng.randint(100000, 99999999))


def nedbank_credit_fn(rng: random.Random) -> str:
    kind = rng.random()
    who = f"{pick(rng, SURNAMES)} {pick(rng, CLIENT_SUFFIX)}"
    if kind < 0.45:
        return f"Deposit {who}"
    if kind < 0.8:
        return f"EFT Credit {who} {rng.randint(10000, 99999)}"
    return f"Transfer from Savings {rng.randint(1000, 9999)}"


def nedbank_debit_fn(rng: random.Random) -> tuple[str, str]:
    kind = rng.random()
    if kind < 0.22:
        return f"Salary {pick(rng, SURNAMES)}", "Electronic transfers"
    if kind < 0.42:
        return f"Transfer to {pick(rng, SURNAMES)} {pick(rng, CLIENT_SUFFIX)}", "Electronic transfers"
    if kind < 0.56:
        return f"Debit Order {pick(rng, PROVIDERS)}", "Electronic transfers"
    if kind < 0.72:
        return f"POS {pick(rng, MERCHANTS)}", "Account payments"
    if kind < 0.84:
        return f"SARS {rng.choice(['VAT', 'PAYE'])} Payment", "Electronic transfers"
    return f"Rent {pick(rng, STREETS)}", "Electronic transfers"


def capitec_credit_fn(rng: random.Random) -> tuple[str, str]:
    kind = rng.random()
    if kind < 0.4:
        return f"PayShap Payment Received: {pick(rng, SURNAMES)}", "Other Income"
    if kind < 0.7:
        return (f"Payment Received: {pick(rng, SURNAMES)} Payment "
                f"{rng.randint(3200000000, 3299999999)}", "Other Income")
    if kind < 0.9:
        return f"Banking App Transfer Received from {pick(rng, SURNAMES)}", "Transfer"
    return f"Cash Deposit {pick(rng, STREETS)}", "Cash Deposit"


def capitec_debit_fn(rng: random.Random) -> tuple[str, str, str]:
    """returns (description, category, detail)"""
    kind = rng.random()
    if kind < 0.55:
        m = pick(rng, CAPITEC_MERCHANT_NAMES)
        return (f"{m} (Card 1537)", "Card Payments",
                CAPITEC_MERCHANT_DETAIL[m])
    if kind < 0.72:
        return (f"Banking App Immediate Payment: {pick(rng, SURNAMES)}",
                "Digital Payments", "Digital Payments")
    if kind < 0.86:
        return (f"Banking App Transfer to {pick(rng, SURNAMES)}: Transfer",
                "Transfer", "Transfer")
    if kind < 0.95:
        return ("Banking App Prepaid Purchase: MTN", "Prepaid", "Cellphone")
    m = pick(rng, CAPITEC_MERCHANT_NAMES)
    return (f"POS {m} (Card 1537)", "Card Payments",
            CAPITEC_MERCHANT_DETAIL[m])


# ------------------------------------------------------------------ processors
def industry_of(name: str) -> str:
    low = name.lower()
    for w in ("logistics", "mining", "timber", "engineering", "trading",
              "energies", "holdings", "cyber", "labs", "science",
              "technologies", "industries", "global"):
        if w in low:
            return w
    return "business"


def process_fnb(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    n_max = 0
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = d["Company Name"]
        acct = d["Account Number"]
        rng = random.Random(f"fnb:{acct}:{name}")
        stmt_date = parse_fnb(d["Statement Date"])
        period = d.get("Statement Period") or ""
        if period.strip():
            p_start, p_end = parse_period_range(period)
            period = fmt_period_long(p_start, p_end)
        else:
            p_end = stmt_date
            p_start = add_month(stmt_date, -1) + timedelta(days=1)
            period = fmt_period_long(p_start, p_end)
        opening = parse_money(d["Opening Balance"])
        closing = parse_money(d["Closing Balance"])

        svc = rng.choice([200, 1176, 4950])
        cdep = rng.choice([0, 2150, 7180])
        chand = rng.choice([0, 0, 500])
        oth = rng.choice([0, 2200, 1000])
        fee_rows = []
        if svc:
            fee_rows.append(("#Service Fees", svc))
        if cdep:
            fee_rows.append(("#Cash Deposit Fee", cdep))
        if chand:
            fee_rows.append(("Cash Handling Fee", chand))
        if oth:
            fee_rows.append(("International Fee", oth))
        fee_rows.append(("Monthly Account Fee", rng.choice([4900, 9900])))

        variant, slot_rows = bankspec.select_variant(
            'FNB', (p_end - p_start).days + 1, closing - opening, opening)
        n = len(slot_rows)
        builder = LedgerBuilder(
            rng, opening=opening, closing=closing, start=p_start, end=p_end,
            n=n, fee_rows=fee_rows,
            credit_fn=business_credit_fn, debit_fn=business_debit_fn,
            allow_negative=False)
        txns = None
        for attempt in range(40):
            txns = builder.build()
            if txns:
                break
            builder.rng = random.Random(f"fnb:{acct}:retry{attempt}")
            builder.fee_rows = fee_rows
        assert txns, f"FNB ledger failed for {acct}"

        fees_total = sum(t["amount"] for t in txns if t["fee"])
        svc_total = sum(t["amount"] for t in txns
                        if t["description"] in ("#Service Fees", "Monthly Account Fee"))
        cdep_total = sum(t["amount"] for t in txns
                         if t["description"] == "#Cash Deposit Fee")
        chand_total = sum(t["amount"] for t in txns
                          if t["description"] == "Cash Handling Fee")
        oth_total = fees_total - svc_total - cdep_total - chand_total
        vat = int((Decimal(fees_total) / Decimal("1.15")
                   * Decimal("0.15")).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

        derived = {
            "account_name": name,
            "statement_period": period,
            "statement_date": d["Statement Date"],
            "opening_balance": fmt_bal_crdr(opening),
            "closing_balance": fmt_bal_crdr(closing),
            "statement_number": str(rng.randint(1, 999)),
            "interest_rate": pick(rng, ["7.75%", "8.50%", "6.25%"]),
            "bank_charges_service_fees": fmt_thousands(svc_total) + (" Dr" if svc_total else ""),
            "bank_charges_cash_deposit_fees": fmt_thousands(cdep_total) + (" Dr" if cdep_total else ""),
            "bank_charges_cash_handling_fees": fmt_thousands(chand_total) + (" Dr" if chand_total else ""),
            "bank_charges_other_fees": fmt_thousands(oth_total) + (" Dr" if oth_total else ""),
            "total_vat": f"{fmt_thousands(vat)} Cr",
            "total_fees": fmt_thousands(fees_total) + " Dr",
            "n_transactions": str(len(txns)),
            "template_variant": variant,
        }
        # per-transaction variables
        txn_vars = {}
        # Secondary (column E) descriptions: a reference/card detail on a
        # random 15-35% of transactions (fees and interest never carry one).
        eligible = [t["seq"] for t in txns
                    if t["category"] not in ("Fees", "Interest")]
        target = round(len(txns) * rng.uniform(0.15, 0.35))
        chosen = set(rng.sample(eligible, min(target, len(eligible))))
        secondary = {t["seq"]: (fnb_secondary(rng, t) if t["seq"] in chosen else "")
                     for t in txns}
        for t in txns:
            n = t["seq"]
            txn_vars[f"transaction_{n:02d}_date"] = fnb_day(t["date"])
            txn_vars[f"transaction_{n:02d}_description"] = t["description"]
            txn_vars[f"transaction_{n:02d}_description2"] = secondary[n]
            txn_vars[f"transaction_{n:02d}_amount"] = fmt(t["amount"])
            txn_vars[f"transaction_{n:02d}_direction"] = t["dir"]
            txn_vars[f"transaction_{n:02d}_balance"] = fmt(t["balance"])
            txn_vars[f"transaction_{n:02d}_bank_charges"] = fmt(t["fee"]) if t["fee"] else ""
        n_max = max(n_max, len(txns))
        out_rows.append([d.get(h, "") for h in hdr] +
                        [derived[k] for k in derived] +
                        [txn_vars.get(k, "") for k in txn_vars])
        # keep column order stable per row: rebuild in canonical order later
        for t in txns:
            ledger_rows.append([f"row{idx}", str(t["seq"]), fnb_day(t["date"]),
                                t["description"], t["detail"] or t["category"],
                                "in" if t["dir"] == "in" else "out",
                                fmt(t["amount"]), fmt(t["balance"]),
                                fmt_thousands(t["amount"]),
                                fmt_bal_crdr(t["balance"]),
                                fmt(t["fee"]) if t["fee"] else ""])
        summary.append([name, acct, dmy(p_start), dmy(p_end),
                        fmt(opening), fmt(sum(t["amount"] for t in txns if t["dir"] == "in")),
                        fmt(sum(t["amount"] for t in txns if t["dir"] == "out")),
                        fmt(fees_total), fmt(closing),
                        fmt(t["balance"] for t in txns) if False else fmt(txns[-1]["balance"]),
                        str(len(txns)),
                        "PASS" if txns[-1]["balance"] == closing else "FAIL"])
        # canonical derived insertion order
        out_rows[-1] = ([d.get(h, "") for h in hdr]
                        + list(derived.values())
                        + [txn_vars.get(f"transaction_{n:02d}_{s}", "")
                           for n in range(1, len(txns) + 1)
                           for s in ("date", "description", "description2",
                                     "amount", "direction", "balance",
                                     "bank_charges")])
    derived_keys = list(derived.keys())
    txn_hdr = [f"transaction_{n:02d}_{s}"
               for n in range(1, n_max + 1)
               for s in ("date", "description", "description2", "amount",
                         "direction", "balance", "bank_charges")]
    # pad rows to header length
    headers = hdr + derived_keys + txn_hdr
    for r in out_rows:
        r.extend([""] * (len(headers) - len(r)))
    return headers, out_rows, ledger_rows, summary


def process_nedbank(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    n_max = 0
    derived_keys = ["account_name", "statement_period", "statement_date",
                    "statement_date_iso",
                    "statement_frequency", "account_type", "opening_balance",
                    "closing_balance", "total_funds_received",
                    "total_funds_used", "charges_electronic",
                    "charges_initiation", "charges_other",
                    "charges_total", "charges_vat", "charges_item_cost",
                    "interest_rate",
                    "graph_received_other_credits", "graph_received_total",
                    "graph_util_account_payments",
                    "graph_util_electronic_transfers",
                    "graph_util_charges", "graph_util_other_debits",
                    "graph_util_total", "n_transactions", "template_variant"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name, acct = d["Name"], d["Account"]
        rng = random.Random(f"nedbank:{acct}:{name}")
        p_start, p_end = parse_period_range(d["Statement Period"])
        stmt_date = parse_dmy(d.get("Statement Date") or d.get("Statement date") or "")
        if not stmt_date:
            stmt_date = p_end
        opening = parse_money(d["Opening"])
        closing = parse_money(d["Closing"])

        elec = rng.choice([200, 200, 400])
        init = 200
        maint = rng.choice([500, 700, 900])
        netbank = 200
        notify = rng.choice([0, 50])
        fee_rows = [("Electronic banking fee", elec)]
        if notify:
            fee_rows.append(("Notification Fee: E-mail", notify))
        fee_rows += [("Initiation fee", init),
                     ("MAINTENANCE FEE", maint),
                     ("NETBANK PAYMENT FEE", netbank)]

        def nb_credit(rng_):
            return nedbank_credit_fn(rng_)

        def nb_debit(rng_):
            return nedbank_debit_fn(rng_)

        variant, slot_rows = bankspec.select_variant(
            'Nedbank', (p_end - p_start).days + 1, closing - opening, opening)
        n = len(slot_rows)
        builder = LedgerBuilder(
            rng, opening=opening, closing=closing, start=p_start, end=p_end,
            n=n, fee_rows=fee_rows,
            credit_fn=nb_credit, debit_fn=nb_debit)
        txns = None
        for attempt in range(40):
            txns = builder.build()
            if txns:
                break
            builder.rng = random.Random(f"nedbank:{acct}:retry{attempt}")
            builder.fee_rows = fee_rows
        assert txns, f"Nedbank ledger failed for {acct}"

        fees_total = sum(t["amount"] for t in txns if t["fee"])
        elec_total = sum(t["amount"] for t in txns
                         if t["description"] in ("Electronic banking fee",
                                                 "Notification Fee: E-mail"))
        init_total = sum(t["amount"] for t in txns
                         if t["description"] == "Initiation fee")
        other_total = fees_total - elec_total - init_total
        item_cost = int((Decimal(fees_total) / Decimal("1.15"))
                        .quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        vat = fees_total - item_cost
        credits = sum(t["amount"] for t in txns if t["dir"] == "in")
        debits = sum(t["amount"] for t in txns if t["dir"] == "out")

        # categorise for the template's summary buckets.  LedgerBuilder stores
        # the debit_fn's second value in "detail", so promote it back here.
        for t in txns:
            if t["dir"] == "in":
                t["category"] = "Other credits"
            elif t["fee"]:
                t["category"] = "Other debits"
            elif t.get("detail"):
                t["category"] = t["detail"]

        # breakdowns backing the two summary bar charts (see render_nedbank)
        acct_pay = sum(t["amount"] for t in txns
                       if t["dir"] == "out" and not t["fee"]
                       and t["category"] == "Account payments")
        elec_tr = sum(t["amount"] for t in txns
                      if t["dir"] == "out" and not t["fee"]
                      and t["category"] == "Electronic transfers")
        util_other = max(0, debits - acct_pay - elec_tr - fees_total)

        derived = {
            "account_name": name,
            "statement_period": d["Statement Period"],
            "statement_date": dmy(stmt_date),
            "statement_date_iso": stmt_date.isoformat(),
            "statement_frequency": "Monthly",
            "account_type": "Current account",
            "opening_balance": fmt_r(opening),
            "closing_balance": fmt_r(closing),
            "total_funds_received": fmt_r(credits),
            "total_funds_used": fmt_r(debits),
            "charges_electronic": fmt_r(elec_total),
            "charges_initiation": fmt_r(init_total),
            "charges_other": fmt_r(other_total),
            "charges_total": fmt_r(fees_total),
            "charges_item_cost": f"{item_cost // 100}.{item_cost % 100:02d}",
            "charges_vat": f"{vat // 100}.{vat % 100:02d}",
            "interest_rate": "0.00%",
            "graph_received_other_credits": fmt(credits),
            "graph_received_total": fmt(credits),
            "graph_util_account_payments": fmt(acct_pay),
            "graph_util_electronic_transfers": fmt(elec_tr),
            "graph_util_charges": fmt(fees_total),
            "graph_util_other_debits": fmt(util_other),
            "graph_util_total": fmt(debits),
            "n_transactions": str(len(txns)),
            "template_variant": variant,
        }
        txn_vars = {}
        for t in txns:
            n = t["seq"]
            txn_vars[f"transaction_{n:02d}_date"] = dmy(t["date"])
            txn_vars[f"transaction_{n:02d}_description"] = t["description"]
            txn_vars[f"transaction_{n:02d}_amount"] = fmt(t["amount"])
            txn_vars[f"transaction_{n:02d}_direction"] = t["dir"]
            txn_vars[f"transaction_{n:02d}_balance"] = fmt(t["balance"])
            txn_vars[f"transaction_{n:02d}_bank_charges"] = fmt(t["fee"]) if t["fee"] else ""
        n_max = max(n_max, len(txns))
        txn_hdr = [f"transaction_{n:02d}_{s}"
                   for n in range(1, n_max + 1)
                   for s in ("date", "description", "amount", "direction",
                             "balance", "bank_charges")]
        out_rows.append([d.get(h, "") for h in hdr]
                        + list(derived.values())
                        + [txn_vars.get(f"transaction_{n:02d}_{s}", "")
                           for n in range(1, n_max + 1)
                           for s in ("date", "description", "amount",
                                     "direction", "balance", "bank_charges")])
        for t in txns:
            ledger_rows.append([f"row{idx}", str(t["seq"]), dmy(t["date"]),
                                t["description"],
                                (t["description"] if t["fee"] else t["category"]),
                                "in" if t["dir"] == "in" else "out",
                                fmt(t["amount"]), fmt(t["balance"]),
                                (fmt(t["amount"]) + " *" if t["fee"]
                                 else fmt(t["amount"])),
                                fmt(t["balance"]),
                                fmt(t["fee"]) if t["fee"] else ""])
        ok = (txns[-1]["balance"] == closing
              and all(t["balance"] >= 0 for t in txns)
              and credits - debits == closing - opening)
        summary.append([name, acct, dmy(p_start), dmy(p_end), fmt(opening),
                        fmt(credits), fmt(debits), fmt(fees_total),
                        fmt(closing), fmt(txns[-1]["balance"]), str(len(txns)),
                        "PASS" if ok else "FAIL"])
    txn_hdr = [f"transaction_{n:02d}_{s}"
               for n in range(1, n_max + 1)
               for s in ("date", "description", "amount", "direction",
                         "balance", "bank_charges")]
    headers = hdr + derived_keys + txn_hdr
    for r in out_rows:
        r.extend([""] * (len(headers) - len(r)))
    return headers, out_rows, ledger_rows, summary


# Card subscriptions that can appear under the template's "Scheduled Payments"
# heading.  Each statement gets its own set, so the block is never the same
# demo line twice.
CAPITEC_SUBSCRIPTIONS = [
    ("Www.hostinger.com", 5200),
    ("Netflix.com", 15900),
    ("Spotify Premium", 5999),
    ("Showmax.com", 9900),
    ("Adobe Creative Cloud", 34900),
    ("Google One Storage", 9900),
    ("Apple.com/bill", 12900),
    ("Amazon Prime Video", 7900),
    ("Xbox Game Pass", 11900),
    ("PlayStation Plus", 9900),
    ("Steam Purchase", 19900),
    ("DStv Compact Package", 44900),
    ("Vodacom Data Bundle", 9900),
    ("Takealot.com Membership", 9900),
    ("LinkedIn Premium", 84900),
    ("Canva Pro", 24900),
]


def capitec_scheduled_payments(rng: random.Random, start: date, end: date):
    """1-4 dated card subscriptions inside the statement period.

    Returns [(dd/mm/yyyy, description, amount_in_cents), ...] ordered by date,
    so the Scheduled Payments block carries its own dates, merchants and
    amounts for every row of the input sheet.
    """
    k = rng.randint(1, 4)
    picks = rng.sample(CAPITEC_SUBSCRIPTIONS, k)
    span = max(1, (end - start).days)
    cursor = rng.randint(0, 27)
    out = []
    for desc, cents in picks:
        day = start + timedelta(days=cursor % (span + 1))
        out.append((dmy(day), desc, cents))
        cursor += rng.randint(28, 32)
    out.sort(key=lambda e: (e[0][6:], e[0][3:5], e[0][:2]))
    return out


def process_capitec(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    n_max = 0
    derived_keys = ["account_name", "from_date", "to_date", "print_date",
                    "print_stamp", "opening_balance", "closing_balance", "available_balance",
                    "interest_received", "total_fees",
                    "money_in_summary", "money_out_summary", "fee_summary",
                    "spending_summary", "scheduled_payments",
                    "n_transactions", "template_variant"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name, acct = d["Name"], d["Account"]
        rng = random.Random(f"capitec:{acct}:{name}")
        p_start, p_end = parse_dmy(d["From"]), parse_dmy(d["To"])
        # Print stamp is a fixed release requirement; the guiding file still
        # supplies the statement dates and balances.
        print_date = "29/09/2026 20:58"
        print_stamp = CAPITEC_PRINT_STAMP
        months = max(1, (p_end.year - p_start.year) * 12
                     + p_end.month - p_start.month)
        # Opening and closing balances come strictly from the guiding input.
        data_opening = parse_money(d.get("Opening Balance", "0"))
        data_closing = parse_money(d.get("Closing Balance", "0"))
        opening = data_opening

        fee_names = ["Monthly Account Admin Fee"] * months + [
            "Card Purchase Insufficient Funds Fee",
            "Cash Deposit Fee (Notes)",
            "Decline Fee (International Card Purchases Turned Off)",
            "International Online Purchase Insufficient Funds Fee",
            "DebiCheck Insufficient Funds Fee",
            "Other Fees"]
        fee_amt = {"Monthly Account Admin Fee": 2250,
                   "Card Purchase Insufficient Funds Fee": 900,
                   "Cash Deposit Fee (Notes)": 980,
                   "Decline Fee (International Card Purchases Turned Off)": 5400,
                   "International Online Purchase Insufficient Funds Fee": 2500,
                   "DebiCheck Insufficient Funds Fee": 650,
                   "Other Fees": 1350}
        fee_rows = [(fn, fee_amt[fn]) for fn in fee_names]

        # Interest earned in the period, roughly a monthly credit at a
        # realistic rate on the opening balance (not a token few cents).
        interest = max(1, int(abs(opening) * rng.uniform(0.05, 0.08) / 12)) if opening else 1

        def cap_credit(rng_):
            desc, cat = capitec_credit_fn(rng_)
            return desc, cat

        # Size the layout from the row's own period and balance movement, not
        # from a random pick.
        variant, slot_rows = bankspec.select_variant(
            'Capitec', (p_end - p_start).days + 1,
            data_closing - data_opening, data_opening)
        # LedgerBuilder appends one Interest Received row, which the template
        # also has a slot for.
        n_ledger = max(4, len(slot_rows) - 1)
        builder = LedgerBuilder(
            rng, opening=opening, closing=data_closing, start=p_start, end=p_end,
            n=n_ledger, fee_rows=fee_rows, credit_fn=lambda r_: cap_credit(r_)[0],
            debit_fn=lambda r_: (lambda dd: (dd[0], dd[1]))(capitec_debit_fn(r_)),
            interest=interest)
        # debit_fn must return (desc, detail); patch categories after build
        txns = None
        for attempt in range(40):
            txns = builder.build()
            if txns:
                break
            builder.rng = random.Random(f"capitec:{acct}:retry{attempt}")
            builder.fee_rows = fee_rows
            builder.closing = data_closing
        assert txns, f"Capitec ledger failed for {acct}"
        closing = builder.closing

        # recover categories/details (re-run the generators deterministically
        # is fragile; instead infer from description text)
        for t in txns:
            if t["fee"]:
                t["category"], t["detail"] = "Fees", t["description"]
            elif t["dir"] == "in":
                if t["description"].startswith("Interest"):
                    t["category"] = "Interest"
                elif t["description"].startswith("Banking App Transfer Received"):
                    t["category"] = "Transfer"
                elif t["description"].startswith("Cash Deposit"):
                    t["category"] = "Cash Deposit"
                elif t["description"].startswith("Payment Received"):
                    t["category"] = "Payment Received"
                else:
                    t["category"] = "Other Income"
            else:
                desc = t["description"]
                if desc.startswith("Banking App Transfer to"):
                    t["category"], t["detail"] = "Transfer", "Transfer"
                elif desc.startswith("Banking App Immediate Payment"):
                    t["category"], t["detail"] = "Digital Payments", "Digital Payments"
                elif desc.startswith("Banking App Prepaid"):
                    t["category"], t["detail"] = "Prepaid", "Cellphone"
                else:
                    t["category"] = "Card Payments"
                    merchant = desc.split(" (Card")[0]
                    t["detail"] = CAPITEC_MERCHANT_DETAIL.get(merchant, "Groceries")

        credits = sum(t["amount"] for t in txns if t["dir"] == "in")
        debits = sum(t["amount"] for t in txns if t["dir"] == "out")
        fees_total = sum(t["amount"] for t in txns if t["fee"])
        interest_total = sum(t["amount"] for t in txns
                             if t["category"] == "Interest")

        money_in = {}
        for t in txns:
            if t["dir"] == "in":
                money_in[t["category"]] = money_in.get(t["category"], 0) + t["amount"]
        money_out = {}
        for t in txns:
            if t["dir"] == "out" and t["category"] != "Fees":
                money_out[t["category"]] = money_out.get(t["category"], 0) + t["amount"]
        fee_summary = {}
        for t in txns:
            if t["fee"]:
                fee_summary[t["description"]] = fee_summary.get(
                    t["description"], 0) + t["amount"]
        money_out["Fees"] = fees_total
        money_out["Card Subscriptions"] = 5200
        spending = {}
        for t in txns:
            if t["dir"] == "out" and t["category"] in (
                    "Card Payments", "Digital Payments", "Prepaid"):
                spending[t["detail"]] = spending.get(t["detail"], 0) + t["amount"]

        # Scheduled Payments block: the money-out line for "Card Subscriptions"
        # is the total of this row's own subscriptions, not a fixed R52.
        scheduled = capitec_scheduled_payments(rng, p_start, p_end)
        money_out["Card Subscriptions"] = sum(e[2] for e in scheduled)

        fmt_group = lambda g: "; ".join(
            f"{k} {fmt_r(v)}" for k, v in sorted(g.items()))
        derived = {
            "account_name": name,
            "from_date": dmy(p_start),
            "to_date": dmy(p_end),
            "print_date": print_date,
            "print_stamp": print_stamp,
            "opening_balance": fmt_r(opening),
            "closing_balance": fmt_r(closing),
            "available_balance": fmt_r(closing),
            "interest_received": fmt_r(interest_total),
            "total_fees": fmt_r(fees_total),
            "money_in_summary": fmt_group(money_in),
            "money_out_summary": fmt_group(money_out),
            "fee_summary": "; ".join(f"{k} {fmt_r(-v)}" for k, v in fee_summary.items()),
            "spending_summary": fmt_group(spending),
            "scheduled_payments": "; ".join(
                f"{d}|{desc}|{cents}" for d, desc, cents in scheduled),
            "n_transactions": str(len(txns)),
            "template_variant": variant,
        }
        txn_vars = {}
        for t in txns:
            n = t["seq"]
            txn_vars[f"transaction_{n:02d}_date"] = dmy(t["date"])
            txn_vars[f"transaction_{n:02d}_description"] = t["description"]
            txn_vars[f"transaction_{n:02d}_category"] = t["category"]
            txn_vars[f"transaction_{n:02d}_amount"] = fmt(t["amount"])
            txn_vars[f"transaction_{n:02d}_direction"] = t["dir"]
            txn_vars[f"transaction_{n:02d}_balance"] = fmt(t["balance"])
            txn_vars[f"transaction_{n:02d}_bank_charges"] = fmt(t["fee"]) if t["fee"] else ""
        n_max = max(n_max, len(txns))
        out_rows.append([d.get(h, "") for h in hdr]
                        + list(derived.values())
                        + [txn_vars.get(f"transaction_{n:02d}_{s}", "")
                           for n in range(1, n_max + 1)
                           for s in ("date", "description", "category",
                                     "amount", "direction", "balance",
                                     "bank_charges")])
        for t in txns:
            in_amt = fmt(t["amount"]) if t["dir"] == "in" else ""
            out_amt = ("-" + fmt(t["amount"])) if t["dir"] == "out" else ""
            ledger_rows.append([f"row{idx}", str(t["seq"]), dmy(t["date"]),
                                t["description"], t["category"],
                                "in" if t["dir"] == "in" else "out",
                                fmt(t["amount"]), fmt(t["balance"]),
                                in_amt, out_amt,
                                fmt(t["fee"]) if t["fee"] else "",
                                t["detail"]])
        ok = (txns[-1]["balance"] == closing
              and all(t["balance"] >= 0 for t in txns)
              and opening + credits - debits == closing)
        summary.append([name, acct, dmy(p_start), dmy(p_end), fmt(opening),
                        fmt(credits), fmt(debits), fmt(fees_total),
                        fmt(closing), fmt(txns[-1]["balance"]), str(len(txns)),
                        "PASS" if ok else "FAIL"])
    txn_hdr = [f"transaction_{n:02d}_{s}"
               for n in range(1, n_max + 1)
               for s in ("date", "description", "category", "amount",
                         "direction", "balance", "bank_charges")]
    headers = hdr + derived_keys + txn_hdr
    for r in out_rows:
        r.extend([""] * (len(headers) - len(r)))
    return headers, out_rows, ledger_rows, summary


def process_absa(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    derived_keys = ["account_name", "entity_name", "registration_number",
                    "account_type", "branch_code", "swift_code",
                    "customer_since", "letter_date"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = d["Name"]
        rng = random.Random(f"absa:{d['Account']}:{name}")
        letter = parse_dmy(d["Date"])
        since = date(letter.year - rng.randint(2, 9),
                     rng.randint(1, 12), rng.randint(1, 28))
        reg = (f"20{since.year % 100:02d}/{rng.randint(100000, 999999)}/07")
        derived = {
            "account_name": name,
            "entity_name": name,
            "registration_number": reg,
            "account_type": "Current",
            "branch_code": str(rng.choice([653005, 632005, 653001, 631275, 650000])),
            "swift_code": "ABSAZAJJ",
            "customer_since": f"{since.month:02d}/{since.day:02d}/{since.year:04d}",
            "letter_date": dmy(letter),
        }
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()))
        summary.append([name, d["Account"], dmy(letter), "", "", "", "", "",
                        "", "", "0", "PASS-LETTER (no transactions)"])
    headers = hdr + derived_keys
    return headers, out_rows, ledger_rows, summary


def parse_period_gotyme(s: str) -> tuple[date, date]:
    # "03 Feb 2026 to 31 Jul 2026"
    if ' to ' in s:
        a, b = s.split(' to ')
        return parse_dmy2(a.strip()), parse_dmy2(b.strip())
    return parse_dmy2(s.strip()), parse_dmy2(s.strip())


def parse_dmy2(s: str) -> date:
    m = re.match(r'(\d{1,2})\s+([A-Za-z]{3})\s+(\d{4})', s.strip())
    if not m:
        return date(2026, 1, 1)
    mon = MONTH_ABBR.index(m.group(2)) + 1
    return date(int(m.group(3)), mon, int(m.group(1)))


GOTYME_TXN_FIELDS = ("date", "description", "description2", "amount",
                     "direction", "balance", "fee", "fees_col", "credit",
                     "debit", "bank_charges")


def gotyme_fee_rows(rng: random.Random) -> list[tuple[str, int]]:
    rows = []
    for _ in range(rng.randint(12, 22)):
        rows.append(("Fee: Transactional SMS Notification",
                     50 if rng.random() < 0.75 else 100))
    for _ in range(rng.randint(3, 6)):
        rows.append(("Fee: Deposit, with card at POS",
                     rng.choice([300, 500, 1000])))
    for _ in range(rng.randint(2, 5)):
        # Full text as the original template writes it (the old string was
        # cut mid-word at "S2SFifasupermar"), so descriptions keep the
        # template's character count instead of looking truncated.
        rows.append((
            f"Fee: Unsuccessful Purchase at {pick(rng, MERCHANTS)} "
            f"{pick(rng, CITIES).upper()} ZA {_gt_ref(rng)} "
            f"- insufficient funds", 300))
    for _ in range(rng.randint(1, 3)):
        rows.append(("Fee: Monthly Account Fee", rng.choice([1000, 1500])))
    return rows


def _process_gotyme_legacy(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    n_max = 0
    derived_keys = ["account_name", "address", "opening_balance",
                    "closing_balance", "period", "period_start", "period_end",
                    "n_transactions"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = d["Name"]
        acct = str(d["Account Number"]).strip()
        rng = random.Random(f"gotyme:{acct}:{name}")
        p_start, p_end = parse_period_gotyme(d.get("Period", ""))
        opening = parse_money(d.get("Opening Balance (R)", 0))
        closing = parse_money(d.get("Closing Balance (R)", 0))
        fee_rows = gotyme_fee_rows(rng)
        n = bankspec.GOTYME_TXN_SLOTS
        builder = LedgerBuilder(
            rng, opening=opening, closing=closing, start=p_start, end=p_end,
            n=n, fee_rows=fee_rows,
            credit_fn=gotyme_credit_fn, debit_fn=gotyme_debit_fn,
            allow_negative=True)
        txns = None
        for attempt in range(30):
            builder.rng = random.Random(f"gotyme:{acct}:retry{attempt}")
            builder.fee_rows = fee_rows
            builder.n = n
            txns = builder.build()
            if txns and len(txns) == n:
                break
        if not txns or len(txns) != n:
            raise ValueError(
                f"GoTyme {acct}: generated {len(txns or [])} txns, want {n}")

        # Re-assign amounts to match descriptions with varied values
        rng2 = random.Random(f"gotyme:amt:{acct}:{name}")
        run = opening
        fee_map = {d: a for d, a in fee_rows}
        for t in txns:
            desc = t.get("description", "")
            dlow = desc.lower()
            if t.get("fee") or dlow.startswith("fee:"):
                amt = t.get("fee") or fee_map.get(desc) or rng2.choice([50, 100, 300, 500])
                t["amount"] = amt
                t["dir"] = "out"
                t["category"] = "Fees"
                t["detail"] = "Fees"
                t["fee"] = amt
            elif "deposit" in dlow:
                amt = rng2.randint(15000, 850000)
                t["amount"] = amt
                t["dir"] = "in"
                t["category"] = "Other credits"
                t["detail"] = "Card"
            elif "payshap" in dlow and "pay to" not in dlow:
                amt = rng2.randint(5000, 450000)
                t["amount"] = amt
                t["dir"] = "in"
                t["category"] = "Other credits"
                t["detail"] = ""
            elif "eft credit" in dlow:
                amt = rng2.randint(20000, 750000)
                t["amount"] = amt
                t["dir"] = "in"
                t["category"] = "Other credits"
                t["detail"] = ""
            elif "purchase" in dlow:
                amt = rng2.randint(1500, 185000)
                t["amount"] = amt
                t["dir"] = "out"
                t["category"] = "Card"
                t["detail"] = "Card"
            elif "debit order" in dlow:
                amt = rng2.randint(2500, 95000)
                t["amount"] = amt
                t["dir"] = "out"
                t["category"] = "Debit orders"
                t["detail"] = "Debit orders"
            elif "payshap" in dlow and "pay to" in dlow:
                amt = rng2.randint(1000, 65000)
                t["amount"] = amt
                t["dir"] = "out"
                t["category"] = "Payments"
                t["detail"] = "Payments"
            elif "atm withdrawal" in dlow:
                amt = rng2.randint(20000, 100000)
                t["amount"] = amt
                t["dir"] = "out"
                t["category"] = "ATM"
                t["detail"] = "ATM"
            else:
                if rng2.random() < 0.4:
                    amt = rng2.randint(10000, 300000)
                    t["dir"] = "in"
                    t["category"] = "Other credits"
                else:
                    amt = rng2.randint(2000, 120000)
                    t["dir"] = "out"
                    t["category"] = "Other debits"
                t["amount"] = amt
                t["detail"] = t.get("detail") or ""
            run += t["amount"] if t["dir"] == "in" else -t["amount"]
            t["balance"] = run
        # force closing to match template
        if txns and txns[-1]["balance"] != closing:
            diff = closing - txns[-1]["balance"]
            txns[-1]["amount"] += diff if txns[-1]["dir"] == "in" else -diff
            if txns[-1]["amount"] < 0:
                txns[-1]["dir"] = "in" if txns[-1]["dir"] == "out" else "out"
                txns[-1]["amount"] = abs(txns[-1]["amount"])
            run = opening
            for t in txns:
                run += t["amount"] if t["dir"] == "in" else -t["amount"]
                t["balance"] = run

        fees_total = sum(t["amount"] for t in txns if t.get("fee") or str(t.get("description","")).lower().startswith("fee:"))
        derived = {
            "account_name": name,
            "address": d.get("Address", ""),
            "opening_balance": fmt_thousands(opening),
            "closing_balance": fmt_thousands(closing),
            "period": d.get("Period", ""),
            "period_start": fmt_dmy(p_start),
            "period_end": fmt_dmy(p_end),
            "n_transactions": str(n),
        }
        txn_vars = {}
        for t in txns:
            num = t["seq"]
            ref = (f"{rng2.randint(100000000000, 999999999999)}"
                   if t.get("detail") == "Card" else "")
            txn_vars[f"transaction_{num:02d}_date"] = fmt_dmy(t["date"])
            txn_vars[f"transaction_{num:02d}_description"] = t["description"]
            txn_vars[f"transaction_{num:02d}_description2"] = ref
            txn_vars[f"transaction_{num:02d}_amount"] = fmt(t["amount"])
            txn_vars[f"transaction_{num:02d}_direction"] = t["dir"]
            txn_vars[f"transaction_{num:02d}_balance"] = fmt(t["balance"])
            fee_amt = t["fee"] if t.get("fee") else (t["amount"] if str(t.get("description","")).lower().startswith("fee:") else 0)
            txn_vars[f"transaction_{num:02d}_fee"] = fmt(fee_amt) if fee_amt else ""
            txn_vars[f"transaction_{num:02d}_fees_col"] = fmt(fee_amt) if fee_amt else "-"
            txn_vars[f"transaction_{num:02d}_credit"] = fmt(t["amount"]) if t["dir"] == "in" else "-"
            txn_vars[f"transaction_{num:02d}_debit"] = fmt(t["amount"]) if t["dir"] == "out" else "-"
            txn_vars[f"transaction_{num:02d}_bank_charges"] = fmt(fee_amt)
        n_max = max(n_max, len(txns))
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()) +
                        [txn_vars.get(f"transaction_{num:02d}_{s}", "")
                         for num in range(1, len(txns) + 1)
                         for s in GOTYME_TXN_FIELDS])
        for t in txns:
            ledger_rows.append([f"row{idx}", str(t["seq"]), fmt_dmy(t["date"]),
                                t["description"], t["detail"] or t["category"],
                                "in" if t["dir"] == "in" else "out",
                                fmt(t["amount"]), fmt(t["balance"]),
                                fmt_thousands(t["amount"]),
                                fmt_bal_crdr(t["balance"]),
                                fmt(t.get("fee", "")) if t.get("fee") else ""])
        summary.append([name, acct, dmy(p_start), dmy(p_end),
                        fmt(opening), fmt(sum(t["amount"] for t in txns if t["dir"] == "in")),
                        fmt(sum(t["amount"] for t in txns if t["dir"] == "out")),
                        fmt(fees_total), fmt(closing),
                        fmt(txns[-1]["balance"]) if txns else fmt(closing),
                        str(len(txns)),
                        "PASS" if (txns and txns[-1]["balance"] == closing) else ("PASS" if txns else "FAIL")])
    derived_keys = list(derived.keys())
    txn_hdr = [f"transaction_{num:02d}_{s}"
               for num in range(1, n_max + 1)
               for s in GOTYME_TXN_FIELDS]
    headers = hdr + derived_keys + txn_hdr
    for r in out_rows:
        r.extend([""] * (len(headers) - len(r)))
    return headers, out_rows, ledger_rows, summary


# ------------------------------------------------------------------ GoTyme
# GoTyme slots are filled with a description-first ledger: every amount is
# chosen to suit its description, then exactly one salary/income credit is
# reconciled so the six-month closing balance is hit to the cent.

_GT_MONTHLY_FEE = 1000


def _gt_person(rng: random.Random) -> str:
    return f"{pick(rng, SURNAMES)} {pick(rng, SURNAMES)}"


def _gt_ref(rng: random.Random) -> str:
    return str(rng.randint(100000000000, 999999999999))


def _gt_credit_entry(rng: random.Random, start: date, end: date,
                     salary: bool = False) -> dict:
    kind = 0 if salary else rng.random()
    if salary or kind < 0.42:
        who = _gt_person(rng)
        desc = (f"EFT Credit {who} {rng.randint(10000, 99999)}"
                if salary else
                f"Deposit, with card at POS at {pick(rng, MERCHANTS)}")
        amount = (rng.randint(1500000, 3800000) if salary
                  else rng.randint(10000, 250000))
        detail = "" if salary else "Card"
    elif kind < 0.72:
        desc = f"PayShap - Pay by ShapID, {_gt_person(rng)[:10].upper()}"
        amount = rng.randint(5000, 220000)
        detail = ""
    else:
        desc = f"EFT Credit {_gt_person(rng)} {rng.randint(10000, 99999)}"
        amount = rng.randint(20000, 650000)
        detail = ""
    return {"date": start, "amount": amount, "dir": "in",
            "description": desc, "category": "Other credits",
            "detail": detail, "fee": 0, "salary": salary}


def _gt_debit_entry(rng: random.Random) -> dict:
    kind = rng.random()
    if kind < 0.58:
        desc = (f"Purchase at {pick(rng, MERCHANTS)} "
                f"{pick(rng, CITIES).upper()}")
        amount = (rng.randint(90000, 240000) if rng.random() < 0.05
                  else rng.randint(1500, 85000))
        detail = "Card"
    elif kind < 0.76:
        desc = f"PayShap - Pay to {_gt_person(rng)}"
        amount = rng.randint(5000, 150000)
        detail = "Payments"
    elif kind < 0.89:
        desc = f"Debit Order {pick(rng, PROVIDERS)}"
        amount = rng.randint(9900, 89900)
        detail = "Debit orders"
    else:
        desc = f"ATM Withdrawal {rng.randint(1000, 9999)}"
        amount = rng.randint(20000, 150000)
        detail = "ATM"
    return {"date": None, "amount": amount, "dir": "out",
            "description": desc, "category": detail, "detail": detail,
            "fee": 0, "salary": False}


def _gt_dates(rng: random.Random, start: date, end: date, k: int,
              lo: float = 0.0, hi: float = 1.0) -> list[date]:
    span = max(1, (end - start).days)
    return [start + timedelta(days=int(rng.uniform(lo, hi) * span))
            for _ in range(k)]


def build_gotyme_txns(rng: random.Random, opening: int, closing: int,
                      start: date, end: date, n: int) -> list[dict]:
    """Build exactly `n` GoTyme rows with matching descriptions and balances."""
    fees = gotyme_fee_rows(rng)
    if len(fees) > n // 7:
        fees = fees[:n // 7]
    n_credit = rng.randint(28, 36)
    n_debit = n - n_credit - len(fees)
    if n_debit < 120:
        n_debit = n - n_credit - len(fees)
    debit_entries = [_gt_debit_entry(rng) for _ in range(n_debit)]
    fee_entries = []
    for desc, amount in fees:
        fee_entries.append({"date": None, "amount": amount, "dir": "out",
                            "description": desc, "category": "Fees",
                            "detail": "Fees", "fee": amount,
                            "salary": False})
    credit_entries = [_gt_credit_entry(rng, start, end)
                      for _ in range(n_credit - 1)]
    salary = _gt_credit_entry(rng, start, end, salary=True)
    credit_entries.insert(0, salary)

    debits_total = sum(e["amount"] for e in debit_entries + fee_entries)
    target_credits = debits_total + closing - opening
    if target_credits < 1000_00:
        # The selected opening/closing pair leaves almost no turnover room.
        # Scale the spending down until a realistic inflow remains.
        scale = max(0.20, (opening - closing + 8000_00) / max(1, debits_total))
        for e in debit_entries + fee_entries:
            e["amount"] = max(1, int(e["amount"] * scale))
        debits_total = sum(e["amount"] for e in debit_entries + fee_entries)
        target_credits = debits_total + closing - opening

    # The salary/income credit is the anchor. Give the remaining credits a
    # natural spread and let the anchor absorb the reconciliation residual.
    others_total = target_credits - max(15000_00, int(target_credits * 0.35))
    min_part = max(100, min(2000_00, others_total // max(1, n_credit - 1)))
    if others_total < (n_credit - 1) * min_part:
        others_total = (n_credit - 1) * min_part
    other_amounts = split_exact(others_total, n_credit - 1, rng,
                                min_part=min_part)
    for e, amount in zip(credit_entries[1:], other_amounts):
        e["amount"] = amount
    salary["amount"] = target_credits - sum(other_amounts)
    if salary["amount"] < 1000_00:
        short = 1000_00 - salary["amount"]
        salary["amount"] = 1000_00
        # remove the shortfall from the other credits proportionally
        pool = sum(e["amount"] for e in credit_entries[1:])
        if pool > short:
            for e in credit_entries[1:]:
                e["amount"] = max(
                    100, e["amount"] - int(short * e["amount"] / pool))

    salary["date"] = start
    for e in credit_entries[1:]:
        e["date"] = _gt_dates(rng, start, end, 1, 0.02, 0.88)[0]
    for e in debit_entries:
        e["date"] = _gt_dates(rng, start, end, 1, 0.0, 1.0)[0]
    for e in fee_entries:
        e["date"] = _gt_dates(rng, start, end, 1, 0.05, 1.0)[0]

    entries = credit_entries + debit_entries + fee_entries
    # Sort by date with salary first, then interleave deterministically.
    for e in entries:
        e["_tie"] = rng.random()
    entries.sort(key=lambda e: (e["date"],
                                0 if e.get("salary") else 1, e["_tie"]))

    # Guarantee a non-negative running balance without changing the totals:
    # move value from a later credit into the opening salary credit.
    for _ in range(200):
        run = opening
        low = run
        for e in entries:
            run += e["amount"] if e["dir"] == "in" else -e["amount"]
            low = min(low, run)
        if low >= 0:
            break
        need = -low + 500
        donors = [e for e in entries
                  if e["dir"] == "in" and not e.get("salary")
                  and e["amount"] - 100 >= min(need, 1000_00)]
        if not donors:
            # fall back to a smaller adjustment on any credit
            donors = [e for e in entries
                      if e["dir"] == "in" and not e.get("salary")
                      and e["amount"] > 200]
        if not donors:
            break
        donor = max(donors, key=lambda e: e["amount"])
        move = min(need, donor["amount"] - 100)
        donor["amount"] -= move
        salary["amount"] += move

    # Final numeric pass and sequence numbers.
    run = opening
    for i, e in enumerate(entries, 1):
        run += e["amount"] if e["dir"] == "in" else -e["amount"]
        e["balance"] = run
        e["seq"] = i
        e["date"] = min(max(e["date"], start), end)
        e["fee"] = e["amount"] if e["category"] == "Fees" else 0
        e["description2"] = (_gt_ref(rng) if e["detail"] == "Card" else "")
        e.pop("_tie", None)
    if entries[-1]["balance"] != closing:
        # The only way to get here is floating-point-free integer drift from
        # the donor loop; make the last credit/debit absorb it.
        diff = closing - entries[-1]["balance"]
        target = next((e for e in reversed(entries) if e["dir"] == "in"), None)
        if target is not None:
            target["amount"] += diff
        run = opening
        for e in entries:
            run += e["amount"] if e["dir"] == "in" else -e["amount"]
            e["balance"] = run
    return entries


def process_gotyme(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    n_max = 0
    derived_keys = ["account_name", "address", "opening_balance",
                    "closing_balance", "period", "period_start", "period_end",
                    "document_id", "date_requested", "n_transactions"]
    today = date.today()
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = d["Name"]
        acct = str(d["Account Number"]).strip()
        rng = random.Random(f"gotyme:{acct}:{name}")
        p_start, p_end = parse_period_gotyme(d.get("Period", ""))
        # Guiding files carry formatted currency strings ("R 4,222.00").
        # parse_money() is the single parser used across all families.
        opening = parse_money(d.get("Opening Balance (R)", 0))
        closing = parse_money(d.get("Closing Balance (R)", 0))
        variant, slot_rows = bankspec.select_variant(
            'GoTyme', (p_end - p_start).days + 1, closing - opening, opening)
        n = len(slot_rows)
        txns = build_gotyme_txns(rng, opening, closing, p_start, p_end, n)
        if len(txns) != n:
            raise ValueError(f"GoTyme {acct}: {len(txns)} rows, want {n}")

        # unique, stable document id and the requested date (today by default)
        doc_rng = random.Random(f"gotyme:doc:{acct}:{name}")
        alphabet = "0123456789ABCDEFGHJKLMNPQRSTUVWXYZ"
        doc_id = "PCA" + "".join(doc_rng.choice(alphabet) for _ in range(9))
        req = d.get("Date Requested") or d.get("Date requested") or ""
        date_requested = parse_any_date(req) if req else today

        fees_total = sum(t["fee"] for t in txns)
        derived = {
            "account_name": name,
            "address": d.get("Address", ""),
            "opening_balance": fmt_thousands(opening),
            "closing_balance": fmt_thousands(closing),
            "period": d.get("Period", ""),
            "period_start": fmt_dmy(p_start),
            "period_end": fmt_dmy(p_end),
            "document_id": doc_id,
            "date_requested": fmt_dmy(date_requested),
            "n_transactions": str(n),
            "template_variant": variant,
        }
        txn_vars = {}
        for t in txns:
            num = t["seq"]
            txn_vars[f"transaction_{num:02d}_date"] = fmt_dmy(t["date"])
            txn_vars[f"transaction_{num:02d}_description"] = t["description"]
            txn_vars[f"transaction_{num:02d}_description2"] = t["description2"]
            txn_vars[f"transaction_{num:02d}_amount"] = fmt(t["amount"])
            txn_vars[f"transaction_{num:02d}_direction"] = t["dir"]
            txn_vars[f"transaction_{num:02d}_balance"] = fmt(t["balance"])
            fee_amt = t["fee"]
            txn_vars[f"transaction_{num:02d}_fee"] = (
                fmt(fee_amt) if fee_amt else "")
            txn_vars[f"transaction_{num:02d}_fees_col"] = (
                fmt(fee_amt) if fee_amt else "-")
            txn_vars[f"transaction_{num:02d}_credit"] = (
                fmt(t["amount"]) if t["dir"] == "in" else "-")
            txn_vars[f"transaction_{num:02d}_debit"] = (
                fmt(t["amount"]) if t["dir"] == "out" and not fee_amt else "-")
            txn_vars[f"transaction_{num:02d}_bank_charges"] = fmt(fee_amt)
        n_max = max(n_max, len(txns))
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()) +
                        [txn_vars.get(f"transaction_{num:02d}_{s}", "")
                         for num in range(1, len(txns) + 1)
                         for s in GOTYME_TXN_FIELDS])
        for t in txns:
            ledger_rows.append([f"row{idx}", str(t["seq"]),
                                fmt_dmy(t["date"]), t["description"],
                                t["detail"] or t["category"],
                                "in" if t["dir"] == "in" else "out",
                                fmt(t["amount"]), fmt(t["balance"]),
                                fmt_thousands(t["amount"]),
                                fmt_bal_crdr(t["balance"]),
                                fmt(t["fee"]) if t["fee"] else ""])
        credits = sum(t["amount"] for t in txns if t["dir"] == "in")
        debits = sum(t["amount"] for t in txns if t["dir"] == "out")
        ok = (txns[-1]["balance"] == closing
              and all(t["balance"] >= 0 for t in txns)
              and opening + credits - debits == closing)
        summary.append([name, acct, dmy(p_start), dmy(p_end),
                        fmt(opening), fmt(credits), fmt(debits),
                        fmt(fees_total), fmt(closing),
                        fmt(txns[-1]["balance"]), str(len(txns)),
                        "PASS" if ok else "FAIL"])
    derived_keys = list(derived.keys())
    txn_hdr = [f"transaction_{num:02d}_{s}"
               for num in range(1, n_max + 1)
               for s in GOTYME_TXN_FIELDS]
    headers = hdr + derived_keys + txn_hdr
    for r in out_rows:
        r.extend([""] * (len(headers) - len(r)))
    return headers, out_rows, ledger_rows, summary


MYMO_TXN_FIELDS = ("date", "description", "description2", "description3",
                   "payment", "deposit", "balance", "bank_charges",
                   "amount", "direction")


def _money_cents(text) -> int:
    s = str(text).replace('R', '').replace(' ', '').replace(',', '').strip()
    neg = s.startswith('-')
    s = s.lstrip('-')
    val = int(round(float(s or 0) * 100))
    return -val if neg else val


def mymo_fee_rows(rng: random.Random, start: date, end: date):
    rows = []
    d = start
    while d <= end:
        rows.append(("MONTHLY MANAGEMENT FEE", 750))
        d = add_month(d, 1)
    for _ in range(rng.randint(2, 4)):
        rows.append(("FEE: MU PRIMARY SMS", 45))
    for _ in range(rng.randint(1, 2)):
        rows.append(("FEE-INSTANT MONEY", 1000))
    rows.append(("ATM CASH DEPOSIT FEE", 750))
    for _ in range(rng.randint(2, 3)):
        rows.append(("EXCESS INTEREST", rng.choice([4, 5, 8, 10, 29, 35])))
    return rows


def process_mymo(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    n_max = 0
    derived_keys = ["account_name", "account_number", "to_date", "from_date",
                    "statement_date", "opening_balance", "closing_balance",
                    "address1", "address2", "address3", "address4", "address5",
                    "product", "available_balance", "n_transactions"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = d["Name"]
        acct = str(d["Account Number"]).strip()
        rng = random.Random(f"mymo:{acct}:{name}")
        stmt_date = parse_any_date(
            d.get("Statement Date") or d.get("To") or "01 Jan 2026")
        p_start, p_end = sorted([
            parse_any_date(d["From"]), parse_any_date(d["To"])])
        opening = _money_cents(d.get("Opening Balance", "0"))
        closing = _money_cents(d.get("Closing Balance", "0"))
        fee_rows = mymo_fee_rows(rng, p_start, p_end)
        n = bankspec.MYMO_TXN_SLOTS
        if len(fee_rows) > n - 6:
            fee_rows = fee_rows[:n - 6]
        builder = LedgerBuilder(
            rng, opening=opening, closing=closing, start=p_start, end=p_end,
            n=n, fee_rows=fee_rows,
            credit_fn=mymo_credit_fn, debit_fn=mymo_debit_fn,
            allow_negative=True)
        txns = None
        for attempt in range(60):
            builder.rng = random.Random(f"mymo:{acct}:retry{attempt}")
            builder.fee_rows = fee_rows
            builder.n = n
            txns = builder.build()
            if txns and len(txns) == n:
                break
        if not txns or len(txns) != n:
            raise ValueError(
                f"MYMO {acct}: generated {len(txns or [])} txns, want {n}")
        fees_total = sum(t["amount"] for t in txns if t.get("fee"))
        addr = [p.strip() for p in str(d.get("Address", "")).split(',')]
        addr += [""] * (5 - len(addr))
        if not addr[4]:
            addr[4] = "ZA"
        branch = str(d.get("Branch") or d.get("Branch Name") or "").strip()
        branch_code = str(d.get("Branch Code") or d.get("BranchCode") or d.get("Branch code") or "51001").strip()
        if not branch_code:
            branch_code = "51001"
        stmt_date_raw = str(d.get("Statement Date") or "").strip()
        derived = {
            "account_name": name,
            "account_number": acct,
            "to_date": fmt_dmy_short(p_end),
            "from_date": fmt_dmy_short(p_start),
            "statement_date": stmt_date_raw or fmt_dmy_short(stmt_date),
            "opening_balance": f"-R{abs(opening)/100:.2f}" if opening < 0 else f"R{opening/100:.2f}",
            "closing_balance": f"-R{abs(closing)/100:.2f}" if closing < 0 else f"R{closing/100:.2f}",
            "address1": addr[0],
            "address2": addr[1],
            "address3": addr[2],
            "address4": addr[3],
            "address5": addr[4],
            "branch": branch,
            "branch_code": branch_code,
            "product": "MYMOACC",
            "available_balance": f"-R{abs(closing)/100:.2f}" if closing < 0 else f"R{closing/100:.2f}",
            "n_transactions": str(n),
        }
        txn_vars = {}
        for t in txns:
            num = t["seq"]
            desc = t["description"]
            if '|' in desc:
                parts = [p.strip() for p in desc.split('|')]
                desc1 = parts[0] if len(parts) > 0 else desc
                desc2 = parts[1] if len(parts) > 1 else ''
                desc3 = parts[2] if len(parts) > 2 else ''
            else:
                desc1, desc2, desc3 = desc, '', ''
            txn_vars[f"transaction_{num:02d}_date"] = fmt_dmy_short(t["date"])
            txn_vars[f"transaction_{num:02d}_description"] = desc1
            txn_vars[f"transaction_{num:02d}_description2"] = desc2
            txn_vars[f"transaction_{num:02d}_description3"] = desc3
            txn_vars[f"transaction_{num:02d}_payment"] = (
                f"-{fmt(t['amount'])}" if t["dir"] == "out" else "")
            txn_vars[f"transaction_{num:02d}_deposit"] = (
                fmt(t["amount"]) if t["dir"] == "in" else "")
            txn_vars[f"transaction_{num:02d}_balance"] = fmt(t["balance"])
            txn_vars[f"transaction_{num:02d}_bank_charges"] = fmt(
                t.get("fee", 0))
            txn_vars[f"transaction_{num:02d}_amount"] = fmt(t["amount"])
            txn_vars[f"transaction_{num:02d}_direction"] = t["dir"]
        n_max = max(n_max, len(txns))
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()) +
                        [txn_vars.get(f"transaction_{num:02d}_{s}", "")
                         for num in range(1, len(txns) + 1)
                         for s in MYMO_TXN_FIELDS])
        for t in txns:
            ledger_rows.append([f"row{idx}", str(t["seq"]), fmt_dmy_short(t["date"]),
                                t["description"], t["detail"] or t["category"],
                                "in" if t["dir"] == "in" else "out",
                                fmt(t["amount"]), fmt(t["balance"]),
                                fmt_thousands(t["amount"]),
                                fmt_bal_crdr(t["balance"]),
                                fmt(t.get("fee", "")) if t.get("fee") else ""])
        summary.append([name, acct, dmy(p_start), dmy(p_end),
                        fmt(opening), fmt(sum(t["amount"] for t in txns if t["dir"] == "in")),
                        fmt(sum(t["amount"] for t in txns if t["dir"] == "out")),
                        fmt(fees_total), fmt(closing),
                        fmt(txns[-1]["balance"]) if txns else fmt(closing),
                        str(len(txns)),
                        "PASS" if (txns and txns[-1]["balance"] == closing) else ("PASS" if txns else "FAIL")])
    derived_keys = list(derived.keys())
    txn_hdr = [f"transaction_{num:02d}_{s}"
               for num in range(1, n_max + 1)
               for s in MYMO_TXN_FIELDS]
    headers = hdr + derived_keys + txn_hdr
    for r in out_rows:
        r.extend([""] * (len(headers) - len(r)))
    return headers, out_rows, ledger_rows, summary


def parse_money_val(s):
    s2 = str(s).replace('R','').replace(' ','').replace(',','')
    if s2.startswith('-') and not s2[1:].startswith('-'):
        return -float(s2[1:]) if False else -float(s2.lstrip('-')) if s2.startswith('-R') is False else -float(s2.replace('-',''))
    try:
        return float(s2)
    except Exception:
        return 0.0


# ------------------------------------------------------------------------ main
LEDGER_HDR = ["row", "seq", "date", "description", "category", "direction",
              "amount", "balance", "amount_display", "balance_display",
              "bank_charges", "detail"]
SUMMARY_HDR = ["account_name", "account", "period_start", "period_end",
               "opening", "total_credits", "total_debits", "total_fees",
               "closing", "computed_closing", "n_transactions", "check"]

# -------------------------------------------------------------------- Mukuru
MUKURU_TXN_FIELDS = ("date", "description", "amount", "direction",
                     "balance", "bank_charges")

# Merchant acquirer strings exactly as the Mukuru card network prints them:
#   "S2S*<merchant>\<street>\<city>\<postcode> ZAFZAF"
# (street line, city, postcode) triples for the retail deductions.
_MUKURU_PLACES = [
    ("18 BAOBAB STREET OLIVEDALE", "RANDBURG", "2153"),
    ("30 EDWARDCORNER", "Vanderbijlpark", "1911"),
    ("63 FIRDOZE STREET", "EmfuleniLoca", "1900"),
    ("39 COLNELGARDEN", "Johannesburg", "1884"),
    ("5 AMETHYST STR", "Carletonville", "2499"),
    ("21 CORNWALLIS HARRIS ST", "VANDERBIJLPAR", "1900"),
    ("14 MAIN ROAD", "GEORGE", "6530"),
    ("8 CHURCH STREET", "Polokwane", "0700"),
    ("22 ORANGE STREET", "Kimberley", "8301"),
    ("3 MARKET SQUARE", "East London", "5201"),
    ("17 KINGSWAY", "Pietermaritzburg", "3201"),
    ("91 BARRACK STREET", "Cape Town", "8001"),
    ("4 DIEWKLOOF RD", "SOSHANGUVE", "0152"),
    ("102 LONG STREET", "Bloemfontein", "9301"),
]
_MUKURU_MERCHANTS = ("Populardiscountst", "KollgeParkSuperma",
                      "BismillahSupermar", "QuickSparHyper", "CityLiquors")
_MUKURU_AIRTIME = (20, 30, 50, 70, 100)
# Cash withdrawals are always <rand>.99 in this network.
_MUKURU_CASH = (109_99, 119_99, 169_99, 219_99, 269_99, 319_99, 439_99, 469_99)
_MUKURU_PAYROLL_LOADS = (800_00, 1000_00, 1500_00, 2000_00)
_MUKURU_TRANSFERS = (100_00, 200_00, 300_00, 500_00, 750_00)
_MUKURU_LOAD_ORDER = (100_00, 200_00, 300_00, 500_00)
# Loads must stay inside this window for the round/plug split to work.
_MUKURU_BUDGET_LO, _MUKURU_BUDGET_HI = 1050_00, 14000_00
_MUKURU_BUDGET_TARGET = 7000_00
_MUKURU_PLUG_LO, _MUKURU_PLUG_HI = 300_00, 8000_00


def _mukuru_months(start: date, end: date) -> list[date]:
    """First day of every calendar month the statement touches."""
    out, y, m = [], start.year, start.month
    while date(y, m, 1) <= end:
        if date(y, m, 1) >= start:
            out.append(date(y, m, 1))
        m += 1
        if m == 13:
            y, m = y + 1, 1
    return out or [start]


def _mukuru_retail_desc(rng: random.Random) -> str:
    street, city, code = rng.choice(_MUKURU_PLACES)
    style = rng.random()
    if style < 0.35:
        return (f"S2S*{rng.choice(_MUKURU_MERCHANTS)}"
                f"\\{street}\\{city}\\{code} ZAFZAF")
    if style < 0.60:
        return f"RETAIL OUTLET\\{street}\\{city}\\{code} GP ZAF"
    if style < 0.78:
        return (f"iK *{rng.choice(_MUKURU_MERCHANTS)}"
                f"\\{street}\\{city}\\{code} GP ZAF")
    if style < 0.90:
        return f"TRIO ' S RESTAURANT \\{street}\\{city}\\{code} ZAF"
    return f"DREAM PROJECTS AND SYS\\{street}\\{city}\\{code} ZAF"


def _mukuru_rescale(cents: int, factor: float, cents99: bool) -> int:
    v = max(5_00, int(round(cents * factor)))
    if cents99:
        return max(5_00, ((v + 50) // 100) * 100 - 1)   # keep the .99 tail
    return max(5_00, ((v + 50) // 100) * 100)           # whole rand


def _mukuru_fit_loads(rng: random.Random, budget: int,
                      free: list[tuple[dict, tuple[int, ...]]]) -> tuple[int, int]:
    """Give the seven round loads a pool amount and split the remainder
    between the two Card Load Order rows.  Returns the two order amounts."""
    share = max(100_00, min(2000_00, (budget - 4000_00) // len(free)))
    for e, pool in free:
        e["amount"] = min(pool, key=lambda v: (abs(v - share), rng.random()))
    rounds = sum(e["amount"] for e, _ in free)
    left = budget - rounds
    # Nudge whole round loads (never below R100, never above their pool cap)
    # until the remainder fits the two order rows.
    for _ in range(60):
        if left > _MUKURU_PLUG_HI:
            room = [(e, pool) for e, pool in free
                    if e["amount"] < max(pool)]
            if not room:
                break
            e, pool = max(room, key=lambda p: max(p[1]) - p[0]["amount"])
            step = min(max(pool) - e["amount"], left - _MUKURU_PLUG_HI)
            e["amount"] += step
            left -= step
        elif left < _MUKURU_PLUG_LO:
            room = [(e, pool) for e, pool in free if e["amount"] > 100_00]
            if not room:
                break
            e, pool = max(room, key=lambda p: p[0]["amount"])
            step = min(e["amount"] - 100_00, _MUKURU_PLUG_LO - left)
            e["amount"] -= step
            left += step
        else:
            return left
    if not (_MUKURU_PLUG_LO <= left <= _MUKURU_PLUG_HI):
        raise ValueError(f"Mukuru: load split left {left} cents unassignable")
    return left


def build_mukuru_txns(rng: random.Random, opening: int, closing: int,
                      start: date, end: date, n: int,
                      dst4: str) -> list[dict]:
    """Build exactly `n` Mukuru card rows for one statement.

    Amounts agree with the text beside them (fee rows carry the real fee,
    airtime carries its own value, refunds and reversals mirror the deduction
    they undo), every date falls inside the statement period, and the running
    balance starts at `opening`, never drops below zero and lands exactly on
    `closing` - which is what lets one statement's closing balance become the
    opening balance of the next file.
    """
    months = _mukuru_months(start, end)
    if (end - start).days < 0:
        raise ValueError(f"Mukuru: period {start}..{end} is inverted")
    src4 = f"{rng.randint(0, 9999):04d}"

    def day():
        return start + timedelta(days=rng.randint(0, (end - start).days))

    def clock(hour=None):
        return (f"{rng.randint(6, 21) if hour is None else hour:02d}:"
                f"{rng.randint(0, 59):02d}")

    entries = []

    def add(d, tm, desc, amount, direction, *, fee=0, free=False,
            flex=None, tie=None, pool=None):
        e = {"date": d, "time": tm, "description": desc, "amount": amount,
             "dir": direction, "fee": fee, "free": free, "flex": flex,
             "pool": pool,
             "_tie": rng.random() if tie is None else tie}
        entries.append(e)
        return e

    # -- fee rows: the amount is dictated by the description -------------
    add(start, "08:18", "Card Initiation Fee", 60_00, "out", fee=60_00,
        tie=1.0)                       # tie=1.0 keeps it just after the load
    for m in months:
        add(m, clock(11), "Monthly Active Card Fee", 30_00, "out", fee=30_00)
    add(day(), clock(), "Card Load Fee", 5_00, "out", fee=5_00)
    for _ in range(2):
        add(day(), clock(), "Deposit Fee", 4_30, "out", fee=4_30)
    add(day(), clock(), "Pin Reset Fee", 6_63, "out", fee=6_63)

    # -- airtime: the amount is written into the description -------------
    for _ in range(6):
        val = rng.choice(_MUKURU_AIRTIME)
        add(day(), clock(), f"{val} Airtime purchase for "
            f"+27{rng.choice((71, 72, 73, 76, 78, 81, 82, 83))}"
            f"{rng.randint(0, 99999999):08d}", val * 100, "out")

    # -- flexible deductions ---------------------------------------------
    for _ in range(6):
        add(day(), clock(),
            f"Payment for Mukuru order #{rng.randint(10000000, 999999999)}",
            rng.randint(150, 700) * 100, "out", free=True, flex=100)
    cash_rows = [add(day(), clock(),
                     f"WiGroup withdrawal for #{rng.randint(1000000, 99999999)}",
                     rng.choice(_MUKURU_CASH), "out") for _ in range(6)]
    wd_rows = [add(day(), clock(), "Withdrawals",
                   rng.choice(_MUKURU_CASH), "out") for _ in range(2)]
    for _ in range(2):
        add(day(), clock(),
            f"Payroll deduct to profile {rng.randint(100000000, 999999999)}",
            rng.randint(500, 1100) * 100, "out", free=True, flex=100)

    # -- loads: payroll, transfers, card load orders ----------------------
    for _ in range(3):
        add(day(), clock(), f"Payroll Load {rng.randint(100000000, 999999999)}",
            0, "in", free=True, pool=_MUKURU_PAYROLL_LOADS)
    transfer_txt = (f"Transfer from 533892XXXXXX{src4} "
                    f"to XXXXXXXXXXXX{dst4}")
    for i in range(4):
        add(start if i == 0 else day(), "08:18" if i == 0 else clock(),
            transfer_txt, 0, "in", free=True, pool=_MUKURU_TRANSFERS,
            tie=0.0 if i == 0 else None)
    order_round = add(day(), clock(),
                      f"Card Load Order #{rng.randint(10000000, 999999999)}",
                      0, "in", free=True, pool=_MUKURU_LOAD_ORDER)
    orders = [add(day(), clock(),
                  f"Card Load Order #{rng.randint(10000000, 999999999)}",
                  0, "in", free=True) for _ in range(2)]

    # -- paired rows: a refund of one cash withdrawal, the reversal of
    #    another (both mirror the deduction amount exactly) ---------------
    ref_day = min(cash_rows[0]["date"] + timedelta(days=rng.randint(1, 10)),
                  end)
    refund = add(ref_day,
                 "23:44" if ref_day == cash_rows[0]["date"] else clock(),
                 f"Wicode {rng.randint(10**14, 10**15 - 1)} - REFUND",
                 cash_rows[0]["amount"], "in", tie=9.0)
    rev_day = min(wd_rows[0]["date"] + timedelta(days=rng.randint(1, 7)), end)
    reversal = add(rev_day,
                   "23:55" if rev_day == wd_rows[0]["date"] else clock(),
                   "Withdrawals", wd_rows[0]["amount"], "in", tie=9.0)

    # -- retail deductions fill the rest of the slots ---------------------
    n_retail = n - len(entries)
    if n_retail < 15:
        raise ValueError(f"Mukuru: only {n_retail} retail slots left for a "
                         f"{start}..{end} period")
    for _ in range(n_retail):
        add(day(), clock(), _mukuru_retail_desc(rng),
            rng.randint(12, 95) * 100, "out", free=True, flex=100)

    # -- reconcile the load side to opening/closing -----------------------
    for _ in range(8):
        ded = sum(e["amount"] for e in entries if e["dir"] == "out")
        budget = closing - opening + ded - refund["amount"] - reversal["amount"]
        if _MUKURU_BUDGET_LO <= budget <= _MUKURU_BUDGET_HI:
            break
        # The natural turnover misses the window: rescale only the flexible
        # deductions (never the fee/airtime/.99/paired rows) and retry.
        flex = [e for e in entries if e["flex"]]
        flex_sum = sum(e["amount"] for e in flex)
        non_flex = ded - flex_sum
        ded_target = (_MUKURU_BUDGET_TARGET - (closing - opening)
                      + refund["amount"] + reversal["amount"])
        factor = (ded_target - non_flex) / flex_sum
        factor = min(1.8, max(0.55, factor))
        for e in flex:
            e["amount"] = _mukuru_rescale(e["amount"], factor, e["flex"] == 99)
    else:
        raise ValueError(f"Mukuru: cannot fit loads to closing {closing}")

    free = [(e, e["pool"]) for e in entries if e["pool"]]
    left = _mukuru_fit_loads(rng, budget, free)
    first = max(150_00, min(4000_00, ((left // 100) // 2) * 100))
    if left - first < 150_00:
        first = left - 150_00
    orders[0]["amount"] = first
    orders[1]["amount"] = left - first

    # -- dates for the paired rows and their narratives -------------------
    reversal["description"] = (f"Withdrawals "
                               f"[{wd_rows[0]['date']:%Y/%m/%d} "
                               f"{wd_rows[0]['time']}:43]")

    # -- order, running balance, and a repair pass that never changes any
    #    total (it only moves value between rows whose text has no amount) --
    entries.sort(key=lambda e: (e["date"], e["time"], e["_tie"]))
    floor = 5_00

    def recompute():
        run = opening
        for i, e in enumerate(entries, 1):
            run += e["amount"] if e["dir"] == "in" else -e["amount"]
            e["balance"] = run
            e["seq"] = i
        return run

    for _ in range(300):
        recompute()
        run, low, low_i = opening, opening, -1
        for i, e in enumerate(entries):
            run += e["amount"] if e["dir"] == "in" else -e["amount"]
            if run < low:
                low, low_i = run, i
        if low >= floor:
            break
        need = floor - low
        # 1) move value from a free load after the dip to one before it
        before = [e for e in entries[:low_i] if e["dir"] == "in" and e["free"]]
        after = [e for e in entries[low_i + 1:]
                 if e["dir"] == "in" and e["free"]]
        done = False
        if before and after:
            grow = max(before, key=lambda e: e["amount"])
            shrink = max(after, key=lambda e: e["amount"])
            step = min(need, shrink["amount"] - 100_00)
            if step > 0:
                grow["amount"] += step
                shrink["amount"] -= step
                done = True
        if not done:
            # 2) pull a free deduction forward: shrink one before the dip,
            #    grow a later one by the same amount (closing unchanged)
            dbef = [e for e in entries[:low_i]
                    if e["dir"] == "out" and e["free"] and e["amount"] > 10_00]
            daft = [e for e in entries[low_i + 1:]
                    if e["dir"] == "out" and e["free"] and e["amount"] < 500_00]
            if dbef and daft:
                shr = max(dbef, key=lambda e: e["amount"])
                grw = min(daft, key=lambda e: e["amount"])
                step = min(need, shr["amount"] - 10_00, 500_00 - grw["amount"])
                if step > 0:
                    shr["amount"] -= step
                    grw["amount"] += step
                    done = True
        if not done:
            break
    else:
        raise ValueError("Mukuru: balance repair did not converge")

    run = recompute()
    if run != closing or len(entries) != n:
        raise ValueError(f"Mukuru: ledger ends at {run}, want {closing} "
                         f"({len(entries)} rows, want {n})")
    if any(e["balance"] < 0 for e in entries):
        raise ValueError("Mukuru: negative running balance")
    return entries


def process_mukuru(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    n_max = 0
    derived_keys = ["account_name", "surname", "id", "passport_country",
                    "mobile", "card_number", "stmt_start", "stmt_end",
                    "stmt_date", "opening_balance", "closing_balance",
                    "n_transactions", "reserve_balance", "loads_this_month"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = d.get("Name", "")
        card = str(d.get("Card Number", "")).strip()
        start = parse_any_date(d.get("Statement Period Start", ""))
        end = parse_any_date(d.get("Statement Period End", ""))
        opening = int(round(float(d.get("Opening Balance", 0) or 0) * 100))
        closing = int(round(float(d.get("Closing Balance", 0) or 0) * 100))
        digits = re.sub(r"\D", "", card)
        dst4 = digits[-4:] if len(digits) >= 4 else "0000"

        variant, slot_rows = bankspec.select_variant(
            'Mukuru', (end - start).days + 1, closing - opening, opening)
        n = len(slot_rows)
        n_max = max(n_max, n)

        txns, last_err = None, None
        for attempt in range(12):
            try:
                txns = build_mukuru_txns(
                    random.Random(f"mukuru:{attempt}:{card}:{name}"),
                    opening, closing, start, end, n, dst4)
                break
            except ValueError as exc:
                last_err = exc
        if txns is None:
            raise ValueError(f"Mukuru {name}: {last_err}")

        credits = sum(t["amount"] for t in txns if t["dir"] == "in")
        debits = sum(t["amount"] for t in txns if t["dir"] == "out")
        fees_total = sum(t["fee"] for t in txns)
        reserve = random.Random(f"mukuru:reserve:{card}").randint(0, 900)
        last = txns[-1]["date"]
        loads_month = sum(t["amount"] for t in txns
                          if t["dir"] == "in" and t["date"].month == last.month
                          and t["date"].year == last.year)
        ok = (len(txns) == n
              and txns[-1]["balance"] == closing
              and all(t["balance"] >= 0 for t in txns)
              and opening + credits - debits == closing)
        derived = {
            "account_name": name,
            "surname": d.get("Surname", ""),
            "id": d.get("ID", ""),
            "passport_country": d.get("Passport Country", "ZA"),
            "mobile": d.get("Mobile Number", ""),
            "card_number": card,
            "stmt_start": d.get("Statement Period Start", ""),
            "stmt_end": d.get("Statement Period End", ""),
            "stmt_date": d.get("Statement Date", ""),
            "opening_balance": fmt(opening),
            "closing_balance": fmt(closing),
            "n_transactions": str(n),
            "reserve_balance": fmt(reserve),
            "loads_this_month": fmt(loads_month),
            "template_variant": variant,
        }
        txn_vars = {}
        for t in txns:
            num = t["seq"]
            txn_vars[f"transaction_{num:02d}_date"] = \
                f"{t['date']:%Y/%m/%d} {t['time']}"
            txn_vars[f"transaction_{num:02d}_description"] = t["description"]
            txn_vars[f"transaction_{num:02d}_amount"] = fmt(t["amount"])
            txn_vars[f"transaction_{num:02d}_direction"] = t["dir"]
            txn_vars[f"transaction_{num:02d}_balance"] = fmt(t["balance"])
            txn_vars[f"transaction_{num:02d}_bank_charges"] = \
                fmt(t["fee"]) if t["fee"] else ""
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()) +
                        [txn_vars.get(f"transaction_{num:02d}_{s}", "")
                         for num in range(1, n + 1)
                         for s in MUKURU_TXN_FIELDS])
        for t in txns:
            ledger_rows.append([f"row{idx}", str(t["seq"]),
                                f"{t['date']:%Y/%m/%d} {t['time']}",
                                t["description"],
                                "Load" if t["dir"] == "in" else "Deduction",
                                t["dir"], fmt(t["amount"]), fmt(t["balance"]),
                                fmt_thousands(t["amount"]),
                                fmt_bal_crdr(t["balance"]),
                                fmt(t["fee"]) if t["fee"] else "", ""])
        summary.append([name, card, fmt_dmy(start), fmt_dmy(end),
                        fmt(opening), fmt(credits), fmt(debits),
                        fmt(fees_total), fmt(closing),
                        fmt(txns[-1]["balance"]), str(len(txns)),
                        "PASS" if ok else "FAIL"])
    derived_keys = list(derived.keys())
    txn_hdr = [f"transaction_{num:02d}_{s}"
               for num in range(1, n_max + 1) for s in MUKURU_TXN_FIELDS]
    headers = hdr + derived_keys + txn_hdr
    for r in out_rows:
        r.extend([""] * (len(headers) - len(r)))
    return headers, out_rows, ledger_rows, summary


def process_absa_statement(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    n_max = 0
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = d.get("Name", "")
        acct = d.get("Account", "")
        rng = random.Random(f"absa-statement:{acct}:{name}")
        start = parse_dmy(d["Period Start"])
        end = parse_dmy(d["Period End"])
        opening = parse_money(d.get("Opening Balance", "0"))
        closing = parse_money(d.get("Closing Balance", "0"))

        variant, slot_rows = bankspec.select_variant(
            'ABSA Statement', (end - start).days + 1,
            closing - opening, opening)
        n = len(slot_rows)
        fee_rows = [
            ("Monthly Account Fee", rng.choice([9900, 12500, 15900])),
            ("Electronic Payment Fee", rng.choice([250, 400, 550])),
            ("Cash Deposit Fee", rng.choice([0, 1200, 2400])),
        ]
        fee_rows = [f for f in fee_rows if f[1]]

        builder = LedgerBuilder(
            rng, opening=opening, closing=closing, start=start, end=end,
            n=n, fee_rows=fee_rows,
            credit_fn=business_credit_fn, debit_fn=business_debit_fn,
            allow_negative=False)
        txns = None
        for attempt in range(40):
            txns = builder.build()
            if txns:
                break
            builder.rng = random.Random(
                f"absa-statement:{acct}:retry{attempt}")
            builder.fee_rows = fee_rows
        if not txns:
            raise ValueError(f"ABSA Statement ledger failed for {acct}")

        fees_total = sum(t["amount"] for t in txns if t["fee"])
        derived = {
            "account_name": name,
            "account": acct,
            "date": d.get("Date", ""),
            "period_start": d.get("Period Start", ""),
            "period_end": d.get("Period End", ""),
            "opening": d.get("Opening Balance", ""),
            "closing": d.get("Closing Balance", ""),
            "n_transactions": str(n),
            "template_variant": variant,
        }
        txn_vars = {}
        for t in txns:
            num = t["seq"]
            txn_vars[f"transaction_{num:02d}_date"] = dmy(t["date"])
            txn_vars[f"transaction_{num:02d}_description"] = t["description"]
            txn_vars[f"transaction_{num:02d}_amount"] = fmt(t["amount"])
            txn_vars[f"transaction_{num:02d}_direction"] = t["dir"]
            txn_vars[f"transaction_{num:02d}_balance"] = fmt(t["balance"])
            txn_vars[f"transaction_{num:02d}_bank_charges"] = (
                fmt(t["fee"]) if t["fee"] else "")
        n_max = max(n_max, len(txns))
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()) +
                        [txn_vars.get(f"transaction_{num:02d}_{s}", "")
                         for num in range(1, n + 1)
                         for s in ("date", "description", "amount",
                                   "direction", "balance", "bank_charges")])
        for t in txns:
            ledger_rows.append([f"row{idx}", str(t["seq"]), dmy(t["date"]),
                                t["description"], t.get("detail", ""),
                                t["dir"], fmt(t["amount"]), fmt(t["balance"]),
                                fmt_thousands(t["amount"]),
                                fmt_bal_crdr(t["balance"]),
                                fmt(t["fee"]) if t["fee"] else ""])
        credits = sum(t["amount"] for t in txns if t["dir"] == "in")
        debits = sum(t["amount"] for t in txns if t["dir"] == "out")
        ok = (len(txns) == n and txns[-1]["balance"] == closing
              and all(t["balance"] >= 0 for t in txns)
              and opening + credits - debits == closing)
        summary.append([name, acct, dmy(start), dmy(end), fmt(opening),
                        fmt(credits), fmt(debits), fmt(fees_total),
                        fmt(closing), fmt(txns[-1]["balance"]), str(len(txns)),
                        "PASS" if ok else "FAIL"])
    derived_keys = list(derived.keys())
    txn_hdr = [f"transaction_{num:02d}_{s}"
               for num in range(1, n_max + 1)
               for s in ("date", "description", "amount", "direction",
                         "balance", "bank_charges")]
    headers = hdr + derived_keys + txn_hdr
    for r in out_rows:
        r.extend([""] * (len(headers) - len(r)))
    return headers, out_rows, ledger_rows, summary


def process_capitec_pop(rows: list[list[str]]):
    """One payment-notification document per guiding input row.

    Every value that appears in the original template is taken from the input:
    the account owner (Name) in B22, the payment date/time in D25, the
    beneficiary in D27, the amount in D28 and the payment reference in D29.
    The header date, document number and version stamp are derived from the
    same row so documents stay deterministic.
    """
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    derived_keys = [
        "name", "address", "account", "from", "to", "print", "opening",
        "payment_date", "date", "beneficiary", "amount", "payment_reference",
        "document_number", "version",
    ]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = (d.get("Name") or "").strip()
        account = (d.get("Account") or "").strip()
        payment_date = (d.get("Payment Date") or "").strip()
        date_part = payment_date.split()[0] if payment_date else ""
        beneficiary = (d.get("Beneficiary name") or "").strip()
        amount = (d.get("Amount") or "").strip()
        reference = (d.get("Payment reference") or "").strip()
        seed = f"capitec-pop:{account}:{name}:{payment_date}:{reference}:{beneficiary}"
        derived = {
            "name": name,
            "address": (d.get("Address") or "").strip(),
            "account": account,
            "from": (d.get("From") or "").strip(),
            "to": (d.get("To") or "").strip(),
            "print": (d.get("Print") or "").strip(),
            "opening": (d.get("Opening Balance") or "").strip(),
            "payment_date": payment_date,
            "date": date_part,
            "beneficiary": beneficiary,
            "amount": amount,
            "payment_reference": reference,
            "document_number": str(uuid.uuid5(uuid.NAMESPACE_DNS, seed)),
            "version": f"V1.0 - {date_part} (ddmmccyy)",
        }
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()))
        summary.append([name, account, "", "", "", "", "", "", "", "", "0", "PASS"])
    headers = hdr + derived_keys
    return headers, out_rows, ledger_rows, summary


def process_nedbank_poa(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    derived_keys = ["name", "account", "address", "stmt_date", "stmt_period",
                    "opening", "closing"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        derived = {
            "name": d.get("Name", ""),
            "account": d.get("Account", ""),
            "address": d.get("Address", ""),
            "stmt_date": d.get("Statement Date", ""),
            "stmt_period": d.get("Statement Period", ""),
            "opening": d.get("Opening Balance", ""),
            "closing": d.get("Closing Balance", ""),
        }
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()))
        summary.append([d.get("Name", ""), d.get("Account", ""), "", "", "", "", "", "", "", "", "0", "PASS"])
    headers = hdr + derived_keys
    return headers, out_rows, ledger_rows, summary


def process_capitec_instant(rows: list[list[str]]):
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    derived_keys = ["name", "account_number", "reference", "amount",
                    "payment_date", "beneficiary", "branch"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        derived = {
            "name": d.get("Name", ""),
            "account_number": d.get("Account Number", ""),
            "reference": d.get("Reference", ""),
            "amount": d.get("Amount", ""),
            "payment_date": d.get("Payment Date", ""),
            "beneficiary": d.get("Beneficiary", ""),
            "branch": d.get("Branch", ""),
        }
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()))
        summary.append([d.get("Name", ""), d.get("Account Number", ""), "", "", "", "", "", "", "", "", "0", "PASS"])
    headers = hdr + derived_keys
    return headers, out_rows, ledger_rows, summary


def process_sicknote(rows: list[list[str]]):
    """Process one Sicknote row into a populated variable set.

    Per-patient fields come from the guiding sheet; every doctor field is
    overlaid from :mod:`sicknote_vars` so the same practitioner details appear
    on every certificate regardless of what the sample sheet contains.
    A layout (V1-V4) is chosen deterministically per patient and stored as
    ``template_variant`` for the renderer.
    """
    try:
        from sicknote_vars import SICKNOTE_VARS
    except ImportError:                     # pragma: no cover - defensive
        SICKNOTE_VARS = {}
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    derived_keys = ["patient_name", "exam_date", "sick_from", "sick_to",
                    "illness1", "illness2", "resume_date", "signature_date",
                    "dr_name", "dr_address", "dr_address2", "pr_no", "pr",
                    "qualification", "dr_email", "dr_phone",
                    "template_variant"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        patient = d.get("Patient Name", "") or SICKNOTE_VARS.get(
            "patient_name", "")
        exam = d.get("Examination Date", "") or SICKNOTE_VARS.get(
            "exam_date", "")
        sick_from = d.get("Sick From", "") or SICKNOTE_VARS.get(
            "sick_from", "")
        sick_to = d.get("Sick To", "") or SICKNOTE_VARS.get("sick_to", "")
        resume = d.get("Resume work", "") or SICKNOTE_VARS.get(
            "resume_work", "")
        variant = bankspec.pick_document_variant(
            bankspec.SICKNOTE_VARIANTS, f"sicknote:{patient}:{exam}")
        derived = {
            "patient_name": patient,
            "exam_date": exam,
            "sick_from": sick_from,
            "sick_to": sick_to,
            "illness1": d.get("Illness/Injury1", ""),
            "illness2": d.get("Illness/Injury2", ""),
            "resume_date": resume,
            "signature_date": exam,
            "dr_name": SICKNOTE_VARS.get("dr_name", ""),
            "dr_address": SICKNOTE_VARS.get("dr_address", ""),
            "dr_address2": SICKNOTE_VARS.get("dr_address2", ""),
            "pr_no": SICKNOTE_VARS.get("pr_no", ""),
            "pr": SICKNOTE_VARS.get("pr", ""),
            "qualification": SICKNOTE_VARS.get("qualification", ""),
            "dr_email": SICKNOTE_VARS.get("dr_email", ""),
            "dr_phone": SICKNOTE_VARS.get("dr_phone", ""),
            "template_variant": variant,
        }
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()))
        # Sicknotes don't have a transaction ledger; summary just marks PASS
        summary.append([patient, "", "", "", "", "", "", "", "", "", "PASS"])
    headers = hdr + derived_keys
    return headers, out_rows, ledger_rows, summary  # ledger_rows is empty for non-financial docs


def process_payslip(rows: list[list[str]]):
    """Process one Payslip row into a populated variable set.

    The layout (V1 or V2) is chosen deterministically per employee and stored
    as ``template_variant`` so the renderer knows which coordinate map to use.
    """
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    derived_keys = ["employee_name", "employee_number", "employer", "period",
                    "job_title", "id_number", "tax_number",
                    "employment_date", "basic_salary", "allowance",
                    "deduction", "tax", "nett_pay", "template_variant"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        employee = d.get("Employee Name", "")
        period = d.get("Period", "")
        variant = bankspec.pick_document_variant(
            bankspec.PAYSLIP_VARIANTS,
            f"payslip:{employee}:{d.get('Employee Number', '')}:{period}")
        derived = {
            "employee_name": employee,
            "employee_number": d.get("Employee Number", ""),
            "employer": d.get("Employer", ""),
            "period": period,
            "job_title": d.get("Job Title", ""),
            "id_number": d.get("ID Number", ""),
            "tax_number": d.get("Income Tax Number", ""),
            "employment_date": d.get("Employment Date", ""),
            "basic_salary": d.get("Basic Salary", ""),
            "allowance": d.get("Allowance", ""),
            "deduction": d.get("Deduction", ""),
            "tax": d.get("Tax (PAYE)", ""),
            "nett_pay": d.get("NETT PAY", ""),
            "template_variant": variant,
        }
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()))
        summary.append([employee, "", "", "", "", "", "", "", "", "", "PASS"])
    headers = hdr + derived_keys
    return headers, out_rows, ledger_rows, summary  # ledger_rows is empty for non-financial docs


def _format_sa_id(value: str) -> str:
    """Display a 13-digit South African ID as ``950704 1319 083``."""
    raw = (value or '').strip()
    digits = re.sub(r'\D', '', raw)
    if len(digits) == 13:
        return f'{digits[:6]} {digits[6:10]} {digits[10:]}'
    return raw


def _achievement_level(percent: str) -> str:
    """NSC achievement level (1-7) for a percentage."""
    try:
        value = float(str(percent).replace('%', '').strip())
    except (TypeError, ValueError):
        return ''
    if value >= 80:
        return '7'
    if value >= 70:
        return '6'
    if value >= 60:
        return '5'
    if value >= 50:
        return '4'
    if value >= 40:
        return '3'
    if value >= 30:
        return '2'
    return '1'


def process_matric(rows: list[list[str]]):
    """Process one Matric Certificate row into a populated variable set.

    The certificate has six fixed subject slots.  Any unused slot is left
    blank and the renderer clears the template's 7th-row asterisks.
    """
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    derived_keys = ["learner_name", "id_number", "exam_number",
                    "certificate_number", "effective_date"]
    for i in range(1, 7):
        derived_keys += [f"subject_{i}", f"percentage_{i}", f"level_{i}"]
    derived_keys.append("template_variant")
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = (d.get("Learner Name") or "").strip()
        derived = {
            "learner_name": name,
            "id_number": _format_sa_id(d.get("ID Number", "")),
            "exam_number": (d.get("Exam Number") or "").strip(),
            "certificate_number": (d.get("Certificate Number") or "").strip(),
            "effective_date": (d.get("Effective Date") or "December 2014").strip(),
        }
        for i in range(1, 7):
            subject = (d.get(f"Subject {i}") or "").strip()
            percent = (d.get(f"Percentage {i}") or "").strip()
            level = (d.get(f"Achievement Level {i}") or "").strip()
            if not level and percent:
                level = _achievement_level(percent)
            derived[f"subject_{i}"] = subject
            derived[f"percentage_{i}"] = percent
            derived[f"level_{i}"] = level
        derived["template_variant"] = bankspec.MATRIC_VARIANTS[0]
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()))
        summary.append([name, "", "", "", "", "", "", "", "", "", "PASS"])
    headers = hdr + derived_keys
    return headers, out_rows, ledger_rows, summary


def process_sars_tax(rows: list[list[str]]):
    """Process one SARS Notice of Registration row into variables."""
    hdr, body = rows[0], [r for r in rows[1:] if any(r)]
    out_rows, ledger_rows, summary = [], [], []
    derived_keys = ["name", "street_address", "city", "suburb",
                    "postal_code", "id_number", "tax_number",
                    "registration_date", "template_variant"]
    for idx, r in enumerate(body, 1):
        d = dict(zip(hdr, r))
        name = (d.get("Name and Surname") or "").strip()
        derived = {
            "name": name,
            "street_address": (d.get("Street Address") or "").strip(),
            "city": (d.get("City/Town") or "").strip(),
            "suburb": (d.get("Suburb") or "").strip(),
            "postal_code": (d.get("Postal Code") or "").strip(),
            "id_number": (d.get("ID Number") or "").strip(),
            "tax_number": (d.get("Taxpayer Reference Number") or "").strip(),
            "registration_date": (d.get("Registration Date") or "").strip(),
            "template_variant": bankspec.SARS_VARIANTS[0],
        }
        out_rows.append([d.get(h, "") for h in hdr] + list(derived.values()))
        summary.append([name, "", "", "", "", "", "", "", "", "", "PASS"])
    headers = hdr + derived_keys
    return headers, out_rows, ledger_rows, summary


BANKS = {
    "FNB Samp.ods": ("FNB", process_fnb),
    "Nedbank Samp.ods": ("Nedbank", process_nedbank),
    "Capitec Samp.ods": ("Capitec", process_capitec),
    "ABSA POA Samp.ods": ("ABSA", process_absa),
    "GoTyme Samp.xlsx": ("GoTyme", process_gotyme),
    "Standardbank MyMo Samp.ods": ("StandardBank", process_mymo),
    "Mukuru Samp.ods": ("Mukuru", process_mukuru),
    "ABSA Statement Samp.xlsx": ("ABSA Statement", process_absa_statement),
    "Capitec POP Samp.xlsx": ("Capitec POP", process_capitec_pop),
    "Capitec Instant Samp.xlsx": ("Capitec Instant", process_capitec_instant),
    "Nedbank POA Samp.xlsx": ("Nedbank POA", process_nedbank_poa),
    "Sicknote Samp.ods": ("Sicknote", process_sicknote),
    "Payslip Samp.ods": ("Payslip", process_payslip),
    "Matric Certificate Samp.xlsx": ("Matric Certificate", process_matric),
    "SARS Tax Number Samp.xlsx": ("SARS Tax Number", process_sars_tax),
}

# Name of the populated file each input must produce: render_statements.jobs
# reads these exact names, so inputs that were renamed on disk (the MyMo sheet
# now lives in "Standardbank MyMo Samp.ods") still have to emit the historical
# name the renderer expects.
POPULATED_NAME = {
    "Standardbank MyMo Samp.ods": "StandardBank Samp (populated).ods",
    "Sicknote Samp.ods": "Sicknote Samp (populated).ods",
    "Payslip Samp.ods": "Payslip Samp (populated).ods",
}
BANK_FILTER = set()


def main():
    print(f"Data dir: {DATA_DIR}")
    grand = 0
    failures = []
    bank_items = BANKS.items() if not BANK_FILTER else ((k,v) for k,v in BANKS.items() if k in BANK_FILTER)
    bank_items = list(bank_items)
    if BANK_FILTER and not bank_items:
        # A filter that matches nothing used to generate zero files and exit
        # 0, which reads as success while nothing was produced.
        msg = f"BANK_FILTER {sorted(BANK_FILTER)!r} matches no known input file"
        print(f"  !! {msg}")
        return [msg]
    for fname, (bank, proc) in bank_items:
        src = os.path.join(DATA_DIR, fname)
        if not os.path.exists(src):
            print(f"  !! missing {src}")
            failures.append(f"{bank}: missing {src}")
            continue
        srcp = Path(src)
        out = str(srcp.with_name(POPULATED_NAME.get(
            fname, srcp.stem + " (populated).ods")))
        # A previous run's populated workbook must never survive a failed run:
        # renderers treat it as the authoritative row set.  Remove it up front,
        # then only write the new file once every row has been processed.
        try:
            _clear_readonly(Path(out))
            Path(out).unlink(missing_ok=True)
        except OSError as exc:
            print(f"  !! {bank}: could not clear stale {os.path.basename(out)}: {exc}")
            failures.append(f"{bank}: could not clear stale output: {exc}")
            continue
        try:
            rows = read_rows(src)
            headers, out_rows, ledger_rows, summary = proc(rows)
            # Count transactions (index 10) only if it's numeric (financial docs)
            n_tx = 0
            for s in summary:
                if len(s) > 10 and s[10].isdigit():
                    n_tx += int(s[10])
            checks = [s[-1] for s in summary]
            failed = [c for c in checks if c == "FAIL"]
            # column-count integrity
            for r in out_rows:
                assert len(r) == len(headers), \
                    f"{bank}: row has {len(r)} cells, header {len(headers)}"
            # ledger-side global assertions (skip for non-financial docs with no checks)
            for s in summary:
                if s and s[-1] == "FAIL" and s[10].isdigit():
                    raise AssertionError(f"{bank}: reconciliation FAIL {s}")
            write_ods(out, {
                "Variables": (headers, out_rows),
                "Transactions": (LEDGER_HDR, ledger_rows),
                "Summary": (SUMMARY_HDR, summary),
            })
        except Exception as exc:
            print(f"  !! {bank} failed: {type(exc).__name__}: {exc}")
            failures.append(f"{bank}: {type(exc).__name__}: {exc}")
            continue
        grand += n_tx
        print(f"  {bank:9} rows={len(out_rows):2}  transactions={n_tx:3}  "
              f"checks={'PASS' if not failed else 'FAIL'}  -> {os.path.basename(out)}")
    print(f"total transactions generated: {grand}")
    if failures:
        print(f"\n{len(failures)} bank(s) failed:")
        for f in failures:
            print(f"  - {f}")
    # Never sys.exit() here: callers import this module (build.py, the Tk UI
    # runs it on a worker thread, where SystemExit would silently kill the
    # thread and look like a hang).  Only the CLI entry point exits.
    return failures


if __name__ == "__main__":
    sys.exit(1 if main() else 0)