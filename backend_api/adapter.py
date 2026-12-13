"""Convert a website order into a populated ODS, render it and export PDF.

The website sends only a template slug, a flat field map and line items. Every
file path, template variant, sheet name and print range is resolved here from
the server-side allowlist in :mod:`backend_api.registry`.
"""
from __future__ import annotations

import os
import re
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import bankspec
import generate_transactions
import pdf_export
import render_statements as rs

from . import config, registry

IN_WORDS = {"credit", "cr", "in", "load", "deposit", "received"}
OUT_WORDS = {"debit", "dr", "out", "deduction", "payment", "withdrawal"}

# Website field key -> renderer variable names. All values are strings.
ALIASES: dict[str, tuple[str, ...]] = {
    "accountHolder": ("Company Name", "company_name", "account_name", "Name", "name"),
    "name": ("Name", "name", "account_name", "entity_name"),
    "accountName": ("account_name", "Name", "name"),
    "account": ("Account", "account", "Account Number", "account_number"),
    "accountNumber": ("Account Number", "account_number", "Account", "account"),
    "address": ("Address", "address", "address1"),
    "email": ("Email", "email"),
    "phone": ("Phone", "phone", "mobile"),
    "statementDate": ("Statement Date", "statement_date", "stmt_date", "Date", "date"),
    "statementPeriod": ("Statement Period", "statement_period"),
    "openingBalance": ("Opening Balance", "opening_balance", "opening"),
    "closingBalance": (
        "Closing Balance", "closing_balance", "closing", "available_balance",
        "Closing Balance (R)",
    ),
    "periodStart": ("Period Start", "period_start", "from_date", "From"),
    "periodEnd": ("Period End", "period_end", "to_date", "To"),
    "from": ("From", "from_date", "period_start"),
    "to": ("To", "to_date", "period_end"),
    "printDate": ("Print", "print_date", "date_requested"),
    "date": ("Date", "date", "letter_date", "payment_date"),
    "branch": ("Branch", "branch", "Branch Name"),
    "branchCode": ("Branch Code", "branch_code", "Branch code"),
    "accountType": ("Account type", "account_type", "Account Type"),
    "idNumber": ("ID Number", "id_number", "id", "Identity Number"),
    "accountOpened": ("Account Opened", "customer_since", "Date Account Opened"),
    "clientNumber": ("Client Number", "client_number"),
    "taxReference": ("Income Tax Reference Number", "tax_number", "Taxpayer Reference Number"),
    "taxpayerReference": ("Income Tax Reference Number", "tax_number", "Taxpayer Reference Number"),
    "taxYear": ("Year of Assessment", "tax_year"),
    "debitInterest": ("Debit Interest", "debit_interest"),
    "creditInterest": ("Credit Interest", "credit_interest"),
    "learnerName": ("learner_name", "Name", "name"),
    "examNumber": ("exam_number", "Exam Number"),
    "certificateNumber": ("certificate_number", "Certificate Number"),
    "examYear": ("exam", "exam_year"),
    "nameAndSurname": ("name", "Name", "learner_name"),
    "streetAddress": ("street_address", "Street Address"),
    "suburb": ("suburb", "Suburb"),
    "city": ("city", "City/Town"),
    "postalCode": ("postal_code", "Postal Code"),
    "registrationDate": ("registration_date", "Registration Date"),
    "employeeName": ("employee_name", "Name", "name"),
    "employeeNumber": ("employee_number", "ID"),
    "employer": ("employer", "Company Name", "account_name"),
    "jobTitle": ("job_title", "occupation"),
    "taxNumber": ("tax_number", "Income Tax Number"),
    "employmentDate": ("employment_date", "date_employed"),
    "basicSalary": ("basic_salary", "Basic Salary"),
    "allowance": ("allowance", "Allowance"),
    "deduction": ("deduction", "Deduction"),
    "tax": ("tax", "Tax (PAYE)"),
    "nettPay": ("nett_pay", "NETT PAY"),
    "patientName": ("patient_name", "Name", "name"),
    "drName": ("dr_name", "Doctor Name"),
    "qualification": ("qualification", "Qualification"),
    "prNo": ("pr_no", "PR No."),
    "pr": ("pr", "PR."),
    "drAddress": ("dr_address", "Dr Address"),
    "drAddress2": ("dr_address2", "Dr Address2"),
    "drEmail": ("dr_email", "Dr Contact Email"),
    "drPhone": ("dr_phone", "Dr Phone Number"),
    "examDate": ("exam_date", "Examination Date"),
    "sickFrom": ("sick_from", "Sick From"),
    "sickTo": ("sick_to", "Sick To"),
    "resumeWork": ("resume_date", "Resume work"),
    "illness1": ("illness1", "Illness/Injury1"),
    "illness2": ("illness2", "Illness/Injury2"),
    "passportCountry": ("passport_country", "Passport Country"),
    "mobileNumber": ("mobile", "Mobile Number"),
    "cardNumber": ("card_number", "Card Number"),
    "surname": ("surname", "Surname"),
    "beneficiary": ("Beneficiary", "beneficiary"),
    "reference": ("Reference", "reference"),
    "amount": ("Amount", "amount"),
    "paymentDate": ("Payment Date", "payment_date"),
}


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _value(values: dict[str, str], *keys: str, default: str = "") -> str:
    for key in keys:
        found = _text(values.get(key))
        if found:
            return found
    return default


def _parse_date(value: Any) -> datetime | None:
    raw = _text(value)
    if not raw:
        return None
    try:
        return datetime.fromisoformat(raw[:10])
    except ValueError:
        pass
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%d %B %Y", "%d %b %Y", "%d %b %y"):
        try:
            return datetime.strptime(raw, fmt)
        except ValueError:
            continue
    return None


def _date(value: Any, fmt: str) -> str:
    parsed = _parse_date(value)
    return parsed.strftime(fmt) if parsed else _text(value)


def _decimal(value: Any) -> Decimal:
    raw = _text(value)
    raw = re.sub(r"\s*(Cr|Dr)\s*$", "", raw, flags=re.IGNORECASE)
    raw = raw.replace("R", "").replace(",", "").replace(" ", "")
    if raw.startswith("(") and raw.endswith(")"):
        raw = "-" + raw[1:-1]
    try:
        return Decimal(raw)
    except InvalidOperation:
        return Decimal(0)


def _comma(value: Any) -> str:
    return f"{_decimal(value):,.2f}"


def _rand(value: Any) -> str:
    return f"R{_comma(value)}"


def _direction(row: dict[str, Any]) -> str:
    raw = _text(row.get("direction") or row.get("type") or row.get("Type") or row.get("Load")).lower()
    if raw in IN_WORDS:
        return "in"
    if raw in OUT_WORDS:
        return "out"
    amount = _decimal(row.get("amount"))
    return "in" if amount >= 0 else "out"


def _transaction_totals(rows: list[dict[str, Any]]) -> dict[str, Decimal]:
    incoming = Decimal(0)
    outgoing = Decimal(0)
    fees = Decimal(0)
    for row in rows:
        amount = _decimal(row.get("amount"))
        if _direction(row) == "in":
            incoming += amount
        else:
            outgoing += amount
        fees += _decimal(row.get("bank_charges") or row.get("fees"))
    return {"in": incoming, "out": outgoing, "fees": fees}


def _base_variables(payload: dict[str, Any]) -> tuple[dict[str, str], dict[str, str]]:
    raw_values = payload.get("fields") or {}
    values = {str(key): _text(value) for key, value in raw_values.items() if isinstance(value, (str, int, float))}
    variables: dict[str, str] = {}
    for key, value in values.items():
        variables.setdefault(key, value)
        for alias in ALIASES.get(key, ()):
            if not _text(variables.get(alias)):
                variables[alias] = value
    return values, variables


def _address_lines(address: str, count: int = 5) -> list[str]:
    parts = [part.strip() for part in address.split(",") if part.strip()]
    return [(parts[i] if i < len(parts) else "") for i in range(count)]


def _expand_transactions(
    variables: dict[str, str],
    cfg: dict[str, Any],
    payload: dict[str, Any],
    tpl_path: str,
) -> dict[str, Decimal]:
    kind = cfg.get("ledger")
    if not kind:
        return {"in": Decimal(0), "out": Decimal(0), "fees": Decimal(0)}

    if cfg.get("slots") is not None:
        count = int(cfg["slots"])
    else:
        count = len(bankspec.slot_rows(kind, tpl_path))
    rows = [row for row in (payload.get("lineItems") or []) if isinstance(row, dict)]
    totals = _transaction_totals(rows)

    for index in range(1, count + 1):
        row = rows[index - 1] if index <= len(rows) else {}
        prefix = f"transaction_{index:02d}_"
        variables[prefix + "date"] = _text(row.get("date"))
        variables[prefix + "description"] = _text(row.get("description"))
        variables[prefix + "description2"] = _text(row.get("description2"))
        variables[prefix + "description3"] = _text(row.get("description3"))
        variables[prefix + "amount"] = _text(row.get("amount"))
        variables[prefix + "direction"] = _direction(row)
        variables[prefix + "balance"] = _text(row.get("balance"))
        variables[prefix + "bank_charges"] = _text(
            row.get("bank_charges") or row.get("fees") or "0.00"
        )
        variables[prefix + "category"] = _text(row.get("category"))

    variables["n_transactions"] = str(count)
    variables["total_credits"] = _comma(totals["in"])
    variables["total_debits"] = _comma(totals["out"])
    variables["total_fees"] = _comma(totals["fees"])
    return totals


def build_variables(slug: str, payload: dict[str, Any], tpl_path: str) -> dict[str, str]:
    """Build the complete renderer variable dict for one website order."""
    cfg = registry.resolve(slug)
    values, v = _base_variables(payload)
    order_id = re.sub(r"[^A-Za-z0-9_-]", "-", _text(payload.get("orderId")))[:40] or "ORDER"

    name = _value(values, "name", "accountHolder", "accountName", "employeeName", "patientName", "learnerName", "nameAndSurname")
    account = _value(values, "accountNumber", "account", "cardNumber", "clientNumber")
    address = _value(values, "address")
    opening = _value(values, "openingBalance", "opening", default="0")
    closing = _value(values, "closingBalance", "closing", default="0")
    statement_date = _value(values, "statementDate", "date", "printDate", "paymentDate")

    if slug == "fnb-bank-statement":
        v.update({
            "Company Name": _value(values, "accountHolder", "name", default=name),
            "Address": address,
            "Account Number": account,
            "statement_number": order_id,
            "statement_period": _value(values, "statementPeriod"),
            "statement_date": _date(statement_date, "%d %b %Y").upper(),
            "opening_balance": f"{_comma(opening)}Cr",
            "closing_balance": f"{_comma(closing)}Cr",
            "total_vat": "0.00 Cr",
            "bank_charges_service_fees": "0.00 Dr",
            "bank_charges_cash_deposit_fees": "0.00 Dr",
            "bank_charges_cash_handling_fees": "0.00 Dr",
            "bank_charges_other_fees": "0.00 Dr",
            "interest_rate": "0.00%",
        })
    elif slug == "nedbank-bank-statement":
        totals = _transaction_totals([r for r in (payload.get("lineItems") or []) if isinstance(r, dict)])
        charges = totals["fees"]
        v.update({
            "Name": name,
            "Address": address,
            "Account": account,
            "account_type": _value(values, "accountType", default="Current account"),
            "statement_date": _date(statement_date, "%d/%m/%Y"),
            "statement_period": _value(values, "statementPeriod"),
            "statement_frequency": "Monthly",
            "charges_electronic": _rand(charges),
            "charges_initiation": "R0.00",
            "charges_other": "R0.00",
            "charges_total": _rand(charges),
            "opening_balance": _rand(opening),
            "closing_balance": _rand(closing),
            "total_funds_received": _rand(totals["in"]),
            "total_funds_used": _rand(totals["out"] + charges),
            "interest_rate": "0.00%",
            "graph_received_other_credits": _comma(totals["in"]),
            "graph_received_total": _comma(totals["in"]),
            "graph_util_account_payments": _comma(totals["out"]),
            "graph_util_electronic_transfers": "0.00",
            "graph_util_charges": _comma(charges),
            "graph_util_other_debits": "0.00",
            "graph_util_total": _comma(totals["out"] + charges),
        })
    elif slug == "absa-bank-statement":
        v.update({
            "Name": name,
            "Address": address,
            "Account": account,
            "Date": _date(_value(values, "date"), "%d/%m/%Y"),
            "Period Start": _date(_value(values, "periodStart"), "%d/%m/%Y"),
            "Period End": _date(_value(values, "periodEnd"), "%d/%m/%Y"),
            "Opening Balance": _rand(opening),
            "Closing Balance": _rand(closing),
            "account_name": name,
            "account": account,
            "date": _date(_value(values, "date"), "%d/%m/%Y"),
            "period_start": _date(_value(values, "periodStart"), "%d/%m/%Y"),
            "period_end": _date(_value(values, "periodEnd"), "%d/%m/%Y"),
            "opening": _rand(opening),
            "closing": _rand(closing),
        })
    elif slug == "capitec-bank-statement":
        totals = _transaction_totals([r for r in (payload.get("lineItems") or []) if isinstance(r, dict)])
        v.update({
            "Name": name,
            "Address": address,
            "Account": account,
            "From": _date(_value(values, "from"), "%d/%m/%Y"),
            "To": _date(_value(values, "to"), "%d/%m/%Y"),
            "Print": _date(statement_date, "%d/%m/%Y"),
            "from_date": _date(_value(values, "from"), "%d/%m/%Y"),
            "to_date": _date(_value(values, "to"), "%d/%m/%Y"),
            "print_date": _date(statement_date, "%d/%m/%Y"),
            "opening_balance": _rand(opening),
            "closing_balance": _rand(closing),
            "available_balance": _rand(closing),
            "interest_received": "R0.00",
            "total_fees": _rand(totals["fees"]),
            "money_in_summary": "",
            "money_out_summary": "",
            "fee_summary": "",
            "spending_summary": "",
            "scheduled_payments": "",
        })
    elif slug == "gotyme-bank-statement":
        v.update({
            "account_name": name,
            "Account Number": account,
            "address": address,
            "period_start": _date(_value(values, "periodStart", "period", "periodStart"), "%d %b %Y"),
            "period_end": _date(_value(values, "periodEnd", "period"), "%d %b %Y"),
            "opening_balance": _comma(opening),
            "closing_balance": _comma(closing),
            "date_requested": _date(_value(values, "printDate", "statementDate", "date"), "%d %b %Y"),
            "document_id": order_id,
        })
        if _text(values.get("period")) and not values.get("periodStart"):
            raw_period = values["period"]
            separator = next(
                (token for token in (" to ", " - ", " – ", " — ") if token in raw_period),
                None,
            )
            period_parts = [p.strip() for p in raw_period.split(separator)] if separator else []
            if len(period_parts) == 2:
                v["period_start"] = _date(period_parts[0], "%d %b %Y")
                v["period_end"] = _date(period_parts[1], "%d %b %Y")
    elif slug == "standardbank-mymo-statement":
        lines = _address_lines(address)
        v.update({
            "account_number": account,
            "account_name": name,
            "product": "MYMOACC",
            "Branch": _value(values, "branch"),
            "address1": lines[0],
            "address2": lines[1],
            "address3": lines[2],
            "address4": lines[3],
            "address5": lines[4],
            "from_date": _date(_value(values, "from"), "%d %b %y"),
            "to_date": _date(_value(values, "to"), "%d %b %y"),
            "statement_date": _date(statement_date, "%d %b %y"),
            "available_balance": _rand(closing),
        })
    elif slug == "mukuru-statement":
        totals = _transaction_totals([r for r in (payload.get("lineItems") or []) if isinstance(r, dict)])
        v.update({
            "account_name": name,
            "surname": _value(values, "surname"),
            "id": _value(values, "idNumber"),
            "passport_country": _value(values, "passportCountry"),
            "mobile": _value(values, "mobileNumber"),
            "card_number": account,
            "closing_balance": _comma(closing),
            "reserve_balance": "0.00",
            "loads_this_month": _comma(totals["in"]),
        })
    elif slug == "absa-proof-of-address":
        v.update({
            "Account": account,
            "Name": name,
            "account_name": name,
            "entity_name": _value(values, "name", default=name),
            "registration_number": _value(values, "idNumber"),
            "account_type": _value(values, "accountType"),
            "branch_code": _value(values, "branchCode"),
            "customer_since": _value(values, "accountOpened"),
            "letter_date": _date(_value(values, "date"), "%d/%m/%Y"),
            "swift_code": "ABSAZAJJ",
        })
    elif slug == "nedbank-proof-of-address":
        v.update({
            "name": name,
            "account": account,
            "address": address,
            "stmt_date": _date(_value(values, "accountOpened", "date"), "%d/%m/%Y"),
        })
    elif slug == "standardbank-proof-of-address":
        v.update({
            "Date": _date(_value(values, "date"), "%d %B %Y"),
            "Name": name,
            "Account Number": account,
            "ID Number": _value(values, "idNumber"),
            "Account Type": _value(values, "accountType"),
            "Branch": _value(values, "branch"),
            "Branch Code": _value(values, "branchCode"),
            "Date Account Opened": _date(_value(values, "accountOpened"), "%d %B %Y"),
        })
    elif slug == "absa-proof-of-payment":
        v.update({
            "Name": name,
            "Account Number": account,
            "Date": _date(statement_date, "%d/%m/%Y"),
            "transaction_number": order_id,
        })
    elif slug == "capitec-proof-of-payment":
        v.update({
            "name": name,
            "account": account,
            "opening": _rand(opening),
            "closing": _rand(closing),
            "print": _date(statement_date, "%d/%m/%Y"),
        })
    elif slug == "capitec-instant-payment":
        v.update({
            "Name": name,
            "Account Number": account,
            "Beneficiary": _value(values, "beneficiary"),
            "Branch": _value(values, "branch"),
            "Reference": _value(values, "reference"),
            "Amount": _rand(_value(values, "amount")),
            "Payment Date": _date(statement_date, "%d/%m/%Y"),
        })
    elif slug == "nedbank-tax-certificate":
        v.update({
            "name": name,
            "Name": name,
            "client_number": _value(values, "clientNumber"),
            "id_number": _value(values, "idNumber"),
            "tax_number": _value(values, "taxReference"),
            "tax_year": _value(values, "taxYear"),
            "account_number": account,
            "debit_interest": _rand(_value(values, "debitInterest", default="0")),
            "credit_interest": _rand(_value(values, "creditInterest", default="0")),
            "closing_balance": _rand(closing),
        })
    elif slug == "matric-certificate":
        v.update({
            "learner_name": name,
            "Name": name,
            "id_number": _value(values, "idNumber"),
            "exam_number": _value(values, "examNumber"),
            "certificate_number": _value(values, "certificateNumber"),
            "exam": _value(values, "examYear"),
        })
        for index, row in enumerate(
            (row for row in (payload.get("lineItems") or []) if isinstance(row, dict)), 1
        ):
            if index > 6:
                break
            v[f"subject_{index}"] = _text(row.get("subject"))
            v[f"percentage_{index}"] = _text(row.get("percentage"))
            v[f"level_{index}"] = _text(row.get("level"))
    elif slug == "sars-tax-number":
        v.update({
            "name": name,
            "Name": name,
            "street_address": _value(values, "streetAddress"),
            "suburb": _value(values, "suburb"),
            "city": _value(values, "city"),
            "postal_code": _value(values, "postalCode"),
            "id_number": _value(values, "idNumber"),
            "tax_number": _value(values, "taxpayerReference"),
            "registration_date": _date(_value(values, "registrationDate"), "%d/%m/%Y"),
        })
    elif slug in {"payslip-v1", "payslip-v2"}:
        v.update({
            "employee_name": name,
            "employee_number": _value(values, "employeeNumber"),
            "employer": _value(values, "employer"),
            "period": _value(values, "period"),
            "job_title": _value(values, "jobTitle"),
            "id_number": _value(values, "idNumber"),
            "tax_number": _value(values, "taxNumber"),
            "employment_date": _value(values, "employmentDate"),
            "basic_salary": _value(values, "basicSalary"),
            "allowance": _value(values, "allowance"),
            "deduction": _value(values, "deduction"),
            "tax": _value(values, "tax"),
            "nett_pay": _value(values, "nettPay"),
        })
    elif slug.startswith("sicknote-"):
        exam = _value(values, "examDate")
        v.update({
            "patient_name": name,
            "dr_name": _value(values, "drName"),
            "qualification": _value(values, "qualification"),
            "pr_no": _value(values, "prNo"),
            "pr": _value(values, "pr"),
            "dr_address": _value(values, "drAddress"),
            "dr_address2": _value(values, "drAddress2"),
            "dr_email": _value(values, "drEmail"),
            "dr_phone": _value(values, "drPhone"),
            "exam_date": _date(exam, "%d %B %Y"),
            "sick_from": _date(_value(values, "sickFrom"), "%d %B %Y"),
            "sick_to": _date(_value(values, "sickTo"), "%d %B %Y"),
            "resume_date": _date(_value(values, "resumeWork"), "%d %B %Y"),
            "signature_date": _date(exam, "%d %B %Y"),
            "illness1": _value(values, "illness1"),
            "illness2": _value(values, "illness2"),
        })

    _expand_transactions(v, cfg, payload, tpl_path)
    v.setdefault("template_variant", cfg["file"])
    return v


# ------------------------------------------------------------------ fallbacks
# These three catalogue templates have no processor/renderer in the original
# batch pipeline. The fallbacks use the same Sheet API as render_statements.py
# and never vary their coordinates from user input.

def _set(sh: rs.Sheet, row: int, col: int, value: Any) -> None:
    sh.set_cell(row, col, [_text(value)])


def render_standardbank_poa(data_file: str, tpl: str, v: dict[str, str]):
    sh = rs.Sheet(tpl)
    name = _text(v.get("Name") or v.get("name"))
    safe = rs.safe_name(name) or "customer"
    _set(sh, 6, 1, v.get("Date", ""))
    _set(sh, 16, 1, name)
    _set(sh, 17, 1, v.get("ID Number", ""))
    _set(sh, 18, 1, v.get("Account Type", ""))
    _set(sh, 19, 1, v.get("Account Number", ""))
    _set(sh, 20, 1, v.get("Branch", ""))
    _set(sh, 21, 1, v.get("Branch Code", ""))
    _set(sh, 23, 1, v.get("Date Account Opened", ""))
    path = os.path.join(rs.OUT, f"StandardBank POA - {safe}.ods")
    sh.save(path)
    return path, 0


def render_absa_pop(data_file: str, tpl: str, v: dict[str, str]):
    sh = rs.Sheet(tpl)
    name = _text(v.get("Name") or v.get("name"))
    safe = rs.safe_name(name) or "payer"
    _set(sh, 7, 6, v.get("Date", ""))
    _set(sh, 9, 0, f"Dear {name}" if name else "Dear Customer")
    _set(sh, 11, 0, f"Subject: Notice Of Payment: {name}" if name else "Subject: Notice Of Payment")
    _set(sh, 15, 3, v.get("transaction_number", ""))
    _set(sh, 16, 3, v.get("Date", ""))
    _set(sh, 17, 3, "Current account")
    _set(sh, 18, 3, name)
    _set(sh, 19, 3, v.get("Account Number", ""))
    _set(sh, 20, 3, "")
    _set(sh, 21, 3, "")
    _set(sh, 22, 3, "Y")
    _set(sh, 23, 3, "")
    path = os.path.join(rs.OUT, f"ABSA POP - {safe}.ods")
    sh.save(path)
    return path, 0


def render_nedbank_tax(data_file: str, tpl: str, v: dict[str, str]):
    sh = rs.Sheet(tpl)
    name = _text(v.get("name") or v.get("Name"))
    account = _text(v.get("account_number"))
    safe = rs.safe_name(name) or "taxpayer"
    debit = _rand(v.get("debit_interest", "0"))
    credit = _rand(v.get("credit_interest", "0"))
    closing = _rand(v.get("closing_balance", "0"))
    _set(sh, 3, 0, " | ".join(filter(None, [name.upper(), v.get("tax_year", ""), account])))
    _set(sh, 13, 0, v.get("client_number", ""))
    _set(sh, 15, 0, v.get("id_number", ""))
    _set(sh, 17, 0, v.get("tax_number", ""))
    _set(sh, 22, 0, account)
    _set(sh, 22, 2, debit)
    _set(sh, 22, 4, credit)
    _set(sh, 22, 6, closing)
    _set(sh, 23, 2, debit)
    _set(sh, 23, 4, credit)
    _set(sh, 23, 6, closing)
    _set(sh, 55, 0, account)
    _set(sh, 55, 2, debit)
    _set(sh, 55, 4, credit)
    _set(sh, 55, 6, closing)
    _set(sh, 56, 2, debit)
    _set(sh, 56, 4, credit)
    _set(sh, 56, 6, closing)
    path = os.path.join(rs.OUT, f"Nedbank Tax Certificate - {safe}.ods")
    sh.save(path)
    return path, 0


_RENDERERS: dict[str, Any] = {
    name: getattr(rs, name)
    for name in (
        "render_fnb", "render_capitec", "render_nedbank", "render_absa",
        "render_gotyme", "render_mymo", "render_mukuru",
        "render_absa_statement", "render_capitec_pop",
        "render_capitec_instant", "render_nedbank_poa",
        "render_sicknote", "render_payslip", "render_matric", "render_sars_tax",
    )
}
_RENDERERS.update({
    "render_standardbank_poa": render_standardbank_poa,
    "render_absa_pop": render_absa_pop,
    "render_nedbank_tax": render_nedbank_tax,
})


def _audit_sheets(variables: dict[str, str], payload: dict[str, Any]) -> dict[str, tuple[list[str], list[list[str]]]]:
    headers = list(variables)
    ledger_rows = []
    for index, row in enumerate((payload.get("lineItems") or []), 1):
        if not isinstance(row, dict):
            continue
        direction = _direction(row)
        amount = _text(row.get("amount"))
        balance = _text(row.get("balance"))
        ledger_rows.append([
            str(index), str(index), _text(row.get("date")),
            _text(row.get("description")), _text(row.get("category")),
            direction, amount, balance,
            ("R" + amount) if amount else "", ("R" + balance) if balance else "",
            _text(row.get("bank_charges") or row.get("fees")), "",
        ])
    summary = [[
        _text(variables.get("account_name") or variables.get("Name")),
        _text(variables.get("account") or variables.get("Account Number")),
        _text(variables.get("period_start")), _text(variables.get("period_end")),
        _text(variables.get("opening") or variables.get("opening_balance")),
        _text(variables.get("total_credits")), _text(variables.get("total_debits")),
        _text(variables.get("total_fees")),
        _text(variables.get("closing") or variables.get("closing_balance")),
        "", _text(variables.get("n_transactions")), "",
    ]]
    return {
        "Variables": (headers, [[variables[key] for key in headers]]),
        "Transactions": (list(generate_transactions.LEDGER_HDR), ledger_rows),
        "Summary": (list(generate_transactions.SUMMARY_HDR), summary),
    }


def render(payload: dict[str, Any]) -> Path:
    """Render one website order into a private PDF and return its path."""
    slug = _text(payload.get("templateSlug"))
    cfg = registry.resolve(slug)
    order_id = re.sub(r"[^A-Za-z0-9_-]", "-", _text(payload.get("orderId")))[:40] or "ORDER"

    tpl_path = bankspec.resolve_path(cfg["file"])
    if tpl_path is None:
        raise FileNotFoundError(f"template not found: {cfg['file']}")

    variables = build_variables(slug, payload, str(tpl_path))
    order_dir = Path(config.WEB_OUT_DIR) / order_id
    order_dir.mkdir(parents=True, exist_ok=True)

    populated_path = order_dir / "populated.ods"
    generate_transactions.write_ods(populated_path, _audit_sheets(variables, payload))

    renderer_name = cfg["renderer"]
    renderer = _RENDERERS.get(renderer_name)
    if renderer is None:
        raise ValueError(f"Unknown renderer: {renderer_name}")

    previous_out = rs.OUT
    try:
        rs.OUT = str(order_dir)
        rs.validate_template(str(tpl_path))
        result = renderer(cfg["dataFile"], str(tpl_path), variables)
    finally:
        rs.OUT = previous_out

    rendered_path = Path(result[0] if isinstance(result, tuple) else result)
    final_ods = order_dir / f"{order_id}.ods"
    if rendered_path.resolve() != final_ods.resolve():
        os.replace(rendered_path, final_ods)

    # Per-template page plans are selected by output basename. Keep the public
    # manifest global, but give each order a unique basename so plans cannot
    # collide between templates.
    manifest = pdf_export.load_manifest()
    manifest[final_ods.name] = pdf_export.rel_template(str(tpl_path))
    pdf_export.save_manifest(manifest)

    pdf_path = order_dir / f"{order_id}.pdf"
    pdf_export.export_pdf(str(final_ods), pdf_path=str(pdf_path))
    return pdf_path
