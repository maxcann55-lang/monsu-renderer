"""Allowlist mapping website template slugs to backend templates and renderers.

Only slugs listed here can be rendered. A caller can never supply a file path,
sheet name, print range, data file or renderer name.
"""
from __future__ import annotations

from typing import Any

# Structure: slug -> fixed, server-side rendering contract.
#   file      = .ods template, always relative to the backend project root
#   dataFile  = canonical populated-ODS basename used by output_name()
#   renderer  = renderer function name (built-in or adapter fallback)
#   ledger    = bankspec family used for transaction slot expansion, if any
#   slots     = fixed row count for families bankspec cannot discover
ALLOWED: dict[str, dict[str, Any]] = {
    "fnb-bank-statement": {
        "file": "Templates/V1/FNB Test NewTbl.ods",
        "dataFile": "FNB Samp (populated).ods",
        "renderer": "render_fnb",
        "ledger": "FNB",
    },
    "nedbank-bank-statement": {
        "file": "Templates/V1/Nedbank Test NewTbl.ods",
        "dataFile": "Nedbank Samp (populated).ods",
        "renderer": "render_nedbank",
        "ledger": "Nedbank",
    },
    "absa-bank-statement": {
        "file": "Templates/V1/ABSA Statement New.ods",
        "dataFile": "ABSA Statement Samp (populated).ods",
        "renderer": "render_absa_statement",
        "ledger": "ABSA Statement",
    },
    "capitec-bank-statement": {
        "file": "Templates/V1/Capitec Personal New Table.ods",
        "dataFile": "Capitec Samp (populated).ods",
        "renderer": "render_capitec",
        "ledger": "Capitec",
    },
    "gotyme-bank-statement": {
        "file": "Templates/V1/GoTyme Statement New Table.ods",
        "dataFile": "GoTyme Samp (populated).ods",
        "renderer": "render_gotyme",
        "ledger": "GoTyme",
    },
    "standardbank-mymo-statement": {
        "file": "Templates/V1/STANDARDBANK MYMO New Table.ods",
        "dataFile": "StandardBank Samp (populated).ods",
        "renderer": "render_mymo",
        "ledger": "MyMo",
        "slots": 32,
    },
    "mukuru-statement": {
        "file": "Templates/V1/Mukuru New Table.ods",
        "dataFile": "Mukuru Samp (populated).ods",
        "renderer": "render_mukuru",
        "ledger": "Mukuru",
    },
    "absa-proof-of-address": {
        "file": "Templates/V1/ABSA POA New Table.ods",
        "dataFile": "ABSA POA Samp (populated).ods",
        "renderer": "render_absa",
    },
    "nedbank-proof-of-address": {
        "file": "Templates/V1/Nedbank POA New Table.ods",
        "dataFile": "Nedbank POA Samp (populated).ods",
        "renderer": "render_nedbank_poa",
    },
    "standardbank-proof-of-address": {
        "file": "Templates/V1/STANDARDBANK POA New Table.ods",
        "dataFile": "StandardBank POA Samp (populated).ods",
        "renderer": "render_standardbank_poa",
    },
    "absa-proof-of-payment": {
        "file": "Templates/V1/ABSA POP New Table.ods",
        "dataFile": "ABSA POP Samp (populated).ods",
        "renderer": "render_absa_pop",
    },
    "capitec-proof-of-payment": {
        "file": "Templates/V1/Capitec POP New Table.ods",
        "dataFile": "Capitec POP Samp (populated).ods",
        "renderer": "render_capitec_pop",
    },
    "capitec-instant-payment": {
        "file": "Templates/V1/Capitec Instant Payment Notification.ods",
        "dataFile": "Capitec Instant Samp (populated).ods",
        "renderer": "render_capitec_instant",
    },
    "nedbank-tax-certificate": {
        "file": "Templates/V1/Nedbank Tax Cert Table.ods",
        "dataFile": "Nedbank Tax Cert (populated).ods",
        "renderer": "render_nedbank_tax",
    },
    "matric-certificate": {
        "file": "Templates/V1/Matric Certificate.ods",
        "dataFile": "Matric Certificate Samp (populated).ods",
        "renderer": "render_matric",
    },
    "sars-tax-number": {
        "file": "Templates/V1/SARS Tax Number.ods",
        "dataFile": "SARS Tax Number Samp (populated).ods",
        "renderer": "render_sars_tax",
    },
    "payslip-v1": {
        "file": "Templates/V1/PAYSLIP V1.ods",
        "dataFile": "Payslip Samp (populated).ods",
        "renderer": "render_payslip",
    },
    "payslip-v2": {
        "file": "Templates/V1/PAYSLIP V2.ods",
        "dataFile": "Payslip Samp (populated).ods",
        "renderer": "render_payslip",
    },
    "sicknote-v1": {
        "file": "Templates/V1/SICKNOTE V1 New Table.ods",
        "dataFile": "Sicknote Samp (populated).ods",
        "renderer": "render_sicknote",
    },
    "sicknote-v2": {
        "file": "Templates/V1/SICKNOTE V2 New Table.ods",
        "dataFile": "Sicknote Samp (populated).ods",
        "renderer": "render_sicknote",
    },
    "sicknote-v3": {
        "file": "Templates/V1/SICKNOTE V3.ods",
        "dataFile": "Sicknote Samp (populated).ods",
        "renderer": "render_sicknote",
    },
    "sicknote-v4": {
        "file": "Templates/V1/SICKNOTE V4.ods",
        "dataFile": "Sicknote Samp (populated).ods",
        "renderer": "render_sicknote",
    },
}


def is_allowed(slug: str) -> bool:
    return slug in ALLOWED


def resolve(slug: str) -> dict[str, Any]:
    if slug not in ALLOWED:
        raise ValueError(f"Unknown template slug: {slug}")
    return dict(ALLOWED[slug])


def all_slugs() -> list[str]:
    return sorted(ALLOWED)
