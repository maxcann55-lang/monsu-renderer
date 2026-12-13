"""Contract tests for the website -> private renderer adapter."""
from __future__ import annotations

from pathlib import Path
from xml.etree import ElementTree as ET
import zipfile

import fitz
import pytest

import bankspec
import generate_transactions
import pdf_export
from backend_api import adapter, registry

TABLE_NS = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
TEXT_NS = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"

EXPECTED_SLUGS = {
    "fnb-bank-statement",
    "nedbank-bank-statement",
    "absa-bank-statement",
    "capitec-bank-statement",
    "gotyme-bank-statement",
    "standardbank-mymo-statement",
    "mukuru-statement",
    "absa-proof-of-address",
    "nedbank-proof-of-address",
    "standardbank-proof-of-address",
    "absa-proof-of-payment",
    "capitec-proof-of-payment",
    "capitec-instant-payment",
    "nedbank-tax-certificate",
    "matric-certificate",
    "sars-tax-number",
    "payslip-v1",
    "payslip-v2",
    "sicknote-v1",
    "sicknote-v2",
    "sicknote-v3",
    "sicknote-v4",
}


def payload(
    slug: str,
    order_id: str,
    fields: dict[str, str],
    line_items: list[dict[str, str]] | None = None,
) -> dict[str, object]:
    return {
        "orderId": order_id,
        "templateSlug": slug,
        "fields": fields,
        "lineItems": line_items or [],
    }


ABSA_POA = payload(
    "absa-proof-of-address",
    "TEST-ABSA-POA-1",
    {
        "date": "2026-03-11",
        "name": "Test Customer Trust",
        "account": "TEST000001",
        "accountType": "Current",
        "branch": "Test Branch",
        "branchCode": "000001",
        "idNumber": "TEST/2020/0001",
        "accountOpened": "2021-11-23",
    },
)

CAPITEC_POP = payload(
    "capitec-proof-of-payment",
    "TEST-CAPITEC-POP-1",
    {
        "name": "Test Customer",
        "account": "TEST000002",
        "from": "2026-03-10",
        "to": "2026-03-30",
        "printDate": "2026-04-17",
        "openingBalance": "160000.00",
        "closingBalance": "85000.00",
    },
)


def _ods_rows(path: Path) -> dict[str, list[list[str]]]:
    """Read the small text-only ODS files written by generate_transactions."""
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read("content.xml"))

    sheets: dict[str, list[list[str]]] = {}
    for table in root.iter(f"{TABLE_NS}table"):
        name = table.get(f"{TABLE_NS}name") or ""
        rows: list[list[str]] = []
        for row in table.findall(f"{TABLE_NS}table-row"):
            cells: list[str] = []
            for cell in row.findall(f"{TABLE_NS}table-cell"):
                text = "".join(
                    "".join(p.itertext())
                    for p in cell.findall(f"{TEXT_NS}p")
                )
                cells.append(text)
            rows.append(cells)
        sheets[name] = rows
    return sheets


@pytest.fixture(scope="module")
def rendered_pdfs() -> dict[str, Path]:
    if pdf_export.soffice_executable() is None:
        pytest.skip("LibreOffice is not installed")
    return {
        "absa": adapter.render(ABSA_POA),
        "capitec": adapter.render(CAPITEC_POP),
    }


def test_registry_covers_every_website_template() -> None:
    assert set(registry.ALLOWED) == EXPECTED_SLUGS
    assert len(registry.ALLOWED) == 22

    for slug, cfg in registry.ALLOWED.items():
        template = bankspec.resolve_path(cfg["file"])
        assert template is not None, f"missing template for {slug}: {cfg['file']}"
        assert template.is_file(), f"template is not a file for {slug}: {template}"
        assert cfg["dataFile"], f"missing dataFile for {slug}"
        assert cfg["renderer"] in adapter._RENDERERS, f"missing renderer for {slug}"
        assert callable(adapter._RENDERERS[cfg["renderer"]])


def test_aliases_normalise_website_field_names() -> None:
    template = bankspec.resolve_path(registry.resolve("matric-certificate")["file"])
    assert template is not None
    variables = adapter.build_variables(
        "matric-certificate",
        payload(
            "matric-certificate",
            "TEST-MATRIC-1",
            {"learnerName": "Test Learner", "idNumber": "TEST-ID"},
            [
                {"subject": "Mathematics", "percentage": "82", "level": "6"},
                {"subject": "English", "percentage": "71", "level": "5"},
            ],
        ),
        str(template),
    )
    assert variables["learner_name"] == "Test Learner"
    assert variables["Name"] == "Test Learner"
    assert variables["subject_1"] == "Mathematics"
    assert variables["percentage_2"] == "71"
    assert variables["level_2"] == "5"


@pytest.mark.parametrize(
    ("period", "expected_start", "expected_end"),
    [
        ("01 Jan 2026 to 31 Jan 2026", "01 Jan 2026", "31 Jan 2026"),
        ("01 Feb 2026 - 28 Feb 2026", "01 Feb 2026", "28 Feb 2026"),
        ("01 Mar 2026 – 31 Mar 2026", "01 Mar 2026", "31 Mar 2026"),
    ],
)
def test_gotyme_accepts_period_separators(
    period: str, expected_start: str, expected_end: str
) -> None:
    template = bankspec.resolve_path(registry.resolve("gotyme-bank-statement")["file"])
    assert template is not None
    variables = adapter.build_variables(
        "gotyme-bank-statement",
        payload(
            "gotyme-bank-statement",
            "TEST-GOTYME-1",
            {"name": "Test Customer", "accountNumber": "TEST000003", "period": period},
        ),
        str(template),
    )
    assert variables["period_start"] == expected_start
    assert variables["period_end"] == expected_end


def test_audit_sheets_match_generate_transactions_shape() -> None:
    item = {
        "date": "2026-03-01",
        "description": "Test credit",
        "category": "Deposit",
        "direction": "credit",
        "amount": "1250.00",
        "balance": "2250.00",
    }
    order = payload(
        "fnb-bank-statement",
        "TEST-FNB-1",
        {
            "accountHolder": "Test Customer",
            "accountNumber": "TEST000004",
            "openingBalance": "1000.00",
            "closingBalance": "2250.00",
        },
        [item],
    )
    template = bankspec.resolve_path(registry.resolve("fnb-bank-statement")["file"])
    assert template is not None
    variables = adapter.build_variables("fnb-bank-statement", order, str(template))
    sheets = adapter._audit_sheets(variables, order)

    assert list(sheets) == ["Variables", "Transactions", "Summary"]
    assert sheets["Transactions"][0] == list(generate_transactions.LEDGER_HDR)
    assert sheets["Summary"][0] == list(generate_transactions.SUMMARY_HDR)
    assert all(len(row) == len(generate_transactions.LEDGER_HDR) for row in sheets["Transactions"][1])
    assert all(len(row) == len(generate_transactions.SUMMARY_HDR) for row in sheets["Summary"][1])
    assert sheets["Transactions"][1][0][3] == "Test credit"
    assert sheets["Transactions"][1][0][5] == "in"
    assert variables["transaction_01_description"] == "Test credit"
    assert variables["transaction_01_direction"] == "in"


def test_golden_audit_workbook_matches_pipeline_output(rendered_pdfs: dict[str, Path]) -> None:
    pdf = rendered_pdfs["absa"]
    populated = pdf.parent / "populated.ods"
    assert populated.is_file()

    variables = adapter.build_variables(
        "absa-proof-of-address", ABSA_POA,
        str(bankspec.resolve_path(registry.resolve("absa-proof-of-address")["file"])),
    )
    assert variables["Name"] == "Test Customer Trust"
    assert variables["Account"] == "TEST000001"
    assert variables["letter_date"] == "11/03/2026"
    assert variables["customer_since"] == "2021-11-23"

    reference = pdf.parent / "golden-reference.ods"
    generate_transactions.write_ods(reference, adapter._audit_sheets(variables, ABSA_POA))
    assert _ods_rows(populated) == _ods_rows(reference)


@pytest.mark.parametrize(
    ("key", "expected_range"),
    [("absa", "A1:J48"), ("capitec", "A1:J61")],
)
def test_pdf_uses_the_saved_template_plan(
    rendered_pdfs: dict[str, Path], key: str, expected_range: str
) -> None:
    pdf = rendered_pdfs[key]
    assert pdf.is_file()
    assert pdf.stat().st_size > 2_000

    spec = pdf_export.spec_for(str(pdf.with_suffix(".ods")))
    assert spec is not None
    assert spec.ranges == [expected_range]

    with fitz.open(str(pdf)) as document:
        assert len(document) >= 1
        assert 590 <= document[0].rect.width <= 600
        assert 835 <= document[0].rect.height <= 850
