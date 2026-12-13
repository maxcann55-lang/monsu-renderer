# Monsu AI

Generate realistic, internally consistent South African bank statements and
supporting documents from spreadsheet templates.

The app reads one row per account from the sample spreadsheets in `Data/`,
synthesises a transaction ledger whose opening balance, running balances and
closing balance reconcile exactly, then renders the result into the matching
ODS template and exports a print-ready PDF.

Supported documents:

| Family | Documents |
| --- | --- |
| Ledger statements | FNB, Capitec Personal, Nedbank, ABSA Statement, GoTyme, StandardBank MyMo, Mukuru |
| Notices / POA | ABSA POA, ABSA POP, Capitec POP, Capitec Instant Payment Notification, Nedbank POA, StandardBank POA |
| Certificates | Nedbank Tax Certificate, Matric Certificate, SARS Tax Number |
| HR | Sicknote V1-V4, Payslip V1-V2 |

## Requirements

- Python 3.10 or newer (tested on 3.13)
- LibreOffice (required for PDF export only)

Install the Python dependencies:

```bat
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

LibreOffice is found automatically in the default install locations. If it is
installed elsewhere, set `MONSU_SOFFICE` to the `soffice.com` executable.

## Running

```bat
run_monsu.bat
```

or directly:

```bat
python monsufull.py
```

Pick a template (or **All templates (bulk)**), optionally choose a data file,
then **Generate**. Output `.ods` files are written to `Statements/`.

Use **Export PDFs to Statements/PDF** to convert the current selection. Each
document is rendered once per page range and centred on its page. The
**PDF Layout** dialog edits the per-template page ranges, page size, scale and
margins stored in `pdf_layouts.json`.

Headless batch:

```bat
run_monsu_dynamic.bat
```

## Project layout

```
Data/                 input sample spreadsheets (one row per account)
Templates/V1..V3/     ODS document templates
Statements/           generated .ods documents (ignored by git)
Statements/PDF/       exported PDFs (ignored by git)
pdf_layouts.json      per-template PDF page plans
pdf_export.py         ODS print preparation, LibreOffice conversion, centring
monsufull.py          primary Tk UI
monsui.py             secondary checkbox-driven UI
generate_transactions.py  ledger synthesis (Variables/Transactions/Summary)
render_statements.py      template rendering
bankspec.py           template registry and slot-capacity discovery
paths.py              resolved project paths
```

## Configuration

All paths can be overridden with environment variables:

| Variable | Default | Meaning |
| --- | --- | --- |
| `MONSU_ROOT` | this folder | project root |
| `MONSU_DATA` | `<root>/Data` | input spreadsheets |
| `MONSU_OUT` | `<root>/Statements` | rendered documents |
| `MONSU_TEMPLATES` | `<root>/Templates` | template folder |
| `MONSU_SOFFICE` | auto-detected | LibreOffice `soffice.com` binary |

## Tests

```bat
python -m pytest _tmp/test_suite.py -q
python build.py --no-generate
```

`build.py` regenerates, renders, removes stale outputs and runs
`verify_outputs.py`; add `--pages` to also convert to PDF and check page
counts (slower).

## Disclaimer

This tool generates **sample** documents for testing and demonstration. The
names, account numbers, balances and transactions are synthetic. Generated
documents must not be presented as genuine bank, tax, education or medical
records. Obtain legal review and add a visible SAMPLE marking before
distributing outputs outside a controlled test environment.
