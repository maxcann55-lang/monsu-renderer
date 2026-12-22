"""Headless counterpart of the local full UI's generation workflow.

`monsufull.py` and the hosted PC agent both call `run_generation()` so the
queued job executes exactly the same generate -> render -> PDF export pipeline
as the Tkinter window. Tk is never imported here.

The module owns the stable option keys published to the hosted admin. Keys are
filenames or template labels, never absolute paths, so the browser cannot learn
where private files live on the PC.
"""

from __future__ import annotations

import shutil
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

import bankspec
import paths

BASE = paths.ROOT
DATA = paths.DATA
OUT = paths.OUT

ALL_TEMPLATES = "All templates (bulk)"

# Token -> (wired input file, populated file, wired template)
BANKS = {
    "FNB": ("FNB Samp.ods", "FNB Samp (populated).ods", "Templates/V1/FNB Test NewTbl.ods"),
    "NEDBANK POA": ("Nedbank POA Samp.xlsx", "Nedbank POA Samp (populated).ods", "Templates/V1/Nedbank POA New Table.ods"),
    "NEDBANK": ("Nedbank Samp.ods", "Nedbank Samp (populated).ods", "Templates/V1/Nedbank Test NewTbl.ods"),
    "CAPITEC INSTANT": ("Capitec Instant Samp.xlsx", "Capitec Instant Samp (populated).ods", "Templates/V1/Capitec Instant Payment Notification.ods"),
    "CAPITEC POP": ("Capitec POP Samp.xlsx", "Capitec POP Samp (populated).ods", "Templates/V1/Capitec POP New Table.ods"),
    "CAPITEC": ("Capitec Samp.ods", "Capitec Samp (populated).ods", "Templates/V1/Capitec Personal New Table.ods"),
    "ABSA STATEMENT": ("ABSA Statement Samp.xlsx", "ABSA Statement Samp (populated).ods", "Templates/V1/ABSA Statement New.ods"),
    "ABSA": ("ABSA POA Samp.ods", "ABSA POA Samp (populated).ods", "Templates/V1/ABSA POA New Table.ods"),
    "GOTYME": ("GoTyme Samp.xlsx", "GoTyme Samp (populated).ods", "Templates/V1/GoTyme Statement New Table.ods"),
    "MUKURU": ("Mukuru Samp.ods", "Mukuru Samp (populated).ods", "Templates/V1/Mukuru New Table.ods"),
    "STANDARDBANK": ("Standardbank MyMo Samp.ods", "StandardBank Samp (populated).ods", "Templates/V1/STANDARDBANK MYMO New Table.ods"),
    "SICKNOTE": ("Sicknote Samp.ods", "Sicknote Samp (populated).ods", "Templates/V1/SICKNOTE V1 New Table.ods"),
    "PAYSLIP": ("Payslip Samp.ods", "Payslip Samp (populated).ods", "Templates/V1/PAYSLIP V1.ods"),
    "MATRIC": ("Matric Certificate Samp.xlsx", "Matric Certificate Samp (populated).ods", "Templates/V1/Matric Certificate.ods"),
    "SARS": ("SARS Tax Number Samp.xlsx", "SARS Tax Number Samp (populated).ods", "Templates/V1/SARS Tax Number.ods"),
}

BANK_FAMILY = {
    "FNB": "FNB", "NEDBANK": "Nedbank", "CAPITEC": "Capitec", "ABSA": "ABSA",
    "GOTYME": "GoTyme", "STANDARDBANK": "StandardBank", "MUKURU": "Mukuru",
    "ABSA STATEMENT": "ABSA", "CAPITEC POP": "Capitec",
    "CAPITEC INSTANT": "Capitec", "NEDBANK POA": "Nedbank",
    "SICKNOTE": "Sicknote", "PAYSLIP": "Payslip",
    "MATRIC": "Matric Certificate", "SARS": "SARS Tax Number",
}

TEMPLATE_ORDER = [
    bankspec.FAMILY_LABELS["GoTyme"],
    bankspec.FAMILY_LABELS["Mukuru"],
    "Templates/V1/ABSA POA New Table.ods",
    bankspec.FAMILY_LABELS["ABSA Statement"],
    "Templates/V1/Nedbank POA New Table.ods",
    "Templates/V1/Capitec POP New Table.ods",
    "Templates/V1/Capitec Instant Payment Notification.ods",
    bankspec.FAMILY_LABELS["FNB"],
    "Templates/V1/SICKNOTE V1 New Table.ods",
    "Templates/V1/SICKNOTE V2 New Table.ods",
    "Templates/V1/SICKNOTE V3.ods",
    "Templates/V1/SICKNOTE V4.ods",
    "Templates/V1/PAYSLIP V1.ods",
    "Templates/V1/PAYSLIP V2.ods",
    "Templates/V1/Matric Certificate.ods",
    "Templates/V1/SARS Tax Number.ods",
    bankspec.FAMILY_LABELS["Capitec"],
    bankspec.FAMILY_LABELS["Nedbank"],
    "Templates/V1/STANDARDBANK MYMO New Table.ods",
]

_KIND_KEY = {
    "FNB": "FNB", "Nedbank": "NEDBANK", "Capitec": "CAPITEC",
    "GoTyme": "GOTYME", "ABSA Statement": "ABSA STATEMENT",
    "Mukuru": "MUKURU",
}

def template_key(entry: str) -> str:
    """Path-free hosted key for a template picker entry."""
    return entry if entry in bankspec.FAMILY_BY_LABEL else Path(entry).stem


TEMPLATE_BY_KEY = {template_key(entry): entry for entry in TEMPLATE_ORDER}

# Hosted jobs use path-free labels. The Tk picker and older automation may still
# pass a concrete relative entry or wired V1 path; all are fixed constants, so
# accepting them keeps one pipeline without opening a path injection hole.
ALLOWED_TEMPLATES = frozenset(TEMPLATE_ORDER).union(
    TEMPLATE_BY_KEY,
    {template for _data, _populated, template in BANKS.values()},
)

LogCallback = Callable[[str], None]


class GenerationInputError(ValueError):
    """A submitted key is unknown or maps to an unsafe local combination."""


@dataclass(frozen=True)
class GenerationResult:
    bank: str
    summary: dict[str, object]
    outputs: list[dict[str, str]]


def _log(callback: LogCallback | None, message: str) -> None:
    if callback is None:
        return
    try:
        callback(message)
    except Exception:
        # A failed log sink must never abort generation.
        pass


def detect_bank(name: str | None) -> str | None:
    upper = (name or "").upper()
    for key in sorted(BANKS, key=len, reverse=True):
        if key in upper:
            return key
    return None


_PROMPT_SYNONYMS = {
    "standard bank": "STANDARDBANK",
    "standardbank": "STANDARDBANK",
    "mymo": "STANDARDBANK",
    "capitec bank": "CAPITEC",
    "absa bank": "ABSA",
    "fnb bank": "FNB",
    "first national": "FNB",
    "sick note": "SICKNOTE",
}

_NO_PDF_PHRASES = (
    "no pdf",
    "without pdf",
    "skip pdf",
    "no optional pdf",
    "drop the pdf",
    "remove the pdf",
)


def _prompt_template(text: str) -> str | None:
    """Return an explicit template entry named in the prompt, if any."""
    for entry in TEMPLATE_ORDER:
        stem = Path(entry).stem.lower()
        if len(stem) >= 4 and stem in text:
            return entry
    return None


def _prompt_bank(text: str) -> str | None:
    """Return the bank token named in the prompt, if any."""
    for phrase, bank in sorted(_PROMPT_SYNONYMS.items(), key=lambda item: len(item[0]), reverse=True):
        if phrase in text:
            return bank
    for bank in sorted(BANKS, key=len, reverse=True):
        filename = BANKS[bank][0]
        stem = Path(filename).stem.lower()
        if filename.lower() in text or (len(stem) >= 4 and stem in text) or bank.lower() in text:
            return bank
    return None


def apply_prompt(
    prompt: str | None,
    data_key: str,
    template_choice: str,
    pdf_key: str | None = None,
) -> tuple[str, str, str | None, list[str]]:
    """Map a natural-language instruction onto the runner's existing knobs.

    The cloud runner has no model call, so prompts are interpreted with a small,
    deterministic vocabulary: bank/template names, "all templates" and "no PDF".
    Anything else is ignored rather than guessed, and every applied change is
    reported back in the job log and summary.
    """
    if not prompt:
        return data_key, template_choice, pdf_key, []

    text = prompt.lower()
    notes: list[str] = []

    if any(phrase in text for phrase in ("all templates", "everything", "bulk run", "every template")):
        if template_choice != ALL_TEMPLATES:
            template_choice = ALL_TEMPLATES
            notes.append(f"template → {ALL_TEMPLATES}")
    else:
        entry = _prompt_template(text)
        bank = _prompt_bank(text) if entry is None else bank_for_template(entry)
        if entry is not None:
            chosen = template_key(entry)
            if template_choice != chosen:
                template_choice = chosen
                notes.append(f"template → {Path(entry).stem}")
        if bank is not None:
            data, _populated, wired = BANKS[bank]
            family_label = BANK_FAMILY.get(bank, bank)
            if entry is None:
                # Family labels let the runner pick V1/V2/V3 per row; narrower
                # tokens (POA/statement/payslip/...) pin their wired template.
                if _KIND_KEY.get(family_label) == bank:
                    chosen, label = family_label, family_label
                else:
                    chosen, label = template_key(wired), Path(wired).stem
                if template_choice != chosen:
                    template_choice = chosen
                    notes.append(f"template → {label}")
            if data_key != data:
                data_key = data
                notes.append(f"data → {data}")

    if any(phrase in text for phrase in _NO_PDF_PHRASES):
        if pdf_key:
            pdf_key = None
            notes.append("optional PDF removed")

    return data_key, template_choice, pdf_key, notes


def bank_for_template(template: str | None) -> str | None:
    if not template:
        return None
    kind = bankspec.FAMILY_BY_LABEL.get(template)
    if kind is not None:
        return _KIND_KEY.get(kind)
    for key, (_data, _populated, wired) in BANKS.items():
        if wired == template:
            return key
    name = Path(template).name
    for key, (_data, _populated, wired) in BANKS.items():
        if Path(wired).name == name:
            return key
    resolved = (Path(template) if Path(template).is_absolute() else BASE / Path(template)).resolve()
    for kind, rels in bankspec.TEMPLATE_VARIANTS.items():
        for rel in rels:
            if (BASE / rel).resolve() == resolved:
                return _KIND_KEY.get(kind)
    upper = name.upper()
    if upper.startswith("SICKNOTE"):
        return "SICKNOTE"
    if upper.startswith("PAYSLIP"):
        return "PAYSLIP"
    if upper.startswith("MATRIC"):
        return "MATRIC"
    if upper.startswith("SARS"):
        return "SARS"
    return None


def template_available(entry: str) -> bool:
    if entry in bankspec.FAMILY_BY_LABEL:
        kind = bankspec.FAMILY_BY_LABEL[entry]
        return any((BASE / rel).exists() for rel in bankspec.TEMPLATE_VARIANTS.get(kind, ()))
    return (BASE / Path(entry)).exists()


def option_catalog() -> list[dict[str, object]]:
    """Stable, path-free options for the hosted admin dropdowns."""
    options: list[dict[str, object]] = []

    for bank, (filename, _populated, _template) in BANKS.items():
        options.append({
            "kind": "data",
            "key": filename,
            "label": f"{bank} — {filename}",
            "available": (DATA / filename).exists(),
        })

    options.append({
        "kind": "template",
        "key": ALL_TEMPLATES,
        "label": ALL_TEMPLATES,
        "available": True,
    })
    for entry in TEMPLATE_ORDER:
        key = template_key(entry)
        options.append({
            "kind": "template",
            "key": key,
            "label": key,
            "available": template_available(entry),
        })

    if DATA.is_dir():
        for pdf in sorted(DATA.glob("*.pdf"), key=lambda p: p.name.lower()):
            options.append({
                "kind": "pdf",
                "key": pdf.name,
                "label": pdf.name,
                "available": True,
            })

    return options


def _resolve_data(key: str | None) -> tuple[Path | None, str | None, str | None]:
    if not key:
        return None, None, None
    canonical = {filename: bank for bank, (filename, _p, _t) in BANKS.items()}
    bank = canonical.get(key)
    if bank is None:
        raise GenerationInputError("UNKNOWN_DATA_FILE")
    path = DATA / key
    if not path.is_file():
        raise GenerationInputError("DATA_FILE_MISSING")
    return path, key, bank


def _resolve_template(key: str | None) -> str | None:
    if not key or key == ALL_TEMPLATES:
        return None
    if key not in ALLOWED_TEMPLATES:
        raise GenerationInputError("UNKNOWN_TEMPLATE")
    entry = TEMPLATE_BY_KEY.get(key, key)
    if not template_available(entry):
        raise GenerationInputError("TEMPLATE_MISSING")
    return entry


def _resolve_pdf(key: str | None) -> Path | None:
    if not key:
        return None
    name = key[5:] if key.startswith("Data/") else key
    if not name or name in (".", "..") or "/" in name or "\\" in name:
        raise GenerationInputError("UNKNOWN_OPTIONAL_PDF")
    path = DATA / name
    if not path.is_file():
        raise GenerationInputError("OPTIONAL_PDF_MISSING")
    return path


def _copy_data_if_needed(source: Path | None, bank: str | None, data_key: str | None) -> None:
    if source is None or data_key is None:
        return
    destination = DATA / data_key
    if source.resolve() == destination.resolve():
        return
    if destination.exists():
        raise GenerationInputError("DATA_DESTINATION_IN_USE")
    try:
        shutil.copy2(source, destination)
    except OSError as exc:
        raise GenerationInputError("DATA_COPY_FAILED") from exc


def _output_files(since: float | None = None) -> list[dict[str, str]]:
    """Return only files written by the current run, never stale local output."""
    if not OUT.is_dir():
        return []
    files: list[dict[str, str]] = []
    for path in sorted(OUT.rglob("*"), key=lambda p: str(p.relative_to(OUT)).lower()):
        if not path.is_file() or path.suffix.lower() not in {".ods", ".pdf"}:
            continue
        if since is not None and path.stat().st_mtime < since - 1:
            continue
        relative = path.relative_to(OUT).as_posix()
        files.append({
            "name": path.name,
            "kind": "pdf" if path.suffix.lower() == ".pdf" else "ods",
            "relativePath": relative,
        })
    return files


def _document_names_from_populated(
    rs_module, populated_files: list[str]
) -> set[str]:
    """Document basenames implied by the rows the generator actually wrote.

    generate_transactions normalises each input row into a populated workbook.
    Reading those workbooks with the renderer's own loader gives the exact set
    of documents the current input permits; every other output is stale.
    """
    allowed: set[str] = set()
    for data_file in populated_files:
        path = DATA / data_file
        if not path.is_file():
            continue
        try:
            variables_rows = rs_module.load_variables(str(path))
        except Exception:
            continue
        for variables in variables_rows:
            try:
                allowed.add(Path(rs_module.output_name(data_file, variables)).name)
            except Exception:
                continue
    return allowed


def run_generation(
    data_key: str | None,
    template_key: str | None,
    pdf_key: str | None = None,
    log: LogCallback | None = None,
    export_pdfs: bool = True,
    data_source: str | Path | None = None,
    pdf_source: str | Path | None = None,
) -> GenerationResult:
    """Run the shared pipeline and return a PII-light summary plus output list.

    ``data_key``/``pdf_key`` are hosted allowlist keys. The local Tk UI instead
    passes browsed ``data_source``/``pdf_source`` paths; the data file is copied
    to its canonical Data/ name before the pipeline starts, preserving the old
    window's behaviour. No absolute path is ever written to the hosted log.
    """
    data_path, data_file, bank_from_data = _resolve_data(data_key)
    template = _resolve_template(template_key)
    optional_pdf = _resolve_pdf(pdf_key)

    if data_source is not None:
        source = Path(data_source)
        if not source.is_file() or source.suffix.lower() not in {".ods", ".xlsx"}:
            raise GenerationInputError("DATA_FILE_MISSING")
        bank_from_browsed = detect_bank(source.name)
        candidate = BANKS[bank_from_browsed][0] if bank_from_browsed else source.name
        destination = DATA / candidate
        if source.resolve() != destination.resolve():
            try:
                shutil.copy2(source, destination)
            except OSError as exc:
                raise GenerationInputError("DATA_COPY_FAILED") from exc
        data_path, data_file, bank_from_data = destination, candidate, bank_from_browsed

    if pdf_source is not None:
        selected_pdf = Path(pdf_source)
        if not selected_pdf.is_file() or selected_pdf.suffix.lower() != ".pdf":
            raise GenerationInputError("OPTIONAL_PDF_MISSING")
        optional_pdf = selected_pdf

    all_mode = template is None
    bank = None if all_mode else bank_from_data or bank_for_template(template)
    if bank_from_data and template and template != ALL_TEMPLATES:
        template_bank = bank_for_template(template)
        if template_bank and template_bank != bank_from_data:
            raise GenerationInputError("BANK_TEMPLATE_MISMATCH")

    _copy_data_if_needed(data_path, bank, data_file)

    if str(BASE) not in sys.path:
        sys.path.insert(0, str(BASE))

    import bankspec as live_bankspec
    import generate_transactions as gt
    import render_statements as rs

    gt.DATA_DIR = DATA
    rs.BASE = str(BASE)
    rs.DATA = str(DATA)
    rs.OUT = str(OUT)
    gt.BANK_FILTER = set()
    rs.TEMPLATE_FILTER = None
    rs.JOB_FILTER = None

    _log(log, "Starting generation")
    if all_mode:
        _log(log, f"All templates (bulk): running all {len(BANKS)} banks")
    elif bank:
        _log(log, f"Selected bank: {bank}")
    elif template:
        _log(log, f"Template pin: {template}")
    if optional_pdf is not None:
        _log(log, "Optional PDF reference selected (not used by the generator)")

    if bank:
        canonical = BANKS[bank][0]
        gt.BANK_FILTER.add(canonical)
        rs.JOB_FILTER = BANKS[bank][1]
        rs.TEMPLATE_FILTER = BANKS[bank][2]

    if template and template != ALL_TEMPLATES:
        if template in bankspec.FAMILY_BY_LABEL:
            live_bankspec.set_override(None)
            _log(log, "Template family: V1/V2/V3 chosen per row")
        else:
            live_bankspec.set_override(template)
            _log(log, "Template pin applied")
    else:
        live_bankspec.set_override(None)

    started_at = time.time()
    populated_files = [BANKS[bank][1]] if bank in BANKS else []
    if all_mode:
        populated_files = [
            populated for _data, populated, _template in BANKS.values()
            if (DATA / populated).is_file()
        ]
    try:
        _log(log, "Running generate_transactions")
        generation_failures = list(gt.main() or [])
        # A failed family leaves its previous populated workbook on disk.  Never
        # use that stale row set as an allowlist, or the renderer will happily
        # regenerate old documents for a family whose generation just failed.
        failed_banks = {str(item).split(":", 1)[0].strip()
                        for item in generation_failures}
        if failed_banks:
            failed_populated = {
                entry[1] for name, entry in BANKS.items()
                if BANK_FAMILY.get(name, name) in failed_banks
            }
            populated_files = [p for p in populated_files
                               if p not in failed_populated]
            _log(log, "Excluding stale output for failed bank(s): "
                      + ", ".join(sorted(failed_banks)))
        allowed = _document_names_from_populated(rs, populated_files)
        rs.ALLOWED_OUTPUTS = allowed
        _log(log, f"Input file contains {len(allowed)} document(s); generating only those rows")
        _log(log, "Running render_statements")
        rs.main()
        problems = generation_failures + list(getattr(rs, "LAST_FAILURES", []))

        allowed_stems = {Path(name).stem.casefold() for name in allowed}
        run_outputs = [
            item for item in _output_files(since=started_at)
            if Path(item["name"]).stem.casefold() in allowed_stems
        ]
        exported = 0
        export_failures = 0
        if export_pdfs:
            import pdf_export
            ods_files = [str(OUT / item["relativePath"]) for item in run_outputs if item.get("kind") == "ods"]
            _log(log, f"Exporting {len(ods_files)} PDF(s)")
            results = pdf_export.export_batch(ods_files)
            exported = sum(1 for _ods, _pdf, error in results if not error)
            export_failures = len(results) - exported
            _log(log, f"PDF export complete: {exported} exported, {export_failures} failed")

        outputs = [
            item for item in _output_files(since=started_at)
            if Path(item["name"]).stem.casefold() in allowed_stems
        ]
        ods_count = sum(1 for item in outputs if item["kind"] == "ods")
        if problems or export_failures:
            _log(log, f"Finished with {len(problems)} pipeline problem(s) and {export_failures} export failure(s)")
        else:
            _log(log, "Complete")

        summary = {
            "bank": bank or "ALL",
            "template": template_key or ALL_TEMPLATES,
            "optionalPdf": bool(optional_pdf),
            "generatedDocuments": ods_count,
            "exportedPdfs": exported,
            "pipelineProblems": len(problems),
            "exportFailures": export_failures,
        }
        return GenerationResult(bank=bank or "ALL", summary=summary, outputs=outputs)
    finally:
        rs.ALLOWED_OUTPUTS = None
        live_bankspec.set_override(None)
