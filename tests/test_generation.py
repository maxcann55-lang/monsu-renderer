"""Tests for the shared generation runner and the PC generation worker."""
from __future__ import annotations

import json
import sys
import types
from pathlib import Path
from typing import Any, Callable, Mapping

import pytest

import generate_transactions as gt
import render_statements as rs

from backend_api import generation_runner as gr
from backend_api.render_agent import AgentConfig, HttpResponse, RenderAgent


class _Bag:
    pass


def _temp_project(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> tuple[Path, Path]:
    data = tmp_path / "Data"
    out = tmp_path / "Statements"
    (data).mkdir()
    (out / "PDF").mkdir(parents=True)
    (data / "FNB Samp.ods").write_bytes(b"sample")
    (data / "Nedbank Samp.ods").write_bytes(b"sample")
    monkeypatch.setattr(gr, "DATA", data)
    monkeypatch.setattr(gr, "OUT", out)
    monkeypatch.setattr(gr, "template_available", lambda entry: True)
    monkeypatch.setattr(gr.bankspec, "set_override", lambda value: None)
    return data, out


def _install_fake_pipeline(
    monkeypatch: pytest.MonkeyPatch, calls: list[Any], out: Path
) -> None:
    gt = _Bag()
    gt.BANK_FILTER = set()
    gt.DATA_DIR = ""
    calls.append(("gt-module", gt))

    def gt_main() -> list[str]:
        calls.append(("generate", set(gt.BANK_FILTER)))
        return []

    gt.main = gt_main

    rs = _Bag()
    rs.LAST_FAILURES = []
    rs.BASE = rs.DATA = rs.OUT = ""
    rs.TEMPLATE_FILTER = None
    rs.JOB_FILTER = None

    def rs_main() -> None:
        calls.append(("render", rs.JOB_FILTER, rs.TEMPLATE_FILTER))
        (out / "FNB Samp (populated).ods").write_bytes(b"ods")

    rs.main = rs_main

    pdf = _Bag()

    def documents_for_families(families: Any) -> list[str]:
        calls.append(("families", families))
        return ["FNB Samp (populated).ods"]

    def export_batch(files: list[str]) -> list[tuple[str, str, str | None]]:
        (out / "PDF" / "FNB Samp (populated).pdf").write_bytes(b"%PDF-test")
        return [(files[0], "PDF/FNB Samp (populated).pdf", None)]

    pdf.documents_for_families = documents_for_families
    pdf.export_batch = export_batch
    monkeypatch.setitem(sys.modules, "generate_transactions", gt)
    monkeypatch.setitem(sys.modules, "render_statements", rs)
    monkeypatch.setitem(sys.modules, "pdf_export", pdf)


def test_option_catalog_uses_stable_keys_without_paths() -> None:
    options = gr.option_catalog()
    assert any(option["key"] == gr.ALL_TEMPLATES for option in options)
    assert any(option["key"] == "FNB Samp.ods" for option in options)
    assert all(":" not in str(option["key"]) for option in options)
    assert all("/" not in str(option["key"]) for option in options)
    assert all("\\" not in str(option["key"]) for option in options)
    assert all(isinstance(option["available"], bool) for option in options)


def test_run_generation_wires_bank_and_returns_safe_summary(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    data, out = _temp_project(tmp_path, monkeypatch)
    calls: list[Any] = []
    _install_fake_pipeline(monkeypatch, calls, out)
    logs: list[str] = []

    result = gr.run_generation(
        data_key="FNB Samp.ods",
        template_key=gr.BANKS["FNB"][2],
        log=logs.append,
    )

    assert ("generate", {"FNB Samp.ods"}) in calls
    assert ("render", "FNB Samp (populated).ods", gr.BANKS["FNB"][2]) in calls
    assert result.summary["bank"] == "FNB"
    assert result.summary["exportedPdfs"] == 1
    assert any(output["kind"] == "pdf" for output in result.outputs)
    assert str(tmp_path) not in " ".join(logs)
    assert str(data) not in " ".join(logs)
    assert str(out) not in " ".join(logs)


def test_run_generation_rejects_unsafe_keys(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    _data, out = _temp_project(tmp_path, monkeypatch)
    calls: list[Any] = []
    _install_fake_pipeline(monkeypatch, calls, out)

    with pytest.raises(gr.GenerationInputError) as unknown:
        gr.run_generation("secret.ods", gr.ALL_TEMPLATES)
    assert str(unknown.value) == "UNKNOWN_DATA_FILE"

    with pytest.raises(gr.GenerationInputError) as mismatch:
        gr.run_generation("Nedbank Samp.ods", gr.BANKS["FNB"][2])
    assert str(mismatch.value) == "BANK_TEMPLATE_MISMATCH"

    with pytest.raises(gr.GenerationInputError) as traversal:
        gr.run_generation("FNB Samp.ods", gr.ALL_TEMPLATES, pdf_key="Data/../../secret.pdf")
    assert str(traversal.value) == "UNKNOWN_OPTIONAL_PDF"

    assert not any(item[0] in {"generate", "render"} for item in calls)


Responder = Callable[[str, str, dict[str, str], bytes | None], HttpResponse]


class FakeTransport:
    def __init__(self, responder: Responder) -> None:
        self.responder = responder
        self.calls: list[tuple[str, str, dict[str, str], bytes | None]] = []

    def __call__(
        self, method: str, url: str, headers: dict[str, str], body: bytes | None, timeout: float
    ) -> HttpResponse:
        self.calls.append((method, url, dict(headers), body))
        return self.responder(method, url, dict(headers), body)


def agent_settings() -> Any:
    return {
        "supabase_url": "https://example.supabase.co",
        "supabase_service_key": "service-role-key",
        "storage_bucket": "monsu-pdfs",
        "backend_url": "http://127.0.0.1:8000",
        "service_secret": "test-service-secret",
        "service_id": "monsu-web",
        "poll_seconds": 0.01,
        "lease_seconds": 900,
        "worker_id": "pc-generation-test",
        "generation_enabled": True,
        "generation_lease_seconds": 1800,
    }


def json_response(payload: Any, status: int = 200) -> HttpResponse:
    return HttpResponse(status, {}, json.dumps(payload).encode("utf-8"))


def test_publish_generation_state_sends_only_allowlisted_labels(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(gr, "option_catalog", lambda: [
        {"kind": "data", "key": "FNB Samp.ods", "label": "FNB sample", "available": True},
    ])
    transport = FakeTransport(
        lambda method, url, headers, body: json_response([])
    )
    agent = RenderAgent(AgentConfig(**agent_settings()), transport=transport)

    agent.publish_generation_state()

    option_calls = [call for call in transport.calls if "/generation_options" in call[1]]
    assert len(option_calls) == 1
    rows = json.loads(option_calls[0][3] or b"[]")
    assert rows[0]["key"] == "FNB Samp.ods"
    assert "C:\\" not in json.dumps(rows)
    assert any("/agent_status" in call[1] for call in transport.calls)


def test_claim_and_run_generation_job_reports_success(monkeypatch: pytest.MonkeyPatch) -> None:
    claim_row = {
        "id": "GEN-test0000000000001",
        "data_key": "FNB Samp.ods",
        "template_key": gr.BANKS["FNB"][2],
        "pdf_key": None,
    }

    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        if method == "POST" and url.endswith("/rpc/claim_generation_job"):
            return json_response([claim_row])
        if method == "POST" and url.endswith("/generation_job_logs"):
            return json_response([{"id": 1}])
        if method == "PATCH" and "/generation_jobs?" in url:
            return json_response([{"id": claim_row["id"]}])
        if method == "PATCH" and "/agent_status?" in url:
            return json_response([{"worker_id": "pc-generation-test"}])
        raise AssertionError(f"unexpected request: {method} {url}")

    transport = FakeTransport(responder)
    agent = RenderAgent(AgentConfig(**agent_settings()), transport=transport)
    fake_result = types.SimpleNamespace(
        summary={"bank": "FNB", "exportedPdfs": 1},
        outputs=[{"name": "sample.pdf", "kind": "pdf", "relativePath": "PDF/sample.pdf"}],
    )
    monkeypatch.setattr(gr, "run_generation", lambda **kwargs: fake_result)
    monkeypatch.setattr(
        agent,
        "_upload_generation_outputs",
        lambda job_id, outputs: [{
            "id": "out-abc123",
            "name": "sample.pdf",
            "kind": "pdf",
            "objectPath": f"generation/{job_id}/out-abc123/sample.pdf",
        }],
    )

    assert agent.process_generation_one() is True
    assert agent._generation_thread is not None
    agent._generation_thread.join(timeout=10)

    assert not agent._generation_active.is_set()
    success = [
        json.loads(call[3] or b"{}")
        for call in transport.calls
        if call[0] == "PATCH" and "/generation_jobs?" in call[1]
    ]
    assert any(row.get("status") == "SUCCEEDED" for row in success)
    assert any("manifest" in row for row in success)


def test_invalid_generation_job_is_marked_failed() -> None:
    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        if method == "POST" and url.endswith("/rpc/claim_generation_job"):
            return json_response([{
                "id": "GEN-bad00000000000001",
                "data_key": "",
                "template_key": "",
            }])
        if method == "PATCH" and "/generation_jobs?" in url:
            return json_response([{"id": "GEN-bad00000000000001"}])
        raise AssertionError(f"unexpected request: {method} {url}")

    agent = RenderAgent(AgentConfig(**agent_settings()), transport=FakeTransport(responder))
    assert agent.process_generation_one() is True
    patches = [
        json.loads(call[3] or b"{}")
        for call in agent._transport.calls
        if isinstance(agent._transport, FakeTransport)
        and call[0] == "PATCH" and "/generation_jobs?" in call[1]
    ]
    assert patches[-1]["status"] == "FAILED"
    assert patches[-1]["error_code"] == "GENERATION_INVALID_INPUT"


def test_write_ods_replaces_readonly_output(tmp_path: Path) -> None:
    target = tmp_path / "Sicknote Samp (populated).ods"
    target.write_bytes(b"old")
    target.chmod(0o444)

    gt.write_ods(target, {"Variables": (["Name"], [["Ada"]])})

    assert target.stat().st_size > len(b"old")


def test_rendered_ods_replaces_readonly_output(tmp_path: Path) -> None:
    class FakeSheet:
        def save(self, path: str) -> None:
            Path(path).write_bytes(b"rendered")

    target = tmp_path / "rendered.ods"
    target.write_bytes(b"old")
    target.chmod(0o444)

    rs._save_workbook(FakeSheet(), target)

    assert target.read_bytes() == b"rendered"
