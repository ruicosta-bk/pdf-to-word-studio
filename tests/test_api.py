import time
from unittest.mock import AsyncMock, patch

import pymupdf
import pytest
from docx import Document
from fastapi.testclient import TestClient

from backend.converters.math_omml import M_NS
from backend.main import app, jobs, rate_limiter


def _make_sample_pdf_bytes() -> bytes:
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 90), "General Chemistry Test Report", fontsize=18)
    page.insert_text((72, 130), "Experiment 1: Calorimeter Constant = 2.94 cal/K", fontsize=12)
    # Draw a simple rectangle to act as a visual figure
    shape = page.new_shape()
    shape.draw_rect(pymupdf.Rect(100, 200, 400, 350))
    shape.finish(color=(0, 0, 0.7), fill=(0.9, 0.95, 1.0), width=1.5)
    shape.commit()
    pdf_bytes = doc.tobytes()
    doc.close()
    return pdf_bytes


@pytest.fixture(autouse=True)
def _reset_state():
    jobs.clear()
    rate_limiter._hits.clear()
    yield
    jobs.clear()


@pytest.fixture
def client():
    with TestClient(app) as c:
        yield c


def test_health_and_ui_routes(client: TestClient):
    r_ui = client.get("/")
    assert r_ui.status_code == 200
    assert "PDF to Word Studio" in r_ui.text
    assert r_ui.headers["x-content-type-options"] == "nosniff"
    assert r_ui.headers["x-frame-options"] == "DENY"

    r_health = client.get("/api/health")
    assert r_health.status_code == 200
    data = r_health.json()
    assert data["status"] == "ok"
    assert data["engines"]["fast"] is True
    assert data["engines"]["ai"] is True


def test_convert_validation_errors(client: TestClient):
    # Non-PDF file rejected
    r = client.post(
        "/api/convert",
        files={"file": ("notes.txt", b"hello", "text/plain")},
        data={"mode": "fast"},
    )
    assert r.status_code == 400

    # Fake PDF magic bytes rejected
    r2 = client.post(
        "/api/convert",
        files={"file": ("fake.pdf", b"not a real pdf", "application/pdf")},
        data={"mode": "fast"},
    )
    assert r2.status_code == 400

    # AI mode without key rejected
    pdf_bytes = _make_sample_pdf_bytes()
    r3 = client.post(
        "/api/convert",
        files={"file": ("sample.pdf", pdf_bytes, "application/pdf")},
        data={"mode": "ai", "provider": "gemini"},
    )
    assert r3.status_code == 400
    assert "API key" in r3.json()["detail"]

    # SSRF localhost base_url rejected
    r4 = client.post(
        "/api/convert",
        headers={"X-API-Key": "dummy-key"},
        files={"file": ("sample.pdf", pdf_bytes, "application/pdf")},
        data={"mode": "ai", "provider": "openai", "base_url": "http://127.0.0.1:8000/v1"},
    )
    assert r4.status_code == 400


def test_fast_mode_end_to_end_conversion(client: TestClient, tmp_path):
    pdf_bytes = _make_sample_pdf_bytes()
    resp = client.post(
        "/api/convert",
        files={"file": ("chemistry_report.pdf", pdf_bytes, "application/pdf")},
        data={"mode": "fast"},
    )
    assert resp.status_code == 202
    job_id = resp.json()["job_id"]

    # Poll until finished
    status_data = None
    for _ in range(40):
        st = client.get(f"/api/jobs/{job_id}")
        assert st.status_code == 200
        status_data = st.json()
        if status_data["status"] in ("done", "error"):
            break
        time.sleep(0.1)

    assert status_data is not None
    assert status_data["status"] == "done", f"Unexpected error: {status_data}"
    assert status_data["stats"]["pages_converted"] == 1

    dl = client.get(status_data["download_url"])
    assert dl.status_code == 200
    assert "chemistry_report.docx" in dl.headers["content-disposition"]

    out = tmp_path / "fast.docx"
    out.write_bytes(dl.content)
    doc = Document(str(out))
    full_text = "\n".join(p.text for p in doc.paragraphs)
    assert "General Chemistry" in full_text


def test_ai_mode_mocked_vision_produces_omml_and_cropped_figure(client: TestClient, tmp_path):
    pdf_bytes = _make_sample_pdf_bytes()
    mocked_md = (
        "# General Chemistry Test Report\n\n"
        "Calorimeter constant:\n\n"
        "$$m_0 c_0 = \\frac{50 \\cdot (48 - 30)}{65 - 48} \\approx 2.94\\text{ cal/K}$$\n\n"
        "![Diagram](crop:230,160,420,680)\n"
    )

    with patch(
        "backend.converters.ai_converter._transcribe_page_with_retry",
        new=AsyncMock(return_value=mocked_md),
    ):
        resp = client.post(
            "/api/convert",
            headers={"X-API-Key": "test-byok-secret"},
            files={"file": ("Báo cáo.pdf", pdf_bytes, "application/pdf")},
            data={"mode": "ai", "provider": "gemini", "model": "gemini-2.5-flash"},
        )
        assert resp.status_code == 202
        job_id = resp.json()["job_id"]

        status_data = None
        for _ in range(40):
            st = client.get(f"/api/jobs/{job_id}")
            status_data = st.json()
            if status_data["status"] in ("done", "error"):
                break
            time.sleep(0.1)

        assert status_data["status"] == "done", f"Unexpected error: {status_data}"
        assert status_data["stats"]["equations_count"] == 1
        assert status_data["stats"]["figures_cropped"] == 1

        dl = client.get(status_data["download_url"])
        assert dl.status_code == 200
        out = tmp_path / "ai.docx"
        out.write_bytes(dl.content)
        doc = Document(str(out))
        assert len(doc.inline_shapes) == 1
        assert len(doc.element.body.findall(f".//{{{M_NS}}}oMathPara")) == 1
