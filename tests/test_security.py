import pytest

from backend.security import (
    SlidingWindowRateLimiter,
    parse_page_range,
    sanitize_filename,
    validate_llm_base_url,
    validate_pdf_bytes,
)


def test_sanitize_filename_strips_traversal_and_control_chars():
    assert sanitize_filename("../../etc/passwd.pdf") == "passwd.docx"
    assert sanitize_filename('bad\r\n"name:*.pdf') == "bad_name_.docx"
    assert sanitize_filename("[CH1004]_ReportGC_CC04_G8.pdf") == "[CH1004]_ReportGC_CC04_G8.docx"
    assert sanitize_filename("Báo cáo thí nghiệm.pdf") == "Báo cáo thí nghiệm.docx"


def test_validate_pdf_bytes_accepts_valid_pdf():
    validate_pdf_bytes(b"%PDF-1.7\n1 0 obj\n<<>>\nendobj\n", "report.pdf", max_bytes=1024)


@pytest.mark.parametrize(
    "data,name,match",
    [
        (b"%PDF-1.7", "notes.txt", "Only .pdf"),
        (b"", "empty.pdf", "empty"),
        (b"%PDF-1.7" + b"0" * 2000, "big.pdf", "maximum allowed size"),
        (b"<html>not a pdf</html>", "fake.pdf", "Invalid PDF file signature"),
    ],
)
def test_validate_pdf_bytes_rejects_bad_inputs(data, name, match):
    with pytest.raises(ValueError, match=match):
        validate_pdf_bytes(data, name, max_bytes=1024)


def test_parse_page_range_valid_cases():
    assert parse_page_range(None, total_pages=5, max_pages=10) == [0, 1, 2, 3, 4]
    assert parse_page_range("1-3, 5", total_pages=6, max_pages=10) == [0, 1, 2, 4]
    assert parse_page_range("4, 2-3, 2", total_pages=5, max_pages=10) == [1, 2, 3]


@pytest.mark.parametrize(
    "spec,total,limit",
    [
        (None, 20, 10),
        ("1-15", 20, 10),
        ("0-2", 5, 10),
        ("4-2", 5, 10),
        ("1-9", 5, 10),
        ("abc", 5, 10),
    ],
)
def test_parse_page_range_rejects_invalid(spec, total, limit):
    with pytest.raises(ValueError):
        parse_page_range(spec, total_pages=total, max_pages=limit)


def test_validate_llm_base_url_blocks_ssrf():
    assert validate_llm_base_url(None) is None
    with pytest.raises(ValueError, match="https://"):
        validate_llm_base_url("http://api.openai.com/v1", allow_local=False)
    with pytest.raises(ValueError, match="Localhost"):
        validate_llm_base_url("https://localhost:11434/v1", allow_local=False)
    with pytest.raises(ValueError, match="Private"):
        validate_llm_base_url("https://127.0.0.1/v1", allow_local=False)
    # Explicitly allowed when self-hosting local LLM
    assert validate_llm_base_url("http://127.0.0.1:11434/v1/", allow_local=True) == "http://127.0.0.1:11434/v1"


def test_rate_limiter_enforces_window():
    limiter = SlidingWindowRateLimiter(max_requests=2, window_seconds=60)
    assert limiter.check("1.2.3.4") is True
    assert limiter.check("1.2.3.4") is True
    assert limiter.check("1.2.3.4") is False
    assert limiter.check("5.6.7.8") is True
