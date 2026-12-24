import ipaddress
import re
import socket
import time
from collections import defaultdict, deque
from pathlib import Path
from typing import Optional
from urllib.parse import urlparse


PDF_MAGIC = b"%PDF-"


def sanitize_filename(filename: str) -> str:
    """Return a safe ASCII/Unicode base filename without path separators or header-breaking chars."""
    name = Path(filename or "document.pdf").name
    name = re.sub(r"[\r\n\t\"\\/;:*?<>|]+", "_", name).strip(" .")
    if not name:
        name = "document.pdf"
    stem = Path(name).stem[:120] or "document"
    return f"{stem}.docx"


def validate_pdf_bytes(data: bytes, filename: str, max_bytes: int) -> None:
    """Validate uploaded PDF extension, non-empty size, upper size bound, and magic header."""
    if not filename or not filename.lower().endswith(".pdf"):
        raise ValueError("Only .pdf files are supported.")
    if not data:
        raise ValueError("Uploaded PDF file is empty.")
    if len(data) > max_bytes:
        max_mb = max_bytes // (1024 * 1024)
        raise ValueError(f"File exceeds the maximum allowed size of {max_mb} MB.")
    # Allow minor leading whitespace/BOM before %PDF-
    if PDF_MAGIC not in data[:1024]:
        raise ValueError("Invalid PDF file signature. Please upload a genuine PDF document.")


def parse_page_range(page_range: Optional[str], total_pages: int, max_pages: int) -> list[int]:
    """Parse 1-indexed page ranges like '1-5, 8, 10-12' into sorted unique 0-indexed page indices."""
    if total_pages <= 0:
        raise ValueError("PDF contains no readable pages.")

    if not page_range or not page_range.strip():
        if total_pages > max_pages:
            raise ValueError(
                f"PDF has {total_pages} pages, exceeding the limit of {max_pages}. "
                f"Specify a page range (e.g. '1-{max_pages}')."
            )
        return list(range(total_pages))

    indices: set[int] = set()
    for part in page_range.split(","):
        token = part.strip()
        if not token:
            continue
        if "-" in token:
            bounds = token.split("-", 1)
            if len(bounds) != 2 or not bounds[0].strip().isdigit() or not bounds[1].strip().isdigit():
                raise ValueError(f"Invalid page range syntax: '{token}'. Use format like '1-5, 8'.")
            start, end = int(bounds[0].strip()), int(bounds[1].strip())
            if start < 1 or end < start or end > total_pages:
                raise ValueError(f"Page range '{token}' is out of bounds (document has {total_pages} pages).")
            indices.update(range(start - 1, end))
        elif token.isdigit():
            page_num = int(token)
            if page_num < 1 or page_num > total_pages:
                raise ValueError(f"Page {page_num} is out of bounds (document has {total_pages} pages).")
            indices.add(page_num - 1)
        else:
            raise ValueError(f"Invalid page range token: '{token}'. Use numbers like '1-3, 5'.")

    if not indices:
        raise ValueError("No valid pages specified in page range.")
    if len(indices) > max_pages:
        raise ValueError(f"Selected {len(indices)} pages, exceeding the maximum of {max_pages} pages per job.")
    return sorted(indices)


def validate_llm_base_url(base_url: Optional[str], allow_local: bool = False) -> Optional[str]:
    """Validate optional custom LLM endpoint URL against SSRF to private/loopback networks."""
    if not base_url or not base_url.strip():
        return None
    url = base_url.strip().rstrip("/")
    parsed = urlparse(url)
    if parsed.scheme not in ("https", "http"):
        raise ValueError("Base URL must start with https:// or http://.")
    if not parsed.hostname:
        raise ValueError("Base URL is missing a valid hostname.")

    host = parsed.hostname.lower()
    if not allow_local:
        if parsed.scheme != "https":
            raise ValueError("Custom Base URL must use https:// (set ALLOW_LOCAL_LLM_URL=true for local http).")
        if host in ("localhost", "localhost.localdomain") or host.endswith(".local"):
            raise ValueError("Localhost endpoints are blocked for security.")
        try:
            infos = socket.getaddrinfo(host, parsed.port or 443, type=socket.SOCK_STREAM)
        except socket.gaierror as exc:
            raise ValueError(f"Could not resolve hostname '{host}'.") from exc
        for info in infos:
            ip = ipaddress.ip_address(info[4][0])
            if ip.is_private or ip.is_loopback or ip.is_link_local or ip.is_reserved or ip.is_multicast:
                raise ValueError("Private or internal network addresses are blocked for security.")
    return url


class SlidingWindowRateLimiter:
    """Simple in-memory per-IP rate limiter for conversion submissions."""

    def __init__(self, max_requests: int, window_seconds: int = 60) -> None:
        self.max_requests = max_requests
        self.window_seconds = window_seconds
        self._hits: dict[str, deque[float]] = defaultdict(deque)

    def check(self, key: str) -> bool:
        now = time.monotonic()
        q = self._hits[key]
        cutoff = now - self.window_seconds
        while q and q[0] < cutoff:
            q.popleft()
        if len(q) >= self.max_requests:
            return False
        q.append(now)
        return True
