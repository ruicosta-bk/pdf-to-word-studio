"""Fast local deterministic PDF -> Word converter powered by pdf2docx."""

from __future__ import annotations

import asyncio
import time
from pathlib import Path
from typing import Callable, Optional

from pdf2docx import Converter

from backend.models import JobStats


def _convert_sync(
    pdf_path: Path,
    docx_path: Path,
    page_indices: list[int],
    on_progress: Optional[Callable[[int, str], None]] = None,
) -> JobStats:
    t0 = time.perf_counter()
    total = len(page_indices)
    if on_progress:
        on_progress(15, f"Converting {total} page(s) in Fast Mode...")

    cv = Converter(str(pdf_path))
    try:
        cv.convert(str(docx_path), pages=page_indices)
    finally:
        cv.close()

    elapsed = round(time.perf_counter() - t0, 2)
    if on_progress:
        on_progress(100, "Conversion complete")
    return JobStats(
        pages_converted=total,
        total_pages=total,
        elapsed_seconds=elapsed,
    )


async def convert_fast(
    pdf_path: Path,
    docx_path: Path,
    page_indices: list[int],
    on_progress: Optional[Callable[[int, str], None]] = None,
) -> JobStats:
    """Run pdf2docx conversion off the main event loop."""
    return await asyncio.to_thread(_convert_sync, pdf_path, docx_path, page_indices, on_progress)
