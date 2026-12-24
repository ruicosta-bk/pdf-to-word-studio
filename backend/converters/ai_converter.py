"""AI Academic PDF -> Word converter using Vision LLMs + high-DPI figure cropping + OMML."""

from __future__ import annotations

import asyncio
import base64
import re
import time
from pathlib import Path
from typing import Callable, Optional

import httpx
import pymupdf

from backend.converters.md_to_docx import build_docx_from_pages
from backend.models import AIProvider, JobStats


SYSTEM_PROMPT = r"""You are an expert document digitizer converting a PDF page image into clean, faithful Markdown with LaTeX math for Microsoft Word reconstruction.

Strict rules:
1. Transcribe ALL visible text faithfully in its original language (preserve Vietnamese diacritics, English, numbers, units, and punctuation accurately). Do NOT summarize, translate, or invent content.
2. Ignore repetitive running page headers and footers (e.g., "Page 2/11", header rules/logos) unless the page is a Cover Page.
3. Structure:
   - Use `#`, `##`, `###` for document titles, sections, and subsections.
   - Use standard Markdown pipe tables (`| Col 1 | Col 2 |`) for all tabular data.
   - Use `- ` for bullet lists and `1) ` / `1. ` for numbered items.
   - Use `**bold**` and `*italic*` where emphasized in the source.
4. Mathematics & Chemistry:
   - Wrap inline math/variables in single `$ ... $` (e.g. `$m_0 c_0$`, `$t_1 \neq t_2$`, `$\Delta H$`).
   - Wrap standalone display equations on their own lines with `$$ ... $$`.
   - Use standard LaTeX (`\frac{a}{b}`, `\log_2\left(\frac{a}{b}\right)`, `\text{CuSO}_4`, `\rightarrow`, `\approx`, `\cdot`, `\times`).
   - For simple chemical formulas in prose/headings, you may write `H<sub>2</sub>SO<sub>4</sub>` or `$\text{H}_2\text{SO}_4$`.
5. Figures, Charts, Graphs, Diagrams, and Logos:
   - Whenever the page contains a non-text visual figure (plot, titration curve, diagram, chart, photo, or cover logo), output a standalone line:
     `![Short caption or empty](crop:ymin,xmin,ymax,xmax)`
   - Coordinates MUST be integers normalized from 0 to 1000 relative to the full page image (top-left = 0,0; bottom-right = 1000,1000), tightly enclosing the figure and its axis labels/legend.
6. Output ONLY the clean Markdown content — no surrounding ```markdown code fences, no commentary."""


def _render_page_b64(doc: pymupdf.Document, page_index: int, dpi: int = 180) -> str:
    page = doc[page_index]
    pix = page.get_pixmap(dpi=dpi)
    jpeg_bytes = pix.tobytes("jpeg", jpg_quality=88)
    return base64.b64encode(jpeg_bytes).decode("ascii")


def _strip_outer_markdown_fence(text: str) -> str:
    cleaned = text.strip()
    m = re.match(r"^```(?:markdown|md)?\s*\n(.*?)\n```\s*$", cleaned, re.DOTALL)
    return m.group(1).strip() if m else cleaned


async def _call_gemini_vision(
    client: httpx.AsyncClient,
    image_b64: str,
    api_key: str,
    model: str,
    page_num: int,
) -> str:
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    payload = {
        "system_instruction": {"parts": [{"text": SYSTEM_PROMPT}]},
        "contents": [
            {
                "role": "user",
                "parts": [
                    {"text": f"Transcribe page {page_num} faithfully into Markdown + LaTeX following all rules."},
                    {"inline_data": {"mime_type": "image/jpeg", "data": image_b64}},
                ],
            }
        ],
        "generationConfig": {"temperature": 0.1},
    }
    headers = {"x-goog-api-key": api_key, "Content-Type": "application/json"}
    resp = await client.post(url, json=payload, headers=headers)
    if resp.status_code >= 400:
        detail = _safe_provider_error("Gemini", resp)
        raise RuntimeError(detail)
    data = resp.json()
    candidates = data.get("candidates") or []
    if not candidates:
        raise RuntimeError(f"Gemini returned no content for page {page_num}.")
    parts = candidates[0].get("content", {}).get("parts") or []
    text = "".join(p.get("text", "") for p in parts if "text" in p)
    return _strip_outer_markdown_fence(text)


async def _call_openai_vision(
    client: httpx.AsyncClient,
    image_b64: str,
    api_key: str,
    model: str,
    page_num: int,
    base_url: Optional[str] = None,
) -> str:
    root = (base_url or "https://api.openai.com/v1").rstrip("/")
    url = f"{root}/chat/completions"
    payload = {
        "model": model,
        "temperature": 0.1,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": f"Transcribe page {page_num} faithfully into Markdown + LaTeX following all rules."},
                    {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{image_b64}", "detail": "high"}},
                ],
            },
        ],
    }
    headers = {"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"}
    resp = await client.post(url, json=payload, headers=headers)
    if resp.status_code >= 400:
        detail = _safe_provider_error("OpenAI-compatible API", resp)
        raise RuntimeError(detail)
    data = resp.json()
    choices = data.get("choices") or []
    if not choices:
        raise RuntimeError(f"Provider returned no choices for page {page_num}.")
    content = choices[0].get("message", {}).get("content", "")
    return _strip_outer_markdown_fence(content)


def _safe_provider_error(provider_name: str, resp: httpx.Response) -> str:
    """Return a concise provider error without echoing request headers or secrets."""
    code = resp.status_code
    if code in (401, 403):
        return f"{provider_name} authentication failed (HTTP {code}). Please verify your API key."
    if code == 429:
        return f"{provider_name} rate limit or quota exceeded (HTTP 429). Wait a moment or try another model."
    if code == 404:
        return f"{provider_name} model or endpoint not found (HTTP 404). Check the model name."
    try:
        err_msg = resp.json().get("error", {}).get("message", "")
        if err_msg:
            return f"{provider_name} error (HTTP {code}): {err_msg[:180]}"
    except Exception:
        pass
    return f"{provider_name} returned HTTP {code}."


async def _transcribe_page_with_retry(
    client: httpx.AsyncClient,
    provider: AIProvider,
    image_b64: str,
    api_key: str,
    model: str,
    page_num: int,
    base_url: Optional[str] = None,
) -> str:
    last_exc: Optional[Exception] = None
    for attempt in range(3):
        try:
            if provider == AIProvider.GEMINI:
                return await _call_gemini_vision(client, image_b64, api_key, model, page_num)
            return await _call_openai_vision(client, image_b64, api_key, model, page_num, base_url=base_url)
        except (httpx.TimeoutException, httpx.TransportError) as exc:
            last_exc = exc
        except RuntimeError as exc:
            # Retry only on 429 / 5xx transient errors
            if any(code in str(exc) for code in ("429", "500", "502", "503", "504")) and attempt < 2:
                last_exc = exc
            else:
                raise
        await asyncio.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"Failed to transcribe page {page_num} after retries: {last_exc}")


async def convert_ai(
    pdf_path: Path,
    docx_path: Path,
    work_dir: Path,
    page_indices: list[int],
    *,
    provider: AIProvider,
    api_key: str,
    model: str,
    base_url: Optional[str] = None,
    font_name: str = "Times New Roman",
    preserve_page_breaks: bool = False,
    concurrency: int = 3,
    on_progress: Optional[Callable[[int, str], None]] = None,
) -> JobStats:
    """Convert selected PDF pages via Vision LLM -> Markdown+LaTeX -> native OMML .docx."""
    t0 = time.perf_counter()
    total = len(page_indices)
    crops_dir = work_dir / "crops"
    crops_dir.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(str(pdf_path))
    try:
        if on_progress:
            on_progress(5, f"Rendering {total} PDF page(s) for AI analysis...")
        page_images = {idx: _render_page_b64(doc, idx) for idx in page_indices}

        sem = asyncio.Semaphore(max(1, concurrency))
        completed = 0
        results: dict[int, str] = {}

        async with httpx.AsyncClient(timeout=httpx.Timeout(90.0, connect=15.0)) as client:
            async def _worker(p_idx: int) -> None:
                nonlocal completed
                async with sem:
                    md = await _transcribe_page_with_retry(
                        client,
                        provider=provider,
                        image_b64=page_images[p_idx],
                        api_key=api_key,
                        model=model,
                        page_num=p_idx + 1,
                        base_url=base_url,
                    )
                    results[p_idx] = md
                    completed += 1
                    if on_progress:
                        pct = 10 + int((completed / total) * 75)
                        on_progress(pct, f"AI transcribed page {completed}/{total}...")

            await asyncio.gather(*(_worker(idx) for idx in page_indices))

        if on_progress:
            on_progress(88, "Compiling native Word OMML equations & high-DPI figures...")

        crop_counter = 0

        def crop_figure(page_idx: int, ymin: float, xmin: float, ymax: float, xmax: float) -> Optional[Path]:
            nonlocal crop_counter
            if ymax <= ymin or xmax <= xmin:
                return None
            # Clamp normalized [0, 1000] box with a tiny safety margin
            y0_n = max(0.0, min(1000.0, ymin)) / 1000.0
            x0_n = max(0.0, min(1000.0, xmin)) / 1000.0
            y1_n = max(0.0, min(1000.0, ymax)) / 1000.0
            x1_n = max(0.0, min(1000.0, xmax)) / 1000.0
            if (y1_n - y0_n) < 0.02 or (x1_n - x0_n) < 0.02:
                return None

            page = doc[page_idx]
            rect = page.rect
            clip = pymupdf.Rect(
                rect.x0 + x0_n * rect.width,
                rect.y0 + y0_n * rect.height,
                rect.x0 + x1_n * rect.width,
                rect.y0 + y1_n * rect.height,
            )
            pix = page.get_pixmap(dpi=300, clip=clip)
            crop_counter += 1
            out_img = crops_dir / f"p{page_idx + 1}_fig{crop_counter}.png"
            pix.save(str(out_img))
            return out_img

        ordered_pages = [(idx, results[idx]) for idx in page_indices]
        build_stats = await asyncio.to_thread(
            build_docx_from_pages,
            ordered_pages,
            docx_path,
            font_name=font_name,
            preserve_page_breaks=preserve_page_breaks,
            crop_figure_fn=crop_figure,
        )
    finally:
        doc.close()

    elapsed = round(time.perf_counter() - t0, 2)
    if on_progress:
        on_progress(100, "Conversion complete")

    return JobStats(
        pages_converted=total,
        total_pages=total,
        equations_count=build_stats.equations_count,
        figures_cropped=build_stats.figures_cropped,
        elapsed_seconds=elapsed,
    )
