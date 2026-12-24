# PDF to Word Studio

A hybrid open-source **PDF → Word (`.docx`)** web application designed for both everyday documents and **academic / LaTeX / STEM reports** with complex math equations, tables, and diagrams.

## Why Hybrid?

Most open-source PDF-to-Word web apps rely solely on `pdf2docx` or LibreOffice, which work well on standard documents but **break LaTeX math equations, stacked fractions, and scanned PDFs**.

**PDF to Word Studio** combines two complementary engines in a single FastAPI app:

| Mode | Engine | Best For | Equations | Scans | API Key |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **Fast Mode** | `pdf2docx` (local) | Standard Word/Google Docs PDFs | Basic text | No | Not needed (Free) |
| **AI Academic Mode** | Vision LLM + pure-Python `LaTeX → OMML` + `PyMuPDF` 300 DPI cropper | LaTeX reports, STEM papers, chemistry/physics formulas, scanned PDFs | **Native editable Word Equations (OMML)** | Yes | BYOK in UI or server `.env` |

## Architecture

```mermaid
flowchart LR
    U["Web UI (Drag & Drop)"] --> API["FastAPI Backend"]
    API -->|Fast Mode| FAST["pdf2docx (Local)"]
    API -->|AI Academic Mode| RENDER["PyMuPDF Render (180 DPI)"]
    RENDER --> VLM["Vision LLM (Gemini / OpenAI-Compatible)"]
    VLM -->|"Markdown + LaTeX + crop coords"| CROP["PyMuPDF High-DPI Crop (300 DPI)"]
    VLM --> OMML["Pure-Python LaTeX → MathML → Word OMML"]
    CROP --> DOCX["python-docx Builder"]
    OMML --> DOCX
    FAST --> OUT[".docx Download"]
    DOCX --> OUT
```

## Key Features

- **Native Word Equations (OMML):** Pure-Python `LaTeX → MathML → OMML` compiler (`backend/converters/math_omml.py`) — produces real editable Microsoft Word equations (`Cambria Math`) without requiring Pandoc or Microsoft Word installed on the server.
- **High-DPI Figure & Graph Preservation:** In AI Mode, the Vision LLM returns normalized figure bounding boxes (`crop:ymin,xmin,ymax,xmax`), and `PyMuPDF` crops them directly from the original vector PDF at 300 DPI.
- **Bring Your Own Key (BYOK) & Privacy:** User API keys are passed strictly via the `X-API-Key` header, held only in memory for the single job, never logged or saved to disk. Uploaded PDFs are deleted immediately after processing, and `.docx` outputs auto-expire (default 15 min).
- **Security Hardened:** Magic-byte `%PDF-` signature validation, file size & page count limits, per-IP rate limiting, filename sanitization, SSRF protection on custom LLM `base_url`, and non-root Docker container.
- **Bilingual UI:** English / Vietnamese toggle built in.

## Quick Start (Local Python)

```bash
git clone https://github.com/<your-username>/pdf-to-word-studio.git
cd pdf-to-word-studio

python -m venv .venv
# Windows (PowerShell):
.\.venv\Scripts\Activate.ps1
# macOS / Linux:
# source .venv/bin/activate

pip install -r requirements.txt
cp .env.example .env   # optional: add server GEMINI_API_KEY / OPENAI_API_KEY

uvicorn backend.main:app --reload
```

Open [http://localhost:8000](http://localhost:8000).

## Quick Start (Docker)

```bash
docker compose up --build
```

Open [http://localhost:8000](http://localhost:8000).

## Deploying Publicly for Free

Because GitHub Pages only hosts static files, deploy the Docker container to any free Python/Docker host:

- **Hugging Face Spaces (Recommended — 16 GB RAM free):** Create a new Space with SDK **Docker**, push this repo, and set `PORT=7860` (or add `app_port: 8000` in Space metadata).
- **Render / Railway / Fly.io:** Connect your GitHub repository directly; the `Dockerfile` automatically binds to `${PORT}`.

> In public deployments, leave `GEMINI_API_KEY` and `OPENAI_API_KEY` blank in server env vars so visitors use Fast Mode for free or supply their own API key (BYOK) for AI Mode.

## REST API

- `GET /api/health` — Engine status, server key availability, and configured limits.
- `POST /api/convert` — Upload PDF (`multipart/form-data`):
  - `file`: PDF file
  - `mode`: `fast` | `ai`
  - `provider`: `gemini` | `openai` (AI mode)
  - `model`: e.g. `gemini-2.5-flash`, `gpt-4o-mini`
  - `base_url`: optional HTTPS OpenAI-compatible endpoint
  - `page_range`: optional (e.g. `1-5, 8`)
  - `font_name`: `Times New Roman` | `Cambria` | `Calibri` | `Arial` | `Georgia`
  - `preserve_page_breaks`: `true` | `false`
  - Header `X-API-Key`: optional BYOK API key
- `GET /api/jobs/{job_id}` — Poll job progress and conversion stats.
- `GET /api/jobs/{job_id}/download` — Download generated `.docx`.

### Example (`curl`)

```bash
# Fast Mode
curl -X POST http://localhost:8000/api/convert \
  -F "file=@report.pdf" \
  -F "mode=fast"

# AI Academic Mode (Gemini BYOK)
curl -X POST http://localhost:8000/api/convert \
  -H "X-API-Key: YOUR_GEMINI_KEY" \
  -F "file=@report.pdf" \
  -F "mode=ai" \
  -F "provider=gemini" \
  -F "model=gemini-2.5-flash"
```

## Running Tests

```bash
pytest -v
```

## License

MIT
