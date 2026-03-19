# Copilot Instructions

## Project Overview

Mirror-Image Document Translator — translates English documents (PDF, DOCX, XLSX) to Hindi while preserving original layout and formatting. Uses Bhashini NMT API for translation, a local LLM for refinement, and OCR for embedded images.

## Running the App

```bash
# Windows
.venv\Scripts\activate
pip install -r requirements.txt
python api.py  # Serves at http://localhost:8000
```

## Configuration

Environment variables via `.env` (see `.env.example`):
- `LLM_BASE_URL` — OpenAI-compatible API (default: `http://localhost:11434/v1`)
- `LLM_MODEL` / `OCR_MODEL` — Models for refinement and OCR
- `BHASHINI_USER_ID`, `BHASHINI_API_KEY`, `BHASHINI_INFERENCE_API_KEY` — Translation API credentials

## Architecture

**Two-file backend + single-file frontend:**

| File | Purpose |
|------|---------|
| `main.py` | Core logic: parsing, Bhashini translation (retry w/ backoff), LLM refinement, OCR, document reconstruction. Contains `TranslationJob` class and format-specific `parse_*`/`reconstruct_*` function pairs. |
| `api.py` | FastAPI server with ThreadPoolExecutor for background jobs. In-memory `jobs` dict with session expiry. |
| `static/index.html` | SPA with drag-drop upload, progress indicator, side-by-side preview with sync scroll. |

## Translation Pipeline

`TranslationJob.run_pipeline()` executes three phases:
1. **Parse** — Extract text segments with positional metadata (handles DOCX tables/headers, XLSX merged cells, PDF text spans + OCR)
2. **Translate** — Bhashini API (batches of 50), then LLM refinement (sub-batches of 20)
3. **Reconstruct** — Re-inject translated text; uses Devanagari fonts (Nirmala UI for DOCX/XLSX, NotoSansDevanagari for PDF)

## Key Conventions

- Custom exceptions: `ParseError`, `TranslationError`, `ReconstructionError`, `OCRError`
- Session files in OS temp under `doc_translator_sessions/`, auto-cleaned after 1 hour
- PDF reconstruction white-boxes original text (2px padding) and overlays Hindi
- DOCX sets `w:cs` font for Devanagari; XLSX skips formula cells and enables text wrap
- No test suite exists currently

## API Endpoints

| Method | Endpoint | Purpose |
|--------|----------|---------|
| POST | `/upload` | Upload document, returns `session_id` |
| POST | `/translate/{session_id}` | Start background translation |
| POST | `/cancel/{session_id}` | Cancel in-progress job |
| GET | `/status/{session_id}` | Poll progress |
| GET | `/download/{session_id}` | Download translated file |
| GET | `/preview/{session_id}/{doc_type}` | Single page preview |
| DELETE | `/session/{session_id}` | Cleanup temp files |
