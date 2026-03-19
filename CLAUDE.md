# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Mirror-Image Document Translator — a web app that translates English documents (PDF, DOCX, XLSX) to Hindi while preserving the original layout and formatting. Uses Bhashini NMT API for machine translation, then a local LLM (gpt-oss via OpenAI-compatible API) refines the output. Embedded images go through OCR (glm-ocr) before translation.

## Running the App

```bash
# Activate virtual environment
.venv/Scripts/activate    # Windows
# source .venv/bin/activate  # Linux/Mac

# Install dependencies
pip install -r requirements.txt

# Start the server (serves frontend at http://localhost:8000)
python api.py
```

## Configuration

All config is via environment variables (with `.env` support via `python-dotenv`). See `.env.example` for the full list. Key variables:

- `LLM_BASE_URL` — OpenAI-compatible API base URL (default: `http://localhost:11434/v1`)
- `LLM_MODEL` — model for translation refinement (default: `gpt-oss:latest`)
- `OCR_MODEL` — model for image OCR (default: `glm-ocr:latest`)
- `ENABLE_OCR` — toggle OCR on/off (default: `true`)
- `MAX_FILE_SIZE_MB` — upload limit (default: `50`)
- `MAX_WORKERS` — thread pool size for concurrent translations (default: `4`)
- `MAX_SESSIONS` — concurrent session limit (default: `20`)

Bhashini API credentials: `BHASHINI_USER_ID`, `BHASHINI_API_KEY`, `BHASHINI_INFERENCE_API_KEY` (defaults hardcoded as fallback).

## Architecture

**Two-file backend + single-file frontend:**

- **`main.py`** — All core logic: document parsing, Bhashini translation (with exponential backoff retry), LLM refinement (chunked into sub-batches of 20), OCR, and document reconstruction. Contains the `TranslationJob` class that orchestrates the pipeline (parse → translate → reconstruct). Each file format has its own `parse_*` and `reconstruct_*` function pair. Custom exceptions: `ParseError`, `TranslationError`, `ReconstructionError`, `OCRError`.

- **`api.py`** — FastAPI server with REST endpoints. Uses `ThreadPoolExecutor` (bounded) for background translation. Holds an in-memory `jobs` dict with automatic session expiry cleanup. Includes `/health` and `/config` endpoints, `/cancel` for job cancellation, and a `POST /session/{id}/cleanup` alias for `sendBeacon` compatibility.

- **`static/index.html`** — Light-themed SPA with: drag-and-drop upload, 5-step progress indicator (Upload → Parse → Translate → Rebuild → Done), side-by-side original/translated preview with sync scroll, segments table view, elapsed time display, keyboard shortcuts (Esc=reset, arrows=page nav), and download in multiple formats.

## Translation Pipeline

`TranslationJob.run_pipeline()` executes three phases with cancellation checkpoints:
1. **Parse** — Extract text segments with positional metadata from the document. Handles DOCX headers/footers/nested tables, XLSX merged cells/formulas, PDF text spans + OCR on images.
2. **Translate** — Batch translate via Bhashini API (chunks of 50 with retry), then refine with LLM in sub-batches of 20 to preserve technical terms. Per-batch error isolation (one batch failure doesn't fail the whole job).
3. **Reconstruct** — Re-inject translated text at original positions. Sets Devanagari-compatible fonts (Nirmala UI for DOCX/XLSX, NotoSansDevanagari for PDF). Auto-scales font size when Hindi text is longer than original.

## Abbreviation Handling System

The translator has a two-layer abbreviation system to handle government/RFP document terminology:

### Abbreviation Expansion (`_ABBREV_RULES`)
80+ regex rules that expand abbreviated terms before sending to Bhashini, so the NMT engine translates full words correctly. Examples:
- `Sr. No.` → `Serial Number` → `क्रमांक` (not `श्री नहीं`)
- `Govt.` → `Government`, `Dept.` → `Department`
- Government titles: `Addl.` → `Additional`, `Dy.` → `Deputy`, `Jt.` → `Joint`
- Financial: `Cr.` → `Crore`, `p.a.` → `per annum`, `w.e.f.` → `with effect from`
- RFP-specific: `Sch.` → `Schedule`, `Spec.` → `Specification`, `Sanc.` → `Sanctioned`

### Do-Not-Translate (DNT) Terms (`_DNT_TERMS`)
150+ acronyms that must remain in English. These are wrapped in `◊` markers before Bhashini translation and restored after:
- Government bodies: CPWD, PWD, NHAI, DRDO, ISRO
- Procurement: RFP, NIT, EMD, BoQ, EPC, DPR, LoA
- Tax/Finance: GST, IGST, CGST, TDS, PAN, GSTIN, MSME
- Standards: ISO, BIS, IRC, FIDIC, ASTM
- Engineering: RCC, PSC, STP, WTP, HVAC, MEP
- Units: km, sqm, MT, nos, LS, cum

The `_protect_terms()` / `_restore_terms()` functions handle the ◊-marker lifecycle.

## Alignment & Layout Preservation

The translator preserves document layout as a mirror image:

- **DOCX**: Paragraph alignment (left/center/right/justify) and table structure (borders, column widths, merged cells, row heights) are automatically preserved because reconstruction only modifies `run.text` and font properties, never paragraph-level XML.
- **XLSX**: Cell horizontal and vertical alignment is captured during parsing and restored during reconstruction. Text wrapping is enabled for Hindi without overriding existing alignment.
- **PDF**: Text alignment is detected via span position heuristics (comparing left/right margins) and stored per segment. Reconstruction uses the detected alignment (`fitz.TEXT_ALIGN_LEFT/CENTER/RIGHT`) instead of always left-aligning.

## LLM Refinement Context

The LLM refinement prompt is optimised for government/RFP documents. It instructs the LLM to:
- Keep acronyms/abbreviations in English (GST, NIT, EMD, etc.)
- Keep proper nouns and organisation names in English
- Preserve numbers, dates, reference numbers exactly
- Produce natural Hindi readable by government officials
- Preserve measurement units in English (km, sqm, MT)

## API Endpoints

- `POST /upload` — Upload document (validates type + size), returns `session_id`
- `POST /translate/{session_id}` — Start background translation via thread pool
- `POST /cancel/{session_id}` — Cancel in-progress translation
- `GET /status/{session_id}` — Poll progress (status + percentage + elapsed time)
- `GET /health` — System health check
- `GET /config` — Non-sensitive configuration for frontend
- `GET /preview/{session_id}/{doc_type}` — Single page preview (base64)
- `GET /preview-all/{session_id}/{doc_type}` — All pages preview
- `GET /download/{session_id}?format=` — Download translated file (optional format conversion)
- `GET /segments/{session_id}` — Debug view of extracted/translated segments
- `DELETE /session/{session_id}` — Cleanup temp files
- `POST /session/{session_id}/cleanup` — POST alias for sendBeacon cleanup

## Key Dependencies

- **PyMuPDF (fitz)** — PDF parsing, rendering, and reconstruction
- **python-docx** — DOCX parsing and reconstruction
- **openpyxl** — XLSX parsing and reconstruction
- **reportlab** — Fallback PDF generation (DOCX→PDF conversion)
- **openai** — Client for LLM refinement and OCR (OpenAI-compatible API)
- **requests** — Bhashini API calls
- **Pillow** — Image preview generation
- **python-dotenv** — Environment variable loading from `.env`

## Important Details

- Session files stored in OS temp directory under `doc_translator_sessions/`, auto-cleaned after 1 hour
- PDF reconstruction white-boxes original text (with 2px padding) and overlays Hindi text using Devanagari font
- Hindi PDF rendering requires a Devanagari font (looks for NotoSansDevanagari in `fonts/` dir, or Windows Nirmala)
- DOCX reconstruction sets `w:cs` font to Nirmala UI for proper Devanagari rendering
- XLSX skips formula cells and merged-cell non-anchors, enables text wrapping for Hindi
- No test suite exists currently
