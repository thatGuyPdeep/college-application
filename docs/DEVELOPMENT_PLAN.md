# Development Plan

Phased implementation. **Documentation and project setup come first** (this phase). Application code follows only after docs are approved / in place.

## Phase 0 — Docs & Setup

- [x] Capture architecture, models, structure, CSV, LLM prompt, OCR interface, error handling
- [x] README, `.cursorrules`, `requirements.txt`, `.env.example`, `.gitignore`
- [x] Create empty folder tree (`data/`, `src/`, `tests/`)
- [x] PRD (`docs/PRD.md`)

## Phase 1 — Domain Models

- [x] Implement Pydantic models in `src/models/applicant.py`
- [x] Unit tests: serialization, aliases (`class`), empty lists, null fields

## Phase 2 — Configuration & Logging

- [x] `src/config.py` + `.env` loading
- [x] `src/utils/logging_setup.py`

## Phase 3 — PDF Text Extraction

- [x] `src/extractor/pdf_reader.py`: PyMuPDF primary, pdfplumber fallback
- [x] Unit tests with fixture PDFs (text + corrupted)

## Phase 4 — Validation & Quarantine

- [x] `src/extractor/validator.py`

## Phase 5 — LLM Extractor

- [x] Prompt from [LLM_PROMPT.md](./LLM_PROMPT.md)
- [x] OpenAI and/or Gemini client behind one interface
- [x] JSON parse + handoff to validator
- [x] Retries for timeout / rate limit

## Phase 6 — CSV Exporter

- [x] Implement dynamic numbered columns per [CSV_FORMAT.md](./CSV_FORMAT.md)
- [x] Tests: multiple education/tech rows, Unicode, empty nested lists

## Phase 7 — Pipeline & CLI

- [x] `src/pipeline.py` + `main.py`
- [x] Scan `data/input_pdfs/`, progress bar, summary stats

## Phase 8 — OCR Interface Stub

- [x] `ExtractedDocument` + `needs_ocr` detection
- [x] Stub `ocr.py` (raises NotImplemented when enabled)


## Phase 9 — Testing Hardening

- Expand tests listed in conversation (Prompt 13)
- Fixtures for multi-education / multi-technical / missing fields

## Phase 10 — Performance (later)

- Parallel PDF extraction
- Async / batched LLM calls
- Memory-friendly streaming if 1000+ PDFs

## Phase 11 — Template Detection (optional optimization)

- Label heuristics before LLM for known college forms
- Reduce API cost; LLM for ambiguous sections only

## Phase 12 — Hostinger Email Ingestion (IMAP)

Ingestion adapter only — feeds raw attachments into the existing pipeline.
Does **not** duplicate extraction / OCR / shortlisting.

- [x] Phase 12a — IMAP SSL connection test (`email test`) + read-only inspect (`email inspect`)
- [ ] Phase 12b — Attachment download, SHA-256 dedupe, SQLite manifest, date filters
- [ ] Phase 12c — Hand-off into existing `process` pipeline (`--source email`) + provenance

---

## Suggested Implementation Order for Cursor Sessions

1. Models + tests  
2. Config + logging  
3. PDF reader + tests  
4. Validator + CSV exporter + tests  
5. LLM extractor  
6. Pipeline + CLI  
7. OCR stub + polish  

## Definition of Done (v1)

- Drop PDFs in `data/input_pdfs/` → run `python main.py` → get `data/output/applicants.csv`
- Failed PDFs listed; invalid JSON saved under `errors/`
- README documents setup, env vars, and usage
- Core modules covered by unit tests
