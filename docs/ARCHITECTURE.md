# Architecture

Production-quality pipeline for extracting structured applicant data from PDF application forms and exporting Excel-friendly CSV.

## Goals

- Process hundreds of applicant PDFs reliably
- Prefer digital text extraction (no OCR unless necessary)
- Use an LLM for structured field extraction when forms vary
- Validate every LLM response with Pydantic before export
- Continue processing after individual PDF failures
- Remain extensible for OCR and template-based extraction later

## High-Level Pipeline

```
Application PDFs (data/input_pdfs/)
        │
        ▼
┌───────────────────┐
│   PDF Reader      │  PyMuPDF (primary) → pdfplumber (fallback)
│   Text Extraction │  Page-by-page, preserve line breaks
└─────────┬─────────┘
          │
          ▼
┌───────────────────┐
│ Template Detection│  Optional / future — label-based heuristics
│ (stub interface)  │  Skip or reduce LLM cost when form is known
└─────────┬─────────┘
          │
          ▼
┌───────────────────┐
│ LLM Structured    │  OpenAI / Gemini (configurable)
│ Extraction        │  JSON-only prompt matching Applicant schema
└─────────┬─────────┘
          │
          ▼
┌───────────────────┐
│ JSON Validation   │  Pydantic models
│                   │  On failure: save raw response, log, continue
└─────────┬─────────┘
          │
          ▼
┌───────────────────┐
│ CSV Generator     │  Flatten nested lists into numbered columns
│                   │  Single Excel-importable file
└─────────┬─────────┘
          │
          ▼
   data/output/applicants.csv
```

## Layer Responsibilities

| Layer | Module area | Responsibility |
|-------|-------------|----------------|
| I/O | `src/extractor/pdf_reader.py` | Read PDFs, extract plain text, raise typed errors |
| Orchestration | `src/pipeline.py` (or `main.py`) | Per-file loop, progress, summary stats |
| LLM | `src/extractor/llm_extractor.py` | Prompt, API call, parse JSON string |
| Validation | `src/extractor/validator.py` | Pydantic parse; quarantine invalid payloads |
| Domain | `src/models/` | Applicant and nested record models only |
| Export | `src/exporters/csv_exporter.py` | Dynamic column expansion, Unicode CSV |
| Config | `src/config.py` + `.env` | Paths, API keys, model name, log level |
| Logging | `src/utils/logging_setup.py` | INFO/DEBUG, file + console |
| OCR (future) | `src/extractor/ocr.py` | Interface only until text density is too low |

## Design Principles

1. **Separation of concerns** — Extraction, validation, and export never share mixed logic in one function.
2. **Never trust LLM output** — Always validate with Pydantic before storing an `Applicant`.
3. **Fail soft** — One bad PDF must not stop the batch; record failure and continue.
4. **Config outside code** — Paths, API keys, model IDs live in `.env` / `config.py`.
5. **Interfaces for OCR** — Text source is behind a reader abstraction so OCR can plug in later without rewriting the pipeline.
6. **Template detection (future)** — Deterministic label parsing can run before the LLM when forms are consistent; LLM remains the fallback for free-form / ambiguous sections.

## Data Flow (Per PDF)

1. Resolve path under `data/input_pdfs/`.
2. Extract text (PyMuPDF → fallback pdfplumber).
3. If text is nearly empty → mark for future OCR path (for now: fail with clear reason).
4. Call LLM with extraction prompt + PDF text.
5. Parse JSON; validate to `Applicant`.
6. On success → append to in-memory list; on failure → write raw JSON to `data/output/errors/` and log.
7. After all files → build CSV with columns sized to max nested record counts → write `data/output/applicants.csv`.

## Batch Summary Contract

The CLI must report:

- Total PDFs found
- Successful extractions
- Failures (with paths)
- Elapsed time
- Output CSV path

## Non-Goals (Initial Release)

- OCR implementation
- Web UI
- Database persistence
- Parallel/async LLM batching (documented for a later phase; see `DEVELOPMENT_PLAN.md`)

## Related Docs

- [PRD.md](./PRD.md) — Product requirements
- [DATA_MODELS.md](./DATA_MODELS.md) — Pydantic schema
- [CSV_FORMAT.md](./CSV_FORMAT.md) — Flattened export design
- [LLM_PROMPT.md](./LLM_PROMPT.md) — Extraction prompt contract
- [OCR_INTERFACE.md](./OCR_INTERFACE.md) — Future OCR hooks
- [ERROR_HANDLING.md](./ERROR_HANDLING.md) — Failure modes
- [DEVELOPMENT_PLAN.md](./DEVELOPMENT_PLAN.md) — Implementation phases
