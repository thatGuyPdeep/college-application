# Project Structure

```
college_applicants/
├── .cursorrules                 # Cursor / agent coding conventions
├── .env.example                 # Documented env vars (copy to .env)
├── .gitignore
├── README.md
├── requirements.txt
├── conversation.md              # Original ChatGPT planning conversation
├── main.py                      # CLI entry point (thin; delegates to pipeline)
│
├── data/
│   ├── input_pdfs/              # Drop applicant PDFs here
│   └── output/
│       ├── applicants.csv       # Generated export (gitignored when present)
│       ├── errors/              # Invalid LLM JSON / failed extracts
│       └── logs/                # Optional log files
│
├── docs/                        # Design docs (this folder)
│   ├── ARCHITECTURE.md
│   ├── DATA_MODELS.md
│   ├── PROJECT_STRUCTURE.md
│   ├── CSV_FORMAT.md
│   ├── LLM_PROMPT.md
│   ├── OCR_INTERFACE.md
│   ├── ERROR_HANDLING.md
│   └── DEVELOPMENT_PLAN.md
│
├── src/
│   ├── __init__.py
│   ├── config.py                # Load settings from env
│   ├── pipeline.py              # Batch orchestration
│   │
│   ├── models/
│   │   ├── __init__.py
│   │   └── applicant.py         # Pydantic models only
│   │
│   ├── extractor/
│   │   ├── __init__.py
│   │   ├── pdf_reader.py        # PyMuPDF + pdfplumber fallback
│   │   ├── llm_extractor.py     # Prompt + API client
│   │   ├── validator.py         # Pydantic validation + error quarantine
│   │   ├── template_detector.py # Future / stub — form heuristics
│   │   └── ocr.py               # Future interface only (see OCR_INTERFACE.md)
│   │
│   ├── exporters/
│   │   ├── __init__.py
│   │   └── csv_exporter.py      # Nested → numbered columns
│   │
│   └── utils/
│       ├── __init__.py
│       └── logging_setup.py
│
└── tests/
    ├── __init__.py
    ├── fixtures/                # Sample PDFs / JSON snippets
    ├── test_pdf_reader.py
    ├── test_validator.py
    ├── test_csv_exporter.py
    └── test_models.py
```

## Why Each Area Exists

| Path | Purpose |
|------|---------|
| `data/input_pdfs/` | User-facing drop folder; keeps binaries out of `src/` |
| `data/output/` | All generated artifacts in one place for Excel / debugging |
| `data/output/errors/` | Persist bad LLM responses for later review without stopping the run |
| `docs/` | Architecture and contracts live before and alongside code |
| `src/models/` | Domain schema isolated from I/O and APIs |
| `src/extractor/` | Everything that turns PDF bytes → validated Applicant |
| `src/exporters/` | Output formats (CSV now; Excel/xlsx later if needed) |
| `src/utils/` | Cross-cutting helpers (logging) with no business rules |
| `src/config.py` | Single settings object; no scattered `os.getenv` |
| `main.py` | CLI only: parse args, call pipeline, exit code |
| `tests/` | Unit tests per public module; fixtures for golden paths |

## Concern Mapping

| Concern | Location |
|---------|----------|
| PDF reading | `extractor/pdf_reader.py` |
| Text extraction | Same module (page text assembly) |
| LLM extraction | `extractor/llm_extractor.py` |
| Validation | `extractor/validator.py` + `models/` |
| CSV exporting | `exporters/csv_exporter.py` |
| Configuration | `config.py` + `.env` |
| Logging | `utils/logging_setup.py` |
| Future OCR | `extractor/ocr.py` (interface) |
| Template detection | `extractor/template_detector.py` (stub) |

## Maintainability Rules

- Do not put API calls in `models/` or CSV logic in `pdf_reader.py`.
- Prefer small modules with one public entry function each.
- Keep `main.py` under ~50 lines when implemented.
- Add new exporters under `exporters/` without changing extractors.
