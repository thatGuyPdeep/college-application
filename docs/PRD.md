# Product Requirements Document (PRD)

**Product:** College Applicants PDF → CSV Extractor  
**Version:** 1.0  
**Status:** Approved for implementation (design docs complete)  
**Source docs:** `docs/ARCHITECTURE.md`, `DATA_MODELS.md`, `CSV_FORMAT.md`, `LLM_PROMPT.md`, `OCR_INTERFACE.md`, `ERROR_HANDLING.md`, `PROJECT_STRUCTURE.md`, `DEVELOPMENT_PLAN.md`

---

## 1. Overview

### 1.1 Problem

Admissions staff receive hundreds of applicant PDF forms in varying layouts. Manually copying name, education, technical qualifications, and experience into Excel is slow and error-prone.

### 1.2 Solution

A Python CLI batch pipeline that:

1. Reads every PDF from a drop folder  
2. Extracts digital text (no OCR in v1)  
3. Uses an LLM to produce structured JSON  
4. Validates with Pydantic  
5. Exports one Excel-friendly CSV  

### 1.3 Success Metric (v1)

Drop PDFs in `data/input_pdfs/` → run `python main.py` → get `data/output/applicants.csv`, with failed files listed and bad LLM payloads quarantined under `data/output/errors/`.

---

## 2. Goals & Non-Goals

### 2.1 Goals

| ID | Goal |
|----|------|
| G1 | Process hundreds of applicant PDFs reliably in one run |
| G2 | Prefer digital text extraction (PyMuPDF → pdfplumber fallback) |
| G3 | Extract structured fields via LLM when forms vary |
| G4 | Validate every LLM response before export |
| G5 | Fail soft: one bad PDF must not stop the batch |
| G6 | Produce a single CSV that opens cleanly in Excel |
| G7 | Keep architecture modular and extensible (OCR, templates later) |

### 2.2 Non-Goals (v1)

| ID | Out of scope |
|----|----------------|
| NG1 | OCR implementation (interface/stub only) |
| NG2 | Web UI |
| NG3 | Database persistence |
| NG4 | Parallel / async LLM batching (later phase) |
| NG5 | Live template detection optimization (later phase) |

---

## 3. Users & Use Cases

### 3.1 Primary User

Admissions / admin staff who receive application PDFs and maintain an Excel tracker.

### 3.2 Primary Use Case

| Step | Action |
|------|--------|
| 1 | Place applicant PDFs in `data/input_pdfs/` |
| 2 | Configure `.env` (API key, model, paths) |
| 3 | Run `python main.py` |
| 4 | Open `data/output/applicants.csv` in Excel |
| 5 | Review failed files from CLI summary and `data/output/errors/` |

### 3.3 Secondary Use Cases

- Re-run after fixing API keys or replacing corrupted PDFs  
- Inspect quarantined invalid JSON for prompt/model tuning  
- Enable DEBUG logging when diagnosing extraction issues  

---

## 4. Functional Requirements

### 4.1 Input

| ID | Requirement |
|----|-------------|
| FR-IN-1 | Automatically scan `data/input_pdfs/` (configurable) for `*.pdf` |
| FR-IN-2 | Support multi-page PDFs |
| FR-IN-3 | Handle tables in extracted text where possible via LLM |

### 4.2 PDF Text Extraction

| ID | Requirement |
|----|-------------|
| FR-PDF-1 | Extract text with PyMuPDF first |
| FR-PDF-2 | Fall back to pdfplumber if primary extraction fails or is insufficient |
| FR-PDF-3 | Extract page-by-page; preserve line breaks; ignore images |
| FR-PDF-4 | Return plain text; raise meaningful, typed exceptions |
| FR-PDF-5 | If character count &lt; configured threshold → fail with `insufficient_text_ocr_required` (OCR not run in v1) |

### 4.3 LLM Structured Extraction

| ID | Requirement |
|----|-------------|
| FR-LLM-1 | Send extracted text to configured provider (`openai` \| `gemini`) |
| FR-LLM-2 | Force JSON-only output matching the Applicant schema |
| FR-LLM-3 | Missing fields → `null`; missing sections → `[]`; never invent values |
| FR-LLM-4 | Preserve names, addresses, phones, dates exactly as written |
| FR-LLM-5 | Include all education, technical, and experience records found |
| FR-LLM-6 | Retry on timeout / rate limit up to `LLM_MAX_RETRIES` |
| FR-LLM-7 | Prefer provider JSON / structured-output mode when available |

### 4.4 Validation

| ID | Requirement |
|----|-------------|
| FR-VAL-1 | Validate every LLM payload with Pydantic `Applicant` models |
| FR-VAL-2 | On invalid JSON or validation failure: quarantine under `data/output/errors/`, log, continue |
| FR-VAL-3 | Do not write failed applicants into the main CSV |
| FR-VAL-4 | Partial forms with nulls/empty lists are valid (not errors) |
| FR-VAL-5 | Pipeline attaches `source_pdf`; LLM must not own this field |

### 4.5 CSV Export

| ID | Requirement |
|----|-------------|
| FR-CSV-1 | One row per successful applicant |
| FR-CSV-2 | Fixed base columns: Source PDF, Applicant Name, Father's Name, Caste, Date of Birth, Address, Phone Number |
| FR-CSV-3 | Expand education / technical / experience into numbered column groups |
| FR-CSV-4 | Column counts = max record counts across the successful batch |
| FR-CSV-5 | Empty cells when an applicant has fewer nested records than the max |
| FR-CSV-6 | UTF-8 with BOM (`utf-8-sig`) for Excel; preserve Unicode; quote multiline fields |
| FR-CSV-7 | Default path: `data/output/applicants.csv` |
| FR-CSV-8 | If zero successes: write header-only CSV (base columns) or equivalent clear behavior |

### 4.6 CLI / Pipeline

| ID | Requirement |
|----|-------------|
| FR-CLI-1 | Entry: `python main.py` |
| FR-CLI-2 | Show progress (e.g. progress bar) while processing |
| FR-CLI-3 | Print final summary: PDFs found, successful, failed, elapsed time, CSV path, failed file list with reasons |
| FR-CLI-4 | Exit `0` all succeeded; `1` startup/config/export hard failure; `2` completed with per-file failures |

### 4.7 Configuration & Logging

| ID | Requirement |
|----|-------------|
| FR-CFG-1 | Load settings from `.env` / `src/config.py` (paths, keys, model, log level, OCR flags) |
| FR-CFG-2 | Missing API key / bad config → fail at startup before processing |
| FR-LOG-1 | Use Python `logging` (not print for ops messages) |
| FR-LOG-2 | Support `LOG_LEVEL=INFO\|DEBUG` |
| FR-LOG-3 | Log startup, per-PDF start/success, timings, validation errors, retries, export completion, failures |

---

## 5. Data Requirements

### 5.1 Applicant (identity)

| Field | Type | Notes |
|-------|------|--------|
| applicant_name | string \| null | Exact spelling |
| fathers_name | string \| null | |
| caste | string \| null | |
| date_of_birth | string \| null | Keep form format (no forced ISO) |
| address | string \| null | Exact; newlines allowed |
| phone_number | string \| null | As written |
| source_pdf | string \| null | Pipeline-owned |

### 5.2 EducationQualification (0..n)

| Field | JSON key | Notes |
|-------|----------|--------|
| class_name | `class` | Alias for Python reserved word |
| board_or_university | same | |
| percentage | same | String (e.g. `85%`, `8.5 CGPA`) |

### 5.3 TechnicalQualification (0..n)

qualification_type, board_or_university, projects, publications — all string \| null.

### 5.4 Experience (0..n)

organization, role, duration, description — all string \| null.

### 5.5 CSV Nested Expansion

- Education *i*: Class, Board, Percentage  
- Technical Qualification *j*: Type, Board, Projects, Publications  
- Experience *k*: Organization, Role, Duration, Description  

Full column rules: [CSV_FORMAT.md](./CSV_FORMAT.md).

---

## 6. Non-Functional Requirements

| ID | Category | Requirement |
|----|----------|-------------|
| NFR-1 | Reliability | Single PDF failure must not abort the batch |
| NFR-2 | Correctness | Never trust LLM output without Pydantic validation |
| NFR-3 | Maintainability | Separate models, extraction, validation, export; no mixed concerns |
| NFR-4 | Observability | Every failure logged with path + reason code |
| NFR-5 | Security | Secrets only in `.env`; never log API keys |
| NFR-6 | Compatibility | Python 3.11+ (3.12 preferred); Excel-openable CSV |
| NFR-7 | Extensibility | Text extraction behind interface for future OCR |
| NFR-8 | Quality | Type hints, PEP 8, unit tests for public modules |
| NFR-9 | Scale (v1) | Correct sequential processing of hundreds of PDFs; 1000+ optimizations later |

---

## 7. Error Handling Requirements

| Error | Behavior |
|-------|----------|
| Corrupted / unreadable PDF | Skip; log; continue |
| Insufficient text (scan) | Skip with `insufficient_text_ocr_required`; continue |
| LLM timeout / rate limit | Retry with backoff; then fail file |
| Invalid JSON / validation | Quarantine raw payload; continue |
| Missing optional fields | Not an error |
| CSV write failure | Hard fail export step after processing |
| Bad config / missing key | Hard fail at startup |

Quarantine paths:

```text
data/output/errors/{pdf_stem}__invalid.json
data/output/errors/{pdf_stem}__validation.txt
```

Details: [ERROR_HANDLING.md](./ERROR_HANDLING.md).

---

## 8. Technical Constraints

| Area | Decision |
|------|----------|
| Language | Python 3.11+ |
| PDF | PyMuPDF primary, pdfplumber fallback |
| Validation | Pydantic v2 |
| Export | CSV (`utf-8-sig`); pandas/openpyxl available |
| LLM | OpenAI and/or Gemini via env |
| Entry | Thin `main.py` → `src/pipeline.py` |
| Layout | Modular tree per [PROJECT_STRUCTURE.md](./PROJECT_STRUCTURE.md) |

---

## 9. Future Requirements (Post-v1)

| ID | Feature | Notes |
|----|---------|--------|
| FUT-1 | OCR | Enable when `needs_ocr` and `OCR_ENABLED`; same LLM path after text |
| FUT-2 | Template detection | Label heuristics before LLM to cut cost/latency |
| FUT-3 | Performance | Parallel PDF extract; async/batched LLM; memory-friendly 1000+ runs |
| FUT-4 | Soft anti-hallucination checks | Warn if name/phone tokens missing from source text |

---

## 10. Acceptance Criteria (v1 Definition of Done)

- [ ] User can place PDFs in `data/input_pdfs/` and run `python main.py`
- [ ] Successful run produces `data/output/applicants.csv` with correct base + numbered nested columns
- [ ] Nested lists expand to batch-max widths; shorter applicants get empty cells
- [ ] Invalid LLM responses are saved under `errors/` and excluded from CSV
- [ ] Corrupted or empty-text PDFs do not crash the run; they appear in the failure summary
- [ ] CLI prints counts, elapsed time, CSV path, and failed files
- [ ] Exit codes follow 0 / 1 / 2 contract
- [ ] README documents setup, env vars, and usage
- [ ] Core modules have unit tests (models, PDF reader, validator, CSV exporter at minimum)
- [ ] OCR is stubbed/detected only; not fully implemented

---

## 11. Delivery Phases

| Phase | Deliverable |
|-------|-------------|
| 0 | Docs & scaffold (done) |
| 1 | Pydantic models + tests |
| 2 | Config + logging |
| 3 | PDF text extraction + tests |
| 4 | Validator + quarantine |
| 5 | LLM extractor |
| 6 | CSV exporter + tests |
| 7 | Pipeline + CLI |
| 8 | OCR interface stub |
| 9 | Test hardening |
| 10+ | Performance & template detection |

See [DEVELOPMENT_PLAN.md](./DEVELOPMENT_PLAN.md).

---

## 12. Risks & Mitigations

| Risk | Mitigation |
|------|------------|
| LLM hallucinates fields | Strict prompt + Pydantic; quarantine failures; optional soft checks later |
| Form layouts vary widely | LLM extraction; future template layer for known forms |
| Scanned PDFs yield no text | Detect low density; fail clearly; OCR in later release |
| API cost / rate limits | Retries; later template pre-pass and batching |
| CSV too wide for many nested records | Accept wide Excel sheets (product choice); document max-column behavior |

---

## 13. Related Documents

| Document | Role |
|----------|------|
| [ARCHITECTURE.md](./ARCHITECTURE.md) | Pipeline design |
| [DATA_MODELS.md](./DATA_MODELS.md) | Schema contract |
| [CSV_FORMAT.md](./CSV_FORMAT.md) | Export column design |
| [LLM_PROMPT.md](./LLM_PROMPT.md) | Extraction prompt rules |
| [OCR_INTERFACE.md](./OCR_INTERFACE.md) | Future OCR hooks |
| [ERROR_HANDLING.md](./ERROR_HANDLING.md) | Failure & logging contract |
| [PROJECT_STRUCTURE.md](./PROJECT_STRUCTURE.md) | Code layout |
| [DEVELOPMENT_PLAN.md](./DEVELOPMENT_PLAN.md) | Implementation roadmap |
