# College Applicants — PDF → CSV Extractor

Local Python pipeline that reads applicant PDFs / resumes in **varied formats**, extracts structured fields locally (no cloud APIs by default), and exports an Excel-friendly CSV.

## Status

**Local-first v1 ready.** Default mode is `EXTRACTION_MODE=local` — no API keys. Optional cloud LLM and local Tesseract OCR are available if you enable them. **25 tests** passing.

## How it works

1. Scan `data/input_pdfs/` for PDFs  
2. Extract selectable text (PyMuPDF → pdfplumber fallback)  
3. Parse fields locally from labels like `Applicant Name:`, education tables, etc.  
4. Validate with Pydantic `Applicant` models  
5. Write `data/output/applicants.csv`  
6. Continue on per-file failures  

Optional: set `OCR_ENABLED=true` for scanned PDFs (needs [Tesseract](https://github.com/tesseract-ocr/tesseract) installed). Optional: `EXTRACTION_MODE=llm` for cloud LLM structuring.

## Extracted Fields

**Applicant:** name, father's name, caste, date of birth, address, phone  

**Education (many):** class, board/university, percentage  

**Technical (many):** type, board/university, projects, publications  

**Experience (many):** organization, role, duration, description  

## Setup

```bash
cd college_applicants
python -m venv .venv

# Windows
.venv\Scripts\activate

pip install -r requirements.txt
copy .env.example .env
```

Place PDFs in `data/input_pdfs/`. No API key needed for local mode.

## Usage

```bash
python main.py
```

Output: `data/output/applicants.csv`

### Scanned PDFs (local OCR)

1. Install [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) and ensure it is on `PATH`  
2. Set `OCR_ENABLED=true` in `.env`  
3. Re-run `python main.py`  

Uses OpenCV for image cleanup + Tesseract for text — still fully local.

## Documentation

| Doc | Contents |
|-----|----------|
| [docs/PRD.md](docs/PRD.md) | Product requirements |
| [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) | Pipeline and layers |
| [docs/DATA_MODELS.md](docs/DATA_MODELS.md) | Pydantic / JSON schema |
| [docs/CSV_FORMAT.md](docs/CSV_FORMAT.md) | Flattened CSV design |
| [docs/OCR_INTERFACE.md](docs/OCR_INTERFACE.md) | OCR hooks |
| [docs/DEVELOPMENT_PLAN.md](docs/DEVELOPMENT_PLAN.md) | Implementation phases |

## Tech Stack

- Python 3.11+
- PyMuPDF, pdfplumber
- Pydantic
- OpenCV + pytesseract (optional local OCR)
- Cloud LLM packages optional (`EXTRACTION_MODE=llm`)

## Conventions

See [.cursorrules](.cursorrules). Prefer modular code, typed APIs, logging over print.
