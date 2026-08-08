# Local Extraction (Zero Cloud)

Default mode for this project. No OpenAI/Gemini API keys required.

## Mode

```env
EXTRACTION_MODE=local
```

Pipeline:

```text
PDF → digital text (PyMuPDF/pdfplumber)
    → optional local OCR (OpenCV + Tesseract) if text is sparse
    → form labels AND multi-format resume heuristics
    → Pydantic Applicant
    → CSV
```

## What it extracts

Same CSV schema for every file:

- Name, phone, address/email, father's name, caste, DOB (when present)
- Education rows (class / board or university / percentage or CGPA)
- Technical / extras (skills, projects, achievements, certifications, co-curricular)
- Experience rows

## Supported layouts

The local extractor is designed for **upcoming resumes in different formats**, not one template:

| Layout | Example cues |
|--------|----------------|
| Application form labels | `Applicant Name:`, `Father's Name:` |
| Resume header | Name on first line + Mobile/Email |
| Line-broken academic table | Grade / Institution / Year / Score on separate lines |
| Inline / pipe education | `10th \| CBSE \| 90%` or `B.Tech from X, 2021, 8.5 CGPA` |
| Experience variants | `Role at Company (2021-2023)`, `Org — Role (dates)`, pipe rows |
| Extra sections | Achievements, Co-curricular, Skills, Projects, Certifications |

Missing fields stay empty — values are never invented.

## How to process a batch

1. Put all resume/application PDFs in `data/input_pdfs/`
2. Run `python main.py`
3. Open `data/output/applicants.csv`

Each new PDF is handled with the same multi-format rules. If a specific college template still mis-parses, share one sample and label patterns can be extended in `src/extractor/resume_parser.py`.

## Local OCR (scanned PDFs)

```env
OCR_ENABLED=true
OCR_LANGUAGE=eng
```

Requires the **Tesseract** binary on your machine, plus `opencv-python-headless` and `pytesseract`.
