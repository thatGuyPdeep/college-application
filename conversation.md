This is a perfect project for Cursor because it's mostly a document processing pipeline. I would **avoid OCR unless absolutely necessary**. Most application PDFs are digitally generated and contain selectable text, which makes extraction much more accurate.

I would build it as a production-quality pipeline rather than a one-off script, because you'll likely receive hundreds of applications and may need to reuse it later.

## Overall Architecture

```
Application PDFs
        │
        ▼
PDF Reader
(PyMuPDF/pdfplumber)
        │
        ▼
Text Extraction
        │
        ▼
LLM Structured Extraction
(GPT-5 / Gemini / Local Model)
        │
        ▼
JSON Validation
(Pydantic)
        │
        ▼
CSV Generator
        │
        ▼
Excel Import
```

---

# Tech Stack

```
Python 3.12

PyMuPDF
pdfplumber
pydantic
openpyxl
pandas
python-dotenv

OpenAI API
or Gemini API
```

Folder structure

```
pdf-extractor/

data/
    input_pdfs/
    output/

src/
    extractor/
        pdf_reader.py
        llm_extractor.py
        validator.py

    models/
        applicant.py

    exporters/
        csv_exporter.py

    utils/

main.py

requirements.txt

.env

README.md

.cursorrules
```

---

# Prompt 1 — Project Planning

Give Cursor:

---

You are a senior software architect.

I need to build a Python application for extracting structured information from applicant PDF forms.

The program should:

* Read every PDF from a folder.
* Extract text from the PDF.
* Send the text to an LLM.
* Convert the response into structured JSON.
* Validate the JSON.
* Export everything into a CSV file.
* The CSV will later be opened in Excel.

The extracted fields are:

Applicant Details

* Applicant Name
* Father's Name
* Caste
* Date of Birth
* Address
* Phone Number

Education Qualification

Each applicant may have multiple education records.

Each record contains

* Class
* Board / University
* Percentage

Technical Qualification

Each applicant may have multiple technical qualifications.

Each contains

* Qualification Type
* Board / University
* Projects
* Publications

Experience

May contain multiple experiences.

The system should gracefully handle:

* Missing fields
* Different application formats
* Multiple pages
* Empty values
* Tables

The architecture should be modular and production quality.

Design the complete architecture before writing code.

---

Cursor will first generate architecture instead of immediately coding.

---

# Prompt 2 — Data Model Design

```
Design the complete Pydantic models for this application.

Create models for:

Applicant

EducationQualification

TechnicalQualification

Experience

The models should support multiple education entries and multiple technical qualification entries.

The final Applicant model should serialize easily to JSON.

Do not write extraction logic yet.

Only design clean models.
```

---

# Prompt 3 — Project Structure

```
Design the entire project folder structure.

Explain why every folder exists.

Separate concerns into

PDF reading

Text extraction

LLM extraction

Validation

CSV exporting

Utilities

Configuration

Logging

Future OCR support

The project should be maintainable even after several years.
```

---

# Prompt 4 — PDF Extraction

```
Implement a PDF extraction module.

Requirements:

Use PyMuPDF first.

Fallback to pdfplumber if necessary.

Extract text page-by-page.

Preserve line breaks.

Ignore images.

Return plain text.

Raise meaningful exceptions.

Create reusable functions.

Include logging.
```

---

# Prompt 5 — LLM Prompt Engineering

This is one of the most important prompts.

```
Design the perfect prompt for GPT-5 that extracts applicant information.

The prompt should force JSON output.

The JSON schema should exactly match the Applicant Pydantic model.

If information is missing,

return null.

Never hallucinate.

Never guess.

Preserve names exactly.

Preserve addresses exactly.

If multiple education qualifications exist, include all.

If multiple technical qualifications exist, include all.

If multiple experiences exist, include all.
```

---

# Prompt 6 — JSON Validation

```
Implement JSON validation using Pydantic.

If validation fails,

save the invalid response.

Continue processing remaining PDFs.

Generate an error log.

Do not crash the application.
```

---

# Prompt 7 — CSV Export

This requires planning because CSV cannot naturally contain nested lists.

```
Design the CSV format.

Education qualifications should expand into columns.

For example

Education 1 Class
Education 1 Board
Education 1 Percentage

Education 2 Class
Education 2 Board
Education 2 Percentage

Similarly,

Technical Qualification 1 Type
Technical Qualification 1 Board
Technical Qualification 1 Projects
Technical Qualification 1 Publications

Continue dynamically until the maximum number of records found among all applicants.

Explain how this should work before implementation.
```

This is the best design for Excel.

---

# Prompt 8 — Main Pipeline

```
Implement the application pipeline.

For every PDF

Extract text

Call the LLM

Validate JSON

Store Applicant object

After all PDFs

Generate a single CSV

Show progress

Show failed PDFs

Generate summary statistics.
```

---

# Prompt 9 — Error Handling

```
Implement production-grade error handling.

Possible errors

Unreadable PDF

Corrupted PDF

LLM timeout

Rate limit

Invalid JSON

Missing fields

CSV write failure

The application should continue processing remaining PDFs.
```

---

# Prompt 10 — Logging

```
Implement logging.

Generate logs for

Application startup

Each PDF processed

Extraction time

LLM time

Validation errors

Export completion

Failed files

Use Python logging.

Support INFO and DEBUG modes.
```

---

# Prompt 11 — CLI

```
Create a clean CLI.

Example

python main.py

The application should

Automatically scan

/data/input_pdfs

Output

output/applicants.csv

Display a progress bar.

Print a final summary.

Example

127 PDFs processed

123 successful

4 failed

Elapsed time

CSV location
```

---

# Prompt 12 — Future OCR

```
Design the architecture so OCR can be added later.

If a PDF contains almost no text,

the system should eventually support OCR.

Do not implement OCR yet.

Only design the interfaces.
```

---

# Prompt 13 — Testing

```
Write unit tests.

Test

PDF extraction

JSON validation

CSV export

Missing fields

Multiple education records

Multiple technical qualifications

Corrupted PDFs
```

---

# Prompt 14 — Performance

```
Optimize the pipeline.

Ideas

Parallel PDF extraction

Batch LLM requests

Async API calls

Memory optimization

Process 1000+ PDFs efficiently.
```

---

# `.cursorrules`

Create a `.cursorrules` file like this:

```markdown
# Python

- Use Python 3.12.
- Use type hints everywhere.
- Follow PEP 8.
- Keep functions under 40 lines where practical.
- Use dataclasses or Pydantic models for structured data.
- Avoid global variables.
- Write modular code.

# Architecture

- Separate extraction, validation, and exporting.
- Do not mix business logic with I/O.
- Keep all configuration in config.py or .env.

# Error Handling

- Never silently ignore exceptions.
- Log every failure.
- Continue processing remaining PDFs after errors.

# LLM

- All prompts must produce JSON only.
- Validate every response with Pydantic.
- Never trust LLM output without validation.

# CSV

- Generate Excel-friendly CSV files.
- Expand nested arrays into numbered columns.
- Preserve Unicode.

# Code Quality

- Prefer readability over cleverness.
- Add docstrings to public functions.
- Use logging instead of print.
- Write reusable modules.

# Testing

- Add tests for every public module.
- Keep code easy to extend with OCR support later.
```

## One architectural improvement

Since you'll be processing many similar application forms, I'd add a **template detection layer** before invoking the LLM:

```
PDF
 ↓
Text Extraction
 ↓
Template Detection
 ↓
Structured Extraction
 ↓
Pydantic Validation
 ↓
CSV Export
```

If the college uses a consistent application form, you can first extract fields using deterministic methods (labels like "Name:", "Father's Name:", etc.) and only use the LLM for ambiguous or free-form sections. This reduces API cost, improves speed, and generally yields more consistent results. The LLM can also normalize education and experience entries into your structured schema when the layout varies.
