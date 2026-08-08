# LLM Extraction Prompt Design

The extraction prompt must force **JSON only**, match the Applicant schema in [DATA_MODELS.md](./DATA_MODELS.md), and minimize hallucination.

## System / Developer Instructions (contract)

```text
You are a careful data-extraction assistant for college applicant PDF forms.

Task:
- Read the provided plain text extracted from an application PDF.
- Extract applicant information into a single JSON object.
- Output JSON only. No markdown fences. No commentary.

Rules:
1. Use exactly these top-level keys:
   applicant_name, fathers_name, caste, date_of_birth, address, phone_number,
   education, technical_qualifications, experiences
2. If a field is missing, unreadable, or not present → use null (or [] for lists).
3. Never invent, guess, or normalize names/addresses beyond what appears in the text.
4. Preserve names, addresses, phone numbers, and dates exactly as written.
5. Include ALL education entries, ALL technical qualifications, and ALL experiences found.
6. Do not add keys not listed in the schema.
7. education items use keys: class, board_or_university, percentage
8. technical_qualifications items use keys: qualification_type, board_or_university, projects, publications
9. experiences items use keys: organization, role, duration, description
10. If a section appears as a table, extract every row that looks like a record.
```

## User Message Template

```text
Extract applicant data from the following PDF text.

--- BEGIN PDF TEXT ---
{pdf_text}
--- END PDF TEXT ---

Return a single JSON object matching the schema.
```

## Expected JSON Schema (for API `response_format` / structured output when available)

Prefer provider structured-output / JSON mode when the chosen API supports it. Schema must mirror [DATA_MODELS.md](./DATA_MODELS.md).

## Post-Processing

1. Strip accidental markdown code fences if the model wraps JSON.
2. `json.loads` → Pydantic `Applicant.model_validate`.
3. Attach `source_pdf` in application code (not from the model).

## Anti-Hallucination Checks (application-side, later)

Optional soft checks (log warnings, do not auto-fix):

- Phone digits extracted should appear somewhere in the source text.
- Applicant name tokens should appear in the source text.

Do not reject solely on soft checks in v1; rely on Pydantic + human review of `errors/`.

## Provider Config

Via `.env`:

- `LLM_PROVIDER` = `openai` | `gemini`
- `LLM_MODEL` = model id
- `OPENAI_API_KEY` / `GEMINI_API_KEY`
- `LLM_TIMEOUT_SECONDS`
- `LLM_MAX_RETRIES`

Exact client code belongs in `src/extractor/llm_extractor.py` during implementation phases.
