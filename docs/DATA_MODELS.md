# Data Models

Pydantic models are the single source of truth for LLM JSON schema, validation, and CSV column mapping.

**Rules**

- Missing values → `null` in JSON → `None` in Python
- Never invent values; empty/missing stays `None` or empty list
- Lists may be empty (`[]`) when the section is absent
- Models must serialize cleanly with `.model_dump()` / `.model_dump_json()`

---

## EducationQualification

| Field | Type | Notes |
|-------|------|--------|
| `class_name` | `str \| None` | Renamed from "Class" (Python reserved word). JSON key: `"class"` via alias if needed |
| `board_or_university` | `str \| None` | Board / University |
| `percentage` | `str \| None` | Keep as string to preserve "85%", "8.5 CGPA", etc. |

Multiple education rows per applicant: `list[EducationQualification]`.

---

## TechnicalQualification

| Field | Type | Notes |
|-------|------|--------|
| `qualification_type` | `str \| None` | e.g. diploma, certificate, course name |
| `board_or_university` | `str \| None` | |
| `projects` | `str \| None` | Free text; join multiple projects with `; ` if needed |
| `publications` | `str \| None` | Free text |

Multiple technical rows: `list[TechnicalQualification]`.

---

## Experience

| Field | Type | Notes |
|-------|------|--------|
| `organization` | `str \| None` | Employer / institution if present |
| `role` | `str \| None` | Designation / role if present |
| `duration` | `str \| None` | As written on form |
| `description` | `str \| None` | Duties / notes |

The conversation listed "Experience" as multi-entry without fixed subfields. Use flexible optional fields so varied forms still validate. Prefer capturing what appears on the PDF; leave unused fields `None`.

Multiple experiences: `list[Experience]`.

---

## Applicant

| Field | Type | Notes |
|-------|------|--------|
| `applicant_name` | `str \| None` | Preserve spelling exactly |
| `fathers_name` | `str \| None` | Father's Name |
| `caste` | `str \| None` | |
| `date_of_birth` | `str \| None` | Preserve form format (do not force ISO) |
| `address` | `str \| None` | Full address; preserve line breaks as `\n` or single string |
| `phone_number` | `str \| None` | As written; do not reformat aggressively |
| `education` | `list[EducationQualification]` | Default `[]` |
| `technical_qualifications` | `list[TechnicalQualification]` | Default `[]` |
| `experiences` | `list[Experience]` | Default `[]` |
| `source_pdf` | `str \| None` | Filled by pipeline (filename), not by LLM |

Optional metadata (pipeline-owned, not LLM):

| Field | Type | Notes |
|-------|------|--------|
| `source_pdf` | `str \| None` | Basename or relative path of input PDF |

---

## JSON Shape (LLM Target)

```json
{
  "applicant_name": "string or null",
  "fathers_name": "string or null",
  "caste": "string or null",
  "date_of_birth": "string or null",
  "address": "string or null",
  "phone_number": "string or null",
  "education": [
    {
      "class": "string or null",
      "board_or_university": "string or null",
      "percentage": "string or null"
    }
  ],
  "technical_qualifications": [
    {
      "qualification_type": "string or null",
      "board_or_university": "string or null",
      "projects": "string or null",
      "publications": "string or null"
    }
  ],
  "experiences": [
    {
      "organization": "string or null",
      "role": "string or null",
      "duration": "string or null",
      "description": "string or null"
    }
  ]
}
```

Use Pydantic `Field(alias="class")` for `class_name` so LLM JSON can use `"class"` while Python stays valid.

---

## Validation Behavior

- Extra unknown keys: ignore (`model_config = ConfigDict(extra="ignore")`) unless debugging.
- Wrong types: validation fails → save raw payload under `data/output/errors/`, continue batch.
- Empty lists are valid.
- All scalar fields optional (`None` allowed) so partial forms still pass.

---

## Implementation Note

Implement only in `src/models/` (e.g. `applicant.py`). No extraction logic in this package.
