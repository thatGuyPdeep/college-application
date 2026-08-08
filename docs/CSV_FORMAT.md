# CSV Format Design

CSV cannot nest lists. Education, technical qualifications, and experiences are expanded into **numbered column groups**. Column count is **dynamic**: sized to the maximum number of records found across the successful batch.

## Design Goals

- Open cleanly in Microsoft Excel (UTF-8 with BOM recommended)
- One row per applicant
- Stable base columns for identity fields
- Numbered repeating groups for nested lists
- Empty cells when an applicant has fewer records than the batch maximum

## Base Columns (fixed order)

| Column | Source field |
|--------|----------------|
| Source PDF | `source_pdf` |
| Applicant Name | `applicant_name` |
| Father's Name | `fathers_name` |
| Caste | `caste` |
| Date of Birth | `date_of_birth` |
| Address | `address` |
| Phone Number | `phone_number` |

## Education Columns (repeat for `i = 1 .. max_education`)

For each `i`:

| Column | Source |
|--------|--------|
| Education {i} Class | `education[i-1].class` / `class_name` |
| Education {i} Board | `education[i-1].board_or_university` |
| Education {i} Percentage | `education[i-1].percentage` |

Example if `max_education = 2`:

```text
Education 1 Class, Education 1 Board, Education 1 Percentage,
Education 2 Class, Education 2 Board, Education 2 Percentage
```

## Technical Qualification Columns (`j = 1 .. max_technical`)

| Column | Source |
|--------|--------|
| Technical Qualification {j} Type | `qualification_type` |
| Technical Qualification {j} Board | `board_or_university` |
| Technical Qualification {j} Projects | `projects` |
| Technical Qualification {j} Publications | `publications` |

## Experience Columns (`k = 1 .. max_experience`)

| Column | Source |
|--------|--------|
| Experience {k} Organization | `organization` |
| Experience {k} Role | `role` |
| Experience {k} Duration | `duration` |
| Experience {k} Description | `description` |

## Algorithm

1. Collect all validated `Applicant` objects.
2. Compute:
   - `max_education = max(len(a.education) for a in applicants)` (or `0`)
   - `max_technical = max(len(a.technical_qualifications) ...)`
   - `max_experience = max(len(a.experiences) ...)`
3. Build header list: base columns + education groups + technical groups + experience groups.
4. For each applicant, emit one row; missing slots → empty string.
5. Write with `csv` module or pandas; encoding `utf-8-sig` for Excel.

## Edge Cases

| Case | Behavior |
|------|----------|
| No applicants succeeded | Still write header-only CSV or skip with clear log (prefer header-only with base columns and zeros for nested max) |
| All nested lists empty | Only base columns |
| Multiline address | Keep newlines inside quoted CSV fields |
| Commas in names/address | Standard CSV quoting |

## Why Not Separate Rows Per Education?

Separate rows break the "one applicant = one Excel row" mental model for admissions staff. Wide numbered columns match how many offline Excel trackers already work and match the planning conversation.

## Output Path

Default: `data/output/applicants.csv`
