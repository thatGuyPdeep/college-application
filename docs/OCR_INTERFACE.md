# OCR Interface (Future)

**Do not implement OCR in the initial release.** Design only so scanned PDFs can be supported later without rewriting the pipeline.

## Problem

Some PDFs are image-only scans. PyMuPDF/pdfplumber return little or no text. The pipeline must detect low text density and eventually route those files through OCR.

## Abstraction

All text acquisition should go through a common interface:

```text
TextSource.extract(path) -> ExtractedDocument
```

Where `ExtractedDocument` conceptually includes:

| Field | Meaning |
|-------|---------|
| `text` | Full plain text |
| `pages` | Optional list of per-page strings |
| `method` | `"pymupdf"` \| `"pdfplumber"` \| `"ocr"` |
| `char_count` | Length of extracted text |
| `needs_ocr` | True if text density below threshold |

## Suggested Protocol / ABC (when coding)

```python
# Conceptual — implement later
class PdfTextExtractor(Protocol):
    def extract(self, path: Path) -> ExtractedDocument: ...

class DigitalPdfExtractor:
    """PyMuPDF then pdfplumber."""

class OcrPdfExtractor:
    """Future: rasterize pages → OCR engine → text."""
```

## Detection Heuristic (v1 without OCR)

After digital extraction:

- If `char_count < MIN_TEXT_CHARS` (config, e.g. 50) → set `needs_ocr=True`, treat as failure with reason `insufficient_text_ocr_required`, save to error log.
- Do not call a stub OCR that returns empty text silently.

## Future OCR Stack (candidates)

- Tesseract (`pytesseract`) + page rasterization via PyMuPDF
- Or cloud OCR APIs if accuracy/volume requires it

OCR output must feed the **same** LLM extraction path as digital text.

## Pipeline Integration Point

```
PDF path
  → DigitalPdfExtractor
  → if needs_ocr and OCR enabled → OcrPdfExtractor
  → if still empty → fail soft
  → else → LLM → validate → collect
```

Config flags (future):

- `OCR_ENABLED=false`
- `OCR_MIN_TEXT_CHARS=50`
- `OCR_LANGUAGE=eng`

## Testing Later

- Fixture: text PDF → digital path
- Fixture: blank/scanned stub → `needs_ocr` flag
- With OCR enabled: mocked OCR returns known text → full pipeline succeeds
