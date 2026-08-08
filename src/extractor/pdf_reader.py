"""PDF text extraction with PyMuPDF primary and pdfplumber fallback."""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal

import fitz  # PyMuPDF
import pdfplumber

logger = logging.getLogger(__name__)

ExtractionMethod = Literal["pymupdf", "pdfplumber", "ocr"]


class PdfReadError(Exception):
    """Raised when a PDF cannot be read or yields no usable text path."""

    def __init__(self, message: str, reason: str = "pdf_read_error") -> None:
        super().__init__(message)
        self.reason = reason


@dataclass
class ExtractedDocument:
    text: str
    pages: list[str] = field(default_factory=list)
    method: ExtractionMethod = "pymupdf"
    char_count: int = 0
    needs_ocr: bool = False

    def __post_init__(self) -> None:
        self.char_count = len(self.text)


def _extract_with_pymupdf(path: Path) -> list[str]:
    pages: list[str] = []
    with fitz.open(path) as doc:
        if doc.is_encrypted and not doc.authenticate(""):
            raise PdfReadError(
                f"PDF is password-protected: {path.name}",
                reason="corrupted_pdf",
            )
        for page in doc:
            pages.append(page.get_text("text") or "")
    return pages


def _extract_with_pdfplumber(path: Path) -> list[str]:
    pages: list[str] = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            pages.append(page.extract_text() or "")
    return pages


def _join_pages(pages: list[str]) -> str:
    return "\n".join(pages).strip()


def extract_pdf_text(
    path: Path,
    *,
    min_text_chars: int = 50,
) -> ExtractedDocument:
    """
    Extract plain text from a PDF.

    Tries PyMuPDF first, then pdfplumber. Sets ``needs_ocr`` when the
    resulting character count is below ``min_text_chars``.
    """
    path = Path(path)
    if not path.exists():
        raise PdfReadError(f"PDF not found: {path}", reason="pdf_not_found")
    if path.suffix.lower() != ".pdf":
        raise PdfReadError(
            f"Not a PDF file: {path.name}", reason="invalid_file_type"
        )

    pages: list[str] = []
    method: ExtractionMethod = "pymupdf"

    try:
        pages = _extract_with_pymupdf(path)
        method = "pymupdf"
        logger.debug("PyMuPDF extracted %s pages from %s", len(pages), path.name)
    except PdfReadError:
        raise
    except Exception as exc:  # noqa: BLE001 — fall back to pdfplumber
        logger.warning(
            "PyMuPDF failed for %s (%s); trying pdfplumber",
            path.name,
            exc,
        )
        try:
            pages = _extract_with_pdfplumber(path)
            method = "pdfplumber"
        except Exception as fallback_exc:  # noqa: BLE001
            raise PdfReadError(
                f"Unreadable or corrupted PDF: {path.name} ({fallback_exc})",
                reason="corrupted_pdf",
            ) from fallback_exc

    text = _join_pages(pages)
    if not text and method == "pymupdf":
        logger.info(
            "PyMuPDF returned empty text for %s; trying pdfplumber",
            path.name,
        )
        try:
            pages = _extract_with_pdfplumber(path)
            method = "pdfplumber"
            text = _join_pages(pages)
        except Exception as exc:  # noqa: BLE001
            logger.warning("pdfplumber fallback failed for %s: %s", path.name, exc)

    doc = ExtractedDocument(
        text=text,
        pages=pages,
        method=method,
        needs_ocr=len(text) < min_text_chars,
    )
    logger.info(
        "Extracted %s chars from %s via %s (needs_ocr=%s)",
        doc.char_count,
        path.name,
        doc.method,
        doc.needs_ocr,
    )
    return doc
