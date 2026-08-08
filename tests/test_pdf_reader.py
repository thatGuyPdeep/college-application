"""Tests for PDF text extraction."""

from pathlib import Path

import fitz
import pytest

from src.extractor.pdf_reader import PdfReadError, extract_pdf_text


def _write_text_pdf(path: Path, text: str) -> None:
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), text)
    doc.save(path)
    doc.close()


def test_extract_text_pdf(tmp_path: Path) -> None:
    pdf_path = tmp_path / "sample.pdf"
    _write_text_pdf(
        pdf_path,
        "Applicant Name: Test User\nFather's Name: Parent User",
    )
    doc = extract_pdf_text(pdf_path, min_text_chars=10)
    assert "Test User" in doc.text
    assert doc.char_count >= 10
    assert doc.needs_ocr is False
    assert doc.method in {"pymupdf", "pdfplumber"}


def test_insufficient_text_sets_needs_ocr(tmp_path: Path) -> None:
    pdf_path = tmp_path / "blankish.pdf"
    _write_text_pdf(pdf_path, "x")
    doc = extract_pdf_text(pdf_path, min_text_chars=50)
    assert doc.needs_ocr is True


def test_missing_pdf_raises(tmp_path: Path) -> None:
    with pytest.raises(PdfReadError) as exc:
        extract_pdf_text(tmp_path / "missing.pdf")
    assert exc.value.reason == "pdf_not_found"


def test_corrupted_pdf_raises(tmp_path: Path) -> None:
    bad = tmp_path / "corrupt.pdf"
    bad.write_bytes(b"this is not a pdf")
    with pytest.raises(PdfReadError) as exc:
        extract_pdf_text(bad)
    assert exc.value.reason == "corrupted_pdf"
