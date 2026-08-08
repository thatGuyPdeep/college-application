"""Extract plain text from DOCX and image files."""

from __future__ import annotations

import logging
from pathlib import Path

logger = logging.getLogger(__name__)


def extract_docx_text(path: Path) -> str:
    """Extract text from a Word .docx file."""
    try:
        from docx import Document
    except ImportError as exc:
        raise RuntimeError(
            "python-docx is required for .docx files. "
            "Install with: pip install python-docx"
        ) from exc

    document = Document(path)
    parts: list[str] = []
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if text:
            parts.append(text)
    for table in document.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if cells:
                parts.append(" | ".join(cells))
    text = "\n".join(parts).strip()
    logger.info("Extracted %s chars from DOCX %s", len(text), path.name)
    return text


def extract_image_text(path: Path, *, language: str = "eng") -> str:
    """OCR a single image file with OpenCV + Tesseract when available."""
    try:
        import cv2
        import pytesseract
    except ImportError as exc:
        raise RuntimeError(
            "opencv-python-headless and pytesseract are required for image OCR"
        ) from exc

    from src.extractor.ocr import configure_tesseract

    configure_tesseract()
    image = cv2.imread(str(path))
    if image is None:
        raise RuntimeError(f"Could not read image: {path}")
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    gray = cv2.bilateralFilter(gray, 9, 75, 75)
    binary = cv2.adaptiveThreshold(
        gray,
        255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY,
        31,
        11,
    )
    try:
        text = pytesseract.image_to_string(binary, lang=language) or ""
    except pytesseract.TesseractNotFoundError as exc:
        raise RuntimeError(
            "Tesseract OCR binary not found on PATH. "
            "Install Tesseract or set TESSERACT_CMD in .env."
        ) from exc
    logger.info("OCR extracted %s chars from image %s", len(text), path.name)
    return text.strip()
