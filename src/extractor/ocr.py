"""Local OCR using PyMuPDF rasterization + optional OpenCV + Tesseract."""

from __future__ import annotations

import logging
import os
from pathlib import Path

import fitz
import numpy as np

from src.extractor.pdf_reader import ExtractedDocument

logger = logging.getLogger(__name__)

_DEFAULT_WINDOWS_TESSERACT = Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe")


class OcrNotImplementedError(NotImplementedError):
    """Raised when OCR cannot run (missing deps or disabled)."""


def configure_tesseract(cmd: str | None = None) -> None:
    """Point pytesseract at the Tesseract binary (PATH or explicit cmd)."""
    import pytesseract

    candidates: list[Path] = []
    if cmd:
        candidates.append(Path(cmd))
    env_cmd = os.getenv("TESSERACT_CMD")
    if env_cmd:
        candidates.append(Path(env_cmd))
    candidates.append(_DEFAULT_WINDOWS_TESSERACT)

    for path in candidates:
        if path.is_file():
            pytesseract.pytesseract.tesseract_cmd = str(path)
            logger.debug("Using Tesseract binary: %s", path)
            return


def _preprocess_with_opencv(image_bgr: np.ndarray) -> np.ndarray:
    """Grayscale + threshold to improve OCR on scans."""
    try:
        import cv2
    except ImportError as exc:
        raise OcrNotImplementedError(
            "opencv-python is required for OCR preprocessing. "
            "Install with: pip install opencv-python-headless"
        ) from exc

    gray = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2GRAY)
    # Light denoise + adaptive threshold
    gray = cv2.bilateralFilter(gray, 9, 75, 75)
    binary = cv2.adaptiveThreshold(
        gray,
        255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY,
        31,
        11,
    )
    return binary


def _ocr_image(image: np.ndarray, language: str) -> str:
    try:
        import pytesseract
    except ImportError as exc:
        raise OcrNotImplementedError(
            "pytesseract is required for OCR. "
            "Install with: pip install pytesseract "
            "and install the Tesseract OCR application on your system."
        ) from exc

    configure_tesseract()
    try:
        return pytesseract.image_to_string(image, lang=language) or ""
    except pytesseract.TesseractNotFoundError as exc:
        raise OcrNotImplementedError(
            "Tesseract OCR binary not found. Install it from "
            "https://github.com/tesseract-ocr/tesseract and ensure it is on PATH "
            "or set TESSERACT_CMD in .env."
        ) from exc


def extract_with_ocr(
    path: Path,
    *,
    language: str = "eng",
    dpi: int = 200,
    max_pages: int | None = None,
) -> ExtractedDocument:
    """
    Rasterize each PDF page and run local Tesseract OCR.

    Uses OpenCV for preprocessing when available.
    """
    path = Path(path)
    pages: list[str] = []
    zoom = dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)

    try:
        with fitz.open(path) as doc:
            page_iter = list(doc)
            total_pages = len(page_iter)
            if max_pages is not None:
                page_iter = page_iter[: max(0, max_pages)]
            logger.info(
                "OCR starting %s (%s/%s pages)",
                path.name,
                len(page_iter),
                total_pages,
            )
            for page in page_iter:
                pix = page.get_pixmap(matrix=matrix, alpha=False)
                image = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
                    pix.height, pix.width, pix.n
                ).copy()
                pix = None  # release MuPDF pixmap early
                if image.shape[2] == 4:
                    image = image[:, :, :3]
                # PyMuPDF gives RGB; OpenCV expects BGR
                image_bgr = image[:, :, ::-1]
                del image
                processed = _preprocess_with_opencv(image_bgr)
                del image_bgr
                page_text = _ocr_image(processed, language)
                del processed
                pages.append(page_text)
    except OcrNotImplementedError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise OcrNotImplementedError(
            f"OCR failed for {path.name}: {exc}"
        ) from exc

    text = "\n".join(pages).strip()
    logger.info(
        "OCR extracted %s chars from %s (%s pages)",
        len(text),
        path.name,
        len(pages),
    )
    return ExtractedDocument(
        text=text,
        pages=pages,
        method="ocr",
        needs_ocr=len(text) < 1,
    )
