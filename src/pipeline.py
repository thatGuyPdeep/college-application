"""Batch pipeline: PDF → text → local/LLM extract → validate → CSV."""

from __future__ import annotations

import logging
import time
from dataclasses import dataclass, field
from pathlib import Path

from tqdm import tqdm

from src.config import Settings
from src.exporters.csv_exporter import export_applicants_csv
from src.extractor.llm_extractor import LlmExtractionError, extract_applicant_json
from src.extractor.local_extractor import extract_applicant_locally
from src.extractor.ocr import OcrNotImplementedError, extract_with_ocr
from src.extractor.pdf_reader import PdfReadError, extract_pdf_text
from src.extractor.template_detector import detect_template
from src.extractor.validator import validate_applicant_payload
from src.models import Applicant

logger = logging.getLogger(__name__)


class ExtractionError(Exception):
    """Raised when structured extraction/validation fails for one PDF."""

    def __init__(self, message: str, reason: str = "extraction_error") -> None:
        super().__init__(message)
        self.reason = reason


@dataclass
class FileFailure:
    path: Path
    reason: str
    detail: str = ""


@dataclass
class PipelineResult:
    total: int = 0
    successful: list[Applicant] = field(default_factory=list)
    failures: list[FileFailure] = field(default_factory=list)
    csv_path: Path | None = None
    elapsed_seconds: float = 0.0

    @property
    def success_count(self) -> int:
        return len(self.successful)

    @property
    def failure_count(self) -> int:
        return len(self.failures)


def discover_pdfs(input_dir: Path) -> list[Path]:
    if not input_dir.exists():
        logger.warning("Input directory does not exist: %s", input_dir)
        return []
    return sorted(input_dir.glob("*.pdf"))


def _extract_structured(text: str, settings: Settings, source_pdf: str) -> Applicant:
    mode = settings.extraction_mode.lower().strip()
    detect_template(text)

    if mode == "local":
        applicant = extract_applicant_locally(text)
        applicant.source_pdf = source_pdf
        return applicant

    if mode == "llm":
        raw_json = extract_applicant_json(text, settings)
        result = validate_applicant_payload(
            raw_json,
            source_pdf=source_pdf,
            errors_dir=settings.errors_dir,
            quarantine=True,
        )
        if not result.success or result.applicant is None:
            raise ExtractionError(
                result.error_message or "validation_error",
                reason=result.error_message or "validation_error",
            )
        return result.applicant

    raise ExtractionError(
        f"Unsupported extraction mode: {mode}",
        reason="config_error",
    )


def process_single_pdf(path: Path, settings: Settings) -> Applicant:
    """Process one PDF into a validated Applicant or raise with reason."""
    document = extract_pdf_text(
        path,
        min_text_chars=settings.ocr_min_text_chars,
    )

    if document.needs_ocr:
        if settings.ocr_enabled:
            try:
                from src.extractor.ocr import configure_tesseract

                configure_tesseract(settings.tesseract_cmd)
                document = extract_with_ocr(
                    path,
                    language=settings.ocr_language,
                    max_pages=settings.ocr_max_pages,
                )
            except OcrNotImplementedError as exc:
                raise PdfReadError(
                    str(exc),
                    reason="insufficient_text_ocr_required",
                ) from exc
            if document.needs_ocr or document.char_count < settings.ocr_min_text_chars:
                raise PdfReadError(
                    f"OCR produced insufficient text for {path.name}",
                    reason="insufficient_text_ocr_required",
                )
        else:
            raise PdfReadError(
                f"Insufficient text in {path.name}; OCR required but disabled "
                "(set OCR_ENABLED=true and install Tesseract for local OCR)",
                reason="insufficient_text_ocr_required",
            )

    return _extract_structured(document.text, settings, path.name)


def run_pipeline(settings: Settings) -> PipelineResult:
    """Run the full batch extraction pipeline."""
    started = time.perf_counter()
    settings.errors_dir.mkdir(parents=True, exist_ok=True)
    settings.output_dir.mkdir(parents=True, exist_ok=True)

    pdfs = discover_pdfs(settings.input_dir)
    outcome = PipelineResult(total=len(pdfs))
    logger.info(
        "Found %s PDF(s) in %s (mode=%s)",
        outcome.total,
        settings.input_dir,
        settings.extraction_mode,
    )

    for pdf_path in tqdm(pdfs, desc="Processing PDFs", unit="pdf"):
        logger.info("Processing %s", pdf_path.name)
        try:
            applicant = process_single_pdf(pdf_path, settings)
            outcome.successful.append(applicant)
            logger.info("Success: %s", pdf_path.name)
        except PdfReadError as exc:
            logger.error("Failed %s: %s", pdf_path.name, exc)
            outcome.failures.append(
                FileFailure(path=pdf_path, reason=exc.reason, detail=str(exc))
            )
        except (ExtractionError, LlmExtractionError) as exc:
            logger.error("Failed %s: %s", pdf_path.name, exc)
            outcome.failures.append(
                FileFailure(path=pdf_path, reason=exc.reason, detail=str(exc))
            )
        except Exception as exc:  # noqa: BLE001 — fail soft per file
            logger.exception("Unexpected failure for %s", pdf_path.name)
            outcome.failures.append(
                FileFailure(
                    path=pdf_path,
                    reason="unexpected_error",
                    detail=str(exc),
                )
            )

    try:
        outcome.csv_path = export_applicants_csv(
            outcome.successful,
            settings.output_csv,
        )
    except OSError as exc:
        logger.error("CSV write failure: %s", exc)
        raise

    outcome.elapsed_seconds = time.perf_counter() - started
    return outcome


def format_summary(result: PipelineResult) -> str:
    minutes, seconds = divmod(int(result.elapsed_seconds), 60)
    hours, minutes = divmod(minutes, 60)
    elapsed = f"{hours}h {minutes}m {seconds}s"
    lines = [
        f"PDFs found: {result.total}",
        f"Successful: {result.success_count}",
        f"Failed: {result.failure_count}",
        f"Elapsed: {elapsed}",
        f"CSV: {result.csv_path}",
    ]
    if result.failures:
        lines.append("Failed files:")
        for failure in result.failures:
            lines.append(f"  - {failure.path.name}: {failure.reason}")
    return "\n".join(lines)
