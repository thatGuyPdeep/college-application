"""Validate LLM JSON payloads and quarantine failures."""

from __future__ import annotations

import json
import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from pydantic import ValidationError

from src.models import Applicant

logger = logging.getLogger(__name__)


@dataclass
class ValidationResult:
    applicant: Applicant | None
    success: bool
    error_message: str | None = None
    raw_payload: Any = None


def _write_quarantine(
    errors_dir: Path,
    pdf_stem: str,
    raw_text: str,
    validation_message: str | None,
) -> None:
    errors_dir.mkdir(parents=True, exist_ok=True)
    invalid_path = errors_dir / f"{pdf_stem}__invalid.json"
    invalid_path.write_text(raw_text, encoding="utf-8")
    if validation_message:
        (errors_dir / f"{pdf_stem}__validation.txt").write_text(
            validation_message,
            encoding="utf-8",
        )


def validate_applicant_payload(
    payload: str | dict[str, Any],
    *,
    source_pdf: str | None = None,
    errors_dir: Path | None = None,
    quarantine: bool = True,
) -> ValidationResult:
    """
    Parse and validate an LLM payload into an ``Applicant``.

    On failure, optionally write quarantine files under ``errors_dir``.
    """
    raw_text: str
    data: Any

    if isinstance(payload, str):
        raw_text = payload
        try:
            data = json.loads(payload)
        except json.JSONDecodeError as exc:
            message = f"Invalid JSON: {exc}"
            logger.warning("Validation failed for %s: %s", source_pdf, message)
            if quarantine and errors_dir and source_pdf:
                _write_quarantine(
                    errors_dir,
                    Path(source_pdf).stem,
                    raw_text,
                    message,
                )
            return ValidationResult(
                applicant=None,
                success=False,
                error_message="invalid_json",
                raw_payload=raw_text,
            )
    else:
        data = payload
        raw_text = json.dumps(payload, ensure_ascii=False, indent=2)

    try:
        applicant = Applicant.model_validate(data)
    except ValidationError as exc:
        message = str(exc)
        logger.warning(
            "Pydantic validation failed for %s: %s", source_pdf, message
        )
        if quarantine and errors_dir and source_pdf:
            _write_quarantine(
                errors_dir,
                Path(source_pdf).stem,
                raw_text,
                message,
            )
        return ValidationResult(
            applicant=None,
            success=False,
            error_message="validation_error",
            raw_payload=data,
        )

    if source_pdf:
        applicant.source_pdf = source_pdf

    return ValidationResult(applicant=applicant, success=True, raw_payload=data)
