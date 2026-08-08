"""Tests for JSON validation and quarantine."""

import json
from pathlib import Path

from src.extractor.validator import validate_applicant_payload


def test_valid_payload(tmp_path: Path) -> None:
    payload = {
        "applicant_name": "Riya",
        "fathers_name": "Raj",
        "education": [{"class": "B.Sc", "board_or_university": "MU", "percentage": "70"}],
        "technical_qualifications": [],
        "experiences": [],
    }
    result = validate_applicant_payload(
        payload,
        source_pdf="riya.pdf",
        errors_dir=tmp_path,
    )
    assert result.success
    assert result.applicant is not None
    assert result.applicant.source_pdf == "riya.pdf"
    assert result.applicant.education[0].class_name == "B.Sc"


def test_invalid_json_quarantined(tmp_path: Path) -> None:
    result = validate_applicant_payload(
        "{not-json",
        source_pdf="bad.pdf",
        errors_dir=tmp_path,
    )
    assert not result.success
    assert result.error_message == "invalid_json"
    assert (tmp_path / "bad__invalid.json").exists()
    assert (tmp_path / "bad__validation.txt").exists()


def test_validation_error_quarantined(tmp_path: Path) -> None:
    # education should be a list, not a string
    payload = json.dumps({"applicant_name": "X", "education": "oops"})
    result = validate_applicant_payload(
        payload,
        source_pdf="wrong.pdf",
        errors_dir=tmp_path,
    )
    assert not result.success
    assert result.error_message == "validation_error"
    assert (tmp_path / "wrong__invalid.json").exists()
