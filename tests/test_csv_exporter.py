"""Tests for CSV export column expansion."""

from pathlib import Path

from src.exporters.csv_exporter import (
    BASE_HEADERS,
    build_headers,
    export_applicants_csv,
)
from src.models import Applicant, EducationQualification, TechnicalQualification


def test_build_headers_dynamic() -> None:
    headers = build_headers(2, 1, 0)
    assert headers[: len(BASE_HEADERS)] == BASE_HEADERS
    assert "Education 2 Percentage" in headers
    assert "Technical Qualification 1 Type" in headers
    assert "Experience 1 Organization" not in headers


def test_export_expands_to_batch_max(tmp_path: Path) -> None:
    a1 = Applicant(
        applicant_name="One",
        source_pdf="one.pdf",
        education=[
            EducationQualification(
                class_name="10th",
                board_or_university="CBSE",
                percentage="80",
            ),
            EducationQualification(
                class_name="12th",
                board_or_university="CBSE",
                percentage="85",
            ),
        ],
    )
    a2 = Applicant(
        applicant_name="Two",
        source_pdf="two.pdf",
        education=[
            EducationQualification(
                class_name="BA",
                board_or_university="State",
                percentage="70",
            )
        ],
        technical_qualifications=[
            TechnicalQualification(
                qualification_type="Diploma",
                board_or_university="Poly",
                projects="IoT; Web",
                publications=None,
            )
        ],
    )
    out = tmp_path / "applicants.csv"
    export_applicants_csv([a1, a2], out)
    text = out.read_text(encoding="utf-8-sig")
    assert "Education 2 Class" in text
    assert "Technical Qualification 1 Projects" in text
    assert "One" in text
    assert "Two" in text
    # a2 has only one education — second education cells empty but columns exist
    lines = text.strip().splitlines()
    assert len(lines) == 3  # header + 2 rows


def test_export_empty_applicants_header_only(tmp_path: Path) -> None:
    out = tmp_path / "empty.csv"
    export_applicants_csv([], out)
    text = out.read_text(encoding="utf-8-sig")
    assert "Applicant Name" in text
    assert len(text.strip().splitlines()) == 1


def test_unicode_preserved(tmp_path: Path) -> None:
    applicant = Applicant(
        applicant_name="राज",
        address="मुंबई",
        source_pdf="unicode.pdf",
    )
    out = tmp_path / "u.csv"
    export_applicants_csv([applicant], out)
    text = out.read_text(encoding="utf-8-sig")
    assert "राज" in text
    assert "मुंबई" in text
