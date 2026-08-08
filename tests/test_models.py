"""Tests for Pydantic applicant models."""

from src.models import (
    Applicant,
    EducationQualification,
    Experience,
    TechnicalQualification,
)


def test_education_class_alias_roundtrip() -> None:
    edu = EducationQualification.model_validate(
        {
            "class": "10th",
            "board_or_university": "CBSE",
            "percentage": "85%",
        }
    )
    assert edu.class_name == "10th"
    dumped = edu.model_dump(by_alias=True)
    assert dumped["class"] == "10th"


def test_applicant_nulls_and_empty_lists() -> None:
    applicant = Applicant.model_validate(
        {
            "applicant_name": None,
            "fathers_name": None,
            "caste": None,
            "date_of_birth": None,
            "address": None,
            "phone_number": None,
            "education": [],
            "technical_qualifications": [],
            "experiences": [],
        }
    )
    assert applicant.education == []
    assert applicant.technical_qualifications == []
    assert applicant.experiences == []


def test_applicant_multiple_nested_records() -> None:
    applicant = Applicant.model_validate(
        {
            "applicant_name": "Ada Lovelace",
            "education": [
                {"class": "10th", "board_or_university": "CBSE", "percentage": "90"},
                {"class": "12th", "board_or_university": "CBSE", "percentage": "92"},
            ],
            "technical_qualifications": [
                {
                    "qualification_type": "Diploma",
                    "board_or_university": "State Board",
                    "projects": "Compiler",
                    "publications": None,
                }
            ],
            "experiences": [
                {
                    "organization": "Analytical Engines",
                    "role": "Mathematician",
                    "duration": "1843",
                    "description": "Notes",
                }
            ],
        }
    )
    assert len(applicant.education) == 2
    assert applicant.education[0].class_name == "10th"
    assert applicant.technical_qualifications[0].qualification_type == "Diploma"
    assert isinstance(applicant.experiences[0], Experience)


def test_extra_keys_ignored() -> None:
    applicant = Applicant.model_validate(
        {"applicant_name": "Test", "unknown_field": "x"}
    )
    assert applicant.applicant_name == "Test"
    assert not hasattr(applicant, "unknown_field")


def test_model_dump_json() -> None:
    tech = TechnicalQualification(qualification_type="Cert")
    applicant = Applicant(applicant_name="A", technical_qualifications=[tech])
    payload = applicant.model_dump_json()
    assert "Cert" in payload
