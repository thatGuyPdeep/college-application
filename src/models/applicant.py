"""Pydantic domain models for applicant extraction."""

from __future__ import annotations

from pydantic import BaseModel, ConfigDict, Field


class EducationQualification(BaseModel):
    model_config = ConfigDict(extra="ignore", populate_by_name=True)

    class_name: str | None = Field(default=None, alias="class")
    board_or_university: str | None = None
    percentage: str | None = None


class TechnicalQualification(BaseModel):
    model_config = ConfigDict(extra="ignore")

    qualification_type: str | None = None
    board_or_university: str | None = None
    projects: str | None = None
    publications: str | None = None


class Experience(BaseModel):
    model_config = ConfigDict(extra="ignore")

    organization: str | None = None
    role: str | None = None
    duration: str | None = None
    description: str | None = None


class Applicant(BaseModel):
    model_config = ConfigDict(extra="ignore", populate_by_name=True)

    applicant_name: str | None = None
    fathers_name: str | None = None
    caste: str | None = None
    date_of_birth: str | None = None
    address: str | None = None
    phone_number: str | None = None
    education: list[EducationQualification] = Field(default_factory=list)
    technical_qualifications: list[TechnicalQualification] = Field(
        default_factory=list
    )
    experiences: list[Experience] = Field(default_factory=list)
    source_pdf: str | None = None
