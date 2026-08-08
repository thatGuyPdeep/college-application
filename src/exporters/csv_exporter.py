"""Excel-friendly CSV export with numbered nested columns."""

from __future__ import annotations

import csv
import logging
from pathlib import Path

from src.models import Applicant

logger = logging.getLogger(__name__)

BASE_HEADERS = [
    "Source PDF",
    "Applicant Name",
    "Father's Name",
    "Caste",
    "Date of Birth",
    "Address",
    "Phone Number",
]


def _cell(value: str | None) -> str:
    return "" if value is None else value


def build_headers(
    max_education: int,
    max_technical: int,
    max_experience: int,
) -> list[str]:
    headers = list(BASE_HEADERS)
    for i in range(1, max_education + 1):
        headers.extend(
            [
                f"Education {i} Class",
                f"Education {i} Board",
                f"Education {i} Percentage",
            ]
        )
    for j in range(1, max_technical + 1):
        headers.extend(
            [
                f"Technical Qualification {j} Type",
                f"Technical Qualification {j} Board",
                f"Technical Qualification {j} Projects",
                f"Technical Qualification {j} Publications",
            ]
        )
    for k in range(1, max_experience + 1):
        headers.extend(
            [
                f"Experience {k} Organization",
                f"Experience {k} Role",
                f"Experience {k} Duration",
                f"Experience {k} Description",
            ]
        )
    return headers


def applicant_to_row(
    applicant: Applicant,
    *,
    max_education: int,
    max_technical: int,
    max_experience: int,
) -> list[str]:
    row = [
        _cell(applicant.source_pdf),
        _cell(applicant.applicant_name),
        _cell(applicant.fathers_name),
        _cell(applicant.caste),
        _cell(applicant.date_of_birth),
        _cell(applicant.address),
        _cell(applicant.phone_number),
    ]

    for i in range(max_education):
        if i < len(applicant.education):
            edu = applicant.education[i]
            row.extend(
                [
                    _cell(edu.class_name),
                    _cell(edu.board_or_university),
                    _cell(edu.percentage),
                ]
            )
        else:
            row.extend(["", "", ""])

    for j in range(max_technical):
        if j < len(applicant.technical_qualifications):
            tech = applicant.technical_qualifications[j]
            row.extend(
                [
                    _cell(tech.qualification_type),
                    _cell(tech.board_or_university),
                    _cell(tech.projects),
                    _cell(tech.publications),
                ]
            )
        else:
            row.extend(["", "", "", ""])

    for k in range(max_experience):
        if k < len(applicant.experiences):
            exp = applicant.experiences[k]
            row.extend(
                [
                    _cell(exp.organization),
                    _cell(exp.role),
                    _cell(exp.duration),
                    _cell(exp.description),
                ]
            )
        else:
            row.extend(["", "", "", ""])

    return row


def export_applicants_csv(
    applicants: list[Applicant],
    output_path: Path,
) -> Path:
    """Write applicants to an Excel-friendly CSV file."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    max_education = max((len(a.education) for a in applicants), default=0)
    max_technical = max(
        (len(a.technical_qualifications) for a in applicants), default=0
    )
    max_experience = max((len(a.experiences) for a in applicants), default=0)

    headers = build_headers(max_education, max_technical, max_experience)
    rows = [
        applicant_to_row(
            a,
            max_education=max_education,
            max_technical=max_technical,
            max_experience=max_experience,
        )
        for a in applicants
    ]

    with output_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(headers)
        writer.writerows(rows)

    logger.info(
        "Wrote %s applicant row(s) to %s (edu=%s tech=%s exp=%s)",
        len(applicants),
        output_path,
        max_education,
        max_technical,
        max_experience,
    )
    return output_path
