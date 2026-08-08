"""Ledger CSV matching the college applications Excel table layout."""

from __future__ import annotations

import csv
import logging
import re
from datetime import date, datetime
from pathlib import Path

from src.models import Applicant, Experience, TechnicalQualification

logger = logging.getLogger(__name__)

# Reference date for age column (folder: college_applications_25th_July)
DEFAULT_AGE_AS_OF = date(2025, 7, 1)


def _cell(value: str | None) -> str:
    if value is None:
        return ""
    return value.replace("\r\n", "\n").strip()


def _parse_dob(value: str | None) -> date | None:
    if not value:
        return None
    text = value.strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d", "%d/%m/%y"):
        try:
            return datetime.strptime(text[:10], fmt).date()
        except ValueError:
            continue
    match = re.search(r"(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})", text)
    if not match:
        return None
    day, month, year = (int(match.group(1)), int(match.group(2)), int(match.group(3)))
    if year < 100:
        year += 1900 if year > 30 else 2000
    try:
        return date(year, month, day)
    except ValueError:
        return None


def compute_age(dob_text: str | None, as_of: date = DEFAULT_AGE_AS_OF) -> str:
    dob = _parse_dob(dob_text)
    if dob is None:
        return ""
    years = as_of.year - dob.year - (
        (as_of.month, as_of.day) < (dob.month, dob.day)
    )
    return str(years) if years >= 0 else ""


def _format_experience(experiences: list[Experience]) -> str:
    parts: list[str] = []
    for exp in experiences:
        bits = [
            x
            for x in (exp.organization, exp.role, exp.duration, exp.description)
            if x
        ]
        if bits:
            parts.append(" — ".join(bits))
    return "; ".join(parts)


def _map_technical(
    tech: TechnicalQualification,
) -> tuple[str, str, str, str]:
    """Map to TYP / COMP / BOARD/UNIV / OTHER per ledger photo."""
    qtype = (tech.qualification_type or "").strip()
    board = _cell(tech.board_or_university)
    projects = _cell(tech.projects)
    publications = _cell(tech.publications)
    computer_like = bool(
        re.search(
            r"(?i)\b(pgdca|dca|cca|computer|mscit|tally|software|it\b)",
            qtype,
        )
    )
    meta_sections = {
        "achievements",
        "co-curricular",
        "skills",
        "projects",
        "certifications",
    }

    if qtype.lower() in meta_sections:
        other = "; ".join(x for x in (projects, publications) if x)
        return qtype, "", board, other

    if computer_like:
        return "NA", qtype, board, "; ".join(x for x in (projects, publications) if x)

    typ = qtype or "NA"
    comp = projects
    other = publications
    return typ, comp, board, other


def build_ledger_headers(
    max_education: int,
    max_technical: int,
    *,
    age_as_of: date = DEFAULT_AGE_AS_OF,
) -> list[str]:
    age_label = f"AGE ON {age_as_of.strftime('%d/%m/%Y')}"
    headers = [
        "SL NO",
        "NAME",
        "FATHERS NAME",
        "CASTE",
        "DATE OF BIRTH",
        age_label,
        "ADDRESS",
        "Phone/Mobile No.",
    ]
    for i in range(1, max_education + 1):
        prefix = f"Edu {i}" if max_education > 1 else "Edu"
        headers.extend(
            [
                f"{prefix} CLASS",
                f"{prefix} BOARD/UNIV",
                f"{prefix} %",
                f"{prefix} Gr %",
            ]
        )
    for j in range(1, max_technical + 1):
        prefix = f"Tech {j}" if max_technical > 1 else "Tech"
        headers.extend(
            [
                f"{prefix} TYP",
                f"{prefix} COMP",
                f"{prefix} BOARD/UNIV",
                f"{prefix} OTHER",
            ]
        )
    headers.append("EXPERIENCE")
    headers.append("SOURCE FILE")
    return headers


def applicant_to_ledger_row(
    applicant: Applicant,
    *,
    serial: int,
    max_education: int,
    max_technical: int,
    age_as_of: date = DEFAULT_AGE_AS_OF,
) -> list[str]:
    row = [
        str(serial),
        _cell(applicant.applicant_name),
        _cell(applicant.fathers_name),
        _cell(applicant.caste),
        _cell(applicant.date_of_birth),
        compute_age(applicant.date_of_birth, age_as_of),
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
                    "",  # Gr % — not usually present on resumes
                ]
            )
        else:
            row.extend(["", "", "", ""])

    for j in range(max_technical):
        if j < len(applicant.technical_qualifications):
            typ, comp, board, other = _map_technical(
                applicant.technical_qualifications[j]
            )
            row.extend([typ, comp, board, other])
        else:
            row.extend(["", "", "", ""])

    row.append(_format_experience(applicant.experiences))
    row.append(_cell(applicant.source_pdf))
    return row


def export_ledger_csv(
    applicants: list[Applicant],
    output_path: Path,
    *,
    age_as_of: date = DEFAULT_AGE_AS_OF,
) -> Path:
    """Write applicants in the college ledger CSV layout (Excel-friendly)."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    max_education = max((len(a.education) for a in applicants), default=1)
    max_technical = max(
        (len(a.technical_qualifications) for a in applicants), default=1
    )
    max_education = max(max_education, 1)
    max_technical = max(max_technical, 1)

    headers = build_ledger_headers(
        max_education, max_technical, age_as_of=age_as_of
    )
    rows = [
        applicant_to_ledger_row(
            applicant,
            serial=index,
            max_education=max_education,
            max_technical=max_technical,
            age_as_of=age_as_of,
        )
        for index, applicant in enumerate(applicants, start=1)
    ]

    with output_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(headers)
        writer.writerows(rows)

    logger.info(
        "Wrote ledger CSV with %s row(s) to %s",
        len(applicants),
        output_path,
    )
    return output_path
