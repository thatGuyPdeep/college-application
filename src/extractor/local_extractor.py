"""Local label/heuristic extraction — no cloud APIs.

Supports:
- College application forms (labeled fields)
- Resumes in varied layouts (tables, inline rows, bullets)
"""

from __future__ import annotations

import logging
import re
from typing import Any

from src.extractor import resume_parser as rp
from src.extractor.application_form import (
    extract_form_address,
    extract_form_field,
    extract_form_name,
    extract_form_phone,
    is_application_form,
    parse_form_education_table,
)
from src.models import (
    Applicant,
    EducationQualification,
    Experience,
    TechnicalQualification,
)

logger = logging.getLogger(__name__)

# Stop labels used to bound multi-line field values (application forms)
_STOP_LABELS = (
    r"applicant\s*name",
    r"name\s*of\s*(?:the\s*)?applicant",
    r"father'?s?\s*name",
    r"mother'?s?\s*name",
    r"caste",
    r"category",
    r"date\s*of\s*birth",
    r"\bdob\b",
    r"address",
    r"permanent\s*address",
    r"correspondence\s*address",
    r"(?:mobile|phone|contact)\s*(?:no|number|#)?",
    r"email",
    r"e-?mail",
    r"educational?\s*qualification",
    r"education(?:al)?\s*(?:details|qualification)?",
    r"academic\s*(?:details|qualification)",
    r"technical\s*qualification",
    r"professional\s*qualification",
    r"experience",
    r"work\s*experience",
    r"employment",
    r"declaration",
    r"signature",
    r"place\s*:",
    r"date\s*:",
)


def _normalize_text(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\u00a0", " ")
    text = text.replace("\u2013", "-").replace("\u2014", "-").replace("\u2019", "'")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def _clean_value(value: str | None) -> str | None:
    return rp.clean_value(value)


def _extract_labeled_field(
    text: str,
    label_patterns: list[str],
    *,
    multiline: bool = False,
    max_lines: int = 4,
) -> str | None:
    """Extract value after a label until the next known label or blank boundary."""
    stop = "|".join(_STOP_LABELS)
    for label in label_patterns:
        if multiline:
            pattern = (
                rf"(?is)(?:^|\n)\s*(?:{label})\s*[:\-]?\s*"
                rf"(?P<value>.+?)"
                rf"(?=(?:\n\s*(?:{stop})\b)|\Z)"
            )
        else:
            pattern = (
                rf"(?im)(?:^|\n)\s*(?:{label})\s*[:\-]?\s*"
                rf"(?P<value>[^\n]+)"
            )
        match = re.search(pattern, text)
        if not match:
            continue
        raw = match.group("value").strip()
        if multiline:
            lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
            kept: list[str] = []
            for line in lines[:max_lines]:
                if re.match(rf"(?i)^(?:{stop})\s*[:\-]?\s*$", line):
                    break
                if re.match(rf"(?i)^(?:{stop})\b", line):
                    break
                kept.append(line)
            raw = "\n".join(kept) if kept else raw
        else:
            raw = raw.split("  ")[0].strip()
        cleaned = _clean_value(raw)
        if cleaned:
            return cleaned
    return None


def _extract_phone(text: str) -> str | None:
    labeled = _extract_labeled_field(
        text,
        [
            r"(?:mobile|phone|contact)\s*(?:no\.?|number|#)?",
            r"(?:mob|ph)\s*(?:no\.?|number)?",
            r"tel(?:ephone)?",
            r"whatsapp\s*(?:no\.?|number)?",
        ],
    )
    if labeled:
        digits = re.sub(r"[^\d+]", "", labeled)
        if len(re.sub(r"\D", "", digits)) >= 10:
            return _clean_value(labeled)
    match = re.search(r"(?<!\d)(?:\+?91[\s\-]?)?[6-9]\d{9}(?!\d)", text)
    return match.group(0).strip() if match else None


def _extract_email(text: str) -> str | None:
    labeled = _extract_labeled_field(text, [r"e-?mail", r"mail"])
    if labeled:
        match = re.search(r"[\w.+-]+@[\w.-]+\.\w+", labeled)
        if match:
            return match.group(0)
    match = re.search(r"[\w.+-]+@[\w.-]+\.\w+", text)
    return match.group(0) if match else None


def _parse_form_education(text: str) -> list[EducationQualification]:
    section = rp.slice_section(
        text,
        start_labels=rp.EDU_START,
        end_labels=rp.EDU_END,
    )
    if not section:
        section = text

    records: list[EducationQualification] = []
    row_re = re.compile(
        r"(?im)^(?P<klass>(?:SSC|HSC|SSLC|PUC|10th|12th|X|XII|"
        r"Matric(?:ulation)?|Intermediate|"
        r"B\.?\s*A\.?|B\.?\s*Sc\.?|B\.?\s*Com\.?|B\.?\s*Tech\.?|"
        r"M\.?\s*A\.?|M\.?\s*Sc\.?|M\.?\s*Com\.?|M\.?\s*Tech\.?|"
        r"Diploma|Graduation|Post\s*Graduation|"
        r"Class\s*\d+|Std\.?\s*\d+)[^\n|]{0,40}?)"
        r"(?:\s*[|\t,]\s*|\s{2,})"
        r"(?P<board>[A-Za-z][^\n|]{1,60}?)"
        r"(?:\s*[|\t,]\s*|\s{2,})"
        r"(?P<pct>\d{1,3}(?:\.\d+)?\s*%?|\d(?:\.\d+)?\s*CGPA)",
    )
    for match in row_re.finditer(section):
        records.append(
            EducationQualification(
                class_name=_clean_value(match.group("klass")),
                board_or_university=_clean_value(match.group("board")),
                percentage=_clean_value(match.group("pct")),
            )
        )
    return records


def _parse_form_technical(text: str) -> list[TechnicalQualification]:
    section = rp.slice_section(
        text,
        start_labels=[
            r"technical\s*qualification",
            r"professional\s*qualification",
            r"computer\s*knowledge",
            r"certification",
        ],
        end_labels=[
            r"experience",
            r"work\s*experience",
            r"employment",
            r"declaration",
            r"educational?\s*qualification",
            r"skills?",
        ],
    )
    if not section:
        return []

    records: list[TechnicalQualification] = []
    for line in section.splitlines():
        line = line.strip()
        if not line or re.match(r"(?i)^(type|qualification|s\.?\s*no)", line):
            continue
        parts = re.split(r"\s*\|\s*|\t+|\s{2,}", line)
        parts = [p.strip() for p in parts if p.strip()]
        if len(parts) >= 2 and not re.match(r"(?i)^technical", parts[0]):
            records.append(
                TechnicalQualification(
                    qualification_type=_clean_value(parts[0]),
                    board_or_university=_clean_value(parts[1])
                    if len(parts) > 1
                    else None,
                    projects=_clean_value(parts[2]) if len(parts) > 2 else None,
                    publications=_clean_value(parts[3]) if len(parts) > 3 else None,
                )
            )
    return records


def _parse_form_experience(text: str) -> list[Experience]:
    section = rp.slice_section(
        text,
        start_labels=rp.EXP_START,
        end_labels=rp.EXP_END,
    )
    if not section:
        return []

    records: list[Experience] = []
    for line in section.splitlines():
        line = line.strip()
        if not line or re.match(
            r"(?i)^(organization|company|s\.?\s*no|experience)", line
        ):
            continue
        parts = re.split(r"\s*\|\s*|\t+|\s{2,}", line)
        parts = [p.strip() for p in parts if p.strip()]
        if len(parts) >= 2:
            records.append(
                Experience(
                    organization=_clean_value(parts[0]),
                    role=_clean_value(parts[1]) if len(parts) > 1 else None,
                    duration=_clean_value(parts[2]) if len(parts) > 2 else None,
                    description=_clean_value(parts[3]) if len(parts) > 3 else None,
                )
            )
    return records


def _best_education(text: str, *, form_like: bool = False) -> list[EducationQualification]:
    """Pick the richest education parse across form + resume layouts."""
    candidates = [
        rp.parse_education(text),
        _parse_form_education(text),
    ]
    if form_like:
        candidates.insert(0, parse_form_education_table(text))
    candidates.sort(key=len, reverse=True)
    return candidates[0] if candidates and candidates[0] else []


def _looks_like_junk_name(name: str | None) -> bool:
    if not name:
        return True
    if re.search(
        r"(?i)block\s*letter|english|application|resume|curriculum|"
        r"objective|qualification|father|mother|address|random",
        name,
    ):
        return True
    if name.startswith("(") or len(name.split()) > 8:
        return True
    return False


def extract_applicant_locally(text: str) -> Applicant:
    """
    Extract an Applicant from PDF plain text.

    Works for application forms and varied resume formats. Missing fields
    remain None / empty lists — values are never invented.
    """
    normalized = _normalize_text(text)
    resume_like = rp.is_resume_like(normalized)
    form_like = is_application_form(normalized)

    name = None
    fathers_name = None
    caste = None
    dob = None
    address = None
    phone = None

    if form_like:
        name = extract_form_name(normalized)
        fathers_name = extract_form_field(
            normalized,
            [
                r"father'?s?\s*/\s*husband'?s?\s*name",
                r"father'?s?\s*name",
            ],
        )
        caste = extract_form_field(
            normalized,
            [r"category", r"caste"],
        )
        dob = extract_form_field(
            normalized,
            [r"date\s*of\s*birth", r"\bdob\b"],
        )
        address = extract_form_address(normalized)
        phone = extract_form_phone(normalized)

    if not name:
        name = _extract_labeled_field(
            normalized,
            [
                r"name\s*of\s*(?:the\s*)?applicant",
                r"applicant'?s?\s*full\s*name",
                r"applicant'?s?\s*name",
                r"full\s*name",
                r"^name",
            ],
        )
    if _looks_like_junk_name(name):
        name = rp.extract_resume_name(normalized)

    if not fathers_name:
        fathers_name = _extract_labeled_field(
            normalized,
            [
                r"father'?s?\s*(?:\/\s*husband'?s?\s*)?name",
                r"name\s*of\s*(?:the\s*)?father",
                r"father\s*name",
            ],
        )
    if not caste:
        caste = _extract_labeled_field(
            normalized,
            [r"caste", r"category(?:\s*/\s*caste)?", r"social\s*category"],
        )
    if not dob:
        dob = _extract_labeled_field(
            normalized,
            [r"date\s*of\s*birth", r"\bdob\b", r"birth\s*date"],
        )
    if not address:
        address = _extract_labeled_field(
            normalized,
            [
                r"permanent\s*address",
                r"correspondence\s*address",
                r"residential\s*address",
                r"address",
            ],
            multiline=True,
            max_lines=5,
        )
    if not address:
        address = rp.extract_resume_address(normalized)
    if not phone:
        phone = _extract_phone(normalized)

    education = _best_education(normalized, form_like=form_like)

    technical = _parse_form_technical(normalized)
    if resume_like or form_like or not technical:
        technical = technical + rp.parse_resume_extras(normalized)

    # Pull PGDCA/DCA rows from education into technical COMP-style entries too
    for edu in education:
        klass = (edu.class_name or "")
        if re.search(r"(?i)pgdca|dca|cca", klass):
            technical.append(
                TechnicalQualification(
                    qualification_type=klass,
                    board_or_university=edu.board_or_university,
                    projects=None,
                    publications=edu.percentage,
                )
            )

    experiences = _parse_form_experience(normalized)
    if not experiences:
        experiences = rp.parse_resume_experience(normalized)

    applicant = Applicant(
        applicant_name=name if not _looks_like_junk_name(name) else None,
        fathers_name=fathers_name,
        caste=caste,
        date_of_birth=dob,
        address=address,
        phone_number=phone,
        education=education,
        technical_qualifications=technical,
        experiences=experiences,
    )

    email = _extract_email(normalized)
    if email and applicant.address and email not in applicant.address:
        applicant.address = f"{applicant.address}\nEmail: {email}"
    elif email and not applicant.address:
        applicant.address = f"Email: {email}"

    logger.info(
        "Local extraction: name=%r edu=%s tech=%s exp=%s form=%s resume=%s",
        applicant.applicant_name,
        len(applicant.education),
        len(applicant.technical_qualifications),
        len(applicant.experiences),
        form_like,
        resume_like,
    )
    return applicant


def applicant_to_payload(applicant: Applicant) -> dict[str, Any]:
    """Serialize for validator/quarantine paths that expect JSON-shaped dicts."""
    return applicant.model_dump(by_alias=True, exclude={"source_pdf"})
