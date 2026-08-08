"""Parser for Ramakrishna Mission / college application-form PDFs."""

from __future__ import annotations

import re

from src.extractor.resume_parser import clean_value
from src.models import EducationQualification


def is_application_form(text: str) -> bool:
    return bool(
        re.search(
            r"(?i)application\s*form|post\s*applied\s*for|"
            r"general\s*information\s*and\s*academic|"
            r"academic\s*qualification\s*\(commencing|"
            r"name\s*\(in\s*english\s*block",
            text,
        )
    )


def extract_form_field(text: str, labels: list[str]) -> str | None:
    for label in labels:
        pattern = (
            rf"(?is)(?:^|\n)\s*(?:\d+\.?\s*)?(?:{label})\s*"
            rf"(?:\([^)]*\)\s*)?[:\-–]?\s*(?P<value>[^\n]+)"
        )
        match = re.search(pattern, text)
        if not match:
            continue
        value = clean_value(match.group("value"))
        if not value:
            continue
        # Skip placeholder / instruction fragments
        if re.search(
            r"(?i)block\s*letter|if\s*any|attach|yes/no|vh/hh|please\s*fill",
            value,
        ):
            continue
        if value in {":", "-", "–"}:
            continue
        return value
    return None


def extract_form_name(text: str) -> str | None:
    # Prefer explicit English block-letter name line
    match = re.search(
        r"(?is)Name\s*\(in\s*English\s*block\s*letter\)\s*:?\s*"
        r"(?P<name>[A-Za-z][A-Za-z .']{1,60})",
        text,
    )
    if match:
        return clean_value(match.group("name"))
    return extract_form_field(
        text,
        [
            r"name\s*\(in\s*english\s*block\s*letter\)",
            r"applicant'?s?\s*name",
            r"^name",
        ],
    )


def extract_form_address(text: str) -> str | None:
    match = re.search(
        r"(?is)\(a\)\s*Address\s*for\s*Correspondence\s*"
        r"(?P<addr>.+?)"
        r"(?=\(b\)\s*Permanent|\(c\)\s*Mobile|Contact\s*details|\d+\.\s*Email|\Z)",
        text,
    )
    if match:
        addr = re.sub(r"\s+", " ", match.group("addr")).strip(" :-")
        return clean_value(addr)
    match = re.search(
        r"(?is)Permanent\s*Address\s*:?\s*(?P<addr>.+?)"
        r"(?=\(c\)\s*Mobile|Mobile/Phone|Email|\d+\.\s)",
        text,
    )
    if match:
        return clean_value(re.sub(r"\s+", " ", match.group("addr")))
    return None


def extract_form_phone(text: str) -> str | None:
    match = re.search(
        r"(?i)(?:Mobile/Phone|Mobile|Phone)\s*:?-?\s*"
        r"(?P<phone>(?:\+?91[\s\-]?)?[6-9]\d{9})",
        text,
    )
    if match:
        return clean_value(match.group("phone"))
    match = re.search(r"(?<!\d)(?:\+?91[\s\-]?)?[6-9]\d{9}(?!\d)", text)
    return match.group(0) if match else None


def parse_form_education_table(text: str) -> list[EducationQualification]:
    """
    Parse academic tables like:
      10th  C.G.B.S.E  2013  332  600  55.33  Second
      B.Com  PT.R.S.U.  Commerce2019  908  1800  50.44
    """
    section = text
    start = re.search(
        r"(?i)academic\s*qualification|educational\s*qualification|"
        r"examination\s*/\s*degree",
        text,
    )
    if start:
        section = text[start.start() :]
    end = re.search(
        r"(?i)research\s*degree|teaching\s*experience|"
        r"technical\s*qualification|declaration|present\s*employment",
        section[200:],
    )
    if end:
        section = section[: 200 + end.start()]

    records: list[EducationQualification] = []
    # Collapsed rows: Degree ... %of marks
    row_re = re.compile(
        r"(?im)^\s*(?P<klass>10th|12th|SSC|HSC|"
        r"B\.?\s*Com\.?|M\.?\s*Com\.?|B\.?\s*Ed\.?|M\.?\s*Ed\.?|"
        r"B\.?\s*A\.?|M\.?\s*A\.?|B\.?\s*Sc\.?|M\.?\s*Sc\.?|"
        r"PGDCA|P\.?\s*G\.?\s*D\.?\s*C\.?\s*A\.?|DCA|"
        r"Ph\.?\s*D\.?|NET|SET|SLET|CGTET|CTET|D\.?\s*El\.?\s*Ed\.?)"
        r"\s+(?P<rest>.+)$"
    )
    for match in row_re.finditer(section):
        klass = clean_value(match.group("klass"))
        rest = match.group("rest").strip()
        # Prefer explicit percentage near end
        pct_match = re.search(
            r"(?P<pct>\d{1,3}(?:\.\d+)?)\s*(?:%|First|Second|Third|Pass|Division)?\s*$",
            rest,
            flags=re.I,
        )
        # Better: "% of marks" style — number like 55.33 before division word
        pct_match2 = re.search(
            r"(?<!\d)(?P<pct>\d{2,3}(?:\.\d{1,2})?)(?!\d)",
            rest,
        )
        percentage = None
        if pct_match2:
            # pick last percentage-like value in 40-100 range ideally
            candidates = [
                m.group("pct")
                for m in re.finditer(
                    r"(?<!\d)(?P<pct>\d{1,3}(?:\.\d{1,2})?)(?!\d)", rest
                )
            ]
            for cand in reversed(candidates):
                try:
                    val = float(cand)
                except ValueError:
                    continue
                if 20 <= val <= 100:
                    percentage = cand if "." in cand or val <= 100 else cand
                    if val <= 100:
                        percentage = f"{cand}%" if "%" not in cand else cand
                        break
        board = rest
        # Trim trailing marks/year noise for board field
        board = re.sub(
            r"\s+(?:19|20)\d{2}\b.*$",
            "",
            board,
        )
        board = re.sub(
            r"\s+\d{2,4}\s+\d{2,4}\s+\d{1,3}(?:\.\d+)?.*$",
            "",
            board,
        )
        board = re.sub(r"(?i)commerce\s*$", "", board).strip()
        board = clean_value(board) or None
        if klass:
            records.append(
                EducationQualification(
                    class_name=klass,
                    board_or_university=board,
                    percentage=percentage,
                )
            )

    # Pipe / docx tables: 1. | 10th | BOARD | BOARD | YEAR | 41%
    pipe_re = re.compile(
        r"(?im)^\s*\d+\.?\s*\|\s*(?P<klass>[^|]+?)\s*\|\s*(?P<board>[^|]+?)"
        r"(?:\s*\|\s*[^|]+?)?\s*\|\s*(?P<year>(?:19|20)\d{2})?\s*"
        r"\|\s*(?P<pct>\d{1,3}(?:\.\d+)?\s*%?)"
    )
    for match in pipe_re.finditer(text):
        records.append(
            EducationQualification(
                class_name=clean_value(match.group("klass")),
                board_or_university=clean_value(match.group("board")),
                percentage=clean_value(match.group("pct")),
            )
        )

    # Deduplicate by class name keeping first rich row
    deduped: list[EducationQualification] = []
    seen: set[str] = set()
    for rec in records:
        key = (rec.class_name or "").lower()
        if not key or key in seen:
            continue
        seen.add(key)
        deduped.append(rec)
    return deduped
