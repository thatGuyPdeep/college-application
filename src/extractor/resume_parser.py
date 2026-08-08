"""Multi-format resume parsing helpers (local, no cloud APIs)."""

from __future__ import annotations

import re

from src.models import (
    EducationQualification,
    Experience,
    TechnicalQualification,
)

# Shared section boundaries across common resume layouts
EDU_START = [
    r"academic\s*details?",
    r"academic\s*(?:profile|qualification|qualifications|background)",
    r"educational?\s*(?:qualification|qualifications|details?|background)",
    r"education(?:al)?\s*(?:details?|qualification|qualifications)?",
    r"qualification(?:s)?\s*(?:details?)?",
    r"scholastic\s*(?:record|details?)",
]

EDU_END = [
    r"achievements?",
    r"co-?curricular",
    r"extra-?curricular",
    r"skills?",
    r"technical\s*(?:skills?|qualification|qualifications)",
    r"professional\s*(?:skills?|qualification|qualifications|experience)",
    r"work\s*experience",
    r"employment(?:\s*history)?",
    r"experience",
    r"projects?",
    r"publications?",
    r"certifications?",
    r"declaration",
    r"hobbies",
    r"interests?",
    r"personal\s*(?:details?|information|profile)",
    r"languages?",
]

EXP_START = [
    r"work\s*experience",
    r"professional\s*experience",
    r"employment(?:\s*history)?",
    r"experience\s*details?",
    r"(?<![a-z])experience(?!\s*details)",
]

EXP_END = [
    r"education",
    r"academic",
    r"skills?",
    r"projects?",
    r"achievements?",
    r"certifications?",
    r"declaration",
    r"publications?",
    r"co-?curricular",
]

TECH_EXTRA_START = [
    r"achievements?",
    r"awards?",
    r"honou?rs?",
    r"co-?curricular\s*activities?",
    r"extra-?curricular\s*activities?",
    r"projects?",
    r"publications?",
    r"certifications?",
    r"technical\s*skills?",
    r"skills?",
]

_GRADE_TOKEN = re.compile(
    r"(?i)^(?:"
    r"10th|12th|ssc|hsc|sslc|puc|matric|xii|ix|xi|"
    r"high\s*school|higher\s*secondr?y|"
    r"dca|pgdca|cca|"
    r"bachelor\s*of\s*commerce|master\s*of\s*commerce|"
    r"bachelor\s*of\s*arts|master\s*of\s*arts|"
    r"bachelor\s*of\s*science|master\s*of\s*science|"
    r"post\s*graduate\s*diploma|"
    r"ba|b\.?\s*a\.?|b\.?\s*sc\.?|b\.?\s*com\.?|b\.?\s*tech\.?|b\.?\s*e\.?|b\.?\s*ed\.?|"
    r"ma\b|m\.?\s*a\.?|m\.?\s*sc\.?|m\.?\s*com\.?|m\.?\s*tech\.?|m\.?\s*e\.?|m\.?\s*ed\.?|"
    r"mba|mca|ll\.?\s*b\.?|"
    r"diploma|phd|ph\.?\s*d\.?|cgtet|ctet|d\.?\s*el\.?\s*ed\.?"
    r")(?:\b|[(\s./])"
)
_YEAR_TOKEN = re.compile(r"^(?:19|20)\d{2}$")
_SCORE_TOKEN = re.compile(
    r"(?i)^(?:\d{1,3}(?:\.\d+)?\s*%|\d+(?:\.\d+)?\s*cgpa|first\s*class|distinction)"
)
_HEADER_SKIP = re.compile(
    r"(?i)^("
    r"grade|class|degree|course|examination|"
    r"institution|university|board|school|college|"
    r"year|duration|passing\s*year|"
    r"score(?:\s*&\s*remarks)?|percentage|marks|result|cgpa|"
    r"academic\s*details?|education(?:al)?\s*(?:details?|qualification)?"
    r")\s*:?\s*$"
)


def clean_value(value: str | None) -> str | None:
    if value is None:
        return None
    cleaned = value.strip(" \t:-–—|•\u2022\uf0b7")
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    if not cleaned or cleaned.lower() in {"n/a", "na", "nil", "-", "--", "none"}:
        return None
    return cleaned


def strip_bullet(line: str) -> str:
    return re.sub(r"^[\u2022\u25cf\uf0b7•\-\*]+\s*", "", line).strip()


def slice_section(
    text: str,
    *,
    start_labels: list[str],
    end_labels: list[str],
) -> str | None:
    start_pat = "|".join(start_labels)
    end_pat = "|".join(end_labels)
    match = re.search(
        rf"(?is)(?:^|\n)\s*(?:{start_pat})\s*[:\-]?\s*\n?(?P<body>.*?)"
        rf"(?=(?:\n\s*(?:{end_pat})\b)|\Z)",
        text,
    )
    if not match:
        return None
    body = match.group("body").strip()
    return body or None


def is_resume_like(text: str) -> bool:
    cues = re.search(
        r"(?i)"
        r"academic\s*details?|career\s*objective|objective|"
        r"co-?curricular|curriculum\s*vitae|\bcv\b|\bresume\b|"
        r"educational?\s*(?:qualification|details)|"
        r"work\s*experience|professional\s*summary|"
        r"skills?\s*:|achievements?",
        text,
    )
    has_contact = bool(
        re.search(r"(?i)mobile|phone|e-?mail|mail\s*:", text)
        or re.search(r"[\w.+-]+@[\w.-]+\.\w+", text)
    )
    has_person_header = bool(
        re.match(
            r"(?m)^[A-Z][A-Za-z .'-]{1,40}$",
            text.lstrip().splitlines()[0] if text.strip() else "",
        )
    )
    return bool(cues or (has_contact and has_person_header))


def extract_resume_name(text: str) -> str | None:
    """Name from header: first person-like line, or line above email/phone."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    section_words = (
        r"objective|academic|education|experience|skill|achievement|"
        r"declaration|profile|summary|project|certification|random|"
        r"application|resume|curriculum"
    )
    for candidate in lines[:8]:
        if re.search(r"[:@]|village|mobile|phone|mail|pin\b|email", candidate, re.I):
            continue
        if re.match(rf"(?i)^(?:{section_words})\b", candidate):
            break
        if candidate.startswith("(") and candidate.endswith(")"):
            continue
        words = candidate.split()
        # Person names are short Title Case tokens (allow initials like R.)
        if not (1 <= len(words) <= 6):
            continue
        if not all(
            re.match(r"^[A-Z][A-Za-z'.-]*\.?$", w) or re.match(r"^[A-Z]\.$", w)
            for w in words
        ):
            continue
        # Reject sentence-like phrases
        if any(
            w.lower() in {"with", "from", "and", "the", "for", "this", "that", "text", "no"}
            for w in words
        ):
            continue
        return clean_value(candidate)

    email_match = re.search(r"(?im)^(.*)\n(?:.*\n){0,2}.*[\w.+-]+@[\w.-]+", text)
    if email_match:
        maybe = email_match.group(1).strip()
        words = maybe.split()
        if (
            maybe
            and 1 <= len(words) <= 6
            and all(re.match(r"^[A-Z][A-Za-z'.-]*\.?$", w) for w in words)
        ):
            return clean_value(maybe)
    return None


def extract_resume_address(text: str) -> str | None:
    """Address from header block above contact lines."""
    upper = text.upper()
    cut_at = len(text)
    for marker in (
        "CAREER OBJECTIVE",
        "OBJECTIVE",
        "ACADEMIC DETAILS",
        "EDUCATION",
        "PROFESSIONAL SUMMARY",
        "SUMMARY",
        "EXPERIENCE",
    ):
        idx = upper.find(marker)
        if idx != -1:
            cut_at = min(cut_at, idx)
    header = text[:cut_at] if cut_at < len(text) else text[:800]

    lines: list[str] = []
    for raw in header.splitlines():
        line = raw.strip()
        if not line:
            continue
        if re.match(r"(?i)^(mail|e-?mail|mobile|phone|tel|contact)\b", line):
            break
        if re.search(
            r"(?i)village|block|district|pin\b|state|road|nagar|colony|"
            r"apartments?|sector|,|\d{6}",
            line,
        ) or (lines and not re.match(r"^[A-Za-z][A-Za-z .'-]+$", line)):
            if (
                not lines
                and re.match(r"^[A-Za-z][A-Za-z .'-]+$", line)
                and len(line.split()) <= 6
            ):
                continue
            lines.append(line)
    if lines:
        return clean_value("\n".join(lines[:5]))

    match = re.search(
        r"(?im)^(?:village|address|location)\s*[:\-]?\s*.+$",
        header,
    )
    return clean_value(match.group(0)) if match else None


def _split_glued_degree(class_name: str, board: str | None) -> tuple[str | None, str | None]:
    glued = re.match(
        r"(?i)^(MA\([^)]+\)|M\.?\s*A\.?(?:\([^)]+\))?|BA|B\.?\s*A\.?|"
        r"B\.?\s*Sc\.?|B\.?\s*Com\.?|B\.?\s*Tech\.?|B\.?\s*E\.?|"
        r"M\.?\s*Sc\.?|M\.?\s*Tech\.?|MBA|MCA|DCA|PGDCA|Diploma|Ph\.?\s*D\.?)"
        r"\s+(.+)$",
        class_name,
    )
    if not glued:
        return clean_value(class_name), board
    degree = clean_value(glued.group(1))
    extra = clean_value(glued.group(2))
    board = clean_value(f"{extra} {board}") if board else extra
    return degree, board


def parse_line_broken_academic_table(text: str) -> list[EducationQualification]:
    """Grade / Institution / Year / Score on separate lines (common PDF table dump)."""
    section = slice_section(text, start_labels=EDU_START, end_labels=EDU_END)
    if not section:
        return []
    if re.search(r"(?im)^(10th|12th|BA|B\.?\s*Sc|MA|DCA).+\|.+\|", section):
        return []

    lines = [strip_bullet(ln) for ln in section.splitlines() if ln.strip()]
    lines = [ln for ln in lines if ln and not _HEADER_SKIP.match(ln)]

    records: list[EducationQualification] = []
    i = 0
    while i < len(lines):
        line = lines[i]
        if not (_GRADE_TOKEN.match(line) or re.match(r"(?i)^ma\(", line)):
            i += 1
            continue

        grade_parts = [line]
        i += 1
        if i < len(lines) and re.match(r"(?i)^standard$", lines[i]):
            grade_parts.append(lines[i])
            i += 1

        institution_parts: list[str] = []
        year: str | None = None
        score: str | None = None

        while i < len(lines):
            cur = lines[i]
            if _YEAR_TOKEN.match(cur) and i + 1 < len(lines) and _SCORE_TOKEN.match(
                lines[i + 1]
            ):
                year = cur
                score = lines[i + 1]
                i += 2
                break
            # Year and score on one line: "2020  86%"
            combo = re.match(
                r"^(?P<year>(?:19|20)\d{2})\s+(?P<score>.+)$",
                cur,
            )
            if combo and _SCORE_TOKEN.match(combo.group("score").strip()):
                year = combo.group("year")
                score = combo.group("score").strip()
                i += 1
                break
            if _GRADE_TOKEN.match(cur) or re.match(r"(?i)^ma\(", cur):
                break
            institution_parts.append(cur)
            i += 1

        class_name = clean_value(" ".join(grade_parts))
        board = clean_value(" ".join(institution_parts)) if institution_parts else None
        if class_name:
            class_name, board = _split_glued_degree(class_name, board)

        if year and score:
            records.append(
                EducationQualification(
                    class_name=class_name,
                    board_or_university=board,
                    percentage=clean_value(score),
                )
            )
    return records


def parse_inline_education_rows(text: str) -> list[EducationQualification]:
    """
    Single-line / condensed education rows, e.g.:
    - 10th | CBSE | 2018 | 86%
    - B.Tech (CSE), ABC University, 2021, 8.2 CGPA
    - BA from XYZ College (2023) - 73%
    """
    section = slice_section(text, start_labels=EDU_START, end_labels=EDU_END) or text
    records: list[EducationQualification] = []

    pipe_re = re.compile(
        r"(?im)^(?P<klass>(?:SSC|HSC|SSLC|PUC|10th|12th|X{1,2}I{0,2}|"
        r"DCA|PGDCA|BA|B\.?\s*A\.?|B\.?\s*Sc\.?|B\.?\s*Com\.?|B\.?\s*Tech\.?|"
        r"MA(?:\([^)]+\))?|M\.?\s*A\.?|M\.?\s*Sc\.?|M\.?\s*Tech\.?|"
        r"MBA|MCA|Diploma|Ph\.?\s*D\.?)[^\n|]{0,50}?)"
        r"\s*\|\s*(?P<board>[^\n|]+?)"
        r"(?:\s*\|\s*(?P<year>(?:19|20)\d{2}))?"
        r"\s*\|\s*(?P<pct>\d{1,3}(?:\.\d+)?\s*%?|\d+(?:\.\d+)?\s*CGPA|"
        r"[^\n|]{2,40})"
    )
    for match in pipe_re.finditer(section):
        pct = clean_value(match.group("pct"))
        year = match.group("year")
        if year and pct and not re.search(r"\d", pct):
            pct = f"{pct} ({year})"
        # Ignore year-only captured as pct when 4-pipe rows use year column
        if pct and re.fullmatch(r"(?:19|20)\d{2}", pct):
            continue
        records.append(
            EducationQualification(
                class_name=clean_value(match.group("klass")),
                board_or_university=clean_value(match.group("board")),
                percentage=pct,
            )
        )

    free_re = re.compile(
        r"(?im)(?P<klass>10th(?:\s*standard)?|12th(?:\s*standard)?|"
        r"SSC|HSC|DCA|PGDCA|"
        r"B\.?\s*Tech\.?(?:\s*\([^)]+\))?|B\.?\s*E\.?(?:\s*\([^)]+\))?|"
        r"B\.?\s*Sc\.?(?:\s*\([^)]+\))?|B\.?\s*Com\.?|B\.?\s*A\.?\b|BA\b|"
        r"M\.?\s*Tech\.?|M\.?\s*Sc\.?|M\.?\s*A\.?(?:\s*\([^)]+\))?|"
        r"MA(?:\([^)]+\))?|MBA|MCA|Diploma|Ph\.?\s*D\.?)"
        r"(?:[^\n]{0,40}?)?"
        r"(?:\s+from\s+|\s*,\s*|\s+-\s*|\s+–\s*)(?P<board>[A-Za-z][^,\n]{2,60}?)"
        r"(?:\s*,\s*(?P<year>(?:19|20)\d{2}))?"
        r"(?:\s*,\s*(?P<pct>\d{1,3}(?:\.\d+)?\s*%|\d+(?:\.\d+)?\s*CGPA))?",
    )
    seen = {
        ((r.class_name or "").lower(), (r.board_or_university or "").lower())
        for r in records
    }
    for match in free_re.finditer(section):
        klass = clean_value(match.group("klass"))
        board = clean_value(match.group("board"))
        key = ((klass or "").lower(), (board or "").lower())
        if key in seen:
            continue
        records.append(
            EducationQualification(
                class_name=klass,
                board_or_university=board,
                percentage=clean_value(match.group("pct")),
            )
        )
        seen.add(key)
    return records


def parse_numbered_qualification_table(text: str) -> list[EducationQualification]:
    """
    Tables like:
      1  10th  CGBSERAIPUR  2014  45.00
      3  B.COM  Hemchand Yadav University, Durg  2019  56.83
      1. | 10th | BOARD | BOARD | YEAR | 41%
    """
    section = slice_section(
        text, start_labels=EDU_START + [r"qualification"], end_labels=EDU_END
    )
    body = section or text
    records: list[EducationQualification] = []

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
    if records:
        return records

    row_re = re.compile(
        r"(?im)^\s*(?:\d+\s+)?(?P<klass>10th|12th|B\.?\s*COM\.?|M\.?\s*COM\.?|"
        r"B\.?\s*ED\.?|PGDCA|P\.?\s*G\.?\s*D\.?\s*C\.?\s*A\.?|DCA|"
        r"Ph\.?\s*D\.?[^\n]{0,20}|CGTET|CTET|D\.?\s*El\.?\s*Ed\.?|"
        r"Bachelor\s+Of\s+\w+|Master\s+Of\s+\w+|Post\s+Graduate\s+Diploma[^\n]{0,40}|"
        r"Higher\s+Secondr?y[^\n]{0,40}|High\s+School[^\n]{0,40})"
        r"\s+(?P<board>[A-Za-z][^\n]{2,60}?)"
        r"\s+(?:(?P<year>(?:19|20)\d{2})\s+)?"
        r"(?P<pct>\d{1,3}(?:\.\d+)?)\s*%?"
    )
    for match in row_re.finditer(body):
        pct = clean_value(match.group("pct"))
        if pct and "%" not in pct:
            pct = f"{pct}%"
        records.append(
            EducationQualification(
                class_name=clean_value(match.group("klass")),
                board_or_university=clean_value(match.group("board")),
                percentage=pct,
            )
        )
    return records


def parse_education(text: str) -> list[EducationQualification]:
    """Try multiple education layouts; return the richest successful parse."""
    candidates = [
        parse_line_broken_academic_table(text),
        parse_inline_education_rows(text),
        parse_numbered_qualification_table(text),
    ]
    candidates.sort(key=len, reverse=True)
    return candidates[0] if candidates and candidates[0] else []


def parse_resume_experience(text: str) -> list[Experience]:
    section = slice_section(text, start_labels=EXP_START, end_labels=EXP_END)
    if not section:
        return []

    records: list[Experience] = []
    lines = [strip_bullet(ln) for ln in section.splitlines() if ln.strip()]
    lines = [
        ln
        for ln in lines
        if not re.match(r"(?i)^(organization|company|role|duration|s\.?\s*no)", ln)
    ]

    # Pattern: Org — Role (2020-2022) or Org | Role | Duration
    for line in lines:
        pipe = re.split(r"\s*\|\s*", line)
        if len(pipe) >= 2 and not re.match(r"(?i)^experience", pipe[0]):
            records.append(
                Experience(
                    organization=clean_value(pipe[0]),
                    role=clean_value(pipe[1]) if len(pipe) > 1 else None,
                    duration=clean_value(pipe[2]) if len(pipe) > 2 else None,
                    description=clean_value(pipe[3]) if len(pipe) > 3 else None,
                )
            )
            continue

        at_match = re.match(
            r"(?i)^(?P<role>.+?)\s+at\s+(?P<org>.+?)(?:\s*[\(,]\s*"
            r"(?P<duration>(?:19|20)\d{2}\s*[-–to]+\s*(?:(?:19|20)\d{2}|present|current))"
            r"\s*[\),]*)?$",
            line,
        )
        if at_match:
            records.append(
                Experience(
                    organization=clean_value(at_match.group("org")),
                    role=clean_value(at_match.group("role")),
                    duration=clean_value(at_match.group("duration")),
                )
            )
            continue

        dash = re.match(
            r"(?i)^(?P<org>[A-Za-z0-9][^–\-|]{1,50}?)\s*[-–—]\s*"
            r"(?P<role>[^(\n]{1,40}?)"
            r"(?:\s*\((?P<duration>[^)]+)\))?$",
            line,
        )
        if dash:
            records.append(
                Experience(
                    organization=clean_value(dash.group("org")),
                    role=clean_value(dash.group("role")),
                    duration=clean_value(dash.group("duration")),
                )
            )

    return records


def _bullet_block(section: str | None) -> list[str]:
    if not section:
        return []
    items: list[str] = []
    for ln in section.splitlines():
        line = strip_bullet(ln)
        if not line:
            continue
        if items and not re.match(
            r"(?i)^(international|national|net|jrf|award|certificate|project)",
            line,
        ):
            # Likely wrapped continuation
            if not line[0].isupper() or len(line) < 40:
                items[-1] = f"{items[-1]} {line}".strip()
                continue
        items.append(line)
    return items


def parse_resume_extras(text: str) -> list[TechnicalQualification]:
    """Achievements, projects, skills, certifications → technical_qualifications."""
    records: list[TechnicalQualification] = []

    achievements = slice_section(
        text,
        start_labels=[r"achievements?", r"awards?", r"honou?rs?"],
        end_labels=[
            r"co-?curricular",
            r"extra-?curricular",
            r"skills?",
            r"experience",
            r"education",
            r"projects?",
            r"declaration",
        ],
    )
    items = _bullet_block(achievements)
    if items:
        records.append(
            TechnicalQualification(
                qualification_type="Achievements",
                publications=clean_value("; ".join(items)),
            )
        )

    cocurricular = slice_section(
        text,
        start_labels=[r"co-?curricular\s*activities?", r"extra-?curricular\s*activities?"],
        end_labels=[r"skills?", r"experience", r"declaration", r"achievements?", r"education"],
    )
    items = _bullet_block(cocurricular)
    if items:
        records.append(
            TechnicalQualification(
                qualification_type="Co-curricular",
                projects=clean_value(
                    next((i for i in items if "research" in i.lower()), None)
                ),
                publications=clean_value(
                    "; ".join(
                        i
                        for i in items
                        if re.search(r"(?i)conference|paper|presented", i)
                    )
                ),
            )
        )

    projects = slice_section(
        text,
        start_labels=[r"projects?"],
        end_labels=[
            r"skills?",
            r"experience",
            r"education",
            r"achievements?",
            r"declaration",
            r"certifications?",
        ],
    )
    items = _bullet_block(projects)
    if items:
        records.append(
            TechnicalQualification(
                qualification_type="Projects",
                projects=clean_value("; ".join(items)),
            )
        )

    skills = slice_section(
        text,
        start_labels=[r"technical\s*skills?", r"skills?", r"key\s*skills?"],
        end_labels=[
            r"experience",
            r"education",
            r"achievements?",
            r"declaration",
            r"projects?",
            r"languages?",
            r"hobbies",
        ],
    )
    if skills:
        skill_text = clean_value(
            "; ".join(strip_bullet(ln) for ln in skills.splitlines() if ln.strip())
        )
        # Also accept comma-separated single line
        if not skill_text:
            skill_text = clean_value(skills)
        if skill_text:
            records.append(
                TechnicalQualification(
                    qualification_type="Skills",
                    projects=skill_text,
                )
            )

    certifications = slice_section(
        text,
        start_labels=[r"certifications?", r"certificates?"],
        end_labels=[
            r"skills?",
            r"experience",
            r"education",
            r"achievements?",
            r"declaration",
        ],
    )
    items = _bullet_block(certifications)
    if items:
        records.append(
            TechnicalQualification(
                qualification_type="Certifications",
                publications=clean_value("; ".join(items)),
            )
        )

    return records
