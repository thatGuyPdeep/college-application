"""Build Computer Science (+ Physics / Mathematics) faculty shortlist Excel."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from scripts.process_folder import (
    detect_subjects_from_filenames,
    discover_files,
    extract_group_text,
    group_files,
)
from src.exporters.ledger_csv import export_ledger_csv
from src.extractor.local_extractor import extract_applicant_locally
from src.models import Applicant

AGE_AS_OF = date(2026, 7, 31)
MASTER_MIN_PCT = 55.0

FOLDER_PRIMARY = Path(r"D:\college_applications_25th_July\Computer Science Faculty")
FOLDER_EXTRA = Path(
    r"D:\college_applications_25th_July\College Employee Selection\Computer Science Faculty"
)
FOLDERS = [FOLDER_PRIMARY, FOLDER_EXTRA]
OUTPUT = FOLDER_PRIMARY / "Computer_Science_Faculty_Shortlist.xlsx"
OUTPUT_EXTRA = FOLDER_EXTRA / "Computer_Science_Faculty_Shortlist.xlsx"
OUTPUT_COPY = Path(
    r"D:\Projects\college_applicants\data\output\Computer_Science_Faculty_Shortlist.xlsx"
)
LEDGER_CSV = FOLDER_PRIMARY / "computer_science_faculty_ledger.csv"
LEDGER_EXTRA = FOLDER_EXTRA / "computer_science_faculty_ledger.csv"
LEDGER_COPY = Path(
    r"D:\Projects\college_applicants\data\output\computer_science_faculty_ledger.csv"
)

GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
GREEN_FONT = Font(name="Calibri", size=11, color="006100")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
RED_FONT = Font(name="Calibri", size=11, color="9C0006")
AMBER_FILL = PatternFill("solid", fgColor="FFEB9C")
AMBER_FONT = Font(name="Calibri", size=11, color="9C5700")
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color="1F4E79")
SUBTITLE_FONT = Font(name="Calibri", size=11, color="595959")
SECTION_FONT = Font(name="Calibri", size=12, bold=True, color="1F4E79")
NORMAL = Font(name="Calibri", size=11)
BOLD = Font(name="Calibri", size=11, bold=True)
THIN = Border(
    left=Side(style="thin", color="B0B0B0"),
    right=Side(style="thin", color="B0B0B0"),
    top=Side(style="thin", color="B0B0B0"),
    bottom=Side(style="thin", color="B0B0B0"),
)
WRAP = Alignment(wrap_text=True, vertical="center")

# Master's patterns for CS / Physics / Maths posts
MASTER_PATTERNS = [
    r"M\.?\s*C\.?\s*A\.?",
    r"Master\s+of\s+Computer\s+Applications?",
    r"M\.?\s*Tech\.?",
    r"M\.?\s*E\.?(?:\s|$|\.)",
    r"Master\s+of\s+(?:Technology|Engineering)",
    r"M\.?\s*Sc\.?\s*(?:\([^)]+\))?",
    r"Master\s+of\s+Science",
    r"M\.?\s*A\.?(?:\s*\([^)]+\))?",
    r"Master\s+of\s+Arts",
    r"M\.?\s*Phil\.?",
]

MASTER_DEGREE_RE = (
    r"(?i)m\.?\s*c\.?\s*a\.?|master\s+of\s+computer\s+applications?|"
    r"m\.?\s*tech|m\.?\s*e\.?(?:\s|$|\.)|master\s+of\s+(?:technology|engineering)|"
    r"m\.?\s*sc|master\s+of\s+science|"
    r"m\.?\s*a\.?|master\s+of\s+arts|m\.?\s*phil"
)

CS_SUBJECTS = [
    "Computer Science",
    "Physics",
    "Mathematics",
    "Chemistry",
    "Lab Attendant",
    "Librarian",
    "Not specified",
]


@dataclass
class EligibilityResult:
    name: str
    applied_subject: str
    phone: str
    fathers_name: str
    caste: str
    dob: str
    age: str
    address: str
    masters_degree: str
    masters_pct: str
    masters_ok: bool | None
    net_set: str
    phd: str
    net_or_phd_ok: bool | None
    age_ok: bool | None
    experience_summary: str
    status: str
    reasons: list[str] = field(default_factory=list)
    source: str = ""
    raw_text_chars: int = 0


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
    day, month, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    if year < 100:
        year += 1900 if year > 30 else 2000
    try:
        return date(year, month, day)
    except ValueError:
        return None


def _age_on(dob_text: str | None, as_of: date = AGE_AS_OF) -> int | None:
    dob = _parse_dob(dob_text)
    if not dob:
        return None
    return as_of.year - dob.year - ((as_of.month, as_of.day) < (dob.month, dob.day))


def _to_float_pct(raw: str | None) -> float | None:
    if not raw:
        return None
    match = re.search(r"(\d{1,3}(?:\.\d+)?)", raw)
    if not match:
        return None
    val = float(match.group(1))
    if val <= 10 and "cgpa" in raw.lower():
        return val * 10
    return val


def _subject_keywords(applied_subject: str) -> list[str]:
    keywords = []
    mapping = {
        "Computer Science": [
            r"computer\s*science",
            r"\bcs\b",
            r"compsci",
            r"information\s*technology",
            r"\bit\b",
            r"\bmca\b",
            r"m\.?\s*c\.?\s*a",
            r"software",
        ],
        "Physics": [r"physics", r"physical\s*science"],
        "Mathematics": [
            r"mathematics",
            r"\bmaths?\b",
            r"applied\s*math",
            r"pure\s*math",
        ],
        "Chemistry": [r"chemistry", r"chemical"],
    }
    for subject in [s.strip() for s in applied_subject.split(",")]:
        keywords.extend(mapping.get(subject, []))
    if not keywords:
        keywords = [
            r"computer\s*science",
            r"physics",
            r"mathematics",
            r"chemistry",
            r"\bmca\b",
            r"\bmaths?\b",
        ]
    return keywords


def find_masters_relevant(
    text: str,
    applicant: Applicant,
    applied_subject: str,
) -> tuple[str, float | None]:
    """Find Master's (MCA/M.Tech/M.Sc/M.A. in relevant subject) with percentage."""
    best_label = ""
    best_pct: float | None = None
    subject_kw = _subject_keywords(applied_subject)
    subject_re = "|".join(subject_kw)

    for edu in applicant.education:
        klass = edu.class_name or ""
        board = edu.board_or_university or ""
        blob = f"{klass} {board}"
        if re.search(MASTER_DEGREE_RE, blob):
            pct = _to_float_pct(edu.percentage)
            label = klass if klass else "Master's"
            if board:
                label = f"{label} — {board}"
            score_boost = 1 if re.search(subject_re, blob, re.I) else 0
            if pct is not None:
                if best_pct is None or pct + score_boost * 0.01 > (best_pct or 0):
                    best_pct = pct
                    best_label = label
            elif not best_label or score_boost:
                best_label = label

    master_alt = "|".join(MASTER_PATTERNS)
    patterns = [
        rf"(?is)(?:{master_alt}).{{0,80}}?(?:{subject_re}).{{0,80}}?"
        rf"(\d{{2,3}}(?:\.\d+)?)\s*%",
        rf"(?is)(?:{master_alt}).{{0,120}}?(\d{{2,3}}(?:\.\d+)?)\s*%",
        rf"(?is)(\d{{2,3}}(?:\.\d+)?)\s*%.{{0,60}}?(?:{master_alt})",
        rf"(?im)(?:{master_alt})[^\n|]*\|[^\n|]*\|[^\n|]*\|"
        rf"\s*(\d{{2,3}}(?:\.\d+)?)\s*%?",
    ]
    for pat in patterns:
        for match in re.finditer(pat, text):
            pct = float(match.group(1))
            if 20 <= pct <= 100 and (best_pct is None or pct > best_pct):
                best_pct = pct
                snippet = re.sub(r"\s+", " ", match.group(0))[:80]
                best_label = best_label or snippet

    block = re.search(
        rf"(?is)(?:{master_alt})\b.{{0,160}}?"
        r"(?P<obtained>\d{2,4})\s+(?P<total>\d{3,4})\s+"
        r"(?P<pct>\d{2,3}(?:\.\d+)?)"
        r"(?=\s*(?:First|Second|Third|Pass|Division|\n))",
        text,
    )
    if block:
        pct = float(block.group("pct"))
        if 20 <= pct <= 100 and (best_pct is None or pct > best_pct):
            best_pct = pct
            best_label = best_label or "Master's"

    if best_pct is None and re.search(
        rf"(?i)(?:{master_alt}).{{0,80}}?First\s*Division",
        text,
    ):
        best_pct = 60.0
        best_label = best_label or "Master's (First Division)"

    if not best_label and re.search(rf"(?i)(?:{master_alt})", text):
        best_label = "Master's found (marks not clearly extracted)"
    return best_label, best_pct


def _form_answer_yes_no(text: str, question: str) -> bool | None:
    """Parse Yes/No next to a recruitment-form question. None = unanswered/unclear."""
    match = re.search(
        rf"(?is)({question})(.{{0,220}})",
        text,
    )
    if not match:
        return None
    # Limit window to this question — stop before next numbered/lettered item
    tail = match.group(2)
    tail = re.split(
        r"(?is)\n\s*(?:[A-D]\s+|M\.?\s*Phil|15\.|16\.|Teaching)",
        tail,
        maxsplit=1,
    )[0]
    window = match.group(1) + tail
    yes_no_template = bool(re.search(r"(?i)\bYes\s*/\s*No\b", window))
    if yes_no_template:
        # Blank form with printed Yes/No options — treat as unanswered
        return None
    answers = list(
        re.finditer(r"(?i)(?<!/)\b(Yes|No)\b(?!\s*/)", window)
    )
    if not answers:
        if re.search(r"(?is)SET/SLET.{0,80}?\bYes\b(?!\s*/)", window):
            return True
        return None
    # First explicit Yes/No after the question is the answer
    return answers[0].group(1).lower() == "yes"


def find_net_set(text: str) -> tuple[str, bool]:
    form_ans = _form_answer_yes_no(
        text,
        r"Whether\s+qualified\s+NET/SET/SLET\??",
    )
    if form_ans is False:
        return "Form states NET/SET/SLET: No", False
    if form_ans is True:
        evidence_m = re.search(
            r"(?is)Whether\s+qualified\s+NET/SET/SLET\??.{0,100}",
            text,
        )
        evidence = (
            re.sub(r"\s+", " ", evidence_m.group(0)).strip()
            if evidence_m
            else "Form states NET/SET/SLET: Yes"
        )
        return evidence[:140], True

    patterns = [
        r"(?i)ugc\s*[- ]?\s*net(?:\s*/\s*jrf)?",
        r"(?i)csir\s*[- ]?\s*net",
        r"(?i)ugcnet|csirnet",
        r"(?i)\bnet\s*/\s*jrf\b",
        r"(?i)\bnet\s+jrf\b",
        r"(?i)joint\s+csir[- ]?ugc\s+net",
        r"(?i)\bjrf\b",
        r"(?i)mp\s*set|mpset",
        r"(?i)c\.?\s*g\.?\s*set|cg\s*set|chhattisgarh\s*set",
        r"(?i)wb\s*set|west\s*bengal\s*set",
        r"(?i)\bslet\b",
        r"(?i)qualified\s+(?:ugc|csir)[- ]?net|(?:ugc|csir)[- ]?net\s+qualified",
        r"(?i)net\s+qualified|qualified\s+net",
    ]
    for pat in patterns:
        match = re.search(pat, text)
        if not match:
            continue
        # Skip bare form headings without a positive answer nearby
        ctx = text[max(0, match.start() - 40) : min(len(text), match.end() + 80)]
        if re.search(r"(?i)whether\s+qualified", ctx):
            if re.search(r"(?i)\bNo\b(?!\s*/)", ctx) and not re.search(
                r"(?i)\bYes\b(?!\s*/)", ctx
            ):
                continue
            if re.search(r"(?i)\bYes\s*/\s*No\b", ctx):
                continue
        start = max(0, match.start() - 25)
        end = min(len(text), match.end() + 50)
        evidence = re.sub(r"\s+", " ", text[start:end]).strip()
        return evidence[:140], True
    return "Not found in documents", False


def find_phd(text: str) -> tuple[str, bool]:
    form_ans = _form_answer_yes_no(
        text,
        r"Whether\s+Ph\.?\s*D\.?\s+awarded\s+as\s+per\s+UGC\s+Regulation",
    )
    if form_ans is False:
        return "Form states Ph.D. awarded: No", False
    if form_ans is True:
        return "Form states Ph.D. awarded as per UGC Regulation: Yes", True

    awarded = re.search(
        r"(?i)(?:ph\.?\s*d\.?|doctorate).{0,40}"
        r"(?:degree\s+awarded|awarded\s+on|completed\s+in|qualified)|"
        r"(?:degree\s+awarded|completed\s+in).{0,30}(?:ph\.?\s*d\.?|doctorate)|"
        r"doctor\s+of\s+philosophy|"
        r"ph\.?\s*d\.?\s*(?:in|from)\s+[A-Za-z]",
        text,
    )
    if awarded:
        evidence = re.sub(r"\s+", " ", awarded.group(0)).strip()
        # Ignore bare form labels
        if not re.search(r"(?i)whether\s+ph\.?\s*d|enclose\s+self-attested", evidence):
            return evidence[:120], True
    # Require substantive thesis mention (not blank form field "Title of the Thesis")
    thesis = re.search(
        r"(?i)(?:ph\.?\s*d\.?\s*thesis\s*(?:title|topic|on|entitled)?\s*[:\-]?\s*[A-Za-z\"“]|"
        r"phd\s+thesis\s*(?:title|topic|on|entitled)?\s*[:\-]?\s*[A-Za-z\"“]|"
        r"title\s+of\s+(?:the\s+)?thesis\s*[:\-]?\s*[A-Za-z\"“]|"
        r"thesis\s+(?:advisor|supervisor)|"
        r"thesis\s+topic\s*[:\-]?\s*[A-Za-z])",
        text,
    )
    if thesis:
        evidence = re.sub(r"\s+", " ", thesis.group(0)).strip()
        return f"Ph.D. thesis mentioned (verify award): {evidence[:80]}", True
    return "Not found / not awarded", False


def format_experience(applicant: Applicant, text: str) -> str:
    parts = []
    for exp in applicant.experiences:
        bits = [x for x in (exp.organization, exp.role, exp.duration) if x]
        if bits:
            parts.append(" — ".join(bits))
    if parts:
        return "; ".join(parts)[:300]
    if re.search(
        r"(?i)assistant\s*professor|teaching\s*experience|lecturer|research\s*scholar",
        text,
    ):
        match = re.search(
            r"(?i).{0,20}(?:assistant\s*professor|teaching\s*experience|lecturer|research\s*scholar).{0,80}",
            text,
        )
        if match:
            return re.sub(r"\s+", " ", match.group(0)).strip()[:300]
    return ""


def evaluate_candidate(
    name_key: str,
    paths: list[Path],
    *,
    batch_label: str = "",
) -> EligibilityResult:
    source = "; ".join(p.name for p in paths)
    if batch_label:
        source = f"[{batch_label}] {source}"
    applied = detect_subjects_from_filenames(paths)
    guessed = re.sub(r"\s+", " ", name_key).title()
    try:
        text = extract_group_text(paths)
    except Exception as exc:  # noqa: BLE001
        return EligibilityResult(
            name=guessed,
            applied_subject=applied,
            phone="",
            fathers_name="",
            caste="",
            dob="",
            age="",
            address="",
            masters_degree="",
            masters_pct="",
            masters_ok=None,
            net_set="",
            phd="",
            net_or_phd_ok=None,
            age_ok=None,
            experience_summary="",
            status="REVIEW",
            reasons=[f"Scanned/unreadable document — OCR/conversion required ({exc})"],
            source=source,
            raw_text_chars=0,
        )

    seeded = f"{guessed}\n{text}"
    applicant = extract_applicant_locally(seeded)
    raw_name = (applicant.applicant_name or "").strip()
    junk_name = bool(
        not raw_name
        or re.fullmatch(
            r"(?i)yes|no|n/?a|nil|none|mrkm\.?|smt\.?|dr\.?|self|s/?o|d/?o|"
            r"\d+\.?|name|applicant",
            raw_name,
        )
        or len(raw_name.split()) > 10
        or re.search(
            r"(?i)block\s*letter|application|mrkm|curriculum\s*vitae|"
            r"curricul+um\s*vitae|^resume$|of\s+organisation|of\s+student|"
            r"subject\s*:",
            raw_name,
        )
        or re.fullmatch(r"[\d.\s/-]+", raw_name)
    )
    if junk_name:
        applicant.applicant_name = guessed
    # Prefer filename name when extracted name looks like a form label fragment
    if re.search(r"(?i)^(of|the|name|student)\b", (applicant.applicant_name or "")):
        applicant.applicant_name = guessed
    applicant.applicant_name = re.sub(
        r"\s*[-_]+\s*$", "", applicant.applicant_name or guessed
    ).strip()
    # Clean leftover role tokens from filename-seeded names
    applicant.applicant_name = re.sub(
        r"(?i)\s+ap\s*application$", "", applicant.applicant_name
    ).strip()

    masters_label, masters_pct = find_masters_relevant(text, applicant, applied)
    net_evidence, has_net = find_net_set(text)
    phd_evidence, has_phd = find_phd(text)
    age = _age_on(applicant.date_of_birth)

    # Filename hints when certificate PDFs are scanned/unreadable
    source_names = " ".join(p.name for p in paths)
    net_file_hint = bool(
        re.search(r"(?i)(?:ugc\s*)?net|slet|\bset\b", source_names)
    )

    reasons: list[str] = []
    if masters_pct is not None:
        masters_ok: bool | None = masters_pct >= MASTER_MIN_PCT
        if not masters_ok:
            reasons.append(
                f"Master's marks {masters_pct}% < required {MASTER_MIN_PCT:g}%"
            )
    elif masters_label:
        masters_ok = None
        reasons.append(
            "Master's found but percentage not clearly readable — verify marksheet"
        )
    else:
        masters_ok = False
        reasons.append(
            "No Master's (MCA/M.Tech/M.Sc/M.A. relevant) clearly found in documents"
        )

    if has_net or has_phd:
        net_or_phd_ok: bool | None = True
    elif net_file_hint and not has_net:
        net_or_phd_ok = None
        net_evidence = net_evidence or "NET/SET filename present — OCR/verify certificate"
        reasons.append(
            "NET/SET suggested by filename but certificate text not readable — verify"
        )
    elif len(text) < 200:
        net_or_phd_ok = None
        reasons.append("Insufficient document text to confirm NET/SLET/SET or Ph.D.")
    elif len(text) > 800:
        net_or_phd_ok = False
        reasons.append("NET/SLET/SET or Ph.D. not found in submitted documents")
    else:
        net_or_phd_ok = None
        reasons.append("Insufficient document text to confirm NET/SLET/SET or Ph.D.")

    if age is None:
        age_ok: bool | None = None
        reasons.append("Date of birth missing — age as on 31/07/2026 not verified")
    else:
        age_ok = age <= 64
        if not age_ok:
            reasons.append(f"Age {age} exceeds maximum 64 years as on 31/07/2026")

    hard_fail = (masters_ok is False) or (net_or_phd_ok is False) or (age_ok is False)
    needs_review = (masters_ok is None) or (net_or_phd_ok is None) or (age_ok is None)

    if hard_fail:
        status = "NOT ELIGIBLE"
    elif needs_review:
        status = "REVIEW"
        if not reasons:
            reasons.append("Manual verification of certificates recommended")
    else:
        status = "ELIGIBLE"
        reasons = ["Meets essential qualifications on available documents"]

    return EligibilityResult(
        name=applicant.applicant_name or guessed,
        applied_subject=applied,
        phone=applicant.phone_number or "",
        fathers_name=applicant.fathers_name or "",
        caste=applicant.caste or "",
        dob=applicant.date_of_birth or "",
        age="" if age is None else str(age),
        address=(applicant.address or "").replace("\n", ", ")[:200],
        masters_degree=masters_label,
        masters_pct="" if masters_pct is None else f"{masters_pct:g}%",
        masters_ok=masters_ok,
        net_set=net_evidence,
        phd=phd_evidence,
        net_or_phd_ok=net_or_phd_ok,
        age_ok=age_ok,
        experience_summary=format_experience(applicant, text),
        status=status,
        reasons=reasons,
        source=source,
        raw_text_chars=len(text),
    )


def _style_header(ws, row: int, cols: int) -> None:
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(
            wrap_text=True, vertical="center", horizontal="center"
        )
        cell.border = THIN


def _apply_status_row(ws, row: int, cols: int, status: str) -> None:
    if status == "ELIGIBLE":
        fill, font = GREEN_FILL, GREEN_FONT
    elif status == "NOT ELIGIBLE":
        fill, font = RED_FILL, RED_FONT
    else:
        fill, font = AMBER_FILL, AMBER_FONT
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill
        cell.font = font
        cell.alignment = WRAP
        cell.border = THIN


def _autosize(ws, max_width: int = 40) -> None:
    for column_cells in ws.columns:
        letter = get_column_letter(column_cells[0].column)
        length = 0
        for cell in column_cells:
            val = "" if cell.value is None else str(cell.value)
            length = max(length, min(len(val), max_width))
        ws.column_dimensions[letter].width = max(12, length + 2)


def build_workbook(results: list[EligibilityResult]) -> Workbook:
    wb = Workbook()
    cover = wb.active
    cover.title = "1. Criteria & Summary"
    cover["A1"] = "Computer Science Faculty — Interview Shortlist Screening"
    cover["A1"].font = TITLE_FONT
    cover["A2"] = (
        "Ramakrishna Mission Vivekananda College, Narayanpur — "
        "Assistant Professor (Computer Science / Physics / Mathematics / Chemistry) "
        "— Academic Session 2026–27 "
        "(includes College Employee Selection + Computer Science Faculty folders)"
    )
    cover["A2"].font = SUBTITLE_FONT
    cover["A3"] = "Source: Detailed Recruitment Notification (Terms & Conditions)"
    cover["A3"].font = SUBTITLE_FONT

    cover["A5"] = "Essential eligibility (Assistant Professor)"
    cover["A5"].font = SECTION_FONT
    criteria = [
        (
            "A",
            "Master's Degree",
            f"Relevant Master's (MCA / M.Tech / M.Sc / M.A. as applicable) with ≥ {MASTER_MIN_PCT:g}% marks",
        ),
        ("B", "NET / SLET / SET", "UGC/CSIR-NET or SLET/SET — OR —"),
        ("B2", "Ph.D. exemption", "Ph.D. as per UGC Regulations 2009 (exempts NET)"),
        ("C", "Age", "Maximum 64 years as on 31 July 2026"),
        (
            "D",
            "Posts / sources in this batch",
            "Computer Science, Physics, Mathematics, Chemistry "
            "(plus Lab Attendant / Librarian if filed here); "
            "merged from Computer Science Faculty + College Employee Selection",
        ),
    ]
    cover["A6"] = "Code"
    cover["B6"] = "Requirement"
    cover["C6"] = "Rule applied"
    _style_header(cover, 6, 3)
    for i, (code, title, rule) in enumerate(criteria, start=7):
        cover.cell(row=i, column=1, value=code).font = BOLD
        cover.cell(row=i, column=2, value=title).font = NORMAL
        cover.cell(row=i, column=3, value=rule).font = NORMAL
        for c in range(1, 4):
            cover.cell(row=i, column=c).border = THIN
            cover.cell(row=i, column=c).alignment = WRAP

    eligible = [r for r in results if r.status == "ELIGIBLE"]
    review = [r for r in results if r.status == "REVIEW"]
    not_el = [r for r in results if r.status == "NOT ELIGIBLE"]

    cover["A13"] = "Screening summary"
    cover["A13"].font = SECTION_FONT
    cover["A14"] = "Total applicants screened"
    cover["B14"] = len(results)
    cover["A15"] = "ELIGIBLE (green)"
    cover["B15"] = len(eligible)
    cover["A15"].fill = GREEN_FILL
    cover["A15"].font = GREEN_FONT
    cover["B15"].fill = GREEN_FILL
    cover["B15"].font = GREEN_FONT
    cover["A16"] = "REVIEW (amber)"
    cover["B16"] = len(review)
    cover["A16"].fill = AMBER_FILL
    cover["A16"].font = AMBER_FONT
    cover["B16"].fill = AMBER_FILL
    cover["B16"].font = AMBER_FONT
    cover["A17"] = "NOT ELIGIBLE (red)"
    cover["B17"] = len(not_el)
    cover["A17"].fill = RED_FILL
    cover["A17"].font = RED_FONT
    cover["B17"].fill = RED_FILL
    cover["B17"].font = RED_FONT

    cover["A19"] = (
        "Green = call for interview on document evidence. "
        "Amber = OCR/certificate verification needed. "
        "Red = fails essential criteria on available documents. "
        "Final shortlist requires original certificate verification."
    )
    cover["A19"].font = SUBTITLE_FONT
    cover.merge_cells("A19:G19")
    _autosize(cover, 55)
    cover.column_dimensions["C"].width = 70

    headers = [
        "SL",
        "STATUS",
        "NAME",
        "APPLIED SUBJECT",
        "FATHERS NAME",
        "CASTE",
        "DATE OF BIRTH",
        "AGE ON 31/07/2026",
        "Phone/Mobile No.",
        "ADDRESS",
        "Master's (relevant)",
        "Master's %",
        "Master's ≥55%?",
        "NET / SLET / SET evidence",
        "Ph.D. evidence",
        "NET or Ph.D. OK?",
        "Age ≤64?",
        "EXPERIENCE (summary)",
        "Eligibility remarks",
        "SOURCE FILE",
    ]

    def write_candidate_sheet(title: str, rows: list[EligibilityResult]) -> None:
        ws = wb.create_sheet(title)
        ws["A1"] = title
        ws["A1"].font = TITLE_FONT
        ws.merge_cells("A1:T1")
        ws["A2"] = (
            f"Rows: {len(rows)}  |  Computer Science / Physics / Maths "
            "Assistant Professor shortlisting"
        )
        ws["A2"].font = SUBTITLE_FONT
        start = 4
        for col, header in enumerate(headers, start=1):
            ws.cell(row=start, column=col, value=header)
        _style_header(ws, start, len(headers))
        ws.row_dimensions[start].height = 32
        ws.freeze_panes = "D5"
        ws.auto_filter.ref = (
            f"A{start}:{get_column_letter(len(headers))}{start + max(len(rows), 1)}"
        )

        for i, item in enumerate(rows, start=1):
            r = start + i
            values = [
                i,
                item.status,
                item.name,
                item.applied_subject,
                item.fathers_name,
                item.caste,
                item.dob,
                item.age,
                item.phone,
                item.address,
                item.masters_degree,
                item.masters_pct,
                {True: "YES", False: "NO", None: "CHECK"}[item.masters_ok],
                item.net_set,
                item.phd,
                {True: "YES", False: "NO", None: "CHECK"}[item.net_or_phd_ok],
                {True: "YES", False: "NO", None: "CHECK"}[item.age_ok],
                item.experience_summary,
                "; ".join(item.reasons),
                item.source,
            ]
            for col, value in enumerate(values, start=1):
                ws.cell(row=r, column=col, value=value)
            _apply_status_row(ws, r, len(headers), item.status)
            ws.row_dimensions[r].height = 45
        _autosize(ws, 36)
        ws.column_dimensions["C"].width = 28
        ws.column_dimensions["D"].width = 22
        ws.column_dimensions["J"].width = 30
        ws.column_dimensions["N"].width = 28
        ws.column_dimensions["S"].width = 42

    order = {"ELIGIBLE": 0, "REVIEW": 1, "NOT ELIGIBLE": 2}
    ranked = sorted(
        results,
        key=lambda x: (order.get(x.status, 9), x.applied_subject, x.name.lower()),
    )
    write_candidate_sheet("2. All Candidates", ranked)
    write_candidate_sheet("3. Eligible (Green)", eligible)
    write_candidate_sheet("4. Review (Amber)", review)
    write_candidate_sheet("5. Not Eligible (Red)", not_el)

    by_subject = wb.create_sheet("6. Eligible by Subject")
    by_subject["A1"] = "Eligible candidates grouped by applied subject"
    by_subject["A1"].font = TITLE_FONT
    row = 3
    for subject in CS_SUBJECTS:
        subset = [
            r
            for r in eligible
            if subject in r.applied_subject
            or (subject == "Not specified" and r.applied_subject == "Not specified")
        ]
        if not subset:
            continue
        by_subject.cell(row=row, column=1, value=subject).font = SECTION_FONT
        row += 1
        by_subject.cell(row=row, column=1, value="NAME").font = BOLD
        by_subject.cell(row=row, column=2, value="Master's %").font = BOLD
        by_subject.cell(row=row, column=3, value="NET/Ph.D.").font = BOLD
        by_subject.cell(row=row, column=4, value="Phone").font = BOLD
        row += 1
        for item in subset:
            by_subject.cell(row=row, column=1, value=item.name)
            by_subject.cell(row=row, column=2, value=item.masters_pct)
            by_subject.cell(
                row=row,
                column=3,
                value="YES" if item.net_or_phd_ok else "CHECK",
            )
            by_subject.cell(row=row, column=4, value=item.phone)
            for c in range(1, 5):
                by_subject.cell(row=row, column=c).fill = GREEN_FILL
                by_subject.cell(row=row, column=c).font = GREEN_FONT
                by_subject.cell(row=row, column=c).border = THIN
            row += 1
        row += 1
    _autosize(by_subject, 40)

    return wb


def build_ledger_applicants(
    groups: dict[str, list[Path]],
    *,
    batch_label: str = "",
) -> list[Applicant]:
    applicants: list[Applicant] = []
    for key, paths in sorted(groups.items()):
        guessed = re.sub(r"\s+", " ", key).title()
        subjects = detect_subjects_from_filenames(paths)
        source = "; ".join(p.name for p in paths)
        prefix = f"[{batch_label}] " if batch_label else ""
        try:
            text = extract_group_text(paths)
            applicant = extract_applicant_locally(f"{guessed}\n{text}")
            if not applicant.applicant_name:
                applicant.applicant_name = guessed
            applicant.source_pdf = f"{prefix}[{subjects}] {source}"
        except Exception:  # noqa: BLE001
            applicant = Applicant(
                applicant_name=guessed,
                source_pdf=f"{prefix}[{subjects}] {source} [SCANNED/OCR REQUIRED]",
            )
        applicants.append(applicant)
    return applicants


def _batch_label(folder: Path) -> str:
    if "College Employee Selection" in str(folder):
        return "College Employee Selection"
    return "Computer Science Faculty"


def collect_groups(
    folders: list[Path],
) -> list[tuple[str, str, list[Path]]]:
    """Return list of (batch_label, name_key, paths), preferring richer file sets on key clash."""
    merged: dict[str, tuple[str, list[Path]]] = {}
    for folder in folders:
        if not folder.is_dir():
            print(f"Skipping missing folder: {folder}")
            continue
        label = _batch_label(folder)
        groups = group_files(discover_files(folder))
        print(f"{label}: {len(groups)} group(s) from {folder}")
        for key, paths in groups.items():
            if key not in merged:
                merged[key] = (label, paths)
                continue
            prev_label, prev_paths = merged[key]
            # Keep the group with more extractable docs; tag both batches if merged
            if len(paths) > len(prev_paths):
                merged[key] = (f"{prev_label}+{label}", paths)
            else:
                merged[key] = (f"{prev_label}+{label}", prev_paths)
    return [(label, key, paths) for key, (label, paths) in sorted(merged.items())]


def main() -> None:
    items = collect_groups(FOLDERS)
    print(f"Merged unique applicants: {len(items)}")

    # Build ledger with batch tags (one Applicant per merged key)
    ledger_applicants: list[Applicant] = []
    results: list[EligibilityResult] = []
    for label, key, paths in items:
        # Temporary single-key dict for ledger helper
        ledger_applicants.extend(
            build_ledger_applicants({key: paths}, batch_label=label)
        )
        results.append(evaluate_candidate(key, paths, batch_label=label))

    for dest in (LEDGER_CSV, LEDGER_EXTRA, LEDGER_COPY):
        dest.parent.mkdir(parents=True, exist_ok=True)
        export_ledger_csv(ledger_applicants, dest, age_as_of=date(2025, 7, 1))
    print(f"Ledger: {LEDGER_COPY}")

    wb = build_workbook(results)
    for dest in (OUTPUT, OUTPUT_EXTRA, OUTPUT_COPY):
        dest.parent.mkdir(parents=True, exist_ok=True)
        wb.save(dest)
    print(f"Shortlist: {OUTPUT_COPY}")

    for status in ("ELIGIBLE", "REVIEW", "NOT ELIGIBLE"):
        names = [
            f"{r.name} ({r.applied_subject})" for r in results if r.status == status
        ]
        print(f"{status}: {len(names)}")
        for n in names:
            print(f"  - {n}".encode("ascii", "replace").decode("ascii"))


if __name__ == "__main__":
    main()
