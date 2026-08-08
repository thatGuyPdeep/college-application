"""Build Hindi / English faculty shortlist Excel with eligibility coloring."""

from __future__ import annotations

import logging
import os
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
    extract_text_from_path,
    group_files,
)
from src.exporters.ledger_csv import export_ledger_csv
from src.extractor.local_extractor import extract_applicant_locally
from src.extractor.ocr import OcrNotImplementedError, extract_with_ocr
from src.extractor.pdf_reader import PdfReadError
from src.models import Applicant

logger = logging.getLogger(__name__)

AGE_AS_OF = date(2026, 7, 31)
MASTER_MIN_PCT = 55.0

FOLDER = Path(r"D:\college_applications_25th_July\Hindi-English-Faculty")
EXTRA_FOLDERS = [
    Path(
        r"D:\college_applications_25th_July\College Employee Selection\Hindi-English-Faculty"
    ),
]
OUTPUT = FOLDER / "Hindi_English_Faculty_Shortlist.xlsx"
OUTPUT_COPY = Path(
    r"D:\Projects\college_applicants\data\output\Hindi_English_Faculty_Shortlist.xlsx"
)
LEDGER_CSV = FOLDER / "hindi_english_faculty_ledger.csv"
LEDGER_COPY = Path(
    r"D:\Projects\college_applicants\data\output\hindi_english_faculty_ledger.csv"
)

# Manual verified transcripts for scans where machine OCR is too noisy
TRANSCRIPT_OVERRIDES: dict[str, Path] = {
    "priyanka sahu": Path(
        r"D:\Projects\college_applicants\data\output\priyanka_sahu_hindi_transcript.txt"
    ),
    "sagnik banerjee": Path(
        r"D:\Projects\college_applicants\data\output\sagnik_banerjee_english_transcript.txt"
    ),
}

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

MASTER_PATTERNS = [
    r"M\.?\s*A\.?(?:\s*\([^)]+\))?",
    r"Master\s+of\s+Arts",
    r"M\.?\s*Phil\.?",
    r"M\.?\s*Lib(?:rary)?\.?\s*(?:Sc\.?|Science)?",
    r"Master\s+of\s+Library",
]

LANG_SUBJECTS = ["Hindi", "English", "Not specified"]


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


def _ensure_tesseract_on_path() -> None:
    candidates = [
        Path(r"C:\Program Files\Tesseract-OCR"),
        Path(r"C:\Program Files (x86)\Tesseract-OCR"),
    ]
    for folder in candidates:
        exe = folder / "tesseract.exe"
        if exe.is_file():
            os.environ["PATH"] = str(folder) + os.pathsep + os.environ.get("PATH", "")
            return


def extract_group_text_with_ocr(paths: list[Path], name_key: str) -> str:
    """Digital text, then OCR, then verified transcript override if present."""
    override = TRANSCRIPT_OVERRIDES.get(name_key.lower().strip())
    if override and override.is_file():
        text = override.read_text(encoding="utf-8")
        if text.strip():
            logger.info("Using verified transcript for %s", name_key)
            return text

    chunks: list[str] = []
    errors: list[str] = []
    _ensure_tesseract_on_path()
    for path in paths:
        try:
            text = extract_text_from_path(path)
            if text.strip():
                chunks.append(text)
                continue
        except (PdfReadError, RuntimeError, OSError, ValueError) as exc:
            logger.warning("Digital extract failed for %s: %s", path.name, exc)

        if path.suffix.lower() != ".pdf":
            errors.append(f"{path.name}: no digital text")
            continue
        try:
            ocr_doc = extract_with_ocr(path, language="eng", dpi=250)
            if ocr_doc.text.strip():
                chunks.append(ocr_doc.text)
                continue
            errors.append(f"{path.name}: OCR returned empty text")
        except OcrNotImplementedError as exc:
            errors.append(f"{path.name}: OCR unavailable ({exc})")
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{path.name}: OCR failed ({exc})")
            logger.warning("OCR failed for %s: %s", path.name, exc)

    if not chunks:
        raise RuntimeError("; ".join(errors) or "no text extracted")
    return "\n\n".join(chunks)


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
        "Hindi": [r"hindi", r"हिंदी", r"हिन्दी"],
        "English": [r"english", r"literature"],
    }
    for subject in [s.strip() for s in applied_subject.split(",")]:
        keywords.extend(mapping.get(subject, []))
    if not keywords:
        keywords = [r"hindi", r"english", r"literature"]
    return keywords


def find_masters_relevant(
    text: str,
    applicant: Applicant,
    applied_subject: str,
) -> tuple[str, float | None]:
    """Find Master's (preferably M.A. in Hindi/English) with percentage."""
    if re.search(
        r"(?i)no\s+master'?s\s+degree|without\s+(?:a\s+)?master'?s|"
        r"master'?s\s+degree.{0,40}not\s+(?:listed|found|available)",
        text,
    ):
        return "", None

    best_label = ""
    best_pct: float | None = None
    subject_kw = _subject_keywords(applied_subject)
    subject_re = "|".join(subject_kw)

    for edu in applicant.education:
        klass = edu.class_name or ""
        board = edu.board_or_university or ""
        blob = f"{klass} {board}"
        # Reject school grades / bachelor / diploma rows mis-tagged as MA
        if re.search(
            r"(?i)\b(?:5th|8th|10th|12th|b\.?\s*a\.?|b\.?\s*ed|d\.?\s*c\.?\s*a|"
            r"intermediate|high\s*school|diploma)\b",
            blob,
        ):
            continue
        if re.search(
            r"(?i)m\.?\s*a\.?|master\s+of\s+arts|m\.?\s*phil|m\.?\s*lib",
            blob,
        ):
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

    # Prefer explicit CV lines: "Passed M.A (Hindi) in 2020 with 71%"
    passed = re.search(
        rf"(?im)Passed\s+(M\.?\s*A\.?(?:\s*\([^)]+\))?)\s+"
        rf"(?:in\s+\d{{4}}\s+)?with\s+(\d{{2,3}}(?:\.\d+)?)\s*%",
        text,
    )
    if passed:
        best_label = re.sub(r"\s+", " ", passed.group(1)).strip()
        best_pct = float(passed.group(2))
        return best_label, best_pct

    master_alt = "|".join(MASTER_PATTERNS)
    patterns = [
        rf"(?is)(?:{master_alt}).{{0,40}}?(?:{subject_re}).{{0,40}}?"
        rf"(\d{{2,3}}(?:\.\d+)?)\s*%",
        rf"(?is)(?:{master_alt}).{{0,60}}?(\d{{2,3}}(?:\.\d+)?)\s*%",
    ]
    for pat in patterns:
        for match in re.finditer(pat, text):
            window = match.group(0)
            if re.search(
                r"(?i)\b(?:5th|8th|10th|12th|b\.?\s*a\.?|b\.?\s*ed|no\s+master)\b",
                window,
            ):
                continue
            pct = float(match.group(1))
            if 20 <= pct <= 100 and (best_pct is None or pct > best_pct):
                best_pct = pct
                snippet = re.sub(r"\s+", " ", window)[:80]
                best_label = best_label or snippet

    if not best_label and re.search(
        rf"(?i)(?<!no\s)(?<!without\s)(?:{master_alt})",
        text,
    ):
        # Avoid matching the words inside "No Master's Degree (M.A....)"
        if not re.search(r"(?i)no\s+master'?s\s+degree\s*\([^)]*m\.?\s*a", text):
            best_label = "Master's found (marks not clearly extracted)"
    return best_label, best_pct

def find_net_set(text: str) -> tuple[str, bool]:
    """Detect UGC-NET / SLET / SET. School TETs (CTET/UPTET) do not count."""
    form_no = re.search(
        r"(?is)Whether\s+qualified\s+NET/SET/SLET\??\s*[:\s]*"
        r"(?:Yes\s*/\s*No\s*)?\bNo\b",
        text,
    )
    if form_no:
        return "Form states NET/SET/SLET: No", False

    form_yes = re.search(
        r"(?is)Whether\s+qualified\s+NET/SET/SLET\??\s*.{0,80}?\bYes\b",
        text,
    )
    if form_yes:
        evidence = re.sub(r"\s+", " ", form_yes.group(0)).strip()
        return evidence[:140], True

    patterns = [
        r"(?i)ugc\s*[- ]?\s*net(?:\s*/\s*jrf)?",
        r"(?i)csir\s*[- ]?\s*net",
        r"(?i)ugcnet|csirnet",
        r"(?i)\bnet\s*/\s*jrf\b",
        r"(?i)\bjrf\b",
        r"(?i)mp\s*set|mpset",
        r"(?i)c\.?\s*g\.?\s*set|cg\s*set|chhattisgarh\s*set",
        r"(?i)wb\s*set|west\s*bengal\s*set",
        r"(?i)\bslet\b",
        r"(?i)(?:ugc|csir)[- ]?net\s+qualified|qualified\s+(?:ugc|csir)[- ]?net",
        r"(?i)\bnet\s+qualified\b",
    ]
    for pat in patterns:
        match = re.search(pat, text)
        if not match:
            continue
        window = text[max(0, match.start() - 40) : min(len(text), match.end() + 40)]
        # Ignore the blank form question itself and school TETs nearby
        if re.search(r"(?i)whether\s+qualified\s+net", window):
            continue
        if re.search(r"(?i)\b(?:ctet|uptet|tet|stet)\b", window) and not re.search(
            r"(?i)ugc|csir|slet|set", match.group(0)
        ):
            continue
        start = max(0, match.start() - 25)
        end = min(len(text), match.end() + 50)
        evidence = re.sub(r"\s+", " ", text[start:end]).strip()
        return evidence[:140], True
    return "Not found in documents", False


def find_phd(text: str) -> tuple[str, bool]:
    form_no = re.search(
        r"(?is)Whether\s+Ph\.?\s*D\.?\s+awarded.{0,80}?\bNo\b",
        text,
    )
    if form_no:
        return "Form states Ph.D. awarded: No", False

    awarded = re.search(
        r"(?i)(?:ph\.?\s*d\.?|doctorate).{0,40}(?:award|qualified|degree\s+awarded|completed)|"
        r"(?:award|completed|qualified).{0,30}(?:ph\.?\s*d\.?|doctorate)|"
        r"ph\.?\s*d\.?\s*qualified|"
        r"doctor\s+of\s+philosophy",
        text,
    )
    if awarded:
        evidence = re.sub(r"\s+", " ", awarded.group(0)).strip()
        return evidence[:120], True
    if re.search(r"(?i)title\s+of\s+(?:the\s+)?thesis|ph\.?\s*d\.?\s*thesis", text):
        return "Ph.D. thesis mentioned (verify award)", True
    return "Not found / not awarded", False


def format_experience(applicant: Applicant, text: str) -> str:
    parts = []
    for exp in applicant.experiences:
        bits = [x for x in (exp.organization, exp.role, exp.duration) if x]
        if bits:
            joined = " — ".join(bits)
            if re.search(r"(?i)not\s+assistant\s+professor|post\s+applied", joined):
                continue
            parts.append(joined)
    if parts:
        return "; ".join(parts)[:300]
    for match in re.finditer(
        r"(?i).{0,20}(?:teaching\s*experience|lecturer|visiting\s+professor|"
        r"\btgt\b|\bpgt\b|seven\s+years\s+teaching|head\s+of\s+the\s+hindi).{0,120}",
        text,
    ):
        snippet = re.sub(r"\s+", " ", match.group(0)).strip()
        if re.search(r"(?i)not\s+assistant\s+professor", snippet):
            continue
        return snippet[:300]
    return ""


def evaluate_candidate(name_key: str, paths: list[Path]) -> EligibilityResult:
    source = "; ".join(f"{p.parent.name}/{p.name}" for p in paths)
    applied = detect_subjects_from_filenames(paths)
    guessed = re.sub(r"\s+", " ", name_key).title()
    guessed = re.sub(r"(?i)^resume[\s_-]*", "", guessed).strip() or guessed
    try:
        text = extract_group_text_with_ocr(paths, name_key)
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
        or re.search(r"(?i)block\s*letter|application|mrkm", raw_name)
        or re.fullmatch(r"[\d.\s/-]+", raw_name)
    )
    if junk_name:
        applicant.applicant_name = guessed
    applicant.applicant_name = re.sub(
        r"\s*[-_]+\s*$", "", applicant.applicant_name or guessed
    ).strip()

    masters_label, masters_pct = find_masters_relevant(text, applicant, applied)
    net_evidence, has_net = find_net_set(text)
    phd_evidence, has_phd = find_phd(text)
    age = _age_on(applicant.date_of_birth)

    reasons: list[str] = []

    # Wrong-post flag (e.g. Librarian form filed under Hindi folder)
    if re.search(r"(?i)post\s+applied\s+for\s*:\s*librarian", text):
        reasons.append(
            "Form states Post applied for = LIBRARIAN (not Assistant Professor Hindi/English)"
        )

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
        reasons.append("No Master's (M.A. Hindi/English or relevant) clearly found")

    if has_net or has_phd:
        net_or_phd_ok: bool | None = True
    elif re.search(r"(?i)\b(?:ctet|uptet)\b", text) and not has_net:
        net_or_phd_ok = False
        reasons.append(
            "CTET/UPTET found but UGC-NET/SLET/SET or Ph.D. not found "
            "(school TET is not a substitute for Assistant Professor)"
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
        # Try DOB from transcript patterns if local extractor missed it
        dob_match = re.search(
            r"(?i)Date of Birth\s*:\s*(\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4})",
            text,
        )
        if dob_match:
            applicant.date_of_birth = dob_match.group(1).replace(".", "/")
            age = _age_on(applicant.date_of_birth)
        # Reject placeholder DOB strings from transcripts
        if applicant.date_of_birth and re.search(
            r"(?i)not\s+mentioned|n/?a|nil|none|missing",
            applicant.date_of_birth,
        ):
            applicant.date_of_birth = ""
            age = None
        if age is None:
            reasons.append("Date of birth missing — age as on 31/07/2026 not verified")
        else:
            age_ok = age <= 64
            if not age_ok:
                reasons.append(f"Age {age} exceeds maximum 64 years as on 31/07/2026")
    else:
        age_ok = age <= 64
        if not age_ok:
            reasons.append(f"Age {age} exceeds maximum 64 years as on 31/07/2026")

    # Fill / clean phone
    if not applicant.phone_number or re.search(
        r"(?i)phone|mobile|email", applicant.phone_number
    ):
        phone_match = re.search(
            r"(?i)(?:Mobile|Phone)(?:/Mobile)?\s*:?\s*(\+?\d[\d\s-]{8,}\d)",
            text,
        )
        if phone_match:
            applicant.phone_number = re.sub(r"\s+", "", phone_match.group(1))
        elif applicant.phone_number:
            digits = re.search(r"(\+?\d[\d\s-]{8,}\d)", applicant.phone_number)
            if digits:
                applicant.phone_number = re.sub(r"\s+", "", digits.group(1))
            else:
                applicant.phone_number = ""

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
    cover["A1"] = "Hindi / English Faculty — Interview Shortlist Screening"
    cover["A1"].font = TITLE_FONT
    cover["A2"] = (
        "Ramakrishna Mission Vivekananda College, Narayanpur — "
        "Assistant Professor (Hindi / English) — Academic Session 2026–27"
    )
    cover["A2"].font = SUBTITLE_FONT
    cover["A3"] = (
        "Source: Detailed Recruitment Notification (Terms & Conditions). "
        "Note: Hindi/English are not listed among the 16 advertised posts; "
        "candidates screened against standard Assistant Professor essential qualifications."
    )
    cover["A3"].font = SUBTITLE_FONT

    cover["A5"] = "Essential eligibility (Assistant Professor)"
    cover["A5"].font = SECTION_FONT
    criteria = [
        (
            "A",
            "Master's Degree",
            f"Relevant subject Master's (M.A. Hindi / English) with ≥ {MASTER_MIN_PCT:g}% marks",
        ),
        ("B", "NET / SLET / SET", "UGC-NET or SLET/SET — OR —"),
        ("B2", "Ph.D. exemption", "Ph.D. as per UGC Regulations 2009 (exempts NET)"),
        ("C", "Age", "Maximum 64 years as on 31 July 2026"),
        (
            "D",
            "Not counted",
            "CTET / UPTET / school TET alone do not satisfy Assistant Professor NET requirement",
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
            f"Rows: {len(rows)}  |  Hindi / English Assistant Professor shortlisting"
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
    for subject in LANG_SUBJECTS:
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
    if row == 3:
        by_subject["A3"] = "No eligible candidates in this folder."
        by_subject["A3"].font = SUBTITLE_FONT
    _autosize(by_subject, 40)

    return wb


def collect_groups(folders: list[Path]) -> dict[str, list[Path]]:
    """Merge applicant groups across folders; later paths append to same person."""
    merged: dict[str, list[Path]] = {}
    for folder in folders:
        if not folder.is_dir():
            logger.warning("Folder not found, skipping: %s", folder)
            continue
        groups = group_files(discover_files(folder))
        print(f"Folder {folder}: {len(groups)} applicant(s)")
        for key, paths in groups.items():
            merged.setdefault(key, []).extend(paths)
    return merged


def build_ledger_applicants(
    groups: dict[str, list[Path]],
) -> list[Applicant]:
    applicants: list[Applicant] = []
    for key, paths in sorted(groups.items()):
        guessed = re.sub(r"\s+", " ", key).title()
        subjects = detect_subjects_from_filenames(paths)
        # Include parent folder so merged batches stay traceable
        source_bits = []
        for p in paths:
            source_bits.append(f"{p.parent.name}/{p.name}")
        source = "; ".join(source_bits)
        try:
            text = extract_group_text_with_ocr(paths, key)
            applicant = extract_applicant_locally(f"{guessed}\n{text}")
            if not applicant.applicant_name or re.search(
                r"(?i)^resume", applicant.applicant_name or ""
            ):
                applicant.applicant_name = guessed
            applicant.source_pdf = f"[{subjects}] {source}"
        except Exception:  # noqa: BLE001
            applicant = Applicant(
                applicant_name=guessed,
                source_pdf=f"[{subjects}] {source} [SCANNED/OCR REQUIRED]",
            )
        applicants.append(applicant)
    return applicants


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    folders = [FOLDER, *[f for f in EXTRA_FOLDERS if f.resolve() != FOLDER.resolve()]]
    groups = collect_groups(folders)
    print(f"Total unique applicants: {len(groups)}")

    ledger_applicants = build_ledger_applicants(groups)
    export_ledger_csv(ledger_applicants, LEDGER_CSV, age_as_of=date(2025, 7, 1))
    export_ledger_csv(ledger_applicants, LEDGER_COPY, age_as_of=date(2025, 7, 1))
    print(f"Ledger: {LEDGER_CSV}")
    print(f"Ledger copy: {LEDGER_COPY}")

    results = [evaluate_candidate(key, paths) for key, paths in sorted(groups.items())]
    # Prefer clean display names
    for item in results:
        if re.search(r"(?i)^resume", item.name):
            item.name = re.sub(r"(?i)^resume[\s_-]*", "", item.name).strip()

    wb = build_workbook(results)
    wb.save(OUTPUT)
    wb.save(OUTPUT_COPY)
    # Also write into the College Employee Selection folder when present
    for extra in EXTRA_FOLDERS:
        if extra.is_dir():
            extra_out = extra / "Hindi_English_Faculty_Shortlist.xlsx"
            wb.save(extra_out)
            print(f"Also saved: {extra_out}")

    print(f"Shortlist: {OUTPUT}")
    print(f"Shortlist copy: {OUTPUT_COPY}")

    for status in ("ELIGIBLE", "REVIEW", "NOT ELIGIBLE"):
        names = [
            f"{r.name} ({r.applied_subject}) — {'; '.join(r.reasons[:2])}"
            for r in results
            if r.status == status
        ]
        print(f"{status}: {len(names)}")
        for n in names:
            print(f"  - {n}")


if __name__ == "__main__":
    main()
