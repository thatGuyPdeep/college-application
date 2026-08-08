"""Build Commerce faculty shortlist Excel with eligibility coloring."""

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
    _file_fingerprint,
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

FOLDERS = [
    Path(r"D:\college_applications_25th_July\Commerece Faculty"),
    Path(r"D:\college_applications_25th_July\College Employee Selection\Commerce Faculty"),
]
OUTPUT = Path(
    r"D:\college_applications_25th_July\College Employee Selection\Commerce Faculty"
    r"\Commerce_Faculty_Shortlist.xlsx"
)
OUTPUT_COPY = Path(r"D:\Projects\college_applicants\data\output\Commerce_Faculty_Shortlist.xlsx")
LEDGER_CSV = Path(
    r"D:\college_applications_25th_July\College Employee Selection\Commerce Faculty"
    r"\commerce_faculty_ledger.csv"
)
LEDGER_COPY = Path(r"D:\Projects\college_applicants\data\output\commerce_faculty_ledger.csv")
# Alternate spellings that should merge into one applicant row
KEY_ALIASES = {
    "surjya ratna pal": "surya ratna pal",
}

# Colors
GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
GREEN_FONT = Font(name="Calibri", size=11, color="006100", bold=False)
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


def _ensure_tesseract_on_path() -> None:
    if any(Path(p).joinpath("tesseract.exe").is_file() for p in os.environ.get("PATH", "").split(os.pathsep)):
        return
    for folder in (
        Path(r"C:\Program Files\Tesseract-OCR"),
        Path(r"C:\Program Files (x86)\Tesseract-OCR"),
    ):
        exe = folder / "tesseract.exe"
        if exe.is_file():
            os.environ["PATH"] = str(folder) + os.pathsep + os.environ.get("PATH", "")
            return


def extract_group_text_with_ocr(paths: list[Path], *, min_digital_chars: int = 400) -> str:
    """Prefer digital text; OCR scanned PDFs only when digital text is insufficient."""
    chunks: list[str] = []
    scanned: list[Path] = []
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
            errors.append(f"{path.name}: {exc}")
        if path.suffix.lower() == ".pdf":
            scanned.append(path)
        else:
            errors.append(f"{path.name}: no digital text")

    digital = "\n\n".join(chunks)
    if len(digital) >= min_digital_chars:
        return digital

    for path in scanned:
        try:
            # First pages usually hold form / bio-data / eligibility evidence
            ocr_doc = extract_with_ocr(path, language="eng", dpi=180, max_pages=8)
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


def _prefer_filename_name(extracted: str | None, guessed: str) -> str:
    """Use filename-derived name when local/OCR extract is clearly wrong."""
    if not extracted or not extracted.strip():
        return guessed
    cleaned = extracted.strip()
    cleaned = re.sub(r"^[\s,.:;\-]+", "", cleaned)
    cleaned = re.sub(
        r"(?i)^\s*(?:ms\.?|mr\.?|mrs\.?|miss|smt\.?|shri/?smt\.?\s*ku\.?|"
        r"shri/?smtku\.?|shri|ku\.?|dr\.?)\s*[:\-]?\s*",
        "",
        cleaned,
    ).strip(" :-")
    if not cleaned:
        return guessed
    guess_tokens = [t for t in re.split(r"\s+", guessed.lower()) if len(t) > 2]
    name_l = cleaned.lower()
    if guess_tokens and all(token in name_l for token in guess_tokens):
        return cleaned
    return guessed


@dataclass
class EligibilityResult:
    name: str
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
    status: str  # ELIGIBLE / NOT ELIGIBLE / REVIEW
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
    # CGPA ~ out of 10 → approximate % if clearly CGPA
    if val <= 10 and "cgpa" in raw.lower():
        return val * 10
    return val


def find_masters_commerce(text: str, applicant: Applicant) -> tuple[str, float | None]:
    """Return (label, percentage) for M.Com / Master of Commerce."""
    best_label = ""
    best_pct: float | None = None
    for edu in applicant.education:
        klass = edu.class_name or ""
        if re.search(r"(?i)m\.?\s*com|master\s*of\s*commerce", klass):
            pct = _to_float_pct(edu.percentage)
            label = klass
            if edu.board_or_university:
                label = f"{klass} — {edu.board_or_university}"
            if pct is not None and (best_pct is None or pct > best_pct):
                best_pct = pct
                best_label = label
            elif not best_label:
                best_label = label
                best_pct = pct

    patterns = [
        r"(?is)(?:M\.?\s*Com\.?|Master\s+Of\s+Commerce)[^\n%]{0,120}?"
        r"(\d{2,3}(?:\.\d+)?)\s*%",
        r"(?is)(\d{2,3}(?:\.\d+)?)\s*%[^\n]{0,40}?"
        r"(?:M\.?\s*Com\.?|Master\s+Of\s+Commerce)",
        r"(?im)M\.?\s*Com\.?[^\n|]*\|\s*[^\n|]*\|\s*[^\n|]*\|\s*"
        r"(\d{2,3}(?:\.\d+)?)\s*%?",
        r"(?im)M\.?\s*COM[^\n|]*\|\s*[^\n|]*\|\s*[^\n|]*\|\s*"
        r"(\d{2,3}(?:\.\d+)?)\s*%?",
        r"(?im)M\.?\s*COM[^\n|]*\|\s*[^\n|]*\|\s*(\d{2,3}(?:\.\d+)?)\s*%?",
    ]
    for pat in patterns:
        for match in re.finditer(pat, text):
            pct = float(match.group(1))
            if 20 <= pct <= 100 and (best_pct is None or pct > best_pct):
                best_pct = pct
                if not best_label:
                    best_label = "M.Com"

    # Explicit form-table block: M.Com ... 704 1000 70.40 First
    block = re.search(
        r"(?is)M\.?\s*Com\.?\b.{0,160}?"
        r"(?P<obtained>\d{2,4})\s+(?P<total>\d{3,4})\s+"
        r"(?P<pct>\d{2,3}(?:\.\d+)?)"
        r"(?=\s*(?:First|Second|Third|Pass|Division|\n|C\.?\s*G))",
        text,
    )
    if block:
        pct = float(block.group("pct"))
        if 20 <= pct <= 100 and (best_pct is None or pct > best_pct):
            best_pct = pct
            best_label = best_label or "M.Com"
    else:
        block2 = re.search(
            r"(?is)M\.?\s*Com\.?\b.{0,120}?(?P<pct>\d{2,3}\.\d{1,2})(?=\s)",
            text,
        )
        if block2:
            pct = float(block2.group("pct"))
            if 20 <= pct <= 100 and (best_pct is None or pct > best_pct):
                best_pct = pct
                best_label = best_label or "M.Com"
    if best_pct is None and re.search(
        r"(?i)(?:M\.?\s*Com\.?|Master\s+Of\s+Commerce)[^\n]{0,80}?"
        r"First\s*Division",
        text,
    ):
        best_pct = 60.0
        best_label = best_label or "M.Com (First Division)"
    elif best_pct is None and re.search(
        r"(?i)(?:M\.?\s*Com\.?|Master\s+Of\s+Commerce)[^\n]{0,80}?"
        r"Second\s*Division",
        text,
    ):
        best_pct = 50.0  # may be < 55 — still capture for review
        best_label = best_label or "M.Com (Second Division)"

    if not best_label and re.search(r"(?i)\b(m\.?\s*com|master\s*of\s*commerce)\b", text):
        best_label = "M.Com (marks not clearly extracted)"
    return best_label, best_pct


def find_net_set(text: str) -> tuple[str, bool]:
    # Explicit application-form Q&A
    form_yes = re.search(
        r"(?is)Whether\s+qualified\s+NET/SET/SLET\??\s*.{0,80}?\bYes\b",
        text,
    )
    if form_yes:
        evidence = re.sub(r"\s+", " ", form_yes.group(0)).strip()
        return evidence[:140], True

    patterns = [
        r"(?i)ugc\s*[- ]?\s*net(?:\s*/\s*jrf)?",
        r"(?i)ugcnet",
        r"(?i)\bnet\s*/\s*jrf\b",
        r"(?i)\bjrf\b",
        r"(?i)mp\s*set|mpset",
        r"(?i)c\.?\s*g\.?\s*set|cg\s*set|chhattisgarh\s*set",
        r"(?i)wb\s*set|west\s*bengal\s*set",
        r"(?i)\bslet\b",
        r"(?i)qualified\s+ugc[- ]?net|ugc[- ]?net\s+qualified",
        r"(?i)net\s+qualified|qualified\s+net",
    ]
    for pat in patterns:
        match = re.search(pat, text)
        if match:
            start = max(0, match.start() - 25)
            end = min(len(text), match.end() + 50)
            evidence = re.sub(r"\s+", " ", text[start:end]).strip()
            return evidence[:140], True
    return "Not found in documents", False


def find_phd(text: str) -> tuple[str, bool]:
    # Awarded / completed Ph.D. — not merely "pursuing"
    awarded = re.search(
        r"(?i)(?:ph\.?\s*d\.?|doctorate).{0,40}(?:award|qualified|degree\s+awarded|completed)|"
        r"(?:award|completed|qualified).{0,30}(?:ph\.?\s*d\.?|doctorate)|"
        r"ph\.?\s*d\.?\s*qualified",
        text,
    )
    if awarded:
        evidence = re.sub(r"\s+", " ", awarded.group(0)).strip()
        return evidence[:120], True
    return "Not found / not awarded", False


def format_experience(applicant: Applicant, text: str) -> str:
    parts = []
    for exp in applicant.experiences:
        bits = [x for x in (exp.organization, exp.role, exp.duration) if x]
        if bits:
            parts.append(" — ".join(bits))
    if parts:
        return "; ".join(parts)[:300]
    if re.search(r"(?i)assistant\s*professor|teaching\s*experience|lecturer", text):
        match = re.search(
            r"(?i).{0,20}(?:assistant\s*professor|teaching\s*experience|lecturer).{0,80}",
            text,
        )
        if match:
            return re.sub(r"\s+", " ", match.group(0)).strip()[:300]
    return ""


def evaluate_candidate(
    name_key: str,
    paths: list[Path],
) -> EligibilityResult:
    source = "; ".join(p.name for p in paths)
    guessed = re.sub(r"\s+", " ", name_key).title()
    try:
        text = extract_group_text_with_ocr(paths)
    except Exception as exc:  # noqa: BLE001
        return EligibilityResult(
            name=guessed,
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
            reasons=[f"Scanned/unreadable document — OCR required ({exc})"],
            source=source,
            raw_text_chars=0,
        )

    seeded = text
    if guessed and not re.search(rf"(?im)^{re.escape(guessed)}$", text):
        seeded = f"{guessed}\n{text}"
    applicant = extract_applicant_locally(seeded)
    display_name = _prefer_filename_name(applicant.applicant_name, guessed)
    applicant.applicant_name = display_name

    masters_label, masters_pct = find_masters_commerce(text, applicant)
    net_evidence, has_net = find_net_set(text)
    phd_evidence, has_phd = find_phd(text)
    age = _age_on(applicant.date_of_birth)

    reasons: list[str] = []
    masters_ok: bool | None
    if masters_pct is not None:
        masters_ok = masters_pct >= MASTER_MIN_PCT
        if not masters_ok:
            reasons.append(
                f"Master's marks {masters_pct}% < required {MASTER_MIN_PCT}% in relevant subject"
            )
    elif masters_label:
        masters_ok = None
        reasons.append("M.Com/Master's found but percentage not clearly readable — verify certificates")
    else:
        masters_ok = False
        reasons.append("No Master's degree in Commerce (M.Com) clearly found")

    net_or_phd_ok: bool | None
    if has_net or has_phd:
        net_or_phd_ok = True
    elif len(text) < 200:
        net_or_phd_ok = None
        reasons.append("Insufficient document text to confirm NET/SLET/SET or Ph.D.")
    elif len(text) > 800:
        net_or_phd_ok = False
        reasons.append("NET/SLET/SET or Ph.D. not found in submitted documents")
    else:
        net_or_phd_ok = None
        reasons.append("Insufficient document text to confirm NET/SLET/SET or Ph.D.")

    age_ok: bool | None
    if age is None:
        age_ok = None
        reasons.append("Date of birth missing — age as on 31/07/2026 not verified")
    else:
        age_ok = age <= 64
        if not age_ok:
            reasons.append(f"Age {age} exceeds maximum 64 years as on 31/07/2026")

    # Final status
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
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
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

    # --- Cover / Criteria ---
    cover = wb.active
    cover.title = "1. Criteria & Summary"
    cover["A1"] = "Commerce Faculty — Interview Shortlist Screening"
    cover["A1"].font = TITLE_FONT
    cover["A2"] = (
        "Ramakrishna Mission Vivekananda College, Narayanpur — "
        "Assistant Professor (Commerce), Academic Session 2026–27"
    )
    cover["A2"].font = SUBTITLE_FONT
    cover["A3"] = "Source: Detailed Recruitment Notification (Terms & Conditions)"
    cover["A3"].font = SUBTITLE_FONT

    cover["A5"] = "Why this Excel format?"
    cover["A5"].font = SECTION_FONT
    cover["A6"] = (
        "Best for shortlisting before interview: one row per candidate, clear ELIGIBLE / "
        "NOT ELIGIBLE / REVIEW status, green-amber-red coloring for instant scanning, "
        "and separate sheets for each category. Matches how the selection committee "
        "scores Academic Record (50) + Experience (10) + Interview (40)."
    )
    cover["A6"].alignment = WRAP
    cover.merge_cells("A6:G6")
    cover.row_dimensions[6].height = 60

    cover["A8"] = "Essential eligibility (Assistant Professor — Commerce)"
    cover["A8"].font = SECTION_FONT
    criteria = [
        ("A", "Master's Degree", f"M.Com / Master's in Commerce with at least {MASTER_MIN_PCT:g}% marks (or equivalent grade)"),
        ("B", "NET / SLET / SET", "Must have cleared UGC-NET / CSIR-NET / SLET / SET — OR —"),
        ("B2", "Ph.D. exemption", "Ph.D. awarded as per UGC (M.Phil./Ph.D.) Regulations, 2009 (exempts NET)"),
        ("C", "Age", "Maximum 64 years as on 31 July 2026"),
        ("D", "Posts", "Commerce — 2 posts (contractual, Session 2026–27)"),
    ]
    cover["A9"] = "Code"
    cover["B9"] = "Requirement"
    cover["C9"] = "Rule applied in this sheet"
    _style_header(cover, 9, 3)
    for i, (code, title, rule) in enumerate(criteria, start=10):
        cover.cell(row=i, column=1, value=code).font = BOLD
        cover.cell(row=i, column=2, value=title).font = NORMAL
        cover.cell(row=i, column=3, value=rule).font = NORMAL
        for c in range(1, 4):
            cover.cell(row=i, column=c).border = THIN
            cover.cell(row=i, column=c).alignment = WRAP

    eligible = [r for r in results if r.status == "ELIGIBLE"]
    review = [r for r in results if r.status == "REVIEW"]
    not_el = [r for r in results if r.status == "NOT ELIGIBLE"]

    cover["A16"] = "Screening summary"
    cover["A16"].font = SECTION_FONT
    cover["A17"] = "Total applicants screened"
    cover["B17"] = len(results)
    cover["A18"] = "ELIGIBLE (green) — shortlist for interview"
    cover["B18"] = len(eligible)
    cover["A18"].fill = GREEN_FILL
    cover["A18"].font = GREEN_FONT
    cover["B18"].fill = GREEN_FILL
    cover["B18"].font = GREEN_FONT
    cover["A19"] = "REVIEW (amber) — verify certificates before deciding"
    cover["B19"] = len(review)
    cover["A19"].fill = AMBER_FILL
    cover["A19"].font = AMBER_FONT
    cover["B19"].fill = AMBER_FILL
    cover["B19"].font = AMBER_FONT
    cover["A20"] = "NOT ELIGIBLE (red) — do not call for interview (on available docs)"
    cover["B20"] = len(not_el)
    cover["A20"].fill = RED_FILL
    cover["A20"].font = RED_FONT
    cover["B20"].fill = RED_FILL
    cover["B20"].font = RED_FONT

    cover["A22"] = "Color legend"
    cover["A22"].font = SECTION_FONT
    cover["A23"] = "ELIGIBLE"
    cover["B23"] = "Meets Master's ≥55%, NET/SET or Ph.D., and age ≤64 on extracted evidence"
    cover["A23"].fill = GREEN_FILL
    cover["A23"].font = GREEN_FONT
    cover["A24"] = "REVIEW"
    cover["B24"] = "Likely relevant but missing clear marks / NET proof / DOB — check originals"
    cover["A24"].fill = AMBER_FILL
    cover["A24"].font = AMBER_FONT
    cover["A25"] = "NOT ELIGIBLE"
    cover["B25"] = "Fails one or more essential conditions on available documents"
    cover["A25"].fill = RED_FILL
    cover["A25"].font = RED_FONT

    cover["A27"] = (
        "Note: Final shortlist is subject to verification of original certificates. "
        "Scanned-only applications need OCR/manual entry before a firm decision."
    )
    cover["A27"].font = SUBTITLE_FONT
    cover.merge_cells("A27:G27")
    _autosize(cover, 55)
    cover.column_dimensions["C"].width = 70

    headers = [
        "SL",
        "STATUS",
        "NAME",
        "FATHERS NAME",
        "CASTE",
        "DATE OF BIRTH",
        "AGE ON 31/07/2026",
        "Phone/Mobile No.",
        "ADDRESS",
        "Master's (Commerce)",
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
        ws.merge_cells("A1:S1")
        ws["A2"] = f"Rows: {len(rows)}  |  Generated for Commerce Assistant Professor shortlisting"
        ws["A2"].font = SUBTITLE_FONT
        start = 4
        for col, header in enumerate(headers, start=1):
            ws.cell(row=start, column=col, value=header)
        _style_header(ws, start, len(headers))
        ws.row_dimensions[start].height = 32
        ws.freeze_panes = "C5"
        ws.auto_filter.ref = f"A{start}:{get_column_letter(len(headers))}{start + max(len(rows), 1)}"

        for i, item in enumerate(rows, start=1):
            r = start + i
            values = [
                i,
                item.status,
                item.name,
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
        ws.column_dimensions["I"].width = 32
        ws.column_dimensions["M"].width = 28
        ws.column_dimensions["R"].width = 45

    # Sort: Eligible → Review → Not eligible, then by name
    order = {"ELIGIBLE": 0, "REVIEW": 1, "NOT ELIGIBLE": 2}
    ranked = sorted(results, key=lambda x: (order.get(x.status, 9), x.name.lower()))

    write_candidate_sheet("2. All Candidates", ranked)
    write_candidate_sheet("3. Eligible (Green)", eligible)
    write_candidate_sheet("4. Review (Amber)", review)
    write_candidate_sheet("5. Not Eligible (Red)", not_el)

    return wb


def discover_all_groups() -> dict[str, list[Path]]:
    """Discover and merge applicant file groups across Commerce batches."""
    merged: dict[str, list[Path]] = {}
    seen_hashes: set[str] = set()
    for folder in FOLDERS:
        if not folder.is_dir():
            print(f"Skipping missing folder: {folder}")
            continue
        for key, paths in group_files(discover_files(folder)).items():
            canon = KEY_ALIASES.get(key, key)
            bucket = merged.setdefault(canon, [])
            for path in paths:
                try:
                    fingerprint = _file_fingerprint(path)
                except OSError:
                    fingerprint = str(path.resolve())
                if fingerprint in seen_hashes:
                    continue
                seen_hashes.add(fingerprint)
                bucket.append(path)
    return merged


def build_ledger_applicants(groups: dict[str, list[Path]]) -> list[Applicant]:
    """Build Applicant rows for the ledger CSV (with OCR fallback)."""
    applicants: list[Applicant] = []
    for key, paths in sorted(groups.items()):
        guessed = re.sub(r"\s+", " ", key).title()
        subjects = detect_subjects_from_filenames(paths)
        source = "; ".join(p.name for p in paths)
        try:
            text = extract_group_text_with_ocr(paths)
            applicant = extract_applicant_locally(f"{guessed}\n{text}")
            applicant.applicant_name = _prefer_filename_name(
                applicant.applicant_name, guessed
            )
            applicant.source_pdf = f"[{subjects}] {source}"
        except Exception as exc:  # noqa: BLE001
            logger.warning("Ledger extract failed for %s: %s", key, exc)
            applicant = Applicant(
                applicant_name=guessed,
                source_pdf=f"[{subjects}] {source} [SCANNED/OCR REQUIRED]",
            )
        applicants.append(applicant)
    return applicants


def main() -> None:
    groups = discover_all_groups()
    print(f"Groups: {len(groups)} from {len(FOLDERS)} folders")

    ledger_applicants = build_ledger_applicants(groups)
    LEDGER_CSV.parent.mkdir(parents=True, exist_ok=True)
    LEDGER_COPY.parent.mkdir(parents=True, exist_ok=True)
    export_ledger_csv(ledger_applicants, LEDGER_CSV, age_as_of=date(2025, 7, 1))
    export_ledger_csv(ledger_applicants, LEDGER_COPY, age_as_of=date(2025, 7, 1))
    print(f"Ledger: {LEDGER_COPY}")

    results = [evaluate_candidate(key, paths) for key, paths in sorted(groups.items())]
    wb = build_workbook(results)
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT_COPY.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT)
    wb.save(OUTPUT_COPY)
    print(f"Saved: {OUTPUT}")
    print(f"Copy:  {OUTPUT_COPY}")
    for status in ("ELIGIBLE", "REVIEW", "NOT ELIGIBLE"):
        names = [r.name for r in results if r.status == status]
        print(f"{status}: {len(names)} -> {names}")


if __name__ == "__main__":
    main()
