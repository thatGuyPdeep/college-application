"""Build Librarian shortlist Excel with eligibility coloring."""

from __future__ import annotations

import hashlib
import logging
import re
import zipfile
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from scripts.process_folder import (
    SUPPORTED_SUFFIXES,
    applicant_key_from_filename,
    detect_subjects_from_filenames,
    extract_group_text,
)
from src.exporters.ledger_csv import export_ledger_csv
from src.extractor.local_extractor import extract_applicant_locally
from src.models import Applicant

logger = logging.getLogger(__name__)

AGE_AS_OF = date(2026, 7, 31)
MASTER_MIN_PCT = 55.0

FOLDERS = [
    Path(r"D:\college_applications_25th_July\Librarian"),
    Path(r"D:\college_applications_25th_July\College Employee Selection\Librarian"),
]
OUTPUT = FOLDERS[0] / "Librarian_Shortlist.xlsx"
OUTPUT_COPY = Path(
    r"D:\Projects\college_applicants\data\output\Librarian_Shortlist.xlsx"
)
LEDGER_CSV = FOLDERS[0] / "librarian_ledger.csv"
LEDGER_COPY = Path(
    r"D:\Projects\college_applicants\data\output\librarian_ledger.csv"
)
ZIP_EXTRACT_ROOT = Path(
    r"D:\Projects\college_applicants\data\output\_tmp_librarian_extracts"
)

# Non-librarian posts accidentally dropped in the Librarian folder
SKIP_NAME_RE = re.compile(r"(?i)\bpeon\b|\blab[- ]?attend")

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


def _file_fingerprint(path: Path) -> str:
    digest = hashlib.md5()
    with path.open("rb") as handle:
        while True:
            chunk = handle.read(1024 * 1024)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def _normalize_person_key(raw: str) -> str:
    text = raw.strip().lower()
    text = re.sub(r"^[_]+", "", text)
    text = re.sub(r"(?i)\([^)]{0,60}\)", " ", text)
    text = re.sub(
        r"(?i)[\s_-]+(?:librarian|library|\blib\b|book[- ]?lift|cv|resume|"
        r"prayog|pari|documents?|application).*$",
        "",
        text,
    )
    text = re.sub(r"[_]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip(" -_")
    return text


def _extract_zip(zip_path: Path, dest: Path) -> list[Path]:
    dest.mkdir(parents=True, exist_ok=True)
    try:
        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(dest)
    except (OSError, zipfile.BadZipFile) as exc:
        logger.warning("Failed extracting %s: %s", zip_path, exc)
        return []
    found: list[Path] = []
    for path in dest.rglob("*"):
        if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES:
            found.append(path)
    return found


def discover_librarian_groups(folders: list[Path]) -> dict[str, list[Path]]:
    """Collect applicant file groups across one or more Librarian folders."""
    groups: dict[str, list[Path]] = defaultdict(list)
    seen_hashes: set[str] = set()

    def _add(key: str, path: Path) -> None:
        if SKIP_NAME_RE.search(path.name):
            logger.info("Skipping non-librarian file: %s", path.name)
            return
        try:
            fingerprint = _file_fingerprint(path)
        except OSError:
            fingerprint = f"path:{path}"
        if fingerprint in seen_hashes:
            logger.info("Skipping duplicate file: %s", path)
            return
        seen_hashes.add(fingerprint)
        groups[key].append(path)

    for folder in folders:
        if not folder.is_dir():
            logger.warning("Folder not found: %s", folder)
            continue

        # Top-level application files
        for path in sorted(folder.iterdir()):
            if not path.is_file():
                continue
            # Email HTML saves without the CV attachment — keep as REVIEW placeholder
            if path.suffix.lower() == ".html" and re.search(
                r"(?i)librarian|library|\blib\b", path.name
            ):
                key = _normalize_person_key(applicant_key_from_filename(path))
                if key and key not in groups:
                    groups[key] = []  # placeholder; evaluate will REVIEW
                continue
            if path.suffix.lower() not in SUPPORTED_SUFFIXES:
                continue
            key = _normalize_person_key(applicant_key_from_filename(path))
            if not key or key.startswith("new doc"):
                key = _normalize_person_key(path.stem) or "unknown applicant"
            _add(key, path)

        # Person subfolders (and nested zips)
        for sub in sorted(folder.iterdir()):
            if not sub.is_dir():
                continue
            if sub.name.lower().endswith("_files"):
                continue
            person_key = _normalize_person_key(sub.name)
            if not person_key:
                continue

            for path in sorted(sub.rglob("*")):
                if not path.is_file():
                    continue
                if path.suffix.lower() == ".zip":
                    extract_dir = ZIP_EXTRACT_ROOT / person_key.replace(" ", "_")
                    for extracted in _extract_zip(path, extract_dir):
                        _add(person_key, extracted)
                    continue
                if path.suffix.lower() in SUPPORTED_SUFFIXES:
                    _add(person_key, path)

    # Prefer PDFs/DOCX over images; for large packs keep CV + LIS credentials first
    preferred: dict[str, list[Path]] = {}
    for key, paths in groups.items():
        docs = [p for p in paths if p.suffix.lower() in {".pdf", ".docx", ".doc"}]
        images = [p for p in paths if p.suffix.lower() not in {".pdf", ".docx", ".doc"}]
        chosen = sorted(docs) if docs else sorted(images)
        if len(chosen) > 8:
            scored: list[tuple[int, Path]] = []
            for path in chosen:
                name = path.name.lower()
                score = 0
                if re.search(r"(?i)\bcv\b|curriculum|resume|bio[- ]?data", name):
                    score += 100
                if re.search(r"(?i)mli|mlisc|m\.?\s*lib|master", name):
                    score += 80
                if re.search(r"(?i)bli|blisc|b\.?\s*lib|net|set|phd|ph\.?\s*d", name):
                    score += 40
                if re.search(r"(?i)experience|joining|exprience", name):
                    score += 20
                if path.suffix.lower() in {".docx", ".doc"}:
                    score += 10
                scored.append((score, path))
            scored.sort(key=lambda item: (-item[0], item[1].name.lower()))
            chosen = [p for _, p in scored[:8]]
        preferred[key] = chosen
    return preferred


# Master's / professional degree in Library & Information Science
MASTER_PATTERNS = [
    r"M\.?\s*L\.?\s*I\.?\s*S\.?c?\.?",
    r"M\.?\s*Lib\.?\s*(?:&\s*)?(?:Inf(?:ormation)?\.?\s*)?(?:Sc\.?)?",
    r"M\.?\s*LIS\b",
    r"MLIS\b",
    r"M\.?\s*LISc\.?",
    r"M\.?\s*Lib\.?\s*I\.?\s*Sc\.?",
    r"M\.?\s*LIB\.?\s*&\s*ISC",
    r"Master\s+of\s+Library(?:\s+(?:and|&)\s+Information)?\s+Science",
    r"Master(?:'s)?\s+(?:Degree\s+)?in\s+Library(?:\s+(?:and|&)\s+Information)?\s+Science",
    r"Master(?:'s)?\s+Degree\s+in\s+Library(?:\s+(?:and|&)\s+Information)?\s+Science",
    r"M\.?\s*Phil\.?\s*(?:\(?(?:Library|LIS|Lib)[^)]*\)?)?",
]

MASTER_ALT = "|".join(MASTER_PATTERNS)

# Bachelor-only LIS — not sufficient for College Librarian
BACHELOR_LIS_RE = re.compile(
    r"(?i)\b(?:B\.?\s*L\.?\s*I\.?\s*Sc\.?|B\.?\s*Lib\.?\s*(?:&\s*)?(?:Inf\.?\s*)?(?:Sc\.?)?|"
    r"BLIS|Bachelor\s+of\s+Library(?:\s+and\s+Information)?\s+Science|"
    r"D\.?\s*Lib\.?|Diploma\s+in\s+Library)\b"
)


@dataclass
class EligibilityResult:
    name: str
    applied_post: str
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
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d", "%d/%m/%y", "%d %b %Y", "%d %B %Y"):
        try:
            return datetime.strptime(text[:12].strip(), fmt).date()
        except ValueError:
            continue
    # e.g. 20 Jan 1990 / 25 MAY 1967
    match = re.search(
        r"(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+(\d{4})",
        text,
        re.I,
    )
    if match:
        try:
            return datetime.strptime(
                f"{match.group(1)} {match.group(2)[:3]} {match.group(3)}",
                "%d %b %Y",
            ).date()
        except ValueError:
            pass
    # 5th May 1993 / 1st June 1995 / 1 -June -1995
    match = re.search(
        r"(\d{1,2})(?:st|nd|rd|th)?\s*[-\s]+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s*[-\s]+(\d{4})",
        text,
        re.I,
    )
    if match:
        try:
            return datetime.strptime(
                f"{int(match.group(1))} {match.group(2)[:3]} {match.group(3)}",
                "%d %b %Y",
            ).date()
        except ValueError:
            pass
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


def find_masters_lis(text: str, applicant: Applicant) -> tuple[str, float | None]:
    """Find Master's in Library & Information Science with percentage."""
    best_label = ""
    best_pct: float | None = None

    for edu in applicant.education:
        klass = edu.class_name or ""
        board = edu.board_or_university or ""
        blob = f"{klass} {board}"
        if re.search(MASTER_ALT, blob, re.I):
            # Skip pure bachelor rows mis-tagged
            if BACHELOR_LIS_RE.search(klass) and not re.search(MASTER_ALT, klass, re.I):
                continue
            pct = _to_float_pct(edu.percentage)
            if pct is not None and not (20 <= pct <= 100):
                pct = None
            label = klass if klass else "M.Lib.I.Sc"
            if board:
                label = f"{label} — {board}"
            if pct is not None:
                if best_pct is None or pct > best_pct:
                    best_pct = pct
                    best_label = label
            elif not best_label:
                best_label = label

    patterns = [
        # Multiline "Master of Library & Information Science ... 56.5%"
        rf"(?is)(?:{MASTER_ALT}).{{0,280}}?(\d{{2,3}}(?:\.\d+)?)\s*%",
        rf"(?is)(\d{{2,3}}(?:\.\d+)?)\s*%.{{0,80}}?(?:{MASTER_ALT})",
        # Compact MLISc / MLIS table cells with bare percentage (not years/phones)
        r"(?is)\bMLISc?\b.{0,60}?(?:University|College|Library).{0,100}?"
        r"(\d{2}(?:\.\d+)?)(?=\s*(?:%|\n|I\b|II\b|First|Second))",
        r"(?is)\bMLISc?\b.{0,160}?(\d{2}(?:\.\d+)?)\s*%",
        rf"(?im)(?:{MASTER_ALT})[^\n|]*\|[^\n|]*\|[^\n|]*\|"
        rf"\s*(\d{{2,3}}(?:\.\d+)?)\s*%?",
        rf"(?im)(?:{MASTER_ALT})[^\n|]*\|\s*(\d{{2,3}}(?:\.\d+)?)",
    ]
    for pat in patterns:
        for match in re.finditer(pat, text):
            pct = float(match.group(1))
            if 20 <= pct <= 100 and (best_pct is None or pct > best_pct):
                best_pct = pct
                snippet = re.sub(r"\s+", " ", match.group(0))[:90]
                best_label = best_label or snippet

    block = re.search(
        rf"(?is)(?:{MASTER_ALT})\b.{{0,160}}?"
        r"(?P<obtained>\d{2,4})\s+(?P<total>\d{3,4})\s+"
        r"(?P<pct>\d{2,3}(?:\.\d+)?)"
        r"(?=\s*(?:First|Second|Third|Pass|Division|\n))",
        text,
    )
    if block:
        pct = float(block.group("pct"))
        if 20 <= pct <= 100 and (best_pct is None or pct > best_pct):
            best_pct = pct
            best_label = best_label or "M.Lib.I.Sc"

    # Marksheet final aggregate near Master's (e.g. 70.70%)
    final = re.search(
        r"(?is)(?:MASTER OF LIBRARY|M\.?\s*Lib|MLISc?).{0,9000}?"
        r"Final Result.{0,120}?(\d{2,3}\.\d{1,2})",
        text,
    )
    if not final:
        final = re.search(
            r"(?is)Final Result.{0,120}?(\d{2,3}\.\d{1,2}).{0,200}?"
            r"(?:CGPA|MASTER OF LIBRARY|1st\+2nd|lst\+2nd)",
            text,
        )
    if not final:
        # 1000 total / 707 obtained / 70.70% style Master's marksheet footer
        final = re.search(
            r"(?is)(?:MASTER OF LIBRARY|MLISc?).{0,9000}?"
            r"\b1000\s+7\d{2}\s+(\d{2}\.\d{2})\b",
            text,
        )
    if final:
        pct = float(final.group(1))
        if 20 <= pct <= 100 and (best_pct is None or pct > best_pct):
            best_pct = pct
            best_label = best_label or "M.Lib.I.Sc (final aggregate)"

    if (
        best_pct is None or best_pct < MASTER_MIN_PCT
    ) and re.search(rf"(?i)(?:{MASTER_ALT})", text) and re.search(
        r"(?i)Master(?:['\u2019]s)?\s+degree\s+with\s+distinction|"
        r"(?:with\s+)?distinction|"
        r"First\s*Division|1st\s*Division|First\s*Class|First\s*Grade",
        text,
    ):
        # Prefer explicit distinction/first-class over a suspicious low %
        if best_pct is None or best_pct < MASTER_MIN_PCT:
            best_pct = 60.0
            best_label = best_label or "MLIS (First Division/Distinction)"

    if not best_label and re.search(rf"(?i)(?:{MASTER_ALT})", text):
        best_label = "Master's in LIS found (marks not clearly extracted)"
    elif not best_label:
        compact = re.search(
            r"(?i)\bM\.?\s*L\.?\s*I\.?\s*S\.?\b|\bM\.?\s*LIB\.?\s*(?:&\s*)?I?S?C?\b",
            text,
        )
        if compact:
            best_label = re.sub(r"\s+", " ", compact.group(0)).strip()

    return best_label, best_pct


def find_net_set(text: str) -> tuple[str, bool]:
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
        r"(?i)(?:\bnet\s+qualified\b|\bqualified\s+net\b)",
        r"(?i)\bnet\s*\(\s*library",
        r"(?i)(?:ugc[- ]?)?net\s+in\s+library",
    ]
    for pat in patterns:
        match = re.search(pat, text)
        if not match:
            continue
        start = max(0, match.start() - 25)
        end = min(len(text), match.end() + 50)
        evidence = re.sub(r"\s+", " ", text[start:end]).strip()
        return evidence[:140], True
    return "Not found in documents", False


def find_phd(text: str) -> tuple[str, bool]:
    # Pursuing / ongoing Ph.D. does not exempt NET — check first when no clear award
    pursuing = re.search(
        r"(?is)ph\.?\s*d\.?.{0,120}(?:pursuing|ongoing|appeared|registered|enrolled)"
        r"|(?:pursuing|ongoing|registered|enrolled).{0,40}ph\.?\s*d",
        text,
    )
    awarded = re.search(
        r"(?is)(?:ph\.?\s*d\.?|doctorate).{0,160}?(?:award(?:ed)?|degree\s+awarded|completed)"
        r"|(?:award(?:ed)?|completed).{0,40}(?:ph\.?\s*d\.?|doctorate)"
        r"|ph\.?\s*d\.?\s*qualified"
        r"|qualified\s+ph\.?\s*d"
        r"|doctor\s+of\s+philosophy",
        text,
    )
    if awarded and not (
        pursuing
        and awarded.start() > pursuing.start()
        and "pursuing" in text[pursuing.start() : pursuing.start() + 200].lower()
    ):
        # If award evidence is clearly for a different (earlier) Ph.D. block, keep it;
        # if the Ph.D. row itself says pursuing, reject.
        window = text[max(0, awarded.start() - 20) : awarded.end() + 80]
        if re.search(r"(?i)pursuing|ongoing|registered", window):
            return "Ph.D. pursuing (not awarded — no NET exemption)", False
        evidence = re.sub(r"\s+", " ", awarded.group(0)).strip()
        return evidence[:140], True
    if pursuing:
        return "Ph.D. pursuing (not awarded — no NET exemption)", False
    if re.search(r"(?i)title\s+of\s+(?:the\s+)?thesis|ph\.?\s*d\.?\s*thesis", text):
        return "Ph.D. thesis mentioned (verify award)", True
    return "Not found / not awarded", False


def format_experience(applicant: Applicant, text: str) -> str:
    parts = []
    for exp in applicant.experiences:
        bits = [x for x in (exp.organization, exp.role, exp.duration) if x]
        if bits:
            parts.append(" — ".join(bits))
    if parts:
        return "; ".join(parts)[:300]
    match = re.search(
        r"(?i).{0,15}(?:librarian|library\s+assistant|library\s+intern|"
        r"faculty\s+librarian|assistant\s+librarian).{0,100}",
        text,
    )
    if match:
        return re.sub(r"\s+", " ", match.group(0)).strip()[:300]
    return ""


def evaluate_candidate(name_key: str, paths: list[Path]) -> EligibilityResult:
    source = "; ".join(_source_label(p) for p in paths) if paths else name_key
    applied = detect_subjects_from_filenames(paths) if paths else "Librarian"
    if applied == "Not specified":
        applied = "Librarian"
    guessed = re.sub(r"\s+", " ", name_key).title()
    if not paths:
        return EligibilityResult(
            name=guessed,
            applied_post=applied,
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
            reasons=[
                "Application email/HTML only — CV/certificates attachment missing; "
                "request documents"
            ],
            source=source,
            raw_text_chars=0,
        )
    try:
        text = extract_group_text(paths)
    except Exception as exc:  # noqa: BLE001
        return EligibilityResult(
            name=guessed,
            applied_post=applied,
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
    junk_name = bool(
        not applicant.applicant_name
        or re.fullmatch(
            r"(?i)yes|no|n/?a|nil|none|mrkm\.?|smt\.?|dr\.?|of|the|and|name|"
            r"of\s+the|of\s+examination|name\s+of\s+examination|examination|"
            r"hen|form|application|resume|curriculum",
            applicant.applicant_name.strip(),
        )
        or len(applicant.applicant_name.strip()) <= 3
        or len(applicant.applicant_name.split()) > 10
        or re.search(
            r"(?i)block\s*letter|application\s*form|mrkm|resume|examination|"
            r"^of\s+|name\s+of|post\s+applied|advertise|"
            r"application\s*form|curriculum\s*vitae|"
            r"[\\/]|^[^A-Za-z]*$|"
            r"(?:^|\s)(?:form|page|subject|college)\s*$",
            applicant.applicant_name,
        )
        # OCR garbage: mostly non-letters or very few vowels in Latin text
        or (
            len(re.findall(r"[A-Za-z]", applicant.applicant_name))
            < max(3, len(applicant.applicant_name) // 3)
        )
    )
    if junk_name:
        applicant.applicant_name = guessed
    # CamelCase filenames like PriyankaPaul
    if applicant.applicant_name and " " not in applicant.applicant_name:
        spaced = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", applicant.applicant_name)
        if spaced != applicant.applicant_name:
            applicant.applicant_name = spaced
    # Prefer fuller name from resume header when guessed is a single token
    header = re.match(
        r"(?im)^\s*((?:Dr\.?\s+|Mrs\.?\s+|Mr\.?\s+|Ms\.?\s+)?[A-Z][A-Za-z.'\u2019]{1,20}"
        r"(?:\s+[A-Z][A-Za-z.'\u2019]{1,20}){1,4})\s*$",
        text[:800],
    )
    if header and len(guessed.split()) <= 2:
        candidate = re.sub(r"\s+", " ", header.group(1)).strip()
        if (
            len(candidate.split()) >= 2
            and not re.search(
                r"(?i)resume|curriculum|objective|address|phone|vitae|"
                r"library|information|c\s+u\s+r|application|form|"
                r"advertise|college|subject",
                candidate,
            )
            and "  " not in candidate
        ):
            applicant.applicant_name = candidate
    # Spaced-out "C U R R I C U L U M" style junk
    if applicant.applicant_name and re.search(
        r"(?i)^(?:[A-Za-z]\s+){4,}[A-Za-z]$", applicant.applicant_name.strip()
    ):
        applicant.applicant_name = guessed
    # Final OCR junk sweep — always prefer filename key when name is garbage
    if applicant.applicant_name and (
        re.search(
            r"(?i)application\s*form|^form$|advertise|post\s+applied|"
            r"[\\/]|^[^A-Za-z]*[A-Za-z]{0,2}[^A-Za-z]*$",
            applicant.applicant_name,
        )
        or len(re.findall(r"[A-Za-z]", applicant.applicant_name))
        < max(3, len(applicant.applicant_name) // 3)
        or len(applicant.applicant_name.strip()) <= 3
    ):
        applicant.applicant_name = guessed
    applicant.applicant_name = re.sub(
        r"\s*[-_]+\s*$", "", applicant.applicant_name or guessed
    ).strip()
    # Strip trailing OCR commas
    applicant.applicant_name = applicant.applicant_name.rstrip(" ,.;")
    # Form-field OCR labels are never the person name
    if applicant.applicant_name and re.search(
        r"(?i)\||\(in\s+hindi\)|name\s*\(|^\d+\s*[.|]|fathers?/?husband|"
        r"date\s+of\s+birth|contact\s+details|academic\s+qual",
        applicant.applicant_name,
    ):
        applicant.applicant_name = guessed
    # Prefer clean filename key over OCR gibberish (mostly consonants / short tokens)
    letters = re.findall(r"[A-Za-z]", applicant.applicant_name or "")
    vowels = sum(1 for c in letters if c.lower() in "aeiou")
    if letters and vowels < max(1, len(letters) // 5):
        applicant.applicant_name = guessed
    if applicant.applicant_name:
        applicant.applicant_name = re.sub(r"\s+", " ", applicant.applicant_name).strip()

    # Prefer DOB from raw text when local extractor misses month-name formats
    if not applicant.date_of_birth:
        dob_match = re.search(
            r"(?i)(?:date\s+of\s+birth|d\.?\s*o\.?\s*b\.?|dob)\s*[:|]?\s*"
            r"(\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4}"
            r"|\d{1,2}(?:st|nd|rd|th)?\s*[-\s]*[A-Za-z]+\s*[-\s]*\d{4})",
            text,
        )
        if dob_match:
            applicant.date_of_birth = dob_match.group(1)

    masters_label, masters_pct = find_masters_lis(text, applicant)
    net_evidence, has_net = find_net_set(text)
    phd_evidence, has_phd = find_phd(text)
    age = _age_on(applicant.date_of_birth)
    has_bachelor_only = bool(BACHELOR_LIS_RE.search(text)) and not masters_label

    reasons: list[str] = []
    if masters_pct is not None:
        masters_ok: bool | None = masters_pct >= MASTER_MIN_PCT
        if not masters_ok:
            reasons.append(
                f"Master's (LIS) marks {masters_pct}% < required {MASTER_MIN_PCT:g}%"
            )
    elif masters_label:
        masters_ok = None
        reasons.append(
            "Master's in LIS found but percentage not clearly readable — verify marksheet"
        )
    else:
        masters_ok = False
        if has_bachelor_only:
            reasons.append(
                "Only B.Lib/B.LIS (or Diploma) found — College Librarian requires Master's in LIS"
            )
        else:
            reasons.append(
                "No Master's in Library & Information Science clearly found in documents"
            )

    if has_net or has_phd:
        net_or_phd_ok: bool | None = True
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
        applied_post=applied,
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
    cover = wb.active
    cover.title = "1. Criteria & Summary"
    cover["A1"] = "Librarian — Interview Shortlist Screening"
    cover["A1"].font = TITLE_FONT
    cover["A2"] = (
        "Ramakrishna Mission Vivekananda College, Narayanpur — "
        "Librarian — Academic Session 2026–27 "
        "(combined: Librarian + College Employee Selection\\Librarian)"
    )
    cover["A2"].font = SUBTITLE_FONT
    cover["A3"] = (
        "Source: UGC College Librarian essential qualifications "
        "(aligned with college recruitment terms)"
    )
    cover["A3"].font = SUBTITLE_FONT

    cover["A5"] = "Essential eligibility (College Librarian)"
    cover["A5"].font = SECTION_FONT
    criteria = [
        (
            "A",
            "Master's Degree (LIS)",
            f"M.Lib.I.Sc / MLIS / equivalent in Library & Information Science "
            f"with ≥ {MASTER_MIN_PCT:g}% marks (B.Lib alone is not sufficient)",
        ),
        ("B", "NET / SLET / SET", "UGC-NET (Library Science) or SLET/SET — OR —"),
        ("B2", "Ph.D. exemption", "Ph.D. in Library & Information Science (exempts NET)"),
        ("C", "Age", "Maximum 64 years as on 31 July 2026"),
        ("D", "Post in this folder", "Librarian"),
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
    cover.column_dimensions["C"].width = 78

    headers = [
        "SL",
        "STATUS",
        "NAME",
        "APPLIED POST",
        "FATHERS NAME",
        "CASTE",
        "DATE OF BIRTH",
        "AGE ON 31/07/2026",
        "Phone/Mobile No.",
        "ADDRESS",
        "Master's (LIS)",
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
        ws["A2"] = f"Rows: {len(rows)}  |  Librarian shortlisting"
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
                item.applied_post,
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
        ws.column_dimensions["J"].width = 30
        ws.column_dimensions["N"].width = 28
        ws.column_dimensions["S"].width = 42

    order = {"ELIGIBLE": 0, "REVIEW": 1, "NOT ELIGIBLE": 2}
    ranked = sorted(results, key=lambda x: (order.get(x.status, 9), x.name.lower()))
    write_candidate_sheet("2. All Candidates", ranked)
    write_candidate_sheet("3. Eligible (Green)", eligible)
    write_candidate_sheet("4. Review (Amber)", review)
    write_candidate_sheet("5. Not Eligible (Red)", not_el)

    return wb


def build_ledger_applicants(
    groups: dict[str, list[Path]],
) -> list[Applicant]:
    applicants: list[Applicant] = []
    for key, paths in sorted(groups.items()):
        guessed = re.sub(r"\s+", " ", key).title()
        post = detect_subjects_from_filenames(paths) or "Librarian"
        if post == "Not specified":
            post = "Librarian"
        source = "; ".join(_source_label(p) for p in paths) if paths else key
        try:
            if not paths:
                raise RuntimeError("No application documents attached")
            text = extract_group_text(paths)
            applicant = extract_applicant_locally(f"{guessed}\n{text}")
            if not applicant.applicant_name:
                applicant.applicant_name = guessed
            junk = bool(
                re.search(
                    r"(?i)examination|curriculum|vitae|^of\s+|name\s+of|resume",
                    applicant.applicant_name or "",
                )
                or re.search(
                    r"(?i)^(?:[A-Za-z]\s+){4,}[A-Za-z]$",
                    (applicant.applicant_name or "").strip(),
                )
                or re.fullmatch(r"(?i)of|the|and|name|of\s+the", (applicant.applicant_name or "").strip())
            )
            if junk:
                applicant.applicant_name = guessed
            # Prefer resume header full name for single-token keys
            header = re.match(
                r"(?im)^\s*((?:Dr\.?\s+|Mrs\.?\s+|Mr\.?\s+|Ms\.?\s+)?"
                r"[A-Z][A-Za-z.'\u2019]{1,20}(?:\s+[A-Z][A-Za-z.'\u2019]{1,20}){1,4})\s*$",
                text[:800],
            )
            if header and len(guessed.split()) <= 2:
                candidate = re.sub(r"\s+", " ", header.group(1)).strip()
                if len(candidate.split()) >= 2 and not re.search(
                    r"(?i)resume|curriculum|objective|address|phone|vitae|library",
                    candidate,
                ):
                    applicant.applicant_name = candidate
            applicant.source_pdf = f"[{post}] {source}"
        except Exception:  # noqa: BLE001
            applicant = Applicant(
                applicant_name=guessed,
                source_pdf=f"[{post}] {source} [SCANNED/OCR REQUIRED]",
            )
        applicants.append(applicant)
    return applicants


def _source_label(path: Path) -> str:
    """Short label showing which batch folder a file came from."""
    parts = path.parts
    if "College Employee Selection" in parts:
        idx = parts.index("College Employee Selection")
        return str(Path(*parts[idx:]))
    if "Librarian" in parts:
        idx = list(parts).index("Librarian")
        # Prefer leaf name for the primary batch to keep rows readable
        return path.name if idx == len(parts) - 2 else str(Path(*parts[idx:]))
    if "_tmp_librarian_extracts" in parts:
        idx = parts.index("_tmp_librarian_extracts")
        return "extracted/" + str(Path(*parts[idx + 1 :]))
    return path.name


def main() -> None:
    OUTPUT_COPY.parent.mkdir(parents=True, exist_ok=True)
    ZIP_EXTRACT_ROOT.mkdir(parents=True, exist_ok=True)
    groups = discover_librarian_groups(FOLDERS)
    print(f"Groups: {len(groups)} from {len(FOLDERS)} folders")

    ledger_applicants = build_ledger_applicants(groups)
    export_ledger_csv(ledger_applicants, LEDGER_CSV, age_as_of=date(2025, 7, 1))
    export_ledger_csv(ledger_applicants, LEDGER_COPY, age_as_of=date(2025, 7, 1))
    print(f"Ledger: {LEDGER_COPY}")

    results = [evaluate_candidate(key, paths) for key, paths in sorted(groups.items())]
    wb = build_workbook(results)
    wb.save(OUTPUT)
    wb.save(OUTPUT_COPY)
    # Also save beside the CES folder for convenience
    ces_out = FOLDERS[1] / "Librarian_Shortlist.xlsx"
    try:
        wb.save(ces_out)
    except OSError as exc:
        logger.warning("Could not write %s: %s", ces_out, exc)
    print(f"Shortlist: {OUTPUT_COPY}")

    for status in ("ELIGIBLE", "REVIEW", "NOT ELIGIBLE"):
        names = [r.name for r in results if r.status == status]
        print(f"{status}: {len(names)}")
        for n in names:
            print(f"  - {n}")


if __name__ == "__main__":
    main()
