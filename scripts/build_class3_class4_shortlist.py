"""Build Class 3 / Class 4 (non-teaching) shortlist Excel with eligibility coloring.

Eligibility is taken from the college Non-Teaching recruitment terms
(Ramakrishna Mission Ashrama, Narayanpur — contract recruitment).
"""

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
    extract_group_text,
)
from src.exporters.ledger_csv import export_ledger_csv
from src.extractor.local_extractor import extract_applicant_locally
from src.models import Applicant

logger = logging.getLogger(__name__)

# Age as on 01-01-2026 per Non-Teaching terms
AGE_AS_OF = date(2026, 1, 1)
BASE_MIN_AGE = 18
BASE_MAX_AGE = 35
ABSOLUTE_MAX_AGE = 45

FOLDERS = [
    Path(r"D:\college_applications_25th_July\Class 3 and Class 4"),
    Path(
        r"D:\college_applications_25th_July\College Employee Selection\Class 3 and Class 4"
    ),
]
OUTPUT = FOLDERS[0] / "Class3_Class4_Shortlist.xlsx"
OUTPUT_CES = FOLDERS[1] / "Class3_Class4_Shortlist.xlsx"
OUTPUT_COPY = Path(
    r"D:\Projects\college_applicants\data\output\Class3_Class4_Shortlist.xlsx"
)
LEDGER_CSV = FOLDERS[0] / "class3_class4_ledger.csv"
LEDGER_COPY = Path(
    r"D:\Projects\college_applicants\data\output\class3_class4_ledger.csv"
)
ZIP_EXTRACT_ROOT = Path(
    r"D:\Projects\college_applicants\data\output\_tmp_class3_class4_extracts"
)
TEXT_CACHE_DIR = Path(
    r"D:\Projects\college_applicants\data\output\_tmp_class3_class4_text_cache"
)

# Wrong posts accidentally dropped in these folders
SKIP_NAME_RE = re.compile(
    r"(?i)\b(?:principal|hod|faculty|assistant\s*professor|"
    r"sport\s*science|pe\s*teacher|computer\s*science|"
    r"libri?arian)\b"
)

POST_LAB_TECH = "Lab Technician"
POST_DEO = "Data Entry Operator"
POST_AG3 = "Assistant Grade-03"
POST_LAB_ATT = "Lab Attendant"
POST_BOOK = "Book Lifter"
POST_PEON = "Peon"
POST_SWEEPER = "Sweeper"
POST_GUARD = "Chowkidar"
POST_UNKNOWN = "Not specified"

ALL_POSTS = [
    POST_LAB_TECH,
    POST_DEO,
    POST_AG3,
    POST_LAB_ATT,
    POST_BOOK,
    POST_PEON,
    POST_SWEEPER,
    POST_GUARD,
]

LAB_TECH_SUBJECTS = (
    r"physics|chemistry|zoology|botany|biology|geography|home\s*science|"
    r"anthropology|psychology|geology|computer\s*science|military\s*science|"
    r"information\s*technology|\bI\.?\s*T\.?\b|\bCS\b|\bB\.?\s*Sc\.?\b|"
    r"\bBCA\b|\bB\.?\s*Tech\.?\b"
)

LAB_ATT_SUBJECTS = (
    r"physics|chemistry|zoology|biology|geography|home\s*science|"
    r"computer\s*science|\bCS\b"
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


def _file_fingerprint(path: Path) -> str:
    digest = hashlib.md5()
    with path.open("rb") as handle:
        while True:
            chunk = handle.read(1024 * 1024)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def detect_post_from_filename(path: Path) -> str:
    """Map filename tokens to one of the 8 non-teaching posts."""
    blob = path.name.lower()

    # Order matters: more specific patterns first
    rules: list[tuple[str, str]] = [
        (
            r"data\s*antry|data[-_\s]*entry|(?<![a-z])deo(?![a-z])|"
            r"d\.?\s*e\.?\s*o\.?(?![a-z])",
            POST_DEO,
        ),
        (
            r"lab[-_\s]*tech|laboratory[-_\s]*tech|prayog(?:shala)?[-_\s]*"
            r"tach|prayog(?:shala)?[-_\s]*takn|prayog(?:shala)?[-_\s]*tech|"
            r"prayog\s*taknisiyan|lab\s*technical|lab\s*technicial|"
            r"praogshala\s*taknishiyan|lab\s*techni",
            POST_LAB_TECH,
        ),
        (
            r"lab[-_\s]*attend|lab[-_\s]*asst|laboratory[-_\s]*attend|"
            r"prayog(?:shala)?[-_\s]*pari|prayog(?:shala)?[-_\s]*prich|"
            r"prayog(?:shala)?[-_\s]*parich|prayog\s*pari|"
            r"prayogshalapricharak|prayogshalaparichalak|lab\s*assistant",
            POST_LAB_ATT,
        ),
        (
            r"assistant[-_\s]*grade|sahayak|(?<![a-z])ag[-_\s]*0?3(?![a-z0-9])|"
            r"grade[-_\s]*0?3|barga[-_\s]*0?3|class[-_\s]*0?3|"
            r"oa\s*grade|sahayak\s*barga",
            POST_AG3,
        ),
        (r"book[-_\s]*lift", POST_BOOK),
        (
            r"(?<![a-z])peon(?![a-z])|bhritya|bharitya|bhrity|britya|"
            r"bhrutya|bhrit",
            POST_PEON,
        ),
        (r"sweep|swiper|cleaner|safai|sweeoer", POST_SWEEPER),
        (
            r"chowkidar|chaukidar|choukidar|chouki|(?<![a-z])guard(?![a-z])|"
            r"watchman|chowki|सुरक्षा\s*गार्ड|चौं?कीदार",
            POST_GUARD,
        ),
        (
            r"computer\s*operat|कंप्यूटर\s*आपरेटर|कम्प्यूटर\s*आपरेटर|"
            r"data\s*antry|डाटा\s*एन्ट्री|डेटा\s*एन्ट्री",
            POST_DEO,
        ),
        (
            r"(?<![a-z])technician(?![a-z])|तकनिशियन|टेक्नीशियन|"
            r"तकनिशीयन|तकनीशीयन",
            POST_LAB_TECH,
        ),
        (
            r"lab\s*paricharak|parichalak|प्रयोग\s*शाला\s*परि|"
            r"prayogsala\s*parich",
            POST_LAB_ATT,
        ),
        (
            r"प्रयोगशाल\s*तकनी|प्रयोगशाला\s*टेक्न|प्रयोगशाला\s*तकनि",
            POST_LAB_TECH,
        ),
        # Hindi Unicode filenames (when preserved)
        (r"प्रयोगशाला\s*तकनीशियन|प्रयोगशाला\s*तकनी|तकनीशियन", POST_LAB_TECH),
        (r"प्रयोगशाला\s*परिचारक|प्रयोगशाला\s*परिच|परिचारक|परिचालक", POST_LAB_ATT),
        (r"डाटा\s*एंट्री|डेटा\s*एंट्री|डाटा\s*एन्ट्री", POST_DEO),
        (r"सहायक\s*वर्ग|सहायक", POST_AG3),
        (r"बुक\s*लिफ्ट", POST_BOOK),
        (r"भृत्य", POST_PEON),
        (r"स्वीपर", POST_SWEEPER),
        (r"चौकीदार", POST_GUARD),
    ]
    for pattern, post in rules:
        if re.search(pattern, blob, re.I):
            return post
    return POST_UNKNOWN


def _normalize_person_key(raw: str) -> str:
    text = raw.strip().lower()
    text = re.sub(r"^[_]+", "", text)
    text = re.sub(r"(?i)\([^)]{0,60}\)", " ", text)
    text = re.sub(
        r"(?i)[\s_-]+(?:data[-_\s]*(?:antry|entry)(?:\s*oprater)?|"
        r"deo(?:\s*post)?|lab[-_\s]*tech(?:nic(?:al|ian|ial))?|"
        r"lab[-_\s]*attend(?:ant)?|lab[-_\s]*asst|"
        r"prayog(?:shala)?(?:[-_\s]*(?:pari(?:charak|chalak)?|pricharak|"
        r"tachnecian|taknishiyan|technisian|tech))?|"
        r"paricharak|pricharak|parichalak|technician|technisian|"
        r"assistant[-_\s]*grade(?:[-_\s]*0?3)?|sahayak(?:\s*barga)?|"
        r"ag[-_\s]*0?3|grade[-_\s]*0?3|barga[-_\s]*0?3|"
        r"book[-_\s]*lift(?:er)?|peon|bhritya|bharitya|"
        r"sweeper|swiper|cleaner|sweeoer|"
        r"chowkidar|chaukidar|choukidar|guard|chouki|"
        r"cv|resume|form|documents?|application|unknown|"
        r"rojgaar\s*panjiyan|all\s*dacument|details).*$",
        "",
        text,
    )
    # Strip trailing Hindi post words if present
    text = re.sub(
        r"(?i)[\s_-]*(?:प्रयोगशाला|तकनीशियन|परिचारक|परिचालक|भृत्य|"
        r"स्वीपर|चौकीदार|सहायक|डाटा|एंट्री).*$",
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


@dataclass(frozen=True)
class GroupKey:
    person: str
    post: str


def discover_groups(folders: list[Path]) -> dict[GroupKey, list[Path]]:
    """Collect (person, post) file groups across Class 3/4 folders."""
    groups: dict[GroupKey, list[Path]] = defaultdict(list)
    seen_hashes: set[str] = set()

    def _add(person: str, post: str, path: Path) -> None:
        if SKIP_NAME_RE.search(path.name):
            logger.info("Skipping non-Class3/4 file: %s", path.name)
            return
        # Librarian applications misplaced here (except Book Lifter)
        if re.search(r"(?i)\blibri?arian\b", path.name) and post != POST_BOOK:
            logger.info("Skipping librarian file in Class3/4: %s", path.name)
            return
        try:
            fingerprint = _file_fingerprint(path)
        except OSError:
            fingerprint = f"path:{path}"
        if fingerprint in seen_hashes:
            logger.info("Skipping duplicate file: %s", path)
            return
        seen_hashes.add(fingerprint)
        key = GroupKey(person=person or "unknown applicant", post=post)
        groups[key].append(path)

    for folder in folders:
        if not folder.is_dir():
            logger.warning("Folder not found: %s", folder)
            continue

        for path in sorted(folder.iterdir()):
            if not path.is_file():
                continue
            if path.suffix.lower() == ".html":
                continue
            if path.suffix.lower() not in SUPPORTED_SUFFIXES:
                continue
            person = _normalize_person_key(applicant_key_from_filename(path))
            if not person or person.startswith("new doc"):
                person = _normalize_person_key(path.stem) or "unknown applicant"
            post = detect_post_from_filename(path)
            _add(person, post, path)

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
                        post = detect_post_from_filename(extracted)
                        if post == POST_UNKNOWN:
                            post = detect_post_from_filename(sub)
                        _add(person_key, post, extracted)
                    continue
                if path.suffix.lower() in SUPPORTED_SUFFIXES:
                    post = detect_post_from_filename(path)
                    if post == POST_UNKNOWN:
                        post = detect_post_from_filename(sub)
                    _add(person_key, post, path)

    # Prefer PDFs/DOCX; for image packs keep a capped set
    preferred: dict[GroupKey, list[Path]] = {}
    for key, paths in groups.items():
        docs = [p for p in paths if p.suffix.lower() in {".pdf", ".docx", ".doc"}]
        images = [p for p in paths if p.suffix.lower() not in {".pdf", ".docx", ".doc"}]
        chosen = sorted(docs) if docs else sorted(images)
        if len(chosen) > 8:
            scored: list[tuple[int, Path]] = []
            for path in chosen:
                name = path.name.lower()
                score = 0
                if re.search(r"(?i)\bcv\b|curriculum|resume|bio[- ]?data|form", name):
                    score += 100
                if re.search(r"(?i)marksheet|certificate|domicile|caste", name):
                    score += 40
                if path.suffix.lower() in {".pdf", ".docx"}:
                    score += 20
                scored.append((score, path))
            scored.sort(key=lambda item: (-item[0], item[1].name.lower()))
            chosen = [p for _, p in scored[:8]]
        preferred[key] = chosen

    # Attach supporting docs (caste/domicile/marksheet) with unknown post
    # to the same person's known-post application groups.
    support_re = re.compile(
        r"(?i)caste|domicile|mark\s*sheet|marksheet|aadhar|adhar|"
        r"experience|certificate|personal\s*details|documents?"
    )
    support_by_person: dict[str, list[Path]] = defaultdict(list)
    unknown_keys = [k for k in preferred if k.post == POST_UNKNOWN]
    for key in unknown_keys:
        paths = preferred[key]
        if paths and all(support_re.search(p.name) for p in paths):
            support_by_person[key.person].extend(paths)
            del preferred[key]

    for person, support_paths in support_by_person.items():
        attached = False
        for key, paths in list(preferred.items()):
            if key.person == person and key.post != POST_UNKNOWN:
                # Avoid re-adding duplicate fingerprints
                existing = {id(p) for p in paths}
                for sp in support_paths:
                    if id(sp) not in existing:
                        paths.append(sp)
                preferred[key] = paths
                attached = True
        if not attached:
            preferred[GroupKey(person=person, post=POST_UNKNOWN)] = support_paths

    return preferred


@dataclass
class EligibilityResult:
    name: str
    applied_post: str
    phone: str
    fathers_name: str
    caste: str
    gender_hint: str
    dob: str
    age: str
    address: str
    education_summary: str
    qualification_ok: bool | None
    cg_domicile_ok: bool | None
    age_ok: bool | None
    max_age_allowed: str
    experience_summary: str
    status: str
    reasons: list[str] = field(default_factory=list)
    source: str = ""
    raw_text_chars: int = 0


def _parse_dob(value: str | None) -> date | None:
    if not value:
        return None
    text = value.strip()
    for fmt in (
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%d.%m.%Y",
        "%Y-%m-%d",
        "%d/%m/%y",
        "%d %b %Y",
        "%d %B %Y",
    ):
        try:
            return datetime.strptime(text[:12].strip(), fmt).date()
        except ValueError:
            continue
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
    match = re.search(
        r"(\d{1,2})(?:st|nd|rd|th)?\s*[-\s]+"
        r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s*[-\s]+(\d{4})",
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


def _yes_no_check(value: bool | None) -> str:
    return {True: "YES", False: "NO", None: "CHECK"}[value]


def _detect_woman(name: str, text: str, caste: str) -> bool | None:
    blob = f"{name}\n{text}\n{caste}"
    if re.search(
        r"(?i)\b(?:miss|mrs\.?|ms\.?|smt\.?|kumari|female|महिला|स्त्री)\b",
        blob,
    ):
        return True
    if re.search(r"(?i)\b(?:mr\.?|shri|male|पुरुष)\b", blob):
        return False
    # Heuristic feminine first names common in this batch (weak)
    first = (name or "").split()[0].lower() if name else ""
    feminine = {
        "anjali",
        "damini",
        "dolly",
        "heena",
        "kritika",
        "madhuri",
        "richa",
        "soniya",
        "yashwati",
        "reshma",
        "nirmala",
        "shraddha",
        "vandana",
        "sharda",
        "sarasvati",
        "sweta",
        "minu",
        "namina",
        "lileswari",
        "anilawati",
        "aneshewati",
        "anesh",
    }
    if first in feminine:
        return True
    return None


def _detect_category(caste: str, text: str) -> str:
    blob = f"{caste}\n{text}"
    if re.search(r"(?i)\b(?:ST|अनुसूचित\s*जनजाति|scheduled\s*tribe)\b", blob):
        return "ST"
    if re.search(
        r"(?i)\b(?:OBC|अन्य\s*पिछड़ा|other\s*backward|A\.?\s*P\.?\s*V\.?|"
        r"अ\.?\s*पि\.?\s*व\.?)\b",
        blob,
    ):
        return "OBC"
    if re.search(r"(?i)\b(?:SC|अनुसूचित\s*जाति|scheduled\s*caste)\b", blob):
        return "SC"
    if re.search(r"(?i)\b(?:UR|unreserved|general|सामान्य|अनारक्षित)\b", blob):
        return "UR"
    return (caste or "").strip() or "Unknown"


def _detect_cg_domicile(text: str, address: str) -> bool | None:
    blob = f"{text}\n{address}"
    if re.search(
        r"(?i)domicile|निवास\s*प्रमाण|छत्तीसगढ़|chhattisgarh|chattisgarh|"
        r"c\.?\s*g\.?\s*domicile|permanent\s*resident\s*of\s*chhattisgarh",
        blob,
    ):
        return True
    if re.search(
        r"(?i)\b(?:narayanpur|kanker|bastar|jagdalpur|raigarh|bilaspur|"
        r"raipur|durg|rajnandgaon|kondagaon|dantewada|sukma|bijapur|"
        r"kawardha|mahasamund|balod|bemetara|gariyaband|mungeli|"
        r"surguja|ambikapur|korba|janjgir)\b",
        blob,
    ):
        return True
    if len(blob) < 200:
        return None
    if re.search(r"(?i)\b(?:bihar|jharkhand|odisha|orissa|up\b|uttar\s*pradesh|"
                 r"madhya\s*pradesh|maharashtra|west\s*bengal)\b", blob) and not re.search(
        r"(?i)chhattisgarh|छत्तीसगढ़", blob
    ):
        return False
    return None


def _has_10th(text: str, applicant: Applicant) -> bool | None:
    for edu in applicant.education:
        klass = (edu.class_name or "").lower()
        if re.search(r"(?i)10th|class\s*x\b|high\s*school|matriculation|ssc", klass):
            return True
    if re.search(
        r"(?i)(?:10th|class\s*x\b|high\s*school|matriculation|ssc|"
        r"highschool|हाई\s*स्कूल|दसवीं)",
        text,
    ):
        return True
    if len(text) < 200:
        return None
    # Higher quals imply 10th
    if re.search(r"(?i)\b(?:12th|graduation|graduate|B\.?\s*A\.?|B\.?\s*Sc|"
                 r"B\.?\s*Com|M\.?\s*A\.?|M\.?\s*Sc|10\+2|intermediate)\b", text):
        return True
    return False


def _has_12th(text: str, applicant: Applicant) -> bool | None:
    for edu in applicant.education:
        klass = (edu.class_name or "").lower()
        if re.search(
            r"(?i)12th|class\s*xii|intermediate|higher\s*secondary|10\+2|hssc",
            klass,
        ):
            return True
    if re.search(
        r"(?i)(?:12th|class\s*xii|intermediate|higher\s*secondary|10\+2|"
        r"hssc|उच्चतर\s*माध्यमिक|बारहवीं)",
        text,
    ):
        return True
    if len(text) < 200:
        return None
    if re.search(r"(?i)\b(?:graduation|graduate|B\.?\s*A\.?|B\.?\s*Sc|"
                 r"B\.?\s*Com|BCA|B\.?\s*Tech)\b", text):
        return True
    return False


def _has_graduation(text: str, applicant: Applicant) -> bool | None:
    for edu in applicant.education:
        klass = (edu.class_name or "").lower()
        if re.search(
            r"(?i)graduat|bachelor|B\.?\s*A\.?\b|B\.?\s*Sc|B\.?\s*Com|"
            r"BCA|B\.?\s*Tech|B\.?\s*E\.?\b|UG\b",
            klass,
        ):
            return True
    if re.search(
        r"(?i)(?:bachelor|graduation|graduate|B\.?\s*A\.?\b|B\.?\s*Sc|"
        r"B\.?\s*Com|BCA|B\.?\s*Tech|B\.?\s*E\.?\b|स्नातक)",
        text,
    ):
        return True
    if len(text) < 200:
        return None
    return False


def _has_relevant_lab_subject(text: str, pattern: str) -> bool | None:
    if re.search(rf"(?i)(?:{pattern})", text):
        return True
    if len(text) < 250:
        return None
    return False


def _has_computer_diploma(text: str) -> bool | None:
    if re.search(
        r"(?i)(?:computer|PGDCA|DCA|RS-CIT|CCC|O\s*level|"
        r"one[- ]year.*(?:computer|diploma)|diploma.*computer|"
        r"कम्प्यूटर.*डिप्लोमा|डिप्लोमा.*कम्प्यूटर)",
        text,
    ):
        return True
    if len(text) < 250:
        return None
    return False


def _has_mom_diploma(text: str) -> bool | None:
    if re.search(
        r"(?i)modern\s*office\s*management|\bMOM\b|"
        r"आधुनिक\s*कार्यालय",
        text,
    ):
        return True
    return None  # optional path if graduate


def _has_typing(text: str, min_keys: int) -> bool | None:
    # Explicit key-depression figures
    for match in re.finditer(
        r"(?i)(\d{1,2}[,.]?\d{3})\s*(?:key|kdph|depress)",
        text,
    ):
        raw = match.group(1).replace(",", "").replace(".", "")
        try:
            if int(raw) >= min_keys:
                return True
        except ValueError:
            continue
    if re.search(
        rf"(?i)typing.{{0,40}}(?:{min_keys}|{min_keys // 1000}\s*,\s*000|"
        rf"hindi.{{0,20}}english|english.{{0,20}}hindi)",
        text,
    ):
        return True
    if re.search(r"(?i)typing\s*(?:certificate|speed|test)|मुद्रलेखन|टंकण", text):
        # Found typing evidence but speed unclear
        return None
    if len(text) < 250:
        return None
    return False


def _education_summary(applicant: Applicant, text: str) -> str:
    parts: list[str] = []
    for edu in applicant.education[:6]:
        bits = [x for x in (edu.class_name, edu.board_or_university, edu.percentage) if x]
        if bits:
            parts.append(" / ".join(bits))
    if parts:
        return "; ".join(parts)[:320]
    match = re.search(
        r"(?i).{0,10}(?:B\.?\s*Sc|B\.?\s*A|B\.?\s*Com|12th|10th|"
        r"graduation|intermediate|high\s*school).{0,80}",
        text,
    )
    if match:
        return re.sub(r"\s+", " ", match.group(0)).strip()[:320]
    return ""


def _experience_summary(applicant: Applicant, text: str) -> str:
    parts = []
    for exp in applicant.experiences:
        bits = [x for x in (exp.organization, exp.role, exp.duration) if x]
        if bits:
            parts.append(" — ".join(bits))
    if parts:
        return "; ".join(parts)[:300]
    match = re.search(
        r"(?i).{0,15}(?:experience|worked|working|lab|office|library|"
        r"peon|attendant|technician).{0,100}",
        text,
    )
    if match:
        return re.sub(r"\s+", " ", match.group(0)).strip()[:300]
    return ""


def _max_age_allowed(
    *,
    cg_domicile: bool | None,
    category: str,
    woman: bool | None,
) -> int:
    max_age = BASE_MAX_AGE
    if cg_domicile:
        max_age += 5
    if category.upper() in {"ST", "OBC", "SC"}:
        # Terms mention ST and OBC explicitly (+5). SC often treated similarly;
        # mark SC with same +5 for screening (verify against terms if disputed).
        max_age += 5
    if woman:
        max_age += 10
    return min(max_age, ABSOLUTE_MAX_AGE)


def evaluate_qualification(
    post: str,
    text: str,
    applicant: Applicant,
) -> tuple[bool | None, list[str], str]:
    """Return (ok, reasons, education summary)."""
    reasons: list[str] = []
    edu_sum = _education_summary(applicant, text)
    has_10 = _has_10th(text, applicant)
    has_12 = _has_12th(text, applicant)
    has_grad = _has_graduation(text, applicant)

    if post in {POST_PEON, POST_SWEEPER, POST_GUARD}:
        if has_10 is True:
            return True, [], edu_sum or "10th / High School evidenced"
        if has_10 is None:
            reasons.append("10th / High School pass not clearly readable — verify")
            return None, reasons, edu_sum
        reasons.append("High School (10th) pass not found — essential for this post")
        return False, reasons, edu_sum

    if post == POST_BOOK:
        if has_12 is True:
            return True, [], edu_sum or "10+2 evidenced"
        if has_12 is None:
            reasons.append("Higher Secondary (10+2) not clearly readable — verify")
            return None, reasons, edu_sum
        reasons.append("Higher Secondary (10+2) not found — essential for Book Lifter")
        return False, reasons, edu_sum

    if post == POST_LAB_ATT:
        if has_12 is not True:
            if has_12 is None:
                reasons.append("10+2 not clearly readable — verify")
                return None, reasons, edu_sum
            reasons.append("Higher Secondary (10+2) not found — essential for Lab Attendant")
            return False, reasons, edu_sum
        subject_ok = _has_relevant_lab_subject(text, LAB_ATT_SUBJECTS)
        if subject_ok is True:
            return True, [], edu_sum
        if subject_ok is None:
            reasons.append(
                "10+2 found but related science subject "
                "(Physics/Chemistry/Zoology/Geography/Home Science/CS) not confirmed"
            )
            return None, reasons, edu_sum
        reasons.append(
            "Related subject at 10+2 (Physics/Chemistry/Zoology/Geography/"
            "Home Science/Computer Science) not found"
        )
        return False, reasons, edu_sum

    if post == POST_LAB_TECH:
        if has_grad is not True:
            if has_grad is None:
                reasons.append("Graduation not clearly readable — verify")
                return None, reasons, edu_sum
            reasons.append("Graduation not found — essential for Lab Technician")
            return False, reasons, edu_sum
        subject_ok = _has_relevant_lab_subject(text, LAB_TECH_SUBJECTS)
        if subject_ok is True:
            return True, [], edu_sum
        if subject_ok is None:
            reasons.append(
                "Graduation found but related lab subject as compulsory "
                "paper not clearly confirmed — verify marksheet"
            )
            return None, reasons, edu_sum
        reasons.append(
            "Related lab subject at graduation "
            "(Physics/Chemistry/Zoology/Botany/Geography/Home Science/"
            "Anthropology/Psychology/Geology/CS/Military Science/IT) not found"
        )
        return False, reasons, edu_sum

    if post in {POST_DEO, POST_AG3}:
        typing_need = 8000 if post == POST_DEO else 5000
        path_grad = has_grad is True
        path_12_mom = has_12 is True and _has_mom_diploma(text) is True
        edu_path_ok: bool | None
        if path_grad or path_12_mom:
            edu_path_ok = True
        elif has_grad is None and has_12 is None:
            edu_path_ok = None
            reasons.append(
                "Graduation or (10+2 + MOM diploma) path not clearly readable"
            )
        elif has_grad is False and not path_12_mom:
            if has_12 is True and _has_mom_diploma(text) is None:
                edu_path_ok = None
                reasons.append(
                    "10+2 found but Modern Office Management (MOM) diploma "
                    "not confirmed (required if not a graduate)"
                )
            else:
                edu_path_ok = False
                reasons.append(
                    "Need Graduation OR (10+2 + MOM diploma from CG polytechnic)"
                )
        else:
            edu_path_ok = None
            reasons.append("Education path for DEO/AG-03 needs certificate verification")

        comp = _has_computer_diploma(text)
        typing = _has_typing(text, typing_need)

        if comp is False:
            reasons.append("One-year computer diploma / computer certificate not found")
        elif comp is None:
            reasons.append("Computer diploma/certificate not clearly readable — verify")

        if typing is False:
            reasons.append(
                f"Hindi & English typing certificate "
                f"({typing_need} key depressions/hour) not found"
            )
        elif typing is None:
            reasons.append(
                f"Typing certificate found or partial — confirm "
                f"{typing_need} key depressions/hour (Hindi & English)"
            )

        checks = [edu_path_ok, comp, typing]
        if any(c is False for c in checks):
            return False, reasons, edu_sum
        if any(c is None for c in checks):
            return None, reasons, edu_sum
        return True, [], edu_sum

    # Unknown post — review
    reasons.append("Applied post not clear from filename — classify manually")
    return None, reasons, edu_sum


def _cached_extract(paths: list[Path]) -> str:
    """Extract group text with an on-disk cache keyed by file fingerprints."""
    TEXT_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    digests = []
    for path in paths:
        try:
            digests.append(_file_fingerprint(path))
        except OSError:
            digests.append(str(path))
    cache_key = hashlib.md5("|".join(digests).encode("utf-8")).hexdigest()
    cache_path = TEXT_CACHE_DIR / f"{cache_key}.txt"
    if cache_path.is_file():
        return cache_path.read_text(encoding="utf-8", errors="replace")
    text = extract_group_text(paths, ocr_enabled=True)
    cache_path.write_text(text, encoding="utf-8", errors="replace")
    return text


def detect_post_from_text(text: str) -> str:
    """Infer applied post from application form content when filename is unclear."""
    rules: list[tuple[str, str]] = [
        (r"(?i)data\s*entry\s*operat|डाटा\s*एंट्री|डेटा\s*एंट्री", POST_DEO),
        (
            r"(?i)lab(?:oratory)?\s*technician|प्रयोगशाला\s*तकनीशियन|"
            r"prayogshala\s*technician",
            POST_LAB_TECH,
        ),
        (
            r"(?i)lab(?:oratory)?\s*attendant|प्रयोगशाला\s*परिचारक|"
            r"prayogshala\s*paricharak",
            POST_LAB_ATT,
        ),
        (
            r"(?i)assistant\s*grade\s*-?\s*0?3|sahayak\s*(?:varg|barga|grade)|"
            r"सहायक\s*वर्ग",
            POST_AG3,
        ),
        (r"(?i)book\s*lift|बुक\s*लिफ्ट", POST_BOOK),
        (r"(?i)\bpeon\b|bhritya|भृत्य", POST_PEON),
        (r"(?i)\bsweeper\b|स्वीपर|safai", POST_SWEEPER),
        (r"(?i)chowkidar|chaukidar|watchman|चौकीदार|security\s*guard", POST_GUARD),
    ]
    for pattern, post in rules:
        if re.search(pattern, text):
            return post
    return POST_UNKNOWN


def evaluate_candidate(key: GroupKey, paths: list[Path]) -> EligibilityResult:
    source = "; ".join(_source_label(p) for p in paths) if paths else key.person
    post = key.post if key.post != POST_UNKNOWN else (
        detect_post_from_filename(paths[0]) if paths else POST_UNKNOWN
    )
    guessed = re.sub(r"\s+", " ", key.person).title()

    if not paths:
        return EligibilityResult(
            name=guessed,
            applied_post=post,
            phone="",
            fathers_name="",
            caste="",
            gender_hint="",
            dob="",
            age="",
            address="",
            education_summary="",
            qualification_ok=None,
            cg_domicile_ok=None,
            age_ok=None,
            max_age_allowed="",
            experience_summary="",
            status="REVIEW",
            reasons=["No application documents attached"],
            source=source,
            raw_text_chars=0,
        )

    try:
        text = _cached_extract(paths)
    except Exception as exc:  # noqa: BLE001
        return EligibilityResult(
            name=guessed,
            applied_post=post,
            phone="",
            fathers_name="",
            caste="",
            gender_hint="",
            dob="",
            age="",
            address="",
            education_summary="",
            qualification_ok=None,
            cg_domicile_ok=None,
            age_ok=None,
            max_age_allowed="",
            experience_summary="",
            status="REVIEW",
            reasons=[f"Scanned/unreadable — OCR failed ({exc})"],
            source=source,
            raw_text_chars=0,
        )

    if post == POST_UNKNOWN:
        post = detect_post_from_text(text)

    seeded = f"{guessed}\n{text}"
    applicant = extract_applicant_locally(seeded)
    junk_name = bool(
        not applicant.applicant_name
        or re.fullmatch(
            r"(?i)yes|no|n/?a|nil|none|mrkm\.?|smt\.?|dr\.?|of|the|and|name|"
            r"of\s+the|of\s+examination|name\s+of\s+examination|examination",
            applicant.applicant_name.strip(),
        )
        or len(applicant.applicant_name.strip()) <= 2
        or len(applicant.applicant_name.split()) > 10
        or re.search(
            r"(?i)block\s*letter|application|mrkm|resume|examination|"
            r"^of\s+|name\s+of",
            applicant.applicant_name,
        )
    )
    if junk_name:
        applicant.applicant_name = guessed
    if applicant.applicant_name and " " not in applicant.applicant_name:
        spaced = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", applicant.applicant_name)
        if spaced != applicant.applicant_name:
            applicant.applicant_name = spaced
    applicant.applicant_name = re.sub(
        r"\s*[-_]+\s*$", "", applicant.applicant_name or guessed
    ).strip()

    if not applicant.date_of_birth:
        dob_match = re.search(
            r"(?i)(?:date\s+of\s+birth|d\.?\s*o\.?\s*b\.?|dob)\s*[:|]?\s*"
            r"(\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4}"
            r"|\d{1,2}(?:st|nd|rd|th)?\s*[-\s]*[A-Za-z]+\s*[-\s]*\d{4})",
            text,
        )
        if dob_match:
            applicant.date_of_birth = dob_match.group(1)

    woman = _detect_woman(applicant.applicant_name or guessed, text, applicant.caste or "")
    category = _detect_category(applicant.caste or "", text)
    cg = _detect_cg_domicile(text, applicant.address or "")
    age = _age_on(applicant.date_of_birth)
    max_age = _max_age_allowed(cg_domicile=cg is True, category=category, woman=woman)

    qual_ok, qual_reasons, edu_sum = evaluate_qualification(post, text, applicant)
    reasons: list[str] = list(qual_reasons)

    if cg is True:
        cg_ok: bool | None = True
    elif cg is False:
        cg_ok = False
        reasons.append("Chhattisgarh domicile / residence not evidenced")
    else:
        cg_ok = None
        reasons.append("CG domicile / residence certificate not clearly confirmed")

    if age is None:
        age_ok: bool | None = None
        reasons.append("Date of birth missing — age as on 01/01/2026 not verified")
    else:
        age_ok = BASE_MIN_AGE <= age <= max_age
        if age < BASE_MIN_AGE:
            reasons.append(f"Age {age} below minimum 18 years as on 01/01/2026")
        elif age > max_age:
            reasons.append(
                f"Age {age} exceeds maximum {max_age} years as on 01/01/2026 "
                f"(base 35 + relaxations; absolute cap {ABSOLUTE_MAX_AGE})"
            )

    hard_fail = (qual_ok is False) or (cg_ok is False) or (age_ok is False)
    needs_review = (qual_ok is None) or (cg_ok is None) or (age_ok is None)

    if hard_fail:
        status = "NOT ELIGIBLE"
    elif needs_review:
        status = "REVIEW"
        if not reasons:
            reasons.append("Manual verification of certificates recommended")
    else:
        status = "ELIGIBLE"
        reasons = ["Meets essential qualifications on available documents"]

    gender_hint = (
        "Female" if woman is True else "Male" if woman is False else "Unknown"
    )

    return EligibilityResult(
        name=applicant.applicant_name or guessed,
        applied_post=post,
        phone=applicant.phone_number or "",
        fathers_name=applicant.fathers_name or "",
        caste=category if category != "Unknown" else (applicant.caste or ""),
        gender_hint=gender_hint,
        dob=applicant.date_of_birth or "",
        age="" if age is None else str(age),
        address=(applicant.address or "").replace("\n", ", ")[:200],
        education_summary=edu_sum,
        qualification_ok=qual_ok,
        cg_domicile_ok=cg_ok,
        age_ok=age_ok,
        max_age_allowed=str(max_age),
        experience_summary=_experience_summary(applicant, text),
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


def _sanitize_excel(value: object) -> object:
    """Strip control chars that openpyxl rejects in cell values."""
    if not isinstance(value, str):
        return value
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", value)


def build_workbook(results: list[EligibilityResult]) -> Workbook:
    wb = Workbook()
    cover = wb.active
    cover.title = "1. Criteria & Summary"
    cover["A1"] = "Class 3 & Class 4 — Non-Teaching Shortlist Screening"
    cover["A1"].font = TITLE_FONT
    cover["A2"] = (
        "Ramakrishna Mission Vivekananda College, Narayanpur — "
        "Non-Teaching (Class III / IV) contract posts — 2026"
    )
    cover["A2"].font = SUBTITLE_FONT
    cover["A3"] = (
        "Source: College Non-Teaching terms & conditions PDF "
        "(combined: Class 3 and Class 4 + College Employee Selection\\Class 3 and Class 4)"
    )
    cover["A3"].font = SUBTITLE_FONT

    cover["A5"] = "Essential eligibility (by post)"
    cover["A5"].font = SECTION_FONT
    criteria = [
        (
            "1",
            POST_LAB_TECH,
            "Graduate with related lab subject as compulsory "
            "(Physics/Chem/Zoo/Botany/Geo/Home Sc/Anthro/Psych/Geology/CS/"
            "Military Sc/IT). Desirable: Hindi typing. Level-06 ₹23,350. "
            "Posts: 5 (2 UR, 2 ST, 1 OBC)",
        ),
        (
            "2",
            POST_DEO,
            "Graduate OR (10+2 + MOM diploma) + 1-year computer diploma + "
            "Hindi & English typing 8,000 key depressions/hour. "
            "Level-06 ₹23,350. Posts: 1 UR",
        ),
        (
            "3",
            POST_AG3,
            "Graduate OR (10+2 + MOM diploma) + 1-year computer diploma + "
            "Hindi & English typing 5,000 key depressions/hour. "
            "Level-04 ₹18,000. Posts: 1 UR",
        ),
        (
            "4",
            POST_LAB_ATT,
            "10+2 with related subject (Physics/Chem/Zoo/Geo/Home Sc/CS). "
            "Desirable: lab attendant certificate & equipment experience. "
            "Level-03 ₹16,615. Posts: 5 (2 UR, 2 ST, 1 OBC)",
        ),
        (
            "5",
            POST_BOOK,
            "10+2 pass. Desirable: Library Science certificate/diploma, "
            "computer & library knowledge, college/university library experience. "
            "Level-01 ₹14,400. Posts: 1 UR",
        ),
        (
            "6",
            POST_PEON,
            "High School (10th) pass. Level-01 ₹14,400. Posts: 2 (1 UR, 1 ST)",
        ),
        (
            "7",
            POST_SWEEPER,
            "High School (10th) pass. Level-01 ₹14,400. Posts: 1 UR",
        ),
        (
            "8",
            POST_GUARD,
            "High School (10th) pass. Level-01 ₹14,400. Posts: 1 UR",
        ),
        (
            "Age",
            "All posts",
            "Min 18 / Max 35 as on 01/01/2026. CG domicile +5; ST/OBC +5; "
            "Women +10; absolute maximum with all relaxations: 45. "
            "Must be Chhattisgarh resident.",
        ),
    ]
    cover["A6"] = "Code"
    cover["B6"] = "Post / Rule"
    cover["C6"] = "Requirement"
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

    summary_row = 18
    cover.cell(row=summary_row, column=1, value="Screening summary").font = SECTION_FONT
    cover.cell(row=summary_row + 1, column=1, value="Total applications screened")
    cover.cell(row=summary_row + 1, column=2, value=len(results))
    cover.cell(row=summary_row + 2, column=1, value="ELIGIBLE (green)")
    cover.cell(row=summary_row + 2, column=2, value=len(eligible))
    cover.cell(row=summary_row + 2, column=1).fill = GREEN_FILL
    cover.cell(row=summary_row + 2, column=1).font = GREEN_FONT
    cover.cell(row=summary_row + 2, column=2).fill = GREEN_FILL
    cover.cell(row=summary_row + 2, column=2).font = GREEN_FONT
    cover.cell(row=summary_row + 3, column=1, value="REVIEW (amber)")
    cover.cell(row=summary_row + 3, column=2, value=len(review))
    cover.cell(row=summary_row + 3, column=1).fill = AMBER_FILL
    cover.cell(row=summary_row + 3, column=1).font = AMBER_FONT
    cover.cell(row=summary_row + 3, column=2).fill = AMBER_FILL
    cover.cell(row=summary_row + 3, column=2).font = AMBER_FONT
    cover.cell(row=summary_row + 4, column=1, value="NOT ELIGIBLE (red)")
    cover.cell(row=summary_row + 4, column=2, value=len(not_el))
    cover.cell(row=summary_row + 4, column=1).fill = RED_FILL
    cover.cell(row=summary_row + 4, column=1).font = RED_FONT
    cover.cell(row=summary_row + 4, column=2).fill = RED_FILL
    cover.cell(row=summary_row + 4, column=2).font = RED_FONT

    cover.cell(row=summary_row + 6, column=1, value="By post").font = SECTION_FONT
    cover.cell(row=summary_row + 7, column=1, value="Post")
    cover.cell(row=summary_row + 7, column=2, value="Total")
    cover.cell(row=summary_row + 7, column=3, value="Eligible")
    cover.cell(row=summary_row + 7, column=4, value="Review")
    cover.cell(row=summary_row + 7, column=5, value="Not Eligible")
    _style_header(cover, summary_row + 7, 5)
    for i, post in enumerate(ALL_POSTS + [POST_UNKNOWN], start=summary_row + 8):
        subset = [r for r in results if r.applied_post == post]
        if not subset and post == POST_UNKNOWN:
            continue
        cover.cell(row=i, column=1, value=post)
        cover.cell(row=i, column=2, value=len(subset))
        cover.cell(
            row=i, column=3, value=sum(1 for r in subset if r.status == "ELIGIBLE")
        )
        cover.cell(
            row=i, column=4, value=sum(1 for r in subset if r.status == "REVIEW")
        )
        cover.cell(
            row=i,
            column=5,
            value=sum(1 for r in subset if r.status == "NOT ELIGIBLE"),
        )

    note_row = summary_row + 8 + len(ALL_POSTS) + 2
    cover.cell(
        row=note_row,
        column=1,
        value=(
            "Green = call for skill/written test on document evidence. "
            "Amber = OCR/certificate verification needed. "
            "Red = fails essential criteria on available documents. "
            "Final appointment requires original certificate verification. "
            "OCR used Tesseract + OpenCV for scanned PDFs/images."
        ),
    )
    cover.cell(row=note_row, column=1).font = SUBTITLE_FONT
    cover.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=7)
    _autosize(cover, 55)
    cover.column_dimensions["C"].width = 78

    headers = [
        "SL",
        "STATUS",
        "NAME",
        "APPLIED POST",
        "FATHERS NAME",
        "CASTE / CATEGORY",
        "GENDER HINT",
        "DATE OF BIRTH",
        "AGE ON 01/01/2026",
        "MAX AGE ALLOWED",
        "Phone/Mobile No.",
        "ADDRESS",
        "EDUCATION (summary)",
        "Qualification OK?",
        "CG Domicile OK?",
        "Age OK?",
        "EXPERIENCE (summary)",
        "Eligibility remarks",
        "SOURCE FILE",
        "OCR chars",
    ]

    def write_candidate_sheet(title: str, rows: list[EligibilityResult]) -> None:
        ws = wb.create_sheet(title[:31])
        ws["A1"] = title
        ws["A1"].font = TITLE_FONT
        ws.merge_cells("A1:T1")
        ws["A2"] = f"Rows: {len(rows)}  |  Class 3 & Class 4 shortlisting"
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
                item.gender_hint,
                item.dob,
                item.age,
                item.max_age_allowed,
                item.phone,
                item.address,
                item.education_summary,
                _yes_no_check(item.qualification_ok),
                _yes_no_check(item.cg_domicile_ok),
                _yes_no_check(item.age_ok),
                item.experience_summary,
                "; ".join(item.reasons),
                item.source,
                item.raw_text_chars,
            ]
            for col, value in enumerate(values, start=1):
                ws.cell(row=r, column=col, value=_sanitize_excel(value))
            _apply_status_row(ws, r, len(headers), item.status)
            ws.row_dimensions[r].height = 45
        _autosize(ws, 36)
        ws.column_dimensions["C"].width = 28
        ws.column_dimensions["L"].width = 28
        ws.column_dimensions["M"].width = 32
        ws.column_dimensions["R"].width = 42

    order = {"ELIGIBLE": 0, "REVIEW": 1, "NOT ELIGIBLE": 2}
    ranked = sorted(
        results,
        key=lambda x: (order.get(x.status, 9), x.applied_post, x.name.lower()),
    )
    write_candidate_sheet("2. All Candidates", ranked)
    write_candidate_sheet("3. Eligible (Green)", eligible)
    write_candidate_sheet("4. Review (Amber)", review)
    write_candidate_sheet("5. Not Eligible (Red)", not_el)

    for post in ALL_POSTS:
        subset = [r for r in ranked if r.applied_post == post]
        if subset:
            short = {
                POST_LAB_TECH: "6. Lab Technician",
                POST_DEO: "7. Data Entry Op",
                POST_AG3: "8. Assistant Gr-03",
                POST_LAB_ATT: "9. Lab Attendant",
                POST_BOOK: "10. Book Lifter",
                POST_PEON: "11. Peon",
                POST_SWEEPER: "12. Sweeper",
                POST_GUARD: "13. Chowkidar",
            }[post]
            write_candidate_sheet(short, subset)

    unknown = [r for r in ranked if r.applied_post == POST_UNKNOWN]
    if unknown:
        write_candidate_sheet("14. Post Unclear", unknown)

    return wb


def build_ledger_applicants(
    groups: dict[GroupKey, list[Path]],
) -> list[Applicant]:
    applicants: list[Applicant] = []
    for key, paths in sorted(groups.items(), key=lambda kv: (kv[0].post, kv[0].person)):
        guessed = re.sub(r"\s+", " ", key.person).title()
        post = key.post
        source = "; ".join(_source_label(p) for p in paths) if paths else key.person
        try:
            if not paths:
                raise RuntimeError("No application documents attached")
            text = _cached_extract(paths)
            applicant = extract_applicant_locally(f"{guessed}\n{text}")
            if not applicant.applicant_name:
                applicant.applicant_name = guessed
            junk = bool(
                re.search(
                    r"(?i)examination|curriculum|vitae|^of\s+|name\s+of|resume",
                    applicant.applicant_name or "",
                )
                or re.fullmatch(
                    r"(?i)of|the|and|name|of\s+the",
                    (applicant.applicant_name or "").strip(),
                )
            )
            if junk:
                applicant.applicant_name = guessed
            applicant.source_pdf = f"[{post}] {source}"
        except Exception:  # noqa: BLE001
            applicant = Applicant(
                applicant_name=guessed,
                source_pdf=f"[{post}] {source} [SCANNED/OCR REQUIRED]",
            )
        applicants.append(applicant)
    return applicants


def _source_label(path: Path) -> str:
    parts = path.parts
    if "College Employee Selection" in parts:
        idx = parts.index("College Employee Selection")
        return str(Path(*parts[idx:]))
    if "Class 3 and Class 4" in parts:
        return path.name
    if "_tmp_class3_class4_extracts" in parts:
        idx = parts.index("_tmp_class3_class4_extracts")
        return "extracted/" + str(Path(*parts[idx + 1 :]))
    return path.name


CHECKPOINT_JSON = Path(
    r"D:\Projects\college_applicants\data\output\_tmp_class3_class4_checkpoint.json"
)


def _result_to_dict(item: EligibilityResult) -> dict:
    return {
        "name": item.name,
        "applied_post": item.applied_post,
        "phone": item.phone,
        "fathers_name": item.fathers_name,
        "caste": item.caste,
        "gender_hint": item.gender_hint,
        "dob": item.dob,
        "age": item.age,
        "address": item.address,
        "education_summary": item.education_summary,
        "qualification_ok": item.qualification_ok,
        "cg_domicile_ok": item.cg_domicile_ok,
        "age_ok": item.age_ok,
        "max_age_allowed": item.max_age_allowed,
        "experience_summary": item.experience_summary,
        "status": item.status,
        "reasons": item.reasons,
        "source": item.source,
        "raw_text_chars": item.raw_text_chars,
        "person_key": "",
        "post_key": item.applied_post,
    }


def _dict_to_result(data: dict) -> EligibilityResult:
    return EligibilityResult(
        name=data.get("name", ""),
        applied_post=data.get("applied_post", POST_UNKNOWN),
        phone=data.get("phone", ""),
        fathers_name=data.get("fathers_name", ""),
        caste=data.get("caste", ""),
        gender_hint=data.get("gender_hint", ""),
        dob=data.get("dob", ""),
        age=data.get("age", ""),
        address=data.get("address", ""),
        education_summary=data.get("education_summary", ""),
        qualification_ok=data.get("qualification_ok"),
        cg_domicile_ok=data.get("cg_domicile_ok"),
        age_ok=data.get("age_ok"),
        max_age_allowed=data.get("max_age_allowed", ""),
        experience_summary=data.get("experience_summary", ""),
        status=data.get("status", "REVIEW"),
        reasons=list(data.get("reasons") or []),
        source=data.get("source", ""),
        raw_text_chars=int(data.get("raw_text_chars") or 0),
    )


def _group_cache_key(key: GroupKey, paths: list[Path]) -> str:
    digests = []
    for path in paths:
        try:
            digests.append(_file_fingerprint(path))
        except OSError:
            digests.append(str(path))
    raw = f"{key.person}|{key.post}|" + "|".join(digests)
    return hashlib.md5(raw.encode("utf-8")).hexdigest()


def main() -> None:
    import json

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )
    OUTPUT_COPY.parent.mkdir(parents=True, exist_ok=True)
    ZIP_EXTRACT_ROOT.mkdir(parents=True, exist_ok=True)
    TEXT_CACHE_DIR.mkdir(parents=True, exist_ok=True)

    groups = discover_groups(FOLDERS)
    print(f"Groups: {len(groups)} from {len(FOLDERS)} folders")
    by_post: dict[str, int] = defaultdict(int)
    for key in groups:
        by_post[key.post] += 1
    for post, count in sorted(by_post.items(), key=lambda x: -x[1]):
        print(f"  {post}: {count}")

    checkpoint: dict[str, dict] = {}
    if CHECKPOINT_JSON.is_file():
        try:
            checkpoint = json.loads(
                CHECKPOINT_JSON.read_text(encoding="utf-8", errors="replace")
            )
            print(f"Resuming from checkpoint: {len(checkpoint)} done")
        except (OSError, json.JSONDecodeError) as exc:
            logger.warning("Could not read checkpoint: %s", exc)
            checkpoint = {}

    results: list[EligibilityResult] = []
    ordered = sorted(groups.items(), key=lambda kv: (kv[0].post, kv[0].person))
    for i, (key, paths) in enumerate(ordered, start=1):
        cache_id = _group_cache_key(key, paths)
        print(f"[{i}/{len(groups)}] {key.post} :: {key.person} ({len(paths)} files)")
        if cache_id in checkpoint:
            result = _dict_to_result(checkpoint[cache_id])
            results.append(result)
            print(f"    → {result.status} (cached)")
            continue
        try:
            result = evaluate_candidate(key, paths)
        except Exception as exc:  # noqa: BLE001
            logger.exception("Failed evaluating %s / %s", key.post, key.person)
            result = EligibilityResult(
                name=re.sub(r"\s+", " ", key.person).title(),
                applied_post=key.post,
                phone="",
                fathers_name="",
                caste="",
                gender_hint="",
                dob="",
                age="",
                address="",
                education_summary="",
                qualification_ok=None,
                cg_domicile_ok=None,
                age_ok=None,
                max_age_allowed="",
                experience_summary="",
                status="REVIEW",
                reasons=[f"Processing error: {exc}"],
                source="; ".join(_source_label(p) for p in paths),
                raw_text_chars=0,
            )
        results.append(result)
        payload = _result_to_dict(result)
        payload["person_key"] = key.person
        payload["post_key"] = key.post
        checkpoint[cache_id] = payload
        if i % 5 == 0 or i == len(groups):
            CHECKPOINT_JSON.write_text(
                json.dumps(checkpoint, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            print(f"    checkpoint saved ({len(checkpoint)} entries)")
        print(f"    → {result.status} ({result.raw_text_chars} chars)")

    ledger_applicants = build_ledger_applicants(groups)
    export_ledger_csv(ledger_applicants, LEDGER_CSV, age_as_of=AGE_AS_OF)
    export_ledger_csv(ledger_applicants, LEDGER_COPY, age_as_of=AGE_AS_OF)
    print(f"Ledger: {LEDGER_COPY}")

    wb = build_workbook(results)
    wb.save(OUTPUT)
    wb.save(OUTPUT_COPY)
    try:
        wb.save(OUTPUT_CES)
    except OSError as exc:
        logger.warning("Could not write %s: %s", OUTPUT_CES, exc)
    print(f"Shortlist: {OUTPUT_COPY}")

    for status in ("ELIGIBLE", "REVIEW", "NOT ELIGIBLE"):
        items = [r for r in results if r.status == status]
        print(f"{status}: {len(items)}")
        for item in items:
            print(f"  - [{item.applied_post}] {item.name}")


if __name__ == "__main__":
    main()
