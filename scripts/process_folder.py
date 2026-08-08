"""Batch-process a folder of applicant files into the ledger CSV format."""

from __future__ import annotations

import argparse
import hashlib
import logging
import re
import sys
from collections import defaultdict
from datetime import date
from pathlib import Path

from src.config import load_settings
from src.exporters.ledger_csv import DEFAULT_AGE_AS_OF, export_ledger_csv
from src.extractor.local_extractor import extract_applicant_locally
from src.extractor.office_reader import extract_docx_text, extract_image_text
from src.extractor.pdf_reader import PdfReadError, extract_pdf_text
from src.models import Applicant
from src.utils.logging_setup import setup_logging

logger = logging.getLogger(__name__)

# Cache OCR/plaintext extractions across ledger + shortlist passes
_TEXT_CACHE: dict[str, str] = {}
_OCR_CACHE_DIR = Path(__file__).resolve().parents[1] / "data" / "output" / "_ocr_cache"

SUPPORTED_SUFFIXES = {
    ".pdf",
    ".docx",
    ".doc",
    ".jpg",
    ".jpeg",
    ".png",
    ".tif",
    ".tiff",
}

# Subject tokens (also used after hyphens are normalized to spaces)
_SUBJECT_TOKEN = r"""
        comm(?:erce)?|com|
        botany|zoology|
        chemistry|chemisttry|chem|
        bio[- ]?tech(?:nology)?|biotech|
        micro[- ]?bio(?:logy)?|microbiology|\bmicro\b|\bmb\b|
        micro\s*\+\s*bio[- ]?tech|
        life\s*sciences?|
        political\s*science|pol\.?\s*sci(?:ence)?|pol\s*sc\b|polsci|political\s*sc\b|
        sociology|socio|
        philosophy|philo|
        geography|grography|\bgeo\b|
        history|
        hindi|
        english|
        computer\s*science|compsci|comp\s*sci|computersci|\bcs\b|
        physics|
        (?<![a-z])maths?(?![a-z])|mathematics|
        libri?arian|library|\blib\b|
        book[- ]?lift(?:er)?|
        lab[- ]?attend(?:ant)?|
        lab[- ]?asst|
        lab[- ]?technician|
        not[_\s-]*(?:mentioned|specified)|
        cv
"""

SUBJECT_SUFFIX_RE = re.compile(
    rf"""
    (?:\s*[-_]+\s*|\s+)
    (?:
        {_SUBJECT_TOKEN}
    )
    .*$
    """,
    re.IGNORECASE | re.VERBOSE,
)

SUBJECT_PREFIX_RE = re.compile(
    r"""^(?:
        physics|chemistry|chem|
        maths?|mathematics|
        computer\s*science|compsci|\bcs\b
    )[-_]+""",
    re.IGNORECASE | re.VERBOSE,
)


def detect_subjects_from_filenames(paths: list[Path]) -> str:
    """Return comma-separated applied subjects inferred from filenames."""
    found: list[str] = []
    mapping = [
        (r"botany", "Botany"),
        (r"zoology", "Zoology"),
        (r"bio[- ]?tech|biotechnology", "Biotechnology"),
        (r"micro[- ]?bio|microbiology|(?<![a-z])micro(?![a-z])|(?<![a-z])mb(?![a-z])", "Microbiology"),
        (r"chemistry|chemisttry|\bchem\b", "Chemistry"),
        (r"life\s*sciences?", "Life Science"),
        (r"political\s*science|pol\.?\s*sci(?:ence)?|pol\s*sc\b|polsci|political\s*sc\b", "Political Science"),
        (r"sociology|\bsocio\b", "Sociology"),
        (r"philosophy|\bphilo\b", "Philosophy"),
        (r"geography|grography|\bgeo\b", "Geography"),
        (r"history", "History"),
        (r"hindi", "Hindi"),
        (r"english", "English"),
        (r"computer\s*science|compsci|comp\s*sci|computersci|(?<![a-z])cs(?![a-z])", "Computer Science"),
        (r"physics", "Physics"),
        (r"(?<![a-z])maths?(?![a-z])|mathematics", "Mathematics"),
        (r"lab[- ]?technician", "Lab Technician"),
        (r"lab[- ]?attend(?:ant)?|lab[- ]?asst", "Lab Attendant"),
        (r"libri?arian|library|\blib\b|book[- ]?lift", "Librarian"),
        (r"comm(?:erce)?|\bcom\b", "Commerce"),
    ]
    for path in paths:
        name = path.name.lower()
        for pattern, label in mapping:
            if re.search(pattern, name) and label not in found:
                found.append(label)
    return ", ".join(found) if found else "Not specified"


def _file_fingerprint(path: Path) -> str:
    digest = hashlib.md5()
    with path.open("rb") as handle:
        while True:
            chunk = handle.read(1024 * 1024)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def applicant_key_from_filename(path: Path) -> str:
    """
    Group multi-page/duplicate files for the same person.

    Examples:
      'POSHAN SAHU - Commerce (1).pdf' -> 'poshan sahu'
      'Aditi Shriya  - Zoology.pdf' -> 'aditi shriya'
      'CV__Bibhas Mondal  - Chem.pdf' -> 'bibhas mondal'
      'Bhumika soni (Commerce) 1.pdf' -> 'bhumika soni'
      'Sohit Pandey-Resume.docx' -> 'sohit pandey'
      'Imran Meman Assistant Professor Commerce.pdf' -> 'imran meman'
      'Rajesh Dubey-Work Experience-Sociology.pdf' -> 'rajesh dubey'
    """
    stem = path.stem
    # Person name often appears in trailing parentheses on generic form titles
    paren_names = [
        m.strip()
        for m in re.findall(r"\(([^)]{2,60})\)", stem)
        if re.search(r"[A-Za-z]{3,}", m)
        and not re.search(
            r"(?i)commerce|botany|zoology|biotech|micro|chem|resume|"
            r"assistant|professor|contractual|application|\d+",
            m,
        )
    ]
    stem = re.sub(r"^cv[_/\s-]*", "", stem, flags=re.I)
    stem = re.sub(r"^resume[_/\s-]*", "", stem, flags=re.I)
    stem = re.sub(r"^dr\.?\s*", "", stem, flags=re.I)
    stem = SUBJECT_PREFIX_RE.sub("", stem)
    stem = re.sub(r"(?i)^cv\d+[_/\s-]*", "", stem)  # CV2026_LEKHRAM
    # Parenthetical markers: (Commerce), (1), (Assistant Professor), etc.
    stem = re.sub(r"\([^)]{0,60}\)", " ", stem)
    # Subject suffixes while separators still match SUBJECT_SUFFIX_RE
    stem = SUBJECT_SUFFIX_RE.sub("", stem)
    stem = stem.replace(".", " ").replace("_", " ").replace("-", " ")
    # Degree / attachment fragments that trail after the person name
    stem = re.sub(
        r"(?i)\s+(?:b\s*a|m\s*a|ph\s*d(?:\s+degree)?|"
        r"whatsapp\s+image|a+dhar(?:\s+card)?(?:\s+copy)?|"
        r"domicile(?:\s+certificate)?|educational(?:\s+documents?)?|"
        r"education|research\s+papers?|work\s+experience|"
        r"cg\s+govt\s+order(?:\s+for\s+allied\s+subjects?)?|"
        r"college\s+form(?:\s+application)?|high\s+mark|"
        r"curricul(?:um|am)\s+vitae|c\s+vitae(?:\s+and\s+certificates?\s+pdf)?|"
        r"image|photo|age|hs\s*pass|santu\s+big|"
        r"12th|10th|bachelor(?:\s*_?\s*certificate)?|"
        r"board(?:\s*_?\s*certificate)?|caste(?:\s*_?\s*certificate)?|"
        r"set(?:\s*_?\s*certificate)?|\bpg\b|exprience(?:\s+lab\s+rims)?|"
        r"lab\s+assistant|lab\s+asst|deo\s+post|bharitya\s+rk|"
        r"updated|docs|doc\s+for\s+ap)\s*$",
        "",
        stem,
    )
    # Role / document-type suffixes that are not part of the person name
    stem = re.sub(
        r"(?i)\s+assistant\s*professor(?:\s+(?:commerce|comm|zoology))?\s*$",
        "",
        stem,
    )
    stem = re.sub(
        r"(?i)\s+(?:ac[ae]?d?e?mic(?:\s+documents?)?|"
        r"documents?|certificates?|resume|curriculum\s*vitae|curriculam\s*vitae|\bcv\b|"
        r"application\s*form|ap\s*application|application|"
        r"pg\s*result|ugc\s*net\s*qualified|net\s*result|"
        r"hs\s*marksheet|marksheet|grade\s*card|manual\s*filled(?:\s+in\s+format)?|"
        r"ba\s*llb(?:\s*certificate)?|under\s*consideration|"
        r"complete\s*education\s*qualification|"
        r"teaching\s*experience|experience|work\s*experience|"
        r"photo|book\s*lifter|lab\s*attendant|lab\s*technician|"
        r"docxbn)\s*$",
        "",
        stem,
    )
    stem = re.sub(
        r"(?i)\s+(?:commerce|comm|maths?|cs|chemistry|physics|"
        r"computer\s*science|sociology|socio|history|geography|geo|hindi|"
        r"political\s*science|pol\s*sci(?:ence)?|pol\s*sc\b|political\s*sc\b|"
        r"botany|zoology|biotech(?:nology)?|microbiology|\bmicro\b|\bmb\b|"
        r"life\s*sciences?)\s*$",
        "",
        stem,
    )
    # Generic form titles — keep trailing person token when present
    app_match = re.match(
        r"(?i)^(?:application(?:\s+form)?(?:\s+for)?(?:\s+ap)?|"
        r"post(?:\s+assistant\s+professor)?|"
        r"assistant\s+professor)\s+(.+)$",
        stem,
    )
    if app_match:
        rest = app_match.group(1).strip()
        rest = re.sub(
            r"(?i)\s+(?:documents?|certificates?|form|pdf)\s*$",
            "",
            rest,
        ).strip()
        if rest and not re.match(
            r"(?i)^(?:application|document|doc|fwd|narayanpur|for\b)",
            rest,
        ):
            stem = rest
        else:
            stem = ""
    elif re.match(
        r"(?i)^(?:application(?:\s+form)?(?:\s+for)?(?:\s+ap)?|"
        r"post(?:\s+assistant\s+professor)?|"
        r"assistant\s+professor|document|doc|fwd|"
        r"narayanpur\s+college)\b",
        stem,
    ):
        named = re.sub(
            r"(?i)^(?:post\s+)?assistant\s+professor\s+",
            "",
            stem,
        ).strip()
        if named and named != stem and not re.match(
            r"(?i)^(?:application|document|doc|fwd|narayanpur)", named
        ):
            stem = named
        else:
            stem = ""
    stem = re.sub(r"(?i)^(?:application\s*form\s*)", "", stem)
    stem = re.sub(r"(?i)\brkm\b", " ", stem)
    stem = re.sub(r"\s*\(\d+\)\s*$", "", stem)
    stem = re.sub(r"\s+\d+\s*$", "", stem)  # "Name 1" / "Name 2"
    stem = re.sub(r"\s+", " ", stem).strip().lower()
    # Drop trailing odd tokens like "seetamuni resume" after a real name
    stem = re.sub(r"(?i)\s+seetamuni(?:\s+resume)?$", "", stem)
    stem = re.sub(r"(?i)\s+my\s+cm$", "", stem)  # Chhoton Mahato-CV_my_cm
    stem = re.sub(r"(?i)\s+dibjyoti$", "", stem)
    stem = re.sub(r"(?i)\s+resume$", "", stem)
    stem = re.sub(r"(?i)\s+ap\s*application$", "", stem)
    stem = re.sub(r"(?i)resume$", "", stem)  # glued: gargiresume
    # Attachment middle phrases after the personal name (CES batch)
    stem = re.sub(
        r"(?i)\s+(?:a+dhar|domicile|educational|education|research|work\s+experience|"
        r"cg\s+govt|college\s+form|high\s+mark|phd\s+intimation|"
        r"intimation\s+latter|santu\s+big|and\s+ph\s*d|"
        r"12th|10th|bachelor|board|caste|set\s+certificate|\bpg\b|"
        r"exprience|lab\s+assistant|deo\s+post|bharitya\s+rk|docs).*$",
        "",
        stem,
    )
    if not stem and paren_names:
        stem = re.sub(r"\s+", " ", paren_names[-1]).strip().lower()
    elif paren_names and re.search(
        r"(?i)application\s*form|ramakrishna|ramkrishna|vivekananda\s+college",
        stem,
    ):
        stem = re.sub(r"\s+", " ", paren_names[-1]).strip().lower()
    return stem


def merge_related_applicant_keys(
    groups: dict[str, list[Path]],
) -> dict[str, list[Path]]:
    """Merge keys where one name is a prefix of another (e.g. megha / megha yadav)."""
    keys = sorted(groups.keys(), key=lambda k: (len(k.split()), len(k)))
    canonical: dict[str, str] = {}
    for key in keys:
        parent = None
        for other in keys:
            if other == key:
                continue
            # Only merge single-token short names into longer ones
            # (megha → megha yadav). Do NOT merge multi-token prefixes
            # (basant kumar ↛ basant kumar sen — different applicants).
            shorter, longer = (key, other) if len(key) <= len(other) else (other, key)
            if len(shorter.split()) > 1:
                continue
            if longer.startswith(shorter + " "):
                parent = longer
                break
        canonical[key] = parent or key

    # Resolve chains
    def root(k: str) -> str:
        seen: set[str] = set()
        while canonical.get(k, k) != k and k not in seen:
            seen.add(k)
            k = canonical[k]
        return k

    merged: dict[str, list[Path]] = {}
    for key, paths in groups.items():
        target = root(key)
        # Prefer longer key label
        if target not in merged:
            merged[target] = list(paths)
        else:
            merged[target].extend(paths)
    # Re-key to longest name among merged cluster
    final: dict[str, list[Path]] = {}
    for key, paths in merged.items():
        cluster = [k for k in groups if root(k) == key]
        best = max(cluster, key=len)
        final[best] = paths
    return final


def discover_files(folder: Path) -> list[Path]:
    files = [
        p
        for p in sorted(folder.iterdir())
        if p.is_file() and p.suffix.lower() in SUPPORTED_SUFFIXES
    ]
    # Drop exact binary duplicates (keep first path)
    seen_hashes: set[str] = set()
    unique: list[Path] = []
    for path in files:
        try:
            fingerprint = _file_fingerprint(path)
        except OSError:
            unique.append(path)
            continue
        if fingerprint in seen_hashes:
            logger.info("Skipping duplicate file: %s", path.name)
            continue
        seen_hashes.add(fingerprint)
        unique.append(path)
    return unique


def group_files(files: list[Path]) -> dict[str, list[Path]]:
    groups: dict[str, list[Path]] = defaultdict(list)
    for path in files:
        groups[applicant_key_from_filename(path)].append(path)

    groups = merge_related_applicant_keys(dict(groups))

    # Prefer PDFs/DOCX, but keep images too — many CES packs mix
    # scanned PDF pages with JPG/PNG attachments that OCR can read.
    preferred: dict[str, list[Path]] = {}
    for key, paths in groups.items():
        docs = [p for p in paths if p.suffix.lower() in {".pdf", ".docx", ".doc"}]
        images = [p for p in paths if p.suffix.lower() not in {".pdf", ".docx", ".doc"}]
        if docs and images:
            preferred[key] = sorted(docs) + sorted(images)
        elif docs:
            preferred[key] = sorted(docs)
        else:
            preferred[key] = sorted(images)
    return preferred


def extract_text_from_path(
    path: Path,
    *,
    min_text_chars: int = 50,
    ocr_enabled: bool | None = None,
    ocr_language: str = "eng",
    ocr_max_pages: int | None = 15,
) -> str:
    """Extract text from a single applicant file, with optional OCR fallback."""
    from src.config import load_settings
    from src.extractor.ocr import OcrNotImplementedError, configure_tesseract, extract_with_ocr

    cache_key = str(path.resolve())
    if cache_key in _TEXT_CACHE:
        return _TEXT_CACHE[cache_key]

    if ocr_enabled is None:
        try:
            settings = load_settings()
            ocr_enabled = settings.ocr_enabled
            ocr_language = settings.ocr_language
            ocr_max_pages = settings.ocr_max_pages
            if settings.tesseract_cmd:
                configure_tesseract(settings.tesseract_cmd)
        except Exception:  # noqa: BLE001
            ocr_enabled = False
    else:
        configure_tesseract()

    suffix = path.suffix.lower()
    if suffix == ".pdf":
        document = extract_pdf_text(path, min_text_chars=min_text_chars)
        if not document.needs_ocr:
            _TEXT_CACHE[cache_key] = document.text
            return document.text
        if not ocr_enabled:
            raise PdfReadError(
                f"Insufficient text in {path.name}; scanned PDF needs OCR",
                reason="insufficient_text_ocr_required",
            )

        _OCR_CACHE_DIR.mkdir(parents=True, exist_ok=True)
        digest = hashlib.md5(f"{cache_key}:{ocr_max_pages}".encode()).hexdigest()[:16]
        cache_file = _OCR_CACHE_DIR / f"{digest}.txt"
        if cache_file.is_file() and cache_file.stat().st_size >= min_text_chars:
            text = cache_file.read_text(encoding="utf-8", errors="ignore")
            print(f"OCR cache hit: {path.name} ({len(text)} chars)", flush=True)
            _TEXT_CACHE[cache_key] = text
            return text

        print(f"OCR starting: {path.name} (max_pages={ocr_max_pages})", flush=True)
        try:
            ocr_doc = extract_with_ocr(
                path,
                language=ocr_language,
                max_pages=ocr_max_pages,
            )
        except OcrNotImplementedError as exc:
            raise PdfReadError(
                str(exc),
                reason="insufficient_text_ocr_required",
            ) from exc
        if len(ocr_doc.text) < min_text_chars:
            raise PdfReadError(
                f"OCR produced insufficient text for {path.name}",
                reason="insufficient_text_ocr_required",
            )
        cache_file.write_text(ocr_doc.text, encoding="utf-8")
        print(f"OCR done: {path.name} ({len(ocr_doc.text)} chars)", flush=True)
        _TEXT_CACHE[cache_key] = ocr_doc.text
        return ocr_doc.text
    if suffix == ".docx":
        text = extract_docx_text(path)
        _TEXT_CACHE[cache_key] = text
        return text
    if suffix == ".doc":
        raise RuntimeError(
            f"Legacy .doc format not supported automatically ({path.name}). "
            "Please convert to .docx or PDF."
        )
    if suffix in {".jpg", ".jpeg", ".png", ".tif", ".tiff"}:
        print(f"OCR image: {path.name}", flush=True)
        text = extract_image_text(path, language=ocr_language)
        _TEXT_CACHE[cache_key] = text
        return text
    raise ValueError(f"Unsupported file type: {path.suffix}")


_GROUP_TEXT_CACHE: dict[tuple[str, ...], str] = {}


def extract_group_text(
    paths: list[Path],
    *,
    min_text_chars: int = 50,
    min_digital_chars: int = 400,
    ocr_enabled: bool | None = None,
) -> str:
    """
    Extract text for one applicant's file group.

    Prefers digital PDF/DOCX text. Runs Tesseract/OpenCV OCR on scanned
    PDFs and images only when digital text is insufficient.
    """
    from src.config import load_settings
    from src.extractor.ocr import configure_tesseract

    cache_key = tuple(
        sorted(f"{p.resolve()}::{p.stat().st_mtime_ns}" for p in paths if p.exists())
    )
    if cache_key and cache_key in _GROUP_TEXT_CACHE:
        return _GROUP_TEXT_CACHE[cache_key]

    if ocr_enabled is None:
        try:
            settings = load_settings()
            ocr_enabled = settings.ocr_enabled
            if settings.tesseract_cmd:
                configure_tesseract(settings.tesseract_cmd)
        except Exception:  # noqa: BLE001
            ocr_enabled = False

    ocr_max_pages: int | None = 8
    try:
        settings = load_settings()
        if settings.ocr_max_pages:
            ocr_max_pages = settings.ocr_max_pages
        if settings.tesseract_cmd:
            configure_tesseract(settings.tesseract_cmd)
    except Exception:  # noqa: BLE001
        pass

    digital_chunks: list[str] = []
    needs_ocr_paths: list[Path] = []
    errors: list[str] = []

    for path in paths:
        suffix = path.suffix.lower()
        try:
            if suffix == ".pdf":
                document = extract_pdf_text(path, min_text_chars=min_text_chars)
                if not document.needs_ocr and document.text.strip():
                    digital_chunks.append(document.text)
                else:
                    needs_ocr_paths.append(path)
            elif suffix == ".docx":
                text = extract_docx_text(path)
                if text.strip():
                    digital_chunks.append(text)
            elif suffix == ".doc":
                errors.append(f"{path.name}: legacy .doc needs conversion")
            elif suffix in {".jpg", ".jpeg", ".png", ".tif", ".tiff"}:
                needs_ocr_paths.append(path)
            else:
                errors.append(f"{path.name}: unsupported type")
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{path.name}: {exc}")
            logger.warning("Failed reading %s: %s", path.name, exc)
            if suffix in {".pdf", ".jpg", ".jpeg", ".png", ".tif", ".tiff"}:
                needs_ocr_paths.append(path)

    digital = "\n\n".join(digital_chunks)
    if len(digital) >= min_digital_chars:
        if cache_key:
            _GROUP_TEXT_CACHE[cache_key] = digital
        return digital

    if not ocr_enabled and not digital:
        raise RuntimeError(
            "; ".join(errors)
            or "no digital text; enable OCR_ENABLED=true for scanned documents"
        )

    ocr_chunks: list[str] = list(digital_chunks)
    if ocr_enabled:
        # Prefer PDFs first (application forms), then images; cap files for speed
        ordered = sorted(
            needs_ocr_paths,
            key=lambda p: (0 if p.suffix.lower() == ".pdf" else 1, p.name.lower()),
        )
        for path in ordered[:6]:
            try:
                text = extract_text_from_path(
                    path,
                    min_text_chars=min_text_chars,
                    ocr_enabled=True,
                    ocr_max_pages=ocr_max_pages,
                )
                if text.strip():
                    ocr_chunks.append(text)
                    print(
                        f"  OCR ok {path.name} ({len(text)} chars)",
                        flush=True,
                    )
                if sum(len(c) for c in ocr_chunks) >= 2500:
                    break
            except Exception as exc:  # noqa: BLE001
                errors.append(f"{path.name}: {exc}")
                logger.warning("OCR failed %s: %s", path.name, exc)

    combined = "\n\n".join(ocr_chunks).strip()
    if not combined:
        raise RuntimeError("; ".join(errors) or "no text extracted")
    if cache_key:
        _GROUP_TEXT_CACHE[cache_key] = combined
    return combined


def process_folder(
    folder: Path,
    output_csv: Path,
    *,
    age_as_of: date = DEFAULT_AGE_AS_OF,
) -> tuple[list[Applicant], list[tuple[str, str]]]:
    files = discover_files(folder)
    groups = group_files(files)
    logger.info(
        "Found %s files → %s applicant group(s) in %s",
        len(files),
        len(groups),
        folder,
    )

    applicants: list[Applicant] = []
    failures: list[tuple[str, str]] = []

    for key in sorted(groups.keys()):
        paths = groups[key]
        source_label = "; ".join(p.name for p in paths)
        logger.info("Processing group %r (%s)", key, source_label)
        try:
            text = extract_group_text(paths)
            # Seed name from filename when resume header is weak
            seeded = text
            guessed_name = re.sub(r"\s+", " ", key).title()
            if guessed_name and not re.search(
                rf"(?im)^{re.escape(guessed_name)}$", text
            ):
                seeded = f"{guessed_name}\n{text}"
            applicant = extract_applicant_locally(seeded)
            if not applicant.applicant_name:
                applicant.applicant_name = guessed_name
            applicant.source_pdf = source_label
            applicants.append(applicant)
            logger.info(
                "OK %s → name=%r edu=%s",
                key,
                applicant.applicant_name,
                len(applicant.education),
            )
        except Exception as exc:  # noqa: BLE001
            logger.error("Failed group %s: %s", key, exc)
            failures.append((source_label, str(exc)))
            # Keep a placeholder row so the ledger lists every applicant
            applicants.append(
                Applicant(
                    applicant_name=re.sub(r"\s+", " ", key).title(),
                    source_pdf=f"{source_label} [SCANNED/OCR REQUIRED]",
                )
            )

    export_ledger_csv(applicants, output_csv, age_as_of=age_as_of)
    return applicants, failures


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Extract applicant ledger CSV from a folder of resumes/forms."
    )
    parser.add_argument(
        "folder",
        type=Path,
        help="Folder containing PDF/DOCX/JPG applicant files",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Output CSV path (default: <folder>/commerce_faculty_ledger.csv)",
    )
    parser.add_argument(
        "--age-as-of",
        default="01/07/2025",
        help="Age reference date DD/MM/YYYY (default: 01/07/2025)",
    )
    args = parser.parse_args(argv)

    settings = load_settings()
    setup_logging(settings.log_level, settings.logs_dir)

    folder = args.folder.resolve()
    if not folder.is_dir():
        print(f"Folder not found: {folder}", file=sys.stderr)
        return 1

    day, month, year = (int(x) for x in args.age_as_of.split("/"))
    age_as_of = date(year, month, day)
    output = args.output or (folder / "commerce_faculty_ledger.csv")

    applicants, failures = process_folder(folder, output, age_as_of=age_as_of)

    print(f"Applicants extracted: {len(applicants)}")
    print(f"Failed groups: {len(failures)}")
    print(f"CSV: {output}")
    if failures:
        print("Failures:")
        for name, reason in failures:
            print(f"  - {name}: {reason}")
    return 0 if applicants else 1


if __name__ == "__main__":
    raise SystemExit(main())
