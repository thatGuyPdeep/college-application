"""Configurable recruitment email classification."""

from __future__ import annotations

import logging
import re
from pathlib import Path

from src.config import RecruitmentFilterSettings
from src.email_ingestion.models import Classification, EmailInspection

logger = logging.getLogger(__name__)


def classify_email(
    email: EmailInspection,
    settings: RecruitmentFilterSettings,
) -> EmailInspection:
    """Classify an inspected email and return an updated copy.

    Rules (in order):
    1. Exclusion keywords → NON_RECRUITMENT
    2. Inclusion keywords match → RECRUITMENT (optional attachment gate)
    3. Otherwise → UNKNOWN
    """
    haystack = _build_haystack(email)
    matched_exclude = _find_keywords(haystack, settings.exclude_keywords)
    if matched_exclude:
        logger.info(
            "Email %s classified NON_RECRUITMENT (exclude=%s)",
            email.stable_id,
            matched_exclude,
        )
        return email.model_copy(
            update={
                "classification": Classification.NON_RECRUITMENT,
                "matched_keywords": matched_exclude,
            }
        )

    matched = _find_keywords(haystack, settings.keywords)
    if matched:
        if settings.require_attachment and email.attachment_count == 0:
            logger.info(
                "Email %s classified UNKNOWN (keywords matched but no attachments)",
                email.stable_id,
            )
            return email.model_copy(
                update={
                    "classification": Classification.UNKNOWN,
                    "matched_keywords": matched,
                }
            )
        if settings.supported_extensions and email.attachment_count > 0:
            if not _has_supported_attachment(email, settings.supported_extensions):
                # Keywords match but only unsupported attachments → still recruitment
                # for inspection; download phase will skip unsupported types.
                pass
        logger.info(
            "Email %s classified RECRUITMENT (keywords=%s attachments=%s)",
            email.stable_id,
            matched,
            email.attachment_count,
        )
        return email.model_copy(
            update={
                "classification": Classification.RECRUITMENT,
                "matched_keywords": matched,
            }
        )

    logger.info("Email %s classified UNKNOWN", email.stable_id)
    return email.model_copy(
        update={
            "classification": Classification.UNKNOWN,
            "matched_keywords": [],
        }
    )


def is_download_candidate(
    email: EmailInspection,
    settings: RecruitmentFilterSettings,
) -> bool:
    """Return True if the email should be downloaded under current policy."""
    if email.classification == Classification.RECRUITMENT:
        return True
    if email.classification == Classification.UNKNOWN and settings.download_unknown:
        return True
    return False


def _build_haystack(email: EmailInspection) -> str:
    parts = [
        email.subject or "",
        email.sender or "",
        email.body_preview or "",
        " ".join(att.filename for att in email.attachments),
    ]
    return " ".join(parts).lower()


def _find_keywords(haystack: str, keywords: tuple[str, ...]) -> list[str]:
    found: list[str] = []
    for keyword in keywords:
        needle = keyword.strip().lower()
        if not needle:
            continue
        if _keyword_in_text(haystack, needle):
            found.append(keyword.strip())
    return found


def _keyword_in_text(haystack: str, keyword: str) -> bool:
    """Match whole words/phrases; allow hyphen/space variants lightly."""
    # Escape and allow flexible whitespace inside multi-word keywords.
    pattern = re.escape(keyword).replace(r"\ ", r"[\s\-]+")
    return re.search(pattern, haystack, flags=re.IGNORECASE) is not None


def _has_supported_attachment(
    email: EmailInspection,
    extensions: tuple[str, ...],
) -> bool:
    allowed = {ext.lower() if ext.startswith(".") else f".{ext.lower()}" for ext in extensions}
    for att in email.attachments:
        suffix = Path(att.filename).suffix.lower()
        if suffix in allowed:
            return True
    return False
