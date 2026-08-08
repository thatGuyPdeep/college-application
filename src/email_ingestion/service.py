"""High-level email ingestion service (test + inspect; download later)."""

from __future__ import annotations

import logging
from datetime import date

from src.config import Settings
from src.email_ingestion.email_filter import classify_email
from src.email_ingestion.email_parser import parse_email_message
from src.email_ingestion.imap_client import (
    ImapClientError,
    open_readonly_mailbox,
    verify_connection,
)
from src.email_ingestion.models import Classification, EmailInspection

logger = logging.getLogger(__name__)


def run_connection_test(settings: Settings) -> list[str]:
    """Phase 1: verify IMAP SSL, auth, and read-only mailbox access."""
    settings.imap.validate()
    logger.info(
        "Testing IMAP connection to %s:%s mailbox=%s",
        settings.imap.host,
        settings.imap.port,
        settings.imap.mailbox,
    )
    return verify_connection(settings.imap)


def inspect_mailbox(
    settings: Settings,
    *,
    since: date | None = None,
    until: date | None = None,
    include_unknown: bool = False,
    limit: int | None = None,
) -> list[EmailInspection]:
    """Phase 2: list matching recruitment emails without downloading attachments.

    Does not mark messages as read. Continues after per-message failures.
    """
    settings.imap.validate()
    results: list[EmailInspection] = []
    failures = 0

    with open_readonly_mailbox(settings.imap) as client:
        uids = client.search_uids(since=since, until=until)
        logger.info("IMAP search returned %s message(s)", len(uids))
        if limit is not None:
            uids = uids[:limit]

        for uid in uids:
            try:
                message = client.fetch_message_peek(uid)
                inspection = parse_email_message(
                    message,
                    uid=uid,
                    mailbox=settings.imap.mailbox,
                )
                inspection = classify_email(inspection, settings.recruitment_filter)
                if inspection.classification == Classification.RECRUITMENT:
                    results.append(inspection)
                elif include_unknown and inspection.classification == Classification.UNKNOWN:
                    results.append(inspection)
            except Exception as exc:  # noqa: BLE001 — fail soft per message
                failures += 1
                logger.error("Failed to inspect UID %s: %s", uid, exc)

    logger.info(
        "Inspection complete: matching=%s failures=%s",
        len(results),
        failures,
    )
    return results


def format_inspection_report(emails: list[EmailInspection]) -> str:
    """Render a concise human-readable inspection report."""
    if not emails:
        return "No matching recruitment emails found."

    blocks: list[str] = []
    for index, email in enumerate(emails, start=1):
        received = (
            email.received_at.isoformat() if email.received_at is not None else "unknown"
        )
        lines = [
            f"--- Email {index} ---",
            f"ID:            {email.stable_id}",
            f"UID:           {email.uid}",
            f"Message-ID:    {email.message_id or '(none)'}",
            f"From:          {email.sender or '(unknown)'}",
            f"Subject:       {email.subject or '(none)'}",
            f"Received:      {received}",
            f"Classification:{email.classification.value}",
            f"Attachments:   {email.attachment_count}",
        ]
        if email.matched_keywords:
            lines.append(f"Matched:       {', '.join(email.matched_keywords)}")
        if email.attachments:
            for att in email.attachments:
                mime = att.mime_type or "unknown"
                lines.append(f"  - {att.filename} ({mime})")
        else:
            lines.append("  (no attachments)")
        blocks.append("\n".join(lines))

    header = f"Matching emails: {len(emails)}\n"
    return header + "\n\n".join(blocks)


def format_connection_error(exc: Exception) -> str:
    """User-facing error text without credentials."""
    if isinstance(exc, ImapClientError):
        return f"IMAP error: {exc}"
    return f"Unexpected error: {exc}"
