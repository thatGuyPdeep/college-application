"""Parse email messages into inspection models (no attachment download)."""

from __future__ import annotations

import hashlib
import logging
import re
from email.header import decode_header, make_header
from email.message import Message
from pathlib import Path

from src.email_ingestion.imap_client import parse_received_datetime
from src.email_ingestion.models import AttachmentInfo, EmailInspection

logger = logging.getLogger(__name__)


def decode_mime_header(value: str | None) -> str | None:
    """Decode RFC 2047 encoded header values to Unicode."""
    if value is None:
        return None
    try:
        return str(make_header(decode_header(value)))
    except Exception:  # noqa: BLE001 — fall back to raw
        logger.debug("Failed to decode header %r", value, exc_info=True)
        return value


def stable_email_id(message_id: str | None, uid: str, mailbox: str) -> str:
    """Build a filesystem-safe stable id for an email.

    Prefer Message-ID when present; otherwise hash mailbox+uid.
    """
    if message_id:
        cleaned = message_id.strip().strip("<>")
        digest = hashlib.sha256(cleaned.encode("utf-8")).hexdigest()[:16]
        return f"email_{digest}"
    digest = hashlib.sha256(f"{mailbox}:{uid}".encode("utf-8")).hexdigest()[:16]
    return f"email_{digest}"


def extract_body_text(message: Message, *, max_chars: int = 4000) -> str:
    """Extract a plain-text body preview for filtering (not logged in full)."""
    parts: list[str] = []
    if message.is_multipart():
        for part in message.walk():
            content_type = part.get_content_type()
            disposition = (part.get_content_disposition() or "").lower()
            if disposition == "attachment":
                continue
            if content_type == "text/plain":
                payload = _decode_part_payload(part)
                if payload:
                    parts.append(payload)
            elif content_type == "text/html" and not parts:
                payload = _decode_part_payload(part)
                if payload:
                    parts.append(_strip_html(payload))
    else:
        payload = _decode_part_payload(message)
        if payload:
            if message.get_content_type() == "text/html":
                parts.append(_strip_html(payload))
            else:
                parts.append(payload)
    text = "\n".join(parts).strip()
    if len(text) > max_chars:
        return text[:max_chars]
    return text


def list_attachments(message: Message) -> list[AttachmentInfo]:
    """List attachment metadata without reading file bytes to disk."""
    attachments: list[AttachmentInfo] = []
    index = 0
    for part in message.walk():
        if part.get_content_maintype() == "multipart":
            continue
        filename = part.get_filename()
        disposition = (part.get_content_disposition() or "").lower()
        if not filename and disposition != "attachment":
            continue
        decoded_name = decode_mime_header(filename) if filename else None
        if not decoded_name:
            ext = _guess_extension(part.get_content_type())
            decoded_name = f"attachment_{index}{ext}"
        size: int | None = None
        try:
            payload = part.get_payload(decode=True)
            if isinstance(payload, (bytes, bytearray)):
                size = len(payload)
        except Exception:  # noqa: BLE001
            logger.debug("Could not measure attachment size for %s", decoded_name)
        attachments.append(
            AttachmentInfo(
                filename=Path(decoded_name).name,
                mime_type=part.get_content_type(),
                size=size,
                content_id=part.get("Content-ID"),
                part_index=index,
            )
        )
        index += 1
    return attachments


def parse_email_message(
    message: Message,
    *,
    uid: str,
    mailbox: str,
) -> EmailInspection:
    """Build an EmailInspection from a parsed email.message.Message."""
    message_id = decode_mime_header(message.get("Message-ID"))
    subject = decode_mime_header(message.get("Subject"))
    sender = decode_mime_header(message.get("From"))
    recipient = decode_mime_header(message.get("To"))
    received_at = parse_received_datetime(message)
    attachments = list_attachments(message)
    body_preview = extract_body_text(message)

    return EmailInspection(
        uid=uid,
        message_id=message_id,
        stable_id=stable_email_id(message_id, uid, mailbox),
        sender=sender,
        recipient=recipient,
        subject=subject,
        received_at=received_at,
        body_preview=body_preview,
        attachments=attachments,
    )


def _decode_part_payload(part: Message) -> str:
    payload = part.get_payload(decode=True)
    if payload is None:
        raw = part.get_payload()
        return raw if isinstance(raw, str) else ""
    if isinstance(payload, str):
        return payload
    charset = part.get_content_charset() or "utf-8"
    try:
        return bytes(payload).decode(charset, errors="replace")
    except LookupError:
        return bytes(payload).decode("utf-8", errors="replace")


def _strip_html(html: str) -> str:
    text = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", html)
    text = re.sub(r"(?s)<[^>]+>", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _guess_extension(content_type: str | None) -> str:
    mapping = {
        "application/pdf": ".pdf",
        "application/msword": ".doc",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document": (
            ".docx"
        ),
        "image/jpeg": ".jpg",
        "image/png": ".png",
    }
    if not content_type:
        return ""
    return mapping.get(content_type.lower(), "")
