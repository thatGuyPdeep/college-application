"""Tests for email parsing (no live IMAP)."""

from __future__ import annotations

from email.message import EmailMessage

from src.email_ingestion.email_parser import (
    list_attachments,
    parse_email_message,
    stable_email_id,
)


def _build_message(
    *,
    subject: str = "Faculty application",
    sender: str = "Applicant <a@example.com>",
    message_id: str = "<msg-001@example.com>",
    body: str = "Please find my resume attached.",
    attachments: list[tuple[str, bytes, str]] | None = None,
) -> EmailMessage:
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = sender
    msg["To"] = "jobs@college.edu"
    msg["Message-ID"] = message_id
    msg["Date"] = "Fri, 08 Aug 2026 10:00:00 +0530"
    msg.set_content(body)
    for filename, payload, mime in attachments or []:
        maintype, _, subtype = mime.partition("/")
        msg.add_attachment(
            payload,
            maintype=maintype or "application",
            subtype=subtype or "octet-stream",
            filename=filename,
        )
    return msg


def test_stable_id_from_message_id() -> None:
    a = stable_email_id("<same@id>", "1", "INBOX")
    b = stable_email_id("<same@id>", "99", "INBOX")
    assert a == b
    assert a.startswith("email_")


def test_stable_id_falls_back_to_uid() -> None:
    a = stable_email_id(None, "42", "INBOX")
    b = stable_email_id(None, "43", "INBOX")
    assert a != b


def test_parse_lists_attachments_without_saving() -> None:
    msg = _build_message(
        attachments=[
            ("Resume.pdf", b"%PDF-1.4 fake", "application/pdf"),
            ("Photo.jpg", b"\xff\xd8\xff", "image/jpeg"),
        ]
    )
    inspection = parse_email_message(msg, uid="10", mailbox="INBOX")
    assert inspection.subject == "Faculty application"
    assert inspection.sender is not None
    assert "a@example.com" in inspection.sender
    assert inspection.attachment_count == 2
    names = [a.filename for a in inspection.attachments]
    assert "Resume.pdf" in names
    assert "Photo.jpg" in names
    assert inspection.attachments[0].mime_type == "application/pdf"


def test_list_attachments_preserves_original_filename() -> None:
    msg = _build_message(
        attachments=[("Degree Certificate.pdf", b"pdf", "application/pdf")]
    )
    atts = list_attachments(msg)
    assert atts[0].filename == "Degree Certificate.pdf"
