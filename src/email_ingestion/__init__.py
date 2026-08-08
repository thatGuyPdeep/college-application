"""IMAP email ingestion adapter for Hostinger (and compatible) mailboxes.

This package downloads recruitment attachments into a raw intake directory.
It does not extract applicant fields — that remains in the existing pipeline.
"""

from src.email_ingestion.models import (
    AttachmentInfo,
    Classification,
    EmailInspection,
)

__all__ = [
    "AttachmentInfo",
    "Classification",
    "EmailInspection",
]
