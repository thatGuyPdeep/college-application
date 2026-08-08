"""Pydantic / dataclass models for email ingestion metadata."""

from __future__ import annotations

from datetime import datetime
from enum import Enum

from pydantic import BaseModel, ConfigDict, Field


class Classification(str, Enum):
    """Recruitment classification for an email."""

    RECRUITMENT = "RECRUITMENT"
    NON_RECRUITMENT = "NON_RECRUITMENT"
    UNKNOWN = "UNKNOWN"


class AttachmentInfo(BaseModel):
    """Attachment metadata discovered without downloading bytes."""

    model_config = ConfigDict(extra="ignore")

    filename: str
    mime_type: str | None = None
    size: int | None = None
    content_id: str | None = None
    part_index: int | None = None


class EmailInspection(BaseModel):
    """Read-only summary of one mailbox message for inspection."""

    model_config = ConfigDict(extra="ignore")

    uid: str
    message_id: str | None = None
    stable_id: str
    sender: str | None = None
    recipient: str | None = None
    subject: str | None = None
    received_at: datetime | None = None
    body_preview: str = ""
    attachments: list[AttachmentInfo] = Field(default_factory=list)
    classification: Classification = Classification.UNKNOWN
    matched_keywords: list[str] = Field(default_factory=list)

    @property
    def attachment_count(self) -> int:
        return len(self.attachments)
