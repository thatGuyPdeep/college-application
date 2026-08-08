"""Tests for recruitment email filtering."""

from __future__ import annotations

from src.config import RecruitmentFilterSettings
from src.email_ingestion.email_filter import classify_email, is_download_candidate
from src.email_ingestion.models import (
    AttachmentInfo,
    Classification,
    EmailInspection,
)


def _filter(**overrides: object) -> RecruitmentFilterSettings:
    defaults: dict[str, object] = {
        "keywords": ("application", "faculty", "librarian", "assistant professor"),
        "exclude_keywords": ("newsletter", "unsubscribe"),
        "require_attachment": False,
        "download_unknown": False,
        "supported_extensions": (".pdf", ".docx"),
    }
    defaults.update(overrides)
    return RecruitmentFilterSettings(**defaults)  # type: ignore[arg-type]


def _email(
    *,
    subject: str = "",
    sender: str = "applicant@example.com",
    body: str = "",
    filenames: list[str] | None = None,
) -> EmailInspection:
    attachments = [
        AttachmentInfo(filename=name, mime_type="application/pdf")
        for name in (filenames or [])
    ]
    return EmailInspection(
        uid="1",
        message_id="<abc@example.com>",
        stable_id="email_abc",
        sender=sender,
        subject=subject,
        body_preview=body,
        attachments=attachments,
    )


def test_recruitment_keyword_in_subject() -> None:
    result = classify_email(
        _email(subject="Application for Assistant Professor"),
        _filter(),
    )
    assert result.classification == Classification.RECRUITMENT
    assert result.matched_keywords


def test_recruitment_keyword_in_body() -> None:
    result = classify_email(
        _email(subject="Hello", body="Please find my faculty CV attached."),
        _filter(),
    )
    assert result.classification == Classification.RECRUITMENT


def test_non_recruitment_exclude_keyword() -> None:
    result = classify_email(
        _email(subject="Weekly newsletter — faculty updates"),
        _filter(),
    )
    assert result.classification == Classification.NON_RECRUITMENT


def test_unknown_when_no_keywords() -> None:
    result = classify_email(
        _email(subject="Lunch plans", body="See you at noon"),
        _filter(),
    )
    assert result.classification == Classification.UNKNOWN


def test_unknown_not_downloadable_by_default() -> None:
    email = classify_email(_email(subject="Random"), _filter())
    assert email.classification == Classification.UNKNOWN
    assert is_download_candidate(email, _filter()) is False


def test_unknown_downloadable_when_configured() -> None:
    settings = _filter(download_unknown=True)
    email = classify_email(_email(subject="Random"), settings)
    assert is_download_candidate(email, settings) is True


def test_require_attachment_gates_recruitment() -> None:
    settings = _filter(require_attachment=True)
    no_att = classify_email(
        _email(subject="Faculty application"),
        settings,
    )
    assert no_att.classification == Classification.UNKNOWN

    with_att = classify_email(
        _email(subject="Faculty application", filenames=["Resume.pdf"]),
        settings,
    )
    assert with_att.classification == Classification.RECRUITMENT


def test_multi_word_keyword_flexible_whitespace() -> None:
    result = classify_email(
        _email(subject="Post of Assistant-Professor – Physics"),
        _filter(),
    )
    assert result.classification == Classification.RECRUITMENT
