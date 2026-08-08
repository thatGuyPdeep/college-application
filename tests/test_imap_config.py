"""Tests for IMAP / email ingestion configuration."""

from __future__ import annotations

from pathlib import Path

import pytest

from src.config import (
    DEFAULT_RECRUITMENT_KEYWORDS,
    ConfigError,
    load_settings,
)


def test_imap_defaults_loaded(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    env = tmp_path / ".env"
    env.write_text("EXTRACTION_MODE=local\n", encoding="utf-8")
    monkeypatch.delenv("IMAP_HOST", raising=False)
    monkeypatch.delenv("IMAP_USERNAME", raising=False)
    monkeypatch.delenv("IMAP_PASSWORD", raising=False)
    settings = load_settings(env)
    assert settings.imap.host == "imap.hostinger.com"
    assert settings.imap.port == 993
    assert settings.imap.mailbox == "INBOX"


def test_imap_validate_requires_credentials(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    env = tmp_path / ".env"
    env.write_text(
        "\n".join(
            [
                "EXTRACTION_MODE=local",
                "IMAP_HOST=imap.hostinger.com",
                "IMAP_PORT=993",
                "IMAP_USERNAME=",
                "IMAP_PASSWORD=",
            ]
        ),
        encoding="utf-8",
    )
    monkeypatch.delenv("IMAP_USERNAME", raising=False)
    monkeypatch.delenv("IMAP_PASSWORD", raising=False)
    settings = load_settings(env)
    settings.validate()  # pipeline mode still OK
    with pytest.raises(ConfigError, match="IMAP_USERNAME"):
        settings.imap.validate()


def test_imap_settings_from_env(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    env = tmp_path / ".env"
    env.write_text(
        "\n".join(
            [
                "EXTRACTION_MODE=local",
                "IMAP_HOST=imap.example.com",
                "IMAP_PORT=993",
                "IMAP_USERNAME=jobs@college.edu",
                "IMAP_PASSWORD=secret",
                "IMAP_MAILBOX=Applications",
            ]
        ),
        encoding="utf-8",
    )
    monkeypatch.setenv("IMAP_USERNAME", "jobs@college.edu")
    monkeypatch.setenv("IMAP_PASSWORD", "secret")
    settings = load_settings(env)
    settings.imap.validate()
    assert settings.imap.host == "imap.example.com"
    assert settings.imap.username == "jobs@college.edu"
    assert settings.imap.mailbox == "Applications"


def test_recruitment_keywords_override(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    env = tmp_path / ".env"
    env.write_text(
        "EXTRACTION_MODE=local\n"
        "RECRUITMENT_KEYWORDS=faculty,librarian\n"
        "RECRUITMENT_EXCLUDE_KEYWORDS=newsletter\n",
        encoding="utf-8",
    )
    monkeypatch.delenv("RECRUITMENT_KEYWORDS", raising=False)
    settings = load_settings(env)
    assert settings.recruitment_filter.keywords == ("faculty", "librarian")
    assert settings.recruitment_filter.exclude_keywords == ("newsletter",)


def test_recruitment_keywords_default_when_unset(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    env = tmp_path / ".env"
    env.write_text("EXTRACTION_MODE=local\n", encoding="utf-8")
    monkeypatch.delenv("RECRUITMENT_KEYWORDS", raising=False)
    settings = load_settings(env)
    assert settings.recruitment_filter.keywords == DEFAULT_RECRUITMENT_KEYWORDS
