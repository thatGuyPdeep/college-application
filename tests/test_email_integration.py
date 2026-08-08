"""Manual integration checks against a real Hostinger mailbox.

Skipped by default. Run explicitly:

    pytest tests/test_email_integration.py -m integration

Requires IMAP_* credentials in `.env`.
"""

from __future__ import annotations

import pytest

from src.config import load_settings
from src.email_ingestion.service import inspect_mailbox, run_connection_test

pytestmark = pytest.mark.integration


def _has_imap_credentials() -> bool:
    settings = load_settings()
    return bool(settings.imap.username and settings.imap.password)


@pytest.mark.skipif(
    not _has_imap_credentials(),
    reason="IMAP credentials not configured in .env",
)
def test_live_connection() -> None:
    settings = load_settings()
    settings.imap.validate()
    lines = run_connection_test(settings)
    assert any("Authentication successful" in line for line in lines)


@pytest.mark.skipif(
    not _has_imap_credentials(),
    reason="IMAP credentials not configured in .env",
)
def test_live_inspect_limit() -> None:
    settings = load_settings()
    settings.imap.validate()
    # Limit scan for safety during manual runs.
    results = inspect_mailbox(settings, limit=5, include_unknown=True)
    assert isinstance(results, list)
