"""Tests for IMAP client helpers with mocked imaplib."""

from __future__ import annotations

from datetime import date
from unittest.mock import MagicMock, patch

import pytest

from src.config import ImapSettings
from src.email_ingestion.imap_client import (
    ImapClient,
    ImapClientError,
    verify_connection,
)


def _imap_settings() -> ImapSettings:
    return ImapSettings(
        host="imap.hostinger.com",
        port=993,
        username="jobs@college.edu",
        password="secret",
        mailbox="INBOX",
    )


def test_connection_success_messages() -> None:
    mock_conn = MagicMock()
    mock_conn.login.return_value = ("OK", [b"Logged in"])
    mock_conn.examine.return_value = ("OK", [b"READONLY"])
    mock_conn.logout.return_value = ("BYE", [])

    with patch(
        "src.email_ingestion.imap_client.imaplib.IMAP4_SSL",
        return_value=mock_conn,
    ):
        lines = verify_connection(_imap_settings())

    assert any("SSL connection established" in line for line in lines)
    assert any("Authentication successful" in line for line in lines)
    assert any("Mailbox INBOX accessible" in line for line in lines)
    mock_conn.examine.assert_called_once_with("INBOX")
    mock_conn.logout.assert_called()


def test_connection_auth_failure() -> None:
    import imaplib

    mock_conn = MagicMock()
    mock_conn.login.side_effect = imaplib.IMAP4.error("AUTH failed")

    with patch(
        "src.email_ingestion.imap_client.imaplib.IMAP4_SSL",
        return_value=mock_conn,
    ):
        with pytest.raises(ImapClientError, match="Authentication failed"):
            verify_connection(_imap_settings())


def test_search_uids_with_since() -> None:
    client = ImapClient(_imap_settings())
    mock_conn = MagicMock()
    mock_conn.uid.return_value = ("OK", [b"1 2 3"])
    client._conn = mock_conn  # noqa: SLF001 — unit test

    uids = client.search_uids(since=date(2026, 8, 1))
    assert uids == ["1", "2", "3"]
    mock_conn.uid.assert_called_once()
    args = mock_conn.uid.call_args[0]
    assert args[0] == "SEARCH"
    assert "SINCE" in args
    assert "01-Aug-2026" in args


def test_examine_uses_readonly() -> None:
    client = ImapClient(_imap_settings())
    mock_conn = MagicMock()
    mock_conn.examine.return_value = ("OK", [b"READONLY"])
    client._conn = mock_conn  # noqa: SLF001

    info = client.examine_mailbox()
    assert info["mailbox"] == "INBOX"
    mock_conn.examine.assert_called_once_with("INBOX")
    mock_conn.select.assert_not_called()


def test_fetch_uses_body_peek() -> None:
    client = ImapClient(_imap_settings())
    mock_conn = MagicMock()
    raw = (
        b"From: a@example.com\r\n"
        b"Subject: Test\r\n"
        b"Message-ID: <x@y>\r\n"
        b"\r\n"
        b"Hello\r\n"
    )
    mock_conn.uid.return_value = ("OK", [(b"1 (BODY[] {N})", raw)])
    client._conn = mock_conn  # noqa: SLF001

    msg = client.fetch_message_peek("1")
    assert msg.get("Subject") == "Test"
    mock_conn.uid.assert_called_once_with("FETCH", "1", "(BODY.PEEK[])")
