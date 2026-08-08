"""Read-only IMAP client for Hostinger Email (SSL/TLS)."""

from __future__ import annotations

import imaplib
import logging
from collections.abc import Iterator
from contextlib import contextmanager
from datetime import date
from email import message_from_bytes
from email.message import Message
from email.utils import parsedate_to_datetime
from typing import Any

from src.config import ImapSettings

logger = logging.getLogger(__name__)


class ImapClientError(Exception):
    """Raised when IMAP connection or mailbox access fails."""


class ImapClient:
    """IMAP client that never modifies mailbox state.

    Uses ``EXAMINE`` (read-only) instead of ``SELECT``, and ``BODY.PEEK``
    fetches so messages are not marked as read.
    """

    def __init__(self, settings: ImapSettings) -> None:
        self._settings = settings
        self._conn: imaplib.IMAP4_SSL | None = None

    @property
    def connected(self) -> bool:
        return self._conn is not None

    def connect(self) -> None:
        """Establish SSL connection and authenticate."""
        host = self._settings.host
        port = self._settings.port
        logger.info("Connecting to %s:%s (SSL)", host, port)
        try:
            self._conn = imaplib.IMAP4_SSL(host, port)
        except OSError as exc:
            raise ImapClientError(
                f"Failed to connect to {host}:{port}: {exc}"
            ) from exc

        logger.info("SSL connection established")
        try:
            status, data = self._conn.login(
                self._settings.username,
                self._settings.password,
            )
        except imaplib.IMAP4.error as exc:
            self.close()
            # Never include password in the error message.
            raise ImapClientError(
                f"Authentication failed for user {self._settings.username!r}: {exc}"
            ) from exc

        if status != "OK":
            self.close()
            raise ImapClientError(
                f"Authentication rejected for user {self._settings.username!r}"
            )
        logger.info(
            "Authentication successful for user %s",
            self._settings.username,
        )
        logger.debug("IMAP login response: %s", data)

    def examine_mailbox(self, mailbox: str | None = None) -> dict[str, Any]:
        """Open mailbox in read-only mode and return status info."""
        conn = self._require_conn()
        name = mailbox or self._settings.mailbox
        logger.info("Opening mailbox %s (read-only EXAMINE)", name)
        status, data = conn.examine(name)
        if status != "OK":
            raise ImapClientError(f"Mailbox {name!r} is not accessible: {data}")
        logger.info("Mailbox %s accessible (read-only)", name)
        return {"mailbox": name, "raw": data}

    def search_uids(
        self,
        *,
        since: date | None = None,
        until: date | None = None,
    ) -> list[str]:
        """Search message UIDs. Prefer IMAP date criteria when provided."""
        conn = self._require_conn()
        criteria: list[str] = ["ALL"]
        if since is not None:
            criteria = ["SINCE", _imap_date(since)]
        if until is not None:
            # IMAP BEFORE is exclusive of the given date.
            criteria = [*criteria, "BEFORE", _imap_date(_next_day(until))]

        logger.info("IMAP UID SEARCH criteria=%s", criteria)
        status, data = conn.uid("SEARCH", None, *criteria)
        if status != "OK":
            raise ImapClientError(f"IMAP SEARCH failed: {data}")
        raw = data[0] if data else b""
        if not raw:
            return []
        return [token.decode("ascii") for token in raw.split() if token]

    def fetch_message_peek(self, uid: str) -> Message:
        """Fetch full RFC822 body without setting the \\Seen flag."""
        conn = self._require_conn()
        status, data = conn.uid("FETCH", uid, "(BODY.PEEK[])")
        if status != "OK" or not data or data[0] is None:
            raise ImapClientError(f"Failed to fetch UID {uid}")

        raw_bytes = _extract_fetch_bytes(data)
        if raw_bytes is None:
            raise ImapClientError(f"Empty body for UID {uid}")
        return message_from_bytes(raw_bytes)

    def fetch_header_peek(self, uid: str) -> Message:
        """Fetch headers only without setting the \\Seen flag."""
        conn = self._require_conn()
        status, data = conn.uid("FETCH", uid, "(BODY.PEEK[HEADER])")
        if status != "OK" or not data or data[0] is None:
            raise ImapClientError(f"Failed to fetch headers for UID {uid}")
        raw_bytes = _extract_fetch_bytes(data)
        if raw_bytes is None:
            raise ImapClientError(f"Empty headers for UID {uid}")
        return message_from_bytes(raw_bytes)

    def close(self) -> None:
        """Logout and close the connection if open."""
        if self._conn is None:
            return
        try:
            self._conn.logout()
        except Exception:  # noqa: BLE001 — best-effort cleanup
            logger.debug("IMAP logout raised; ignoring", exc_info=True)
        finally:
            self._conn = None
            logger.info("IMAP connection closed")

    def _require_conn(self) -> imaplib.IMAP4_SSL:
        if self._conn is None:
            raise ImapClientError("Not connected; call connect() first")
        return self._conn


@contextmanager
def open_readonly_mailbox(settings: ImapSettings) -> Iterator[ImapClient]:
    """Connect, examine mailbox read-only, yield client, then close."""
    client = ImapClient(settings)
    try:
        client.connect()
        client.examine_mailbox()
        yield client
    finally:
        client.close()


def verify_connection(settings: ImapSettings) -> list[str]:
    """Run Phase-1 connectivity checks; return human-readable status lines."""
    lines = [
        f"Connecting to {settings.host}:{settings.port}...",
    ]
    client = ImapClient(settings)
    try:
        client.connect()
        lines.append("✓ SSL connection established")
        lines.append("✓ Authentication successful")
        client.examine_mailbox()
        lines.append(f"✓ Mailbox {settings.mailbox} accessible")
    finally:
        client.close()
    return lines


def _imap_date(value: date) -> str:
    """Format a date for IMAP SEARCH (e.g. 01-Aug-2026)."""
    return value.strftime("%d-%b-%Y")


def _next_day(value: date) -> date:
    from datetime import timedelta

    return value + timedelta(days=1)


def _extract_fetch_bytes(data: list[Any]) -> bytes | None:
    """Pull message bytes from an IMAP FETCH response tuple list."""
    for item in data:
        if isinstance(item, tuple) and len(item) >= 2:
            payload = item[1]
            if isinstance(payload, (bytes, bytearray)):
                return bytes(payload)
    return None


def parse_received_datetime(message: Message) -> Any:
    """Parse Date header; return datetime or None."""
    raw = message.get("Date")
    if not raw:
        return None
    try:
        return parsedate_to_datetime(raw)
    except (TypeError, ValueError, IndexError):
        logger.debug("Unparseable Date header: %s", raw)
        return None
