"""Command-line interface for College Applicants."""

from __future__ import annotations

import argparse
import logging
import sys
from datetime import date, datetime

from src.config import ConfigError, load_settings
from src.email_ingestion.imap_client import ImapClientError
from src.email_ingestion.service import (
    format_connection_error,
    format_inspection_report,
    inspect_mailbox,
    run_connection_test,
)
from src.pipeline import format_summary, run_pipeline
from src.utils.logging_setup import setup_logging

logger = logging.getLogger(__name__)


def _parse_iso_date(value: str) -> date:
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            f"Invalid date {value!r}; expected YYYY-MM-DD"
        ) from exc


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="college_applicants",
        description="College Applicants — PDF extraction and email ingestion",
    )
    subparsers = parser.add_subparsers(dest="command")

    # Default / legacy: process local PDFs
    process_parser = subparsers.add_parser(
        "process",
        help="Run the local PDF extraction pipeline (default)",
    )
    process_parser.set_defaults(handler=_cmd_process)

    # Email ingestion group
    email_parser = subparsers.add_parser(
        "email",
        help="Hostinger IMAP email ingestion commands",
    )
    email_sub = email_parser.add_subparsers(dest="email_command", required=True)

    test_parser = email_sub.add_parser(
        "test",
        help="Test IMAP SSL connection and mailbox access (read-only)",
    )
    test_parser.set_defaults(handler=_cmd_email_test)

    inspect_parser = email_sub.add_parser(
        "inspect",
        help="List matching recruitment emails without downloading",
    )
    inspect_parser.add_argument(
        "--since",
        type=_parse_iso_date,
        default=None,
        help="Only emails on/after this date (YYYY-MM-DD)",
    )
    inspect_parser.add_argument(
        "--until",
        type=_parse_iso_date,
        default=None,
        help="Only emails on/before this date (YYYY-MM-DD)",
    )
    inspect_parser.add_argument(
        "--include-unknown",
        action="store_true",
        help="Also show UNKNOWN classifications (not downloaded by default)",
    )
    inspect_parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Max messages to scan (for debugging)",
    )
    inspect_parser.set_defaults(handler=_cmd_email_inspect)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    # No subcommand → preserve legacy `python main.py` behavior via process.
    if args.command is None:
        return _cmd_process(args)

    handler = getattr(args, "handler", None)
    if handler is None:
        parser.print_help()
        return 1
    return handler(args)


def _bootstrap_logging(*, require_imap: bool = False):
    try:
        settings = load_settings()
        settings.validate()
        if require_imap:
            settings.imap.validate()
        setup_logging(settings.log_level, settings.logs_dir)
        return settings
    except ConfigError as exc:
        print(f"Configuration error: {exc}", file=sys.stderr)
        raise


def _cmd_process(args: argparse.Namespace) -> int:
    try:
        settings = _bootstrap_logging(require_imap=False)
    except ConfigError:
        return 1
    except Exception as exc:  # noqa: BLE001
        print(f"Startup failure: {exc}", file=sys.stderr)
        return 1

    logger.info(
        "Starting pipeline (mode=%s input=%s)",
        settings.extraction_mode,
        settings.input_dir,
    )
    try:
        result = run_pipeline(settings)
    except OSError as exc:
        logger.error("Export failed: %s", exc)
        return 1
    except Exception:
        logger.exception("Pipeline hard failure")
        return 1

    summary = format_summary(result)
    print(summary)
    logger.info("Run complete\n%s", summary)

    if result.total == 0:
        return 0
    if result.failure_count == 0:
        return 0
    return 2


def _cmd_email_test(args: argparse.Namespace) -> int:
    try:
        settings = _bootstrap_logging(require_imap=True)
    except ConfigError:
        return 1
    except Exception as exc:  # noqa: BLE001
        print(f"Startup failure: {exc}", file=sys.stderr)
        return 1

    try:
        lines = run_connection_test(settings)
    except (ConfigError, ImapClientError) as exc:
        print(format_connection_error(exc), file=sys.stderr)
        logger.error("IMAP connection test failed: %s", exc)
        return 1
    except Exception as exc:  # noqa: BLE001
        print(format_connection_error(exc), file=sys.stderr)
        logger.exception("IMAP connection test failed unexpectedly")
        return 1

    for line in lines:
        print(line)
    return 0


def _cmd_email_inspect(args: argparse.Namespace) -> int:
    try:
        settings = _bootstrap_logging(require_imap=True)
    except ConfigError:
        return 1
    except Exception as exc:  # noqa: BLE001
        print(f"Startup failure: {exc}", file=sys.stderr)
        return 1

    try:
        emails = inspect_mailbox(
            settings,
            since=args.since,
            until=args.until,
            include_unknown=args.include_unknown,
            limit=args.limit,
        )
    except (ConfigError, ImapClientError) as exc:
        print(format_connection_error(exc), file=sys.stderr)
        logger.error("Email inspection failed: %s", exc)
        return 1
    except Exception as exc:  # noqa: BLE001
        print(format_connection_error(exc), file=sys.stderr)
        logger.exception("Email inspection failed unexpectedly")
        return 1

    print(format_inspection_report(emails))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
