"""CLI entry point for the college applicants PDF → CSV pipeline.

Prefer ``python -m college_applicants`` for subcommands (email test/inspect).
``python main.py`` remains supported and runs the local PDF pipeline.
"""

from __future__ import annotations

from src.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
