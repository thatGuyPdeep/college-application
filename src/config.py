"""Application settings loaded from environment variables."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

from dotenv import load_dotenv

PROJECT_ROOT = Path(__file__).resolve().parent.parent

# Defaults for recruitment filtering — overridable via env (not business logic).
DEFAULT_RECRUITMENT_KEYWORDS: tuple[str, ...] = (
    "application",
    "recruitment",
    "faculty",
    "professor",
    "assistant professor",
    "associate professor",
    "non teaching",
    "non-teaching",
    "librarian",
    "lab technician",
    "job application",
    "employment",
)

DEFAULT_ATTACHMENT_EXTENSIONS: tuple[str, ...] = (
    ".pdf",
    ".doc",
    ".docx",
    ".jpg",
    ".jpeg",
    ".png",
)


class ConfigError(Exception):
    """Raised when required configuration is missing or invalid."""


@dataclass(frozen=True)
class ImapSettings:
    """Hostinger (or other) IMAP connection settings."""

    host: str
    port: int
    username: str
    password: str
    mailbox: str

    def validate(self) -> None:
        """Require credentials for email ingestion commands."""
        if not self.host.strip():
            raise ConfigError("IMAP_HOST is required for email ingestion")
        if self.port <= 0:
            raise ConfigError(f"Invalid IMAP_PORT={self.port}")
        if not self.username.strip():
            raise ConfigError("IMAP_USERNAME is required for email ingestion")
        if not self.password:
            raise ConfigError("IMAP_PASSWORD is required for email ingestion")
        if not self.mailbox.strip():
            raise ConfigError("IMAP_MAILBOX is required for email ingestion")


@dataclass(frozen=True)
class RecruitmentFilterSettings:
    """Configurable recruitment email classification rules."""

    keywords: tuple[str, ...]
    exclude_keywords: tuple[str, ...]
    require_attachment: bool
    download_unknown: bool
    supported_extensions: tuple[str, ...]


@dataclass(frozen=True)
class Settings:
    input_dir: Path
    output_dir: Path
    output_csv: Path
    errors_dir: Path
    logs_dir: Path
    log_level: str
    extraction_mode: str
    llm_provider: str
    llm_model: str
    llm_timeout_seconds: int
    llm_max_retries: int
    openai_api_key: str | None
    gemini_api_key: str | None
    ocr_enabled: bool
    ocr_min_text_chars: int
    ocr_language: str
    tesseract_cmd: str | None
    ocr_max_pages: int | None
    imap: ImapSettings = field(
        default_factory=lambda: ImapSettings(
            host="imap.hostinger.com",
            port=993,
            username="",
            password="",
            mailbox="INBOX",
        )
    )
    recruitment_filter: RecruitmentFilterSettings = field(
        default_factory=lambda: RecruitmentFilterSettings(
            keywords=DEFAULT_RECRUITMENT_KEYWORDS,
            exclude_keywords=(),
            require_attachment=False,
            download_unknown=False,
            supported_extensions=DEFAULT_ATTACHMENT_EXTENSIONS,
        )
    )
    email_raw_dir: Path = field(
        default_factory=lambda: PROJECT_ROOT / "data" / "raw" / "recruitment"
    )
    email_db_path: Path = field(
        default_factory=lambda: PROJECT_ROOT / "data" / "raw" / "ingestion.db"
    )

    def validate(self) -> None:
        mode = self.extraction_mode.lower().strip()
        if mode not in {"local", "llm"}:
            raise ConfigError(
                f"Unsupported EXTRACTION_MODE={self.extraction_mode!r}; "
                "use 'local' (default, no API) or 'llm'"
            )
        if mode == "llm":
            self.require_llm_credentials()

    def require_llm_credentials(self) -> None:
        provider = self.llm_provider.lower().strip()
        if provider == "openai":
            if not self.openai_api_key:
                raise ConfigError(
                    "OPENAI_API_KEY is required when EXTRACTION_MODE=llm "
                    "and LLM_PROVIDER=openai"
                )
        elif provider == "gemini":
            if not self.gemini_api_key:
                raise ConfigError(
                    "GEMINI_API_KEY is required when EXTRACTION_MODE=llm "
                    "and LLM_PROVIDER=gemini"
                )
        else:
            raise ConfigError(
                f"Unsupported LLM_PROVIDER={self.llm_provider!r}; "
                "use 'openai' or 'gemini'"
            )


def _as_bool(value: str | None, default: bool = False) -> bool:
    if value is None or value.strip() == "":
        return default
    return value.strip().lower() in {"1", "true", "yes", "on"}


def _as_int(value: str | None, default: int) -> int:
    if value is None or value.strip() == "":
        return default
    return int(value)


def _resolve_path(raw: str) -> Path:
    path = Path(raw)
    if not path.is_absolute():
        path = PROJECT_ROOT / path
    return path.resolve()


def _parse_csv_list(value: str | None, defaults: tuple[str, ...]) -> tuple[str, ...]:
    """Parse a comma-separated env list; empty/missing uses defaults."""
    if value is None:
        return defaults
    stripped = value.strip()
    if not stripped:
        return defaults
    items = tuple(part.strip() for part in stripped.split(",") if part.strip())
    return items if items else defaults


def _parse_optional_csv_list(value: str | None) -> tuple[str, ...]:
    if value is None or not value.strip():
        return ()
    return tuple(part.strip() for part in value.split(",") if part.strip())


def load_settings(env_file: Path | None = None) -> Settings:
    """Load settings from `.env` and process environment."""
    dotenv_path = env_file or (PROJECT_ROOT / ".env")
    # Explicit env_file (e.g. tests) overrides; default .env does not clobber OS env.
    load_dotenv(dotenv_path, override=env_file is not None)

    output_dir = _resolve_path(os.getenv("OUTPUT_DIR", "data/output"))
    settings = Settings(
        input_dir=_resolve_path(os.getenv("INPUT_DIR", "data/input_pdfs")),
        output_dir=output_dir,
        output_csv=_resolve_path(
            os.getenv("OUTPUT_CSV", "data/output/applicants.csv")
        ),
        errors_dir=output_dir / "errors",
        logs_dir=output_dir / "logs",
        log_level=os.getenv("LOG_LEVEL", "INFO").upper(),
        extraction_mode=os.getenv("EXTRACTION_MODE", "local").lower().strip(),
        llm_provider=os.getenv("LLM_PROVIDER", "openai").lower().strip(),
        llm_model=os.getenv("LLM_MODEL", "gpt-4o-mini"),
        llm_timeout_seconds=_as_int(os.getenv("LLM_TIMEOUT_SECONDS"), 60),
        llm_max_retries=_as_int(os.getenv("LLM_MAX_RETRIES"), 3),
        openai_api_key=os.getenv("OPENAI_API_KEY") or None,
        gemini_api_key=os.getenv("GEMINI_API_KEY") or None,
        ocr_enabled=_as_bool(os.getenv("OCR_ENABLED"), False),
        ocr_min_text_chars=_as_int(os.getenv("OCR_MIN_TEXT_CHARS"), 50),
        ocr_language=os.getenv("OCR_LANGUAGE", "eng"),
        tesseract_cmd=os.getenv("TESSERACT_CMD") or None,
        ocr_max_pages=_as_int(os.getenv("OCR_MAX_PAGES"), 15) or None,
        imap=ImapSettings(
            host=os.getenv("IMAP_HOST", "imap.hostinger.com").strip(),
            port=_as_int(os.getenv("IMAP_PORT"), 993),
            username=(os.getenv("IMAP_USERNAME") or "").strip(),
            password=os.getenv("IMAP_PASSWORD") or "",
            mailbox=(os.getenv("IMAP_MAILBOX") or "INBOX").strip(),
        ),
        recruitment_filter=RecruitmentFilterSettings(
            keywords=_parse_csv_list(
                os.getenv("RECRUITMENT_KEYWORDS"),
                DEFAULT_RECRUITMENT_KEYWORDS,
            ),
            exclude_keywords=_parse_optional_csv_list(
                os.getenv("RECRUITMENT_EXCLUDE_KEYWORDS")
            ),
            require_attachment=_as_bool(
                os.getenv("RECRUITMENT_REQUIRE_ATTACHMENT"), False
            ),
            download_unknown=_as_bool(os.getenv("EMAIL_DOWNLOAD_UNKNOWN"), False),
            supported_extensions=_parse_csv_list(
                os.getenv("EMAIL_ATTACHMENT_EXTENSIONS"),
                DEFAULT_ATTACHMENT_EXTENSIONS,
            ),
        ),
        email_raw_dir=_resolve_path(
            os.getenv("EMAIL_RAW_DIR", "data/raw/recruitment")
        ),
        email_db_path=_resolve_path(
            os.getenv("EMAIL_DB_PATH", "data/raw/ingestion.db")
        ),
    )
    return settings
