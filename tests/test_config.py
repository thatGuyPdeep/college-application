"""Tests for configuration loading."""

from pathlib import Path

import pytest

from src.config import ConfigError, load_settings


def test_local_mode_needs_no_api_key(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    env = tmp_path / ".env"
    env.write_text(
        "\n".join(
            [
                f"INPUT_DIR={tmp_path / 'in'}",
                f"OUTPUT_DIR={tmp_path / 'out'}",
                f"OUTPUT_CSV={tmp_path / 'out' / 'applicants.csv'}",
                "EXTRACTION_MODE=local",
                "LOG_LEVEL=DEBUG",
            ]
        ),
        encoding="utf-8",
    )
    monkeypatch.delenv("OPENAI_API_KEY", raising=False)
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    settings = load_settings(env)
    assert settings.extraction_mode == "local"
    settings.validate()


def test_llm_mode_requires_api_key(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    env = tmp_path / ".env"
    env.write_text(
        "EXTRACTION_MODE=llm\nLLM_PROVIDER=openai\nOPENAI_API_KEY=\n",
        encoding="utf-8",
    )
    monkeypatch.delenv("OPENAI_API_KEY", raising=False)
    settings = load_settings(env)
    with pytest.raises(ConfigError):
        settings.validate()


def test_llm_mode_with_key(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    env = tmp_path / ".env"
    env.write_text(
        "EXTRACTION_MODE=llm\nLLM_PROVIDER=openai\nOPENAI_API_KEY=sk-test\n",
        encoding="utf-8",
    )
    monkeypatch.setenv("OPENAI_API_KEY", "sk-test")
    settings = load_settings(env)
    settings.validate()
