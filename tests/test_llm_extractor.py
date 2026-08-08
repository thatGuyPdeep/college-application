"""Tests for LLM helper utilities (no live API calls)."""

from src.extractor.llm_extractor import build_user_prompt, strip_json_fences


def test_strip_json_fences() -> None:
    raw = '```json\n{"applicant_name": "A"}\n```'
    assert strip_json_fences(raw) == '{"applicant_name": "A"}'


def test_build_user_prompt_contains_text() -> None:
    prompt = build_user_prompt("Hello PDF")
    assert "Hello PDF" in prompt
    assert "BEGIN PDF TEXT" in prompt
