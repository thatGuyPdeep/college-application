"""LLM-based structured extraction for applicant PDF text."""

from __future__ import annotations

import json
import logging
import re
import time
from typing import Any

from src.config import Settings

logger = logging.getLogger(__name__)

SYSTEM_PROMPT = """You are a careful data-extraction assistant for college applicant PDF forms.

Task:
- Read the provided plain text extracted from an application PDF.
- Extract applicant information into a single JSON object.
- Output JSON only. No markdown fences. No commentary.

Rules:
1. Use exactly these top-level keys:
   applicant_name, fathers_name, caste, date_of_birth, address, phone_number,
   education, technical_qualifications, experiences
2. If a field is missing, unreadable, or not present → use null (or [] for lists).
3. Never invent, guess, or normalize names/addresses beyond what appears in the text.
4. Preserve names, addresses, phone numbers, and dates exactly as written.
5. Include ALL education entries, ALL technical qualifications, and ALL experiences found.
6. Do not add keys not listed in the schema.
7. education items use keys: class, board_or_university, percentage
8. technical_qualifications items use keys: qualification_type, board_or_university, projects, publications
9. experiences items use keys: organization, role, duration, description
10. If a section appears as a table, extract every row that looks like a record.
"""


class LlmExtractionError(Exception):
    """Raised when the LLM call fails after retries."""

    def __init__(self, message: str, reason: str = "llm_error") -> None:
        super().__init__(message)
        self.reason = reason


def build_user_prompt(pdf_text: str) -> str:
    return (
        "Extract applicant data from the following PDF text.\n\n"
        "--- BEGIN PDF TEXT ---\n"
        f"{pdf_text}\n"
        "--- END PDF TEXT ---\n\n"
        "Return a single JSON object matching the schema."
    )


def strip_json_fences(text: str) -> str:
    """Remove accidental markdown code fences around JSON."""
    cleaned = text.strip()
    fence = re.match(
        r"^```(?:json)?\s*(.*?)\s*```$",
        cleaned,
        flags=re.DOTALL | re.IGNORECASE,
    )
    if fence:
        return fence.group(1).strip()
    return cleaned


def _call_openai(settings: Settings, pdf_text: str) -> str:
    from openai import OpenAI, RateLimitError, APITimeoutError, APIError

    client = OpenAI(
        api_key=settings.openai_api_key,
        timeout=settings.llm_timeout_seconds,
    )
    last_error: Exception | None = None
    for attempt in range(1, settings.llm_max_retries + 1):
        try:
            response = client.chat.completions.create(
                model=settings.llm_model,
                temperature=0,
                response_format={"type": "json_object"},
                messages=[
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {"role": "user", "content": build_user_prompt(pdf_text)},
                ],
            )
            content = response.choices[0].message.content or ""
            return content
        except (RateLimitError, APITimeoutError, APIError) as exc:
            last_error = exc
            sleep_for = min(2**attempt, 30)
            logger.warning(
                "OpenAI attempt %s/%s failed (%s); retrying in %ss",
                attempt,
                settings.llm_max_retries,
                exc,
                sleep_for,
            )
            time.sleep(sleep_for)
    reason = "llm_rate_limit" if last_error and "rate" in str(last_error).lower() else "llm_timeout"
    raise LlmExtractionError(
        f"OpenAI extraction failed after retries: {last_error}",
        reason=reason,
    )


def _call_gemini(settings: Settings, pdf_text: str) -> str:
    import google.generativeai as genai
    from google.api_core import exceptions as google_exceptions

    genai.configure(api_key=settings.gemini_api_key)
    model = genai.GenerativeModel(
        settings.llm_model,
        system_instruction=SYSTEM_PROMPT,
    )
    last_error: Exception | None = None
    for attempt in range(1, settings.llm_max_retries + 1):
        try:
            response = model.generate_content(
                build_user_prompt(pdf_text),
                generation_config={
                    "temperature": 0,
                    "response_mime_type": "application/json",
                },
                request_options={"timeout": settings.llm_timeout_seconds},
            )
            return response.text or ""
        except (
            google_exceptions.ResourceExhausted,
            google_exceptions.DeadlineExceeded,
            google_exceptions.ServiceUnavailable,
            google_exceptions.GoogleAPIError,
        ) as exc:
            last_error = exc
            sleep_for = min(2**attempt, 30)
            logger.warning(
                "Gemini attempt %s/%s failed (%s); retrying in %ss",
                attempt,
                settings.llm_max_retries,
                exc,
                sleep_for,
            )
            time.sleep(sleep_for)
    reason = (
        "llm_rate_limit"
        if last_error and "quota" in str(last_error).lower()
        else "llm_timeout"
    )
    raise LlmExtractionError(
        f"Gemini extraction failed after retries: {last_error}",
        reason=reason,
    )


def extract_applicant_json(pdf_text: str, settings: Settings) -> str:
    """Call the configured LLM and return a JSON string (fences stripped)."""
    started = time.perf_counter()
    provider = settings.llm_provider.lower().strip()
    if provider == "openai":
        raw = _call_openai(settings, pdf_text)
    elif provider == "gemini":
        raw = _call_gemini(settings, pdf_text)
    else:
        raise LlmExtractionError(
            f"Unsupported LLM provider: {provider}",
            reason="config_error",
        )

    cleaned = strip_json_fences(raw)
    elapsed = time.perf_counter() - started
    logger.info("LLM extraction via %s completed in %.2fs", provider, elapsed)

    # Ensure it is at least parseable JSON shape later; early sanity check
    try:
        parsed: Any = json.loads(cleaned)
        if not isinstance(parsed, dict):
            raise LlmExtractionError(
                "LLM returned JSON that is not an object",
                reason="invalid_json",
            )
    except json.JSONDecodeError:
        # Let validator quarantine; still return cleaned string
        logger.warning("LLM response is not valid JSON; passing to validator")

    return cleaned
