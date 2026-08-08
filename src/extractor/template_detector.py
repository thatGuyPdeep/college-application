"""Future template detection stub for known application forms."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass
class TemplateDetectionResult:
    template_id: str | None
    confidence: float
    used_deterministic: bool = False


def detect_template(text: str) -> TemplateDetectionResult:
    """
    Detect a known form template.

    v1 always returns unknown so the pipeline uses the LLM path.
    """
    _ = text
    return TemplateDetectionResult(
        template_id=None,
        confidence=0.0,
        used_deterministic=False,
    )
