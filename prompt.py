"""Prompt construction for the Accessible PowerPoint Generator."""

from __future__ import annotations

from config import DEFAULT_MAX_ALT_TEXT_WORDS

_SYSTEM_PROMPT = """You write concise instructional alt text for undergraduate biology slides.
Describe educationally relevant visual information accurately. Use the slide title and
instructional text only as context. Do not repeat nearby text, invent details, or reveal
an answer students must determine. Avoid 'image of' and return only the alt text."""

_USER_PROMPT_TEMPLATE = """Create alt text for the attached PowerPoint picture.

Slide title: {slide_title}

Instructional context: {instructional_context}

Requirements:
- Use no more than {max_words} words.
- Focus on details supporting the instructional purpose.
- Include meaningful labels, relationships, trends, or processes when visible.
- Omit decorative details, credits, licenses, URLs, and redundant wording.
- Do not mention the slide or the act of viewing the picture.
- Return only the finished alt text, without a heading or explanation."""


def build_system_prompt() -> str:
    """Return the shared system prompt for alt-text generation."""
    return _SYSTEM_PROMPT.strip()


def build_alt_text_prompt(
    slide_title: str | None,
    instructional_context: str | None,
    max_words: int = DEFAULT_MAX_ALT_TEXT_WORDS,
) -> str:
    """Build an image-specific prompt from prepared slide context."""
    if max_words < 1:
        raise ValueError("max_words must be at least 1.")

    title = " ".join((slide_title or "Untitled slide").split())
    context = " ".join((instructional_context or "No additional context.").split())
    return _USER_PROMPT_TEMPLATE.format(
        slide_title=title,
        instructional_context=context,
        max_words=max_words,
    ).strip()
