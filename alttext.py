#!/usr/bin/env python3
"""
PowerPoint Accessible PowerPoint Generator - Version 2

Generate reviewable instructional alt text for pictures in a PowerPoint
presentation using the OpenAI Responses API and a vision-capable model.

Version 2 design goals:
- Keep PowerPoint processing separate from OpenAI processing.
- Preserve slide order and picture order.
- Process picture bytes directly from PowerPoint in memory.
- Ignore likely non-instructional text such as credits, licenses, URLs,
  and attribution boilerplate when building slide context.
- Save a reviewable CSV without modifying the source presentation.
- Make prompts and output settings easy to change.

macOS usage example:
    python3 alttext.py Lecture.pptx

Optional arguments:
    python3 alttext.py Lecture.pptx --output alt_text.csv
    python3 alttext.py Lecture.pptx --model gpt-5.5
    python3 alttext.py Lecture.pptx --min-words 40 --max-words 80

Requirements:
    pip install openai python-pptx
    export OPENAI_API_KEY="your_api_key"
"""

from __future__ import annotations

import argparse
import base64
import csv
import logging
import mimetypes
import os
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Sequence

from openai import OpenAI
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE


# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

DEFAULT_MODEL = "gpt-5.5"
DEFAULT_MIN_WORDS = 40
DEFAULT_MAX_WORDS = 80
DEFAULT_OUTPUT_SUFFIX = "_alt_text.csv"

# A small set of terms commonly associated with text that should not become
# part of instructional context. This is intentionally conservative: the goal
# is to remove obvious attribution/administrative text without accidentally
# deleting biology content.
NON_INSTRUCTIONAL_MARKERS = (
    "photo by",
    "photograph by",
    "image by",
    "figure credit",
    "image credit",
    "photo credit",
    "credit:",
    "credits:",
    "courtesy of",
    "source:",
    "licensed under",
    "license:",
    "creative commons",
    "cc by",
    "cc-by",
    "public domain",
    "all rights reserved",
    "doi:",
    "www.",
    "http://",
    "https://",
)

# URL-like text is almost always metadata rather than instructional text.
URL_PATTERN = re.compile(
    r"(?:https?://|www\.)\S+|\b[a-z0-9.-]+\.(?:com|org|edu|gov|net|io)\b\S*",
    re.IGNORECASE,
)

# Creative Commons/license identifiers often appear as short, isolated text.
LICENSE_PATTERN = re.compile(
    r"\b(?:CC\s*BY(?:-?SA|-?NC|-?ND)?|CC0|GFDL|GPL)\b",
    re.IGNORECASE,
)

# A standalone copyright line is generally attribution rather than instruction.
COPYRIGHT_PATTERN = re.compile(r"(?:^|\s)[©®]\s*\d{4}|\bcopyright\b", re.IGNORECASE)


# ---------------------------------------------------------------------------
# Data models
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class PictureRecord:
    """A picture extracted from a PowerPoint slide, kept entirely in memory."""

    slide_number: int
    picture_number: int
    shape_index: int
    image_extension: str
    image_mime_type: str
    image_bytes: bytes


@dataclass(frozen=True)
class SlideContext:
    """Instructional context selected from one slide."""

    title: str
    instructional_text: tuple[str, ...]

    @property
    def combined_text(self) -> str:
        """Return context in a compact, readable form for the model."""
        sections: list[str] = []

        if self.title:
            sections.append(f"Slide title: {self.title}")

        if self.instructional_text:
            sections.append(
                "Instructional slide text:\n"
                + "\n".join(self.instructional_text)
            )

        return "\n\n".join(sections).strip()


@dataclass(frozen=True)
class AltTextResult:
    """One reviewable alt-text result."""

    slide_number: int
    picture_number: int
    slide_title: str
    instructional_context: str
    image_extension: str
    alt_text: str
    status: str
    error: str = ""


# ---------------------------------------------------------------------------
# Prompt configuration
# ---------------------------------------------------------------------------

SYSTEM_PROMPT = """
You write accessible instructional alt text for undergraduate biology lecture
presentations.

Your job is to describe what matters educationally about the supplied image,
using the slide context to determine its instructional purpose.

Core principles:
- Be accurate, concise, and useful to a student using a screen reader.
- Describe the important visual relationships, structures, processes, trends,
  comparisons, or other concepts that the image teaches.
- Prefer meaning and instructional purpose over exhaustive visual inventory.
- Do not simply repeat nearby slide text.
- Do not invent facts that are not supported by the image or context.
- Do not begin with phrases such as "Image of" or "Picture of" unless that
  wording is genuinely useful.
- Do not include photo credits, licensing information, URLs, or attribution.
- When the image is being used to test students' visual identification or
  inference, do not reveal the answer. Describe the relevant visual evidence
  or instructional purpose without supplying the expected answer.
- If labels are central to the instructional purpose, incorporate the most
  important labels naturally rather than listing every label.
""".strip()

USER_PROMPT_TEMPLATE = """
Write concise instructional alt text for this undergraduate biology lecture image.

{context}

Length target: approximately {min_words}-{max_words} words.

Return only the alt text. Do not add a heading, quotation marks, commentary,
or a note about uncertainty.
""".strip()


# ---------------------------------------------------------------------------
# PowerPoint text handling
# ---------------------------------------------------------------------------

def normalize_text(text: str) -> str:
    """Collapse whitespace while preserving readable word boundaries."""
    return re.sub(r"\s+", " ", text).strip()


def is_non_instructional_text(text: str) -> bool:
    """Return True when text looks like attribution or administrative metadata."""
    cleaned = normalize_text(text)
    if not cleaned:
        return True

    lowered = cleaned.lower()

    if URL_PATTERN.search(cleaned):
        return True

    if LICENSE_PATTERN.search(cleaned):
        return True

    if COPYRIGHT_PATTERN.search(cleaned):
        return True

    if any(marker in lowered for marker in NON_INSTRUCTIONAL_MARKERS):
        return True

    # Very short attribution-like lines are usually not useful instructional
    # context. Keep short scientific statements if they contain more than a
    # bare name/credit pattern.
    if len(cleaned.split()) <= 4 and re.search(
        r"\b(?:credit|courtesy|source|photo|photograph|image|license)\b",
        lowered,
    ):
        return True

    return False


def extract_shape_text(shape) -> list[str]:
    """Extract visible text from a shape, including table cells when possible."""
    results: list[str] = []

    if getattr(shape, "has_text_frame", False):
        text = normalize_text(shape.text)
        if text:
            results.append(text)

    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                text = normalize_text(cell.text)
                if text:
                    results.append(text)

    return results


def find_slide_title(slide) -> str:
    """Find the slide title using PowerPoint's title placeholder when available."""
    try:
        title_shape = slide.shapes.title
    except (AttributeError, ValueError):
        title_shape = None

    if title_shape is not None:
        title = normalize_text(getattr(title_shape, "text", ""))
        if title:
            return title

    # Fallback: use the first text-bearing shape near the top of the slide.
    candidates: list[tuple[float, str]] = []
    for shape in slide.shapes:
        texts = extract_shape_text(shape)
        if not texts:
            continue

        # Prefer the top-most text shape as a practical fallback. We do not
        # attempt to infer a full document hierarchy from the PowerPoint XML.
        candidates.append((float(getattr(shape, "top", 0)), texts[0]))

    if not candidates:
        return ""

    candidates.sort(key=lambda item: item[0])
    return candidates[0][1]


def build_slide_context(slide) -> SlideContext:
    """Extract title and instructional text while filtering metadata-like text."""
    title = find_slide_title(slide)
    instructional_text: list[str] = []

    for shape in slide.shapes:
        for text in extract_shape_text(shape):
            if text == title:
                continue
            if is_non_instructional_text(text):
                continue
            instructional_text.append(text)

    # Preserve on-slide order while removing exact duplicates.
    deduplicated: list[str] = []
    seen: set[str] = set()
    for text in instructional_text:
        key = text.casefold()
        if key in seen:
            continue
        seen.add(key)
        deduplicated.append(text)

    return SlideContext(
        title=title,
        instructional_text=tuple(deduplicated),
    )


# ---------------------------------------------------------------------------
# Picture extraction
# ---------------------------------------------------------------------------

def image_mime_type(extension: str) -> str:
    """Return a MIME type suitable for a data URL."""
    extension = extension.lower().lstrip(".")
    known = {
        "jpg": "image/jpeg",
        "jpeg": "image/jpeg",
        "png": "image/png",
        "gif": "image/gif",
        "bmp": "image/bmp",
        "tif": "image/tiff",
        "tiff": "image/tiff",
        "webp": "image/webp",
    }
    return known.get(extension, mimetypes.types_map.get(f".{extension}", "application/octet-stream"))


def extract_pictures(slide, slide_number: int) -> list[PictureRecord]:
    """
    Extract pictures in their on-slide shape order.

    The image bytes come directly from python-pptx's Picture.image.blob and
    remain in memory. No temporary image file is created.
    """
    pictures: list[PictureRecord] = []
    picture_number = 0

    for shape_index, shape in enumerate(slide.shapes):
        if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
            continue

        picture_number += 1

        try:
            image = shape.image
        except ValueError as exc:
            logging.warning(
                "Skipping slide %d picture %d (%s): %s",
                slide_number,
                picture_number,
                shape.name,
                exc,
            )
            continue

        extension = image.ext.lower().lstrip(".") or "bin"
        mime_type = image_mime_type(extension)

        pictures.append(
            PictureRecord(
                slide_number=slide_number,
                picture_number=picture_number,
                shape_index=shape_index,
                image_extension=extension,
                image_mime_type=mime_type,
                image_bytes=image.blob,
            )
        )

    return pictures


# ---------------------------------------------------------------------------
# OpenAI integration
# ---------------------------------------------------------------------------

class AltTextGenerator:
    """Generate alt text using the OpenAI Responses API."""

    def __init__(
        self,
        client: OpenAI,
        model: str = DEFAULT_MODEL,
        min_words: int = DEFAULT_MIN_WORDS,
        max_words: int = DEFAULT_MAX_WORDS,
    ) -> None:
        if min_words <= 0:
            raise ValueError("min_words must be greater than zero.")
        if max_words < min_words:
            raise ValueError("max_words must be greater than or equal to min_words.")

        self.client = client
        self.model = model
        self.min_words = min_words
        self.max_words = max_words

    def build_user_prompt(self, context: SlideContext) -> str:
        """Build the user prompt from the configurable template."""
        context_text = context.combined_text
        if not context_text:
            context_text = "No instructional slide text was available."

        return USER_PROMPT_TEMPLATE.format(
            context=context_text,
            min_words=self.min_words,
            max_words=self.max_words,
        )

    @staticmethod
    def image_data_url(image_bytes: bytes, mime_type: str) -> str:
        """Convert in-memory image bytes to a data URL."""
        encoded = base64.b64encode(image_bytes).decode("ascii")
        return f"data:{mime_type};base64,{encoded}"

    def generate(self, picture: PictureRecord, context: SlideContext) -> str:
        """Send one image and its slide context to the vision-capable model."""
        response = self.client.responses.create(
            model=self.model,
            input=[
                {
                    "role": "system",
                    "content": [
                        {
                            "type": "input_text",
                            "text": SYSTEM_PROMPT,
                        }
                    ],
                },
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "input_text",
                            "text": self.build_user_prompt(context),
                        },
                        {
                            "type": "input_image",
                            "image_url": self.image_data_url(
                                picture.image_bytes,
                                picture.image_mime_type,
                            ),
                        },
                    ],
                },
            ],
        )

        alt_text = normalize_text(response.output_text)
        if not alt_text:
            raise RuntimeError("The OpenAI response contained no output text.")

        return alt_text


# ---------------------------------------------------------------------------
# CSV output
# ---------------------------------------------------------------------------

def write_results_csv(results: Sequence[AltTextResult], output_path: Path) -> None:
    """Write results in a stable, review-friendly column order."""
    output_path.parent.mkdir(parents=True, exist_ok=True)

    fieldnames = [
        "slide",
        "picture",
        "slide_title",
        "instructional_context",
        "image_extension",
        "alt_text",
        "status",
        "error",
    ]

    with output_path.open("w", newline="", encoding="utf-8-sig") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=fieldnames)
        writer.writeheader()

        for result in results:
            writer.writerow(
                {
                    "slide": result.slide_number,
                    "picture": result.picture_number,
                    "slide_title": result.slide_title,
                    "instructional_context": result.instructional_context,
                    "image_extension": result.image_extension,
                    "alt_text": result.alt_text,
                    "status": result.status,
                    "error": result.error,
                }
            )


# ---------------------------------------------------------------------------
# Presentation processing
# ---------------------------------------------------------------------------

def process_presentation(
    presentation_path: Path,
    output_path: Path,
    generator: AltTextGenerator,
) -> list[AltTextResult]:
    """Process all slides and pictures, preserving source order."""
    if not presentation_path.exists():
        raise FileNotFoundError(f"Presentation not found: {presentation_path}")

    if presentation_path.suffix.lower() != ".pptx":
        raise ValueError("The input file must be a .pptx PowerPoint presentation.")

    logging.info("Opening presentation: %s", presentation_path)
    presentation = Presentation(str(presentation_path))

    results: list[AltTextResult] = []
    total_pictures = 0

    for slide_number, slide in enumerate(presentation.slides, start=1):
        context = build_slide_context(slide)
        pictures = extract_pictures(slide, slide_number)
        total_pictures += len(pictures)

        logging.info(
            "Slide %d: %d picture(s), title=%r",
            slide_number,
            len(pictures),
            context.title,
        )

        for picture in pictures:
            logging.info(
                "Processing slide %d picture %d",
                picture.slide_number,
                picture.picture_number,
            )

            try:
                alt_text = generator.generate(picture, context)
                result = AltTextResult(
                    slide_number=picture.slide_number,
                    picture_number=picture.picture_number,
                    slide_title=context.title,
                    instructional_context=context.combined_text,
                    image_extension=picture.image_extension,
                    alt_text=alt_text,
                    status="success",
                )
            except Exception as exc:  # Keep the rest of the batch running.
                logging.exception(
                    "Failed to generate alt text for slide %d picture %d.",
                    picture.slide_number,
                    picture.picture_number,
                )
                result = AltTextResult(
                    slide_number=picture.slide_number,
                    picture_number=picture.picture_number,
                    slide_title=context.title,
                    instructional_context=context.combined_text,
                    image_extension=picture.image_extension,
                    alt_text="",
                    status="error",
                    error=str(exc),
                )

            results.append(result)

    write_results_csv(results, output_path)
    logging.info(
        "Finished: %d picture(s) processed. Results saved to %s",
        total_pictures,
        output_path,
    )

    return results


# ---------------------------------------------------------------------------
# Command-line interface
# ---------------------------------------------------------------------------

def default_output_path(input_path: Path) -> Path:
    """Generate the default CSV filename beside the source presentation."""
    return input_path.with_name(input_path.stem + DEFAULT_OUTPUT_SUFFIX)


def parse_args(argv: Iterable[str] | None = None) -> argparse.Namespace:
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description="Generate instructional alt text for pictures in a PowerPoint presentation."
    )
    parser.add_argument(
        "presentation",
        type=Path,
        help="Path to the source .pptx presentation.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Output CSV path. Defaults to <presentation>_alt_text.csv.",
    )
    parser.add_argument(
        "--model",
        default=DEFAULT_MODEL,
        help=f"OpenAI model to use (default: {DEFAULT_MODEL}).",
    )
    parser.add_argument(
        "--min-words",
        type=int,
        default=DEFAULT_MIN_WORDS,
        help=f"Minimum target word count for generated alt text (default: {DEFAULT_MIN_WORDS}).",
    )
    parser.add_argument(
        "--max-words",
        type=int,
        default=DEFAULT_MAX_WORDS,
        help=f"Maximum target word count for generated alt text (default: {DEFAULT_MAX_WORDS}).",
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Enable detailed logging.",
    )

    return parser.parse_args(argv)


def validate_output_path(output_path: Path, input_path: Path) -> None:
    """Prevent accidental replacement of the source PowerPoint."""
    try:
        same_file = output_path.resolve() == input_path.resolve()
    except OSError:
        same_file = output_path.absolute() == input_path.absolute()

    if same_file:
        raise ValueError("The output path must not be the same as the original PowerPoint file.")


def main(argv: Iterable[str] | None = None) -> int:
    """Application entry point."""
    args = parse_args(argv)

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(levelname)s: %(message)s",
    )

    input_path = args.presentation.expanduser()
    output_path = (
        args.output.expanduser()
        if args.output is not None
        else default_output_path(input_path)
    )

    try:
        validate_output_path(output_path, input_path)

        if not os.getenv("OPENAI_API_KEY"):
            raise EnvironmentError(
                "OPENAI_API_KEY is not set. On macOS, run:\n"
                '  export OPENAI_API_KEY="your_api_key"'
            )

        client = OpenAI()
        generator = AltTextGenerator(
            client=client,
            model=args.model,
            min_words=args.min_words,
            max_words=args.max_words,
        )

        results = process_presentation(
            presentation_path=input_path,
            output_path=output_path,
            generator=generator,
        )

        success_count = sum(result.status == "success" for result in results)
        error_count = sum(result.status == "error" for result in results)

        print()
        print("Completed.")
        print(f"Pictures processed: {len(results)}")
        print(f"Successful:         {success_count}")
        print(f"Errors:             {error_count}")
        print(f"CSV:                {output_path}")
        print("Original PowerPoint was not modified.")

        return 0 if error_count == 0 else 2

    except KeyboardInterrupt:
        logging.error("Operation cancelled by user.")
        return 130
    except Exception as exc:
        logging.error("%s", exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
