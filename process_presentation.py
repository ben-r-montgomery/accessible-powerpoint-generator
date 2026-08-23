#!/usr/bin/env python3
"""
Accessible PowerPoint Generator - process_presentation.py - Version 2

Process a PowerPoint presentation and generate a reviewable CSV of
instructional alt text for every picture in slide order.

This module is intentionally focused on presentation orchestration. The
PowerPoint-specific extraction, context filtering, OpenAI integration, and
CSV-writing helpers live in alttext.py.

Version 2 design goals:
- Preserve slide order and picture order.
- Keep picture bytes in memory; do not create intermediate image files.
- Reuse the processing classes and functions from alttext.py.
- Continue processing when one picture fails.
- Never modify or overwrite the source PowerPoint.
- Provide a clean command-line entry point for batch processing.

macOS usage:
    python3 process_presentation.py Lecture.pptx

Examples:
    python3 process_presentation.py Lecture.pptx \
        --output Lecture_alt_text.csv

    python3 process_presentation.py Lecture.pptx \
        --model gpt-5.5 --min-words 30 --max-words 60

Requirements:
    pip install openai python-pptx
    export OPENAI_API_KEY="your_api_key"
"""

from __future__ import annotations

import argparse
import logging
import os
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from openai import OpenAI
from pptx import Presentation

from alttext import (
    DEFAULT_MAX_WORDS,
    DEFAULT_MIN_WORDS,
    DEFAULT_MODEL,
    DEFAULT_OUTPUT_SUFFIX,
    AltTextGenerator,
    AltTextResult,
    build_slide_context,
    extract_pictures,
    validate_output_path,
    write_results_csv,
)


@dataclass(frozen=True)
class ProcessingSummary:
    """Counts and output information for one presentation run."""

    slides_processed: int
    pictures_processed: int
    successful: int
    errors: int
    output_path: Path


class PresentationProcessor:
    """
    Orchestrate PowerPoint reading and alt-text generation.

    The processor deliberately does not contain prompt text or OpenAI request
    construction. Those responsibilities belong to AltTextGenerator in
    alttext.py, keeping this module focused on presentation workflow.
    """

    def __init__(self, generator: AltTextGenerator) -> None:
        self.generator = generator

    def process(self, presentation_path: Path) -> tuple[list[AltTextResult], int]:
        """
        Process every slide and picture in source order.

        Returns:
            A list of per-picture results and the number of slides processed.

        Raises:
            FileNotFoundError: if the presentation does not exist.
            ValueError: if the input is not a .pptx file.
        """
        presentation_path = presentation_path.expanduser().resolve()

        if not presentation_path.exists():
            raise FileNotFoundError(
                f"Presentation not found: {presentation_path}"
            )

        if not presentation_path.is_file():
            raise ValueError(
                f"Presentation path is not a file: {presentation_path}"
            )

        if presentation_path.suffix.lower() != ".pptx":
            raise ValueError(
                "The input file must be a .pptx PowerPoint presentation."
            )

        logging.info("Opening presentation: %s", presentation_path)
        presentation = Presentation(str(presentation_path))

        results: list[AltTextResult] = []

        for slide_number, slide in enumerate(presentation.slides, start=1):
            context = build_slide_context(slide)
            pictures = extract_pictures(slide, slide_number)

            logging.info(
                "Slide %d/%d: %d picture(s), title=%r",
                slide_number,
                len(presentation.slides),
                len(pictures),
                context.title,
            )

            for picture in pictures:
                result = self._process_picture(picture, context)
                results.append(result)

        return results, len(presentation.slides)

    def _process_picture(self, picture, context) -> AltTextResult:
        """Generate alt text for one picture without writing an image file."""
        logging.info(
            "Processing slide %d picture %d",
            picture.slide_number,
            picture.picture_number,
        )

        try:
            alt_text = self.generator.generate(picture, context)
        except Exception as exc:
            logging.exception(
                "Failed to generate alt text for slide %d picture %d.",
                picture.slide_number,
                picture.picture_number,
            )
            return AltTextResult(
                slide_number=picture.slide_number,
                picture_number=picture.picture_number,
                slide_title=context.title,
                instructional_context=context.combined_text,
                image_extension=picture.image_extension,
                alt_text="",
                status="error",
                error=str(exc),
            )

        return AltTextResult(
            slide_number=picture.slide_number,
            picture_number=picture.picture_number,
            slide_title=context.title,
            instructional_context=context.combined_text,
            image_extension=picture.image_extension,
            alt_text=alt_text,
            status="success",
        )


def default_output_path(input_path: Path) -> Path:
    """Return the default CSV path beside the source presentation."""
    return input_path.with_name(input_path.stem + DEFAULT_OUTPUT_SUFFIX)


def parse_args(argv: Iterable[str] | None = None) -> argparse.Namespace:
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description=(
            "Generate instructional alt text for every picture in a "
            "PowerPoint presentation."
        )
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
        help=(
            "Minimum target word count for generated alt text "
            f"(default: {DEFAULT_MIN_WORDS})."
        ),
    )
    parser.add_argument(
        "--max-words",
        type=int,
        default=DEFAULT_MAX_WORDS,
        help=(
            "Maximum target word count for generated alt text "
            f"(default: {DEFAULT_MAX_WORDS})."
        ),
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Enable detailed logging.",
    )

    return parser.parse_args(argv)


def configure_logging(verbose: bool) -> None:
    """Configure a simple CLI-friendly logging format."""
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="%(levelname)s: %(message)s",
    )


def require_api_key() -> None:
    """Fail early with a helpful macOS setup message when no API key exists."""
    if os.getenv("OPENAI_API_KEY"):
        return

    raise EnvironmentError(
        "OPENAI_API_KEY is not set. On macOS, run:\n"
        '  export OPENAI_API_KEY="your_api_key"'
    )


def build_generator(args: argparse.Namespace) -> AltTextGenerator:
    """Create the OpenAI-backed alt-text generator from CLI settings."""
    require_api_key()

    client = OpenAI()
    return AltTextGenerator(
        client=client,
        model=args.model,
        min_words=args.min_words,
        max_words=args.max_words,
    )


def summarize_results(
    results: list[AltTextResult],
    slides_processed: int,
    output_path: Path,
) -> ProcessingSummary:
    """Build a compact summary for console reporting and callers."""
    successful = sum(result.status == "success" for result in results)
    errors = sum(result.status == "error" for result in results)

    return ProcessingSummary(
        slides_processed=slides_processed,
        pictures_processed=len(results),
        successful=successful,
        errors=errors,
        output_path=output_path,
    )


def print_summary(summary: ProcessingSummary) -> None:
    """Print a human-readable processing summary."""
    print()
    print("Completed.")
    print(f"Slides processed:   {summary.slides_processed}")
    print(f"Pictures processed: {summary.pictures_processed}")
    print(f"Successful:         {summary.successful}")
    print(f"Errors:             {summary.errors}")
    print(f"CSV:                {summary.output_path}")
    print("Original PowerPoint was not modified.")


def main(argv: Iterable[str] | None = None) -> int:
    """Application entry point."""
    args = parse_args(argv)
    configure_logging(args.verbose)

    input_path = args.presentation.expanduser()
    output_path = (
        args.output.expanduser()
        if args.output is not None
        else default_output_path(input_path)
    )

    try:
        validate_output_path(output_path, input_path)

        generator = build_generator(args)
        processor = PresentationProcessor(generator)

        results, slides_processed = processor.process(input_path)
        write_results_csv(results, output_path)

        summary = summarize_results(
            results=results,
            slides_processed=slides_processed,
            output_path=output_path,
        )
        print_summary(summary)

        # Return a non-zero status when some pictures failed so shell scripts
        # can detect that the CSV needs review, while still preserving all
        # successful results.
        return 0 if summary.errors == 0 else 2

    except KeyboardInterrupt:
        logging.error("Operation cancelled by user.")
        return 130
    except Exception as exc:
        logging.exception("Unhandled exception")
        return 1


if __name__ == "__main__":
    sys.exit(main())
