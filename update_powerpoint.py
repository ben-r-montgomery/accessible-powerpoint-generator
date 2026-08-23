#!/usr/bin/env python3
"""Write reviewed image alt text into a new PowerPoint presentation.

The program reads a source ``.pptx`` file and a reviewed CSV, matches rows to
pictures by one-based slide and picture numbers, updates approved alt text, and
saves the result to a new presentation. The source presentation is never
modified or overwritten.
"""

from __future__ import annotations

import argparse
import csv
import sys
from collections.abc import Iterator, Sequence
from dataclasses import dataclass
from pathlib import Path
from zipfile import BadZipFile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.exc import PackageNotFoundError
from pptx.presentation import Presentation as PresentationType
from pptx.shapes.base import BaseShape
from pptx.shapes.picture import Picture
from pptx.shapes.placeholder import PlaceholderPicture
from pptx.slide import Slide


DEFAULT_OUTPUT_SUFFIX = "_with_alt_text.pptx"
VALID_STATUSES = frozenset({"use", "success","revise", "decorative", "skip", "error"})


class UpdatePowerPointError(RuntimeError):
    """Base exception for expected update failures."""


class ReviewCSVError(UpdatePowerPointError):
    """Raised when the reviewed CSV is missing or invalid."""


class PictureMatchError(UpdatePowerPointError):
    """Raised when a CSV row cannot be matched to a presentation picture."""


class AltTextWriteError(UpdatePowerPointError):
    """Raised when alt text cannot be written to a picture shape."""


@dataclass(frozen=True, slots=True)
class ReviewRow:
    """One reviewed CSV instruction for a picture."""

    line_number: int
    slide_number: int
    picture_number: int
    status: str
    alt_text: str

    @property
    def key(self) -> tuple[int, int]:
        """Return the one-based slide and picture lookup key."""
        return self.slide_number, self.picture_number


@dataclass(frozen=True, slots=True)
class PictureReference:
    """A picture shape identified by presentation order."""

    slide_number: int
    picture_number: int
    shape: BaseShape

    @property
    def key(self) -> tuple[int, int]:
        """Return the one-based slide and picture lookup key."""
        return self.slide_number, self.picture_number


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description=(
            "Write reviewed picture alt text into a new PowerPoint presentation."
        )
    )
    parser.add_argument(
        "input_powerpoint",
        type=Path,
        help="Path to the original .pptx presentation.",
    )
    parser.add_argument(
        "csv_path",
        type=Path,
        help="Path to the reviewed CSV file.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help=(
            "Path for the new .pptx file. Defaults to "
            "<input>_with_alt_text.pptx beside the original."
        ),
    )
    return parser.parse_args(argv)


def default_output_path(input_path: Path) -> Path:
    """Return the default output path beside the source presentation."""
    return input_path.with_name(input_path.stem + DEFAULT_OUTPUT_SUFFIX)


def validate_paths(
    input_powerpoint: Path,
    csv_path: Path,
    output_path: Path,
) -> tuple[Path, Path, Path]:
    """Validate and normalize all file paths before processing."""
    source = input_powerpoint.expanduser().resolve()
    reviewed_csv = csv_path.expanduser().resolve()
    destination = output_path.expanduser().resolve()

    if not source.exists():
        raise FileNotFoundError(f"Input PowerPoint not found: {source}")
    if not source.is_file():
        raise ValueError(f"Input PowerPoint path is not a file: {source}")
    if source.suffix.lower() != ".pptx":
        raise ValueError(f"Input PowerPoint must be a .pptx file: {source}")

    if not reviewed_csv.exists():
        raise FileNotFoundError(f"Reviewed CSV not found: {reviewed_csv}")
    if not reviewed_csv.is_file():
        raise ValueError(f"Reviewed CSV path is not a file: {reviewed_csv}")
    if reviewed_csv.suffix.lower() != ".csv":
        raise ValueError(f"Reviewed file must be a .csv file: {reviewed_csv}")

    if destination.suffix.lower() != ".pptx":
        raise ValueError(f"Output path must use the .pptx extension: {destination}")

    if destination == source:
        raise ValueError(
            "The output path resolves to the original PowerPoint. "
            "Choose a different output path."
        )

    if destination.exists():
        try:
            if destination.samefile(source):
                raise ValueError(
                    "The output path refers to the original PowerPoint. "
                    "Choose a different output path."
                )
        except OSError:
            pass

        raise FileExistsError(
            f"Output file already exists and will not be overwritten: {destination}"
        )

    return source, reviewed_csv, destination


def load_presentation(path: Path) -> PresentationType:
    """Open a PowerPoint presentation with clear error reporting."""
    try:
        return Presentation(str(path))
    except (PackageNotFoundError, BadZipFile, KeyError, ValueError, OSError) as exc:
        raise UpdatePowerPointError(
            f"Could not open PowerPoint presentation: {path}"
        ) from exc


def load_review_rows(csv_path: Path) -> dict[tuple[int, int], ReviewRow]:
    """Load and validate reviewed CSV rows keyed by slide and picture."""
    try:
        csv_file = csv_path.open("r", newline="", encoding="utf-8-sig")
    except OSError as exc:
        raise ReviewCSVError(f"Could not open reviewed CSV: {csv_path}") from exc

    with csv_file:
        reader = csv.DictReader(csv_file)
        if reader.fieldnames is None:
            raise ReviewCSVError("The reviewed CSV has no header row.")

        columns = _normalized_column_map(reader.fieldnames)
        missing = [name for name in ("slide", "picture", "alt_text") if name not in columns]
        if missing:
            raise ReviewCSVError(
                "The reviewed CSV is missing required column(s): "
                + ", ".join(missing)
            )

        status_column = columns.get("status") or columns.get("action")
        if status_column is None:
            raise ReviewCSVError(
                "The reviewed CSV must contain a 'status' column. "
                "An 'action' column is also accepted for compatibility with "
                "process_presentation.py."
            )

        rows: dict[tuple[int, int], ReviewRow] = {}
        for line_number, raw_row in enumerate(reader, start=2):
            if _row_is_blank(raw_row):
                continue

            slide_number = _parse_positive_integer(
                raw_row.get(columns["slide"], ""),
                column_name="slide",
                line_number=line_number,
            )
            picture_number = _parse_positive_integer(
                raw_row.get(columns["picture"], ""),
                column_name="picture",
                line_number=line_number,
            )

            raw_status = str(raw_row.get(status_column, "") or "").strip().lower()
            status = raw_status or "use" or "success"
            if status not in VALID_STATUSES:
                allowed = ", ".join(sorted(VALID_STATUSES))
                raise ReviewCSVError(
                    f"CSV line {line_number} has invalid status {raw_status!r}. "
                    f"Expected one of: {allowed}, or blank for 'use'."
                )

            alt_text = str(raw_row.get(columns["alt_text"], "") or "").strip()
            row = ReviewRow(
                line_number=line_number,
                slide_number=slide_number,
                picture_number=picture_number,
                status=status,
                alt_text=alt_text,
            )

            if row.key in rows:
                previous = rows[row.key]
                raise ReviewCSVError(
                    f"CSV line {line_number} duplicates slide {slide_number}, "
                    f"picture {picture_number}, first listed on line "
                    f"{previous.line_number}."
                )

            rows[row.key] = row

    return rows


def _normalized_column_map(fieldnames: Sequence[str | None]) -> dict[str, str]:
    """Map normalized CSV column names to their original header text."""
    columns: dict[str, str] = {}
    for fieldname in fieldnames:
        if fieldname is None:
            continue

        normalized = fieldname.strip().lower()
        if not normalized:
            continue
        if normalized in columns:
            raise ReviewCSVError(
                f"The reviewed CSV contains duplicate column {normalized!r}."
            )
        columns[normalized] = fieldname

    return columns


def _row_is_blank(row: dict[str | None, str | None]) -> bool:
    """Return True when every cell in a CSV row is empty or whitespace."""
    return all(not str(value or "").strip() for value in row.values())


def _parse_positive_integer(
    value: str | None,
    *,
    column_name: str,
    line_number: int,
) -> int:
    """Parse a one-based integer from a CSV cell."""
    text = str(value or "").strip()
    try:
        number = int(text)
    except (TypeError, ValueError) as exc:
        raise ReviewCSVError(
            f"CSV line {line_number} has invalid {column_name} value {text!r}; "
            "a positive whole number is required."
        ) from exc

    if number < 1:
        raise ReviewCSVError(
            f"CSV line {line_number} has invalid {column_name} value {number}; "
            "numbering starts at 1."
        )

    return number


def is_picture_shape(shape: BaseShape) -> bool:
    """Return True for picture shapes counted during alt-text generation."""
    if isinstance(shape, (Picture, PlaceholderPicture)):
        return True

    if shape.shape_type not in {
        MSO_SHAPE_TYPE.PICTURE,
        MSO_SHAPE_TYPE.LINKED_PICTURE,
    }:
        return False

    try:
        shape.image
    except (AttributeError, KeyError, TypeError, ValueError, OSError):
        return False

    return True


def iter_picture_shapes(slide: Slide) -> Iterator[BaseShape]:
    """Yield pictures in slide shape-tree order, including grouped pictures."""
    yield from _iter_picture_shapes_in_collection(slide.shapes)


def _iter_picture_shapes_in_collection(shapes) -> Iterator[BaseShape]:
    """Recursively yield picture shapes from a shape collection."""
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_picture_shapes_in_collection(shape.shapes)
            continue

        if is_picture_shape(shape):
            yield shape


def build_picture_references(
    presentation: PresentationType,
) -> tuple[list[PictureReference], dict[int, int]]:
    """Index all pictures in presentation order and count pictures per slide."""
    references: list[PictureReference] = []
    picture_counts: dict[int, int] = {}

    for slide_number, slide in enumerate(presentation.slides, start=1):
        picture_count = 0
        for picture_count, shape in enumerate(iter_picture_shapes(slide), start=1):
            references.append(
                PictureReference(
                    slide_number=slide_number,
                    picture_number=picture_count,
                    shape=shape,
                )
            )
        picture_counts[slide_number] = picture_count

    return references, picture_counts


def validate_picture_matches(
    rows: dict[tuple[int, int], ReviewRow],
    *,
    slide_count: int,
    picture_counts: dict[int, int],
) -> None:
    """Ensure every reviewed CSV row identifies an existing picture."""
    errors: list[str] = []

    for row in rows.values():
        if row.slide_number > slide_count:
            errors.append(
                f"CSV line {row.line_number} references slide {row.slide_number}, "
                f"but the presentation contains {slide_count} slide(s)."
            )
            continue

        pictures_on_slide = picture_counts.get(row.slide_number, 0)
        if row.picture_number > pictures_on_slide:
            errors.append(
                f"CSV line {row.line_number} references slide {row.slide_number}, "
                f"picture {row.picture_number}, but that slide contains "
                f"{pictures_on_slide} picture(s)."
            )

    if errors:
        raise PictureMatchError(
            "One or more CSV rows could not be matched:\n  - "
            + "\n  - ".join(errors)
        )


def apply_review_rows(
    picture_references: Sequence[PictureReference],
    rows: dict[tuple[int, int], ReviewRow],
) -> tuple[int, int, int]:
    """Apply reviewed actions in original presentation picture order."""
    updated = 0
    cleared = 0
    unchanged = 0

    for picture in picture_references:
        row = rows.get(picture.key)
        if row is None:
            unchanged += 1
            continue

        location = f"slide {picture.slide_number}, picture {picture.picture_number}"

        if row.status in {"use", "success","revise"}:
            set_picture_alt_text(picture.shape, row.alt_text)
            updated += 1
            print(f"Updated {location} with reviewed alt text ({row.status}).")
        elif row.status == "decorative":
            clear_picture_alt_text(picture.shape)
            cleared += 1
            print(f"Cleared alt text for {location} (decorative).")
        else:
            unchanged += 1
            print(f"Left {location} unchanged ({row.status}).")

    return updated, cleared, unchanged


def set_picture_alt_text(shape: BaseShape, alt_text: str) -> None:
    """Write alt text to a picture's non-visual drawing properties."""
    c_nv_pr = _get_nonvisual_drawing_properties(shape)
    c_nv_pr.attrib.pop("title", None)
    c_nv_pr.set("descr", alt_text)


def clear_picture_alt_text(shape: BaseShape) -> None:
    """Remove existing picture alt-text title and description attributes."""
    c_nv_pr = _get_nonvisual_drawing_properties(shape)
    c_nv_pr.attrib.pop("title", None)
    c_nv_pr.attrib.pop("descr", None)


def _get_nonvisual_drawing_properties(shape: BaseShape):
    """Return the picture ``p:cNvPr`` XML element used for alt text."""
    element = getattr(shape, "_element", None)
    if element is None:
        raise AltTextWriteError(
            f"Picture shape {getattr(shape, 'shape_id', '?')} has no XML element."
        )

    try:
        c_nv_pr = element.nvPicPr.cNvPr
    except AttributeError:
        matches = element.xpath(
            "./*[local-name()='nvPicPr']/*[local-name()='cNvPr']"
        )
        if not matches:
            raise AltTextWriteError(
                "Could not locate the picture's non-visual drawing properties "
                f"for shape {getattr(shape, 'shape_id', '?')}."
            )
        c_nv_pr = matches[0]

    return c_nv_pr


def save_presentation(
    presentation: PresentationType,
    output_path: Path,
) -> None:
    """Save the modified presentation to a new output file."""
    try:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        presentation.save(str(output_path))
    except OSError as exc:
        raise UpdatePowerPointError(
            f"Could not save updated PowerPoint: {output_path}"
        ) from exc


def update_powerpoint(
    input_powerpoint: Path,
    csv_path: Path,
    output_path: Path | None = None,
) -> Path:
    """Apply reviewed CSV alt text and save a new PowerPoint presentation."""
    candidate_output = output_path or default_output_path(input_powerpoint)
    source, reviewed_csv, destination = validate_paths(
        input_powerpoint,
        csv_path,
        candidate_output,
    )

    print(f"Opening PowerPoint: {source}")
    presentation = load_presentation(source)

    print(f"Reading reviewed CSV: {reviewed_csv}")
    rows = load_review_rows(reviewed_csv)
    print(f"Loaded {len(rows)} reviewed row(s).")

    picture_references, picture_counts = build_picture_references(presentation)
    print(
        f"Found {len(picture_references)} picture(s) across "
        f"{len(presentation.slides)} slide(s)."
    )

    validate_picture_matches(
        rows,
        slide_count=len(presentation.slides),
        picture_counts=picture_counts,
    )

    updated, cleared, unchanged = apply_review_rows(picture_references, rows)

    print(f"Saving new PowerPoint: {destination}")
    save_presentation(presentation, destination)
    print(
        "Complete: "
        f"{updated} updated, {cleared} cleared, {unchanged} unchanged."
    )

    return destination


def main(argv: Sequence[str] | None = None) -> int:
    """Run the command-line application."""
    args = parse_args(argv)

    try:
        output_path = args.output or default_output_path(args.input_powerpoint)
        update_powerpoint(
            input_powerpoint=args.input_powerpoint,
            csv_path=args.csv_path,
            output_path=output_path,
        )
    except (
        FileNotFoundError,
        FileExistsError,
        ValueError,
        UpdatePowerPointError,
    ) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\nCancelled.", file=sys.stderr)
        return 130

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
