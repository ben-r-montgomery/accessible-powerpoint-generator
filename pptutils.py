"""PowerPoint helper functions for the Accessible PowerPoint Generator.

This module owns all ``python-pptx`` interaction used during presentation
analysis. It extracts slide context and picture bytes while preserving slide
and picture order. It does not construct prompts, call OpenAI, or write CSV
files.
"""

from __future__ import annotations

import mimetypes
import re
from collections.abc import Iterator, Sequence
from dataclasses import dataclass
from pathlib import Path
from zipfile import BadZipFile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.exc import PackageNotFoundError
from pptx.presentation import Presentation as PresentationType
from pptx.shapes.base import BaseShape
from pptx.shapes.placeholder import PlaceholderPicture
from pptx.shapes.picture import Picture
from pptx.slide import Slide

from config import SUPPORTED_PRESENTATION_EXTENSIONS

__all__ = [
    "PictureData",
    "PictureExtractionError",
    "PresentationLoadError",
    "SlideContext",
    "extract_picture_data",
    "get_instructional_text",
    "get_slide_context",
    "get_slide_title",
    "is_picture_shape",
    "iter_slide_pictures",
    "load_presentation",
]


class PresentationLoadError(RuntimeError):
    """Raised when a PowerPoint presentation cannot be opened."""


class PictureExtractionError(RuntimeError):
    """Raised when bytes or metadata cannot be read from a picture shape."""


@dataclass(frozen=True, slots=True)
class SlideContext:
    """Instructional context extracted from one slide."""

    title: str
    instructional_text: tuple[str, ...]

    @property
    def instructional_context(self) -> str:
        """Return the instructional text as one prompt-ready string."""
        return "\n".join(self.instructional_text)


@dataclass(frozen=True, slots=True)
class PictureData:
    """One PowerPoint picture and its original in-memory image data.

    ``shape_path`` contains one-based indexes into the slide shape tree. A
    nested tuple such as ``(4, 2)`` identifies the second child of the fourth
    top-level shape and can support future alt-text write-back.
    """

    slide_number: int
    picture_number: int
    shape_id: int
    shape_name: str
    shape_path: tuple[int, ...]
    image_bytes: bytes
    image_mime_type: str
    image_extension: str


_URL_PATTERN = re.compile(
    r"(?:https?://|www\.)\S+"
    r"|\b[a-z0-9][a-z0-9.-]*\.(?:com|org|edu|gov|net|io)\b\S*",
    re.IGNORECASE,
)
_EMAIL_PATTERN = re.compile(r"\b[\w.+-]+@[\w.-]+\.[a-z]{2,}\b", re.IGNORECASE)
_CREDIT_PATTERN = re.compile(
    r"^(?:"
    r"(?:photo(?:graph)?|image|figure|illustration|diagram)\s+"
    r"(?:by|credit(?:s)?(?:\s+to)?|source)\b"
    r"|courtesy\s+of\b|adapted\s+from\b|modified\s+from\b"
    r"|(?:credit(?:s)?|source)\s*[:\-]"
    r")",
    re.IGNORECASE,
)
_LICENSE_PATTERN = re.compile(
    r"\b(?:creative\s+commons|public\s+domain|licensed?\s+under|"
    r"all\s+rights\s+reserved|cc\s*0|cc\s*by(?:[-\s](?:sa|nc|nd))*|"
    r"gnu\s+(?:free\s+documentation|general\s+public)\s+license)\b",
    re.IGNORECASE,
)
_COPYRIGHT_PATTERN = re.compile(
    r"(?:©\s*(?:\d{4}(?:\s*[-–]\s*\d{4})?)?"
    r"|\bcopyright\b\s*(?:\d{4}(?:\s*[-–]\s*\d{4})?)?"
    r"|\(c\)\s*\d{4})",
    re.IGNORECASE,
)
_DOI_PATTERN = re.compile(r"\bdoi\s*:\s*\S+", re.IGNORECASE)
_ATTRIBUTION_SITE_PATTERN = re.compile(
    r"\b(?:wikimedia\s+commons|unsplash|pixabay|shutterstock|istock)\b",
    re.IGNORECASE,
)


def load_presentation(path: str | Path) -> PresentationType:
    """Validate and open a ``.pptx`` presentation.

    The source file is opened for reading only. This function never saves or
    modifies the original presentation.
    """
    presentation_path = Path(path).expanduser().resolve()

    if not presentation_path.exists():
        raise FileNotFoundError(f"Presentation not found: {presentation_path}")
    if not presentation_path.is_file():
        raise ValueError(f"Presentation path is not a file: {presentation_path}")
    if presentation_path.suffix.lower() not in SUPPORTED_PRESENTATION_EXTENSIONS:
        supported = ", ".join(sorted(SUPPORTED_PRESENTATION_EXTENSIONS))
        raise ValueError(f"Presentation must use a supported extension: {supported}")

    try:
        return Presentation(str(presentation_path))
    except (PackageNotFoundError, BadZipFile, KeyError, ValueError, OSError) as exc:
        raise PresentationLoadError(
            f"Could not open PowerPoint presentation: {presentation_path}"
        ) from exc


def get_slide_title(slide: Slide) -> str:
    """Return the slide title, using a conservative visual fallback."""
    title_shape = _find_title_shape(slide)
    if title_shape is None:
        return ""

    return _shape_text_as_block(title_shape)


def get_instructional_text(slide: Slide) -> tuple[str, ...]:
    """Return filtered instructional text in deterministic shape-tree order.

    Title text is excluded because callers pass it to the prompt separately.
    Text is collected paragraph by paragraph so a credit or URL line can be
    removed without discarding useful text elsewhere in the same text box.
    """
    title_shape = _find_title_shape(slide)
    title_shape_id = getattr(title_shape, "shape_id", None)

    collected: list[str] = []
    seen: set[str] = set()

    for shape, _ in _iter_shapes_with_paths(slide.shapes):
        if title_shape_id is not None and shape.shape_id == title_shape_id:
            continue

        for raw_text in _iter_shape_text_items(shape):
            cleaned = _clean_instructional_text(raw_text)
            if not cleaned:
                continue

            key = cleaned.casefold()
            if key in seen:
                continue

            seen.add(key)
            collected.append(cleaned)

    return tuple(collected)


def get_slide_context(slide: Slide) -> SlideContext:
    """Return the prepared title and instructional text for one slide."""
    return SlideContext(
        title=get_slide_title(slide),
        instructional_text=get_instructional_text(slide),
    )


def is_picture_shape(shape: BaseShape) -> bool:
    """Return ``True`` for standard, linked, and placeholder pictures."""
    if isinstance(shape, (Picture, PlaceholderPicture)):
        return True

    return (
        shape.shape_type
        in {MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE}
        and hasattr(shape, "image")
    )


def iter_slide_pictures(slide: Slide, slide_number: int) -> Iterator[PictureData]:
    """Yield pictures in PowerPoint shape-tree order, including nested groups.

    Image bytes are read directly from each picture's image part and remain in
    memory. No temporary or intermediate image files are created.
    """
    if slide_number < 1:
        raise ValueError("slide_number must be at least 1.")

    picture_number = 0
    for shape, shape_path in _iter_shapes_with_paths(slide.shapes):
        if not is_picture_shape(shape):
            continue

        picture_number += 1
        yield extract_picture_data(
            shape,
            slide_number=slide_number,
            picture_number=picture_number,
            shape_path=shape_path,
        )


def extract_picture_data(
    shape: BaseShape,
    *,
    slide_number: int,
    picture_number: int,
    shape_path: tuple[int, ...] = (),
) -> PictureData:
    """Extract one picture's bytes and metadata without creating a file."""
    if slide_number < 1:
        raise ValueError("slide_number must be at least 1.")
    if picture_number < 1:
        raise ValueError("picture_number must be at least 1.")
    if not is_picture_shape(shape):
        raise TypeError(f"Shape {shape.shape_id} is not a picture shape.")

    try:
        image = shape.image
        image_bytes = bytes(image.blob)
        extension = str(image.ext or "").lower().lstrip(".")
        mime_type = str(image.content_type or "").lower().strip()
    except (AttributeError, KeyError, TypeError, ValueError, OSError) as exc:
        raise PictureExtractionError(
            f"Could not extract slide {slide_number}, picture {picture_number}."
        ) from exc

    if not image_bytes:
        raise PictureExtractionError(
            f"Slide {slide_number}, picture {picture_number} contains no image data."
        )

    if not mime_type and extension:
        mime_type = mimetypes.guess_type(f"image.{extension}")[0] or ""
    if not extension and mime_type:
        extension = (mimetypes.guess_extension(mime_type) or "").lstrip(".")

    return PictureData(
        slide_number=slide_number,
        picture_number=picture_number,
        shape_id=int(shape.shape_id),
        shape_name=str(shape.name or f"Picture {picture_number}"),
        shape_path=shape_path,
        image_bytes=image_bytes,
        image_mime_type=mime_type or "application/octet-stream",
        image_extension=extension or "bin",
    )


def _find_title_shape(slide: Slide) -> BaseShape | None:
    """Return the title placeholder or the best top-of-slide text candidate."""
    try:
        title_shape = slide.shapes.title
    except (AttributeError, KeyError, ValueError):
        title_shape = None

    if title_shape is not None and _shape_text_as_block(title_shape):
        return title_shape

    candidates: list[tuple[int, int, int, BaseShape]] = []
    source_order = 0

    for shape, _ in _iter_shapes_with_paths(slide.shapes):
        source_order += 1
        if not getattr(shape, "has_text_frame", False):
            continue

        text = _shape_text_as_block(shape)
        if not text or not _clean_instructional_text(text):
            continue

        top = int(getattr(shape, "top", 0) or 0)
        left = int(getattr(shape, "left", 0) or 0)
        candidates.append((top, left, source_order, shape))

    if not candidates:
        return None

    candidates.sort(key=lambda item: item[:3])
    return candidates[0][3]


def _iter_shapes_with_paths(
    shapes: Sequence[BaseShape],
    parent_path: tuple[int, ...] = (),
) -> Iterator[tuple[BaseShape, tuple[int, ...]]]:
    """Recursively flatten a shape tree while retaining one-based paths."""
    for index, shape in enumerate(shapes, start=1):
        shape_path = (*parent_path, index)

        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes_with_paths(shape.shapes, shape_path)
            continue

        yield shape, shape_path


def _iter_shape_text_items(shape: BaseShape) -> Iterator[str]:
    """Yield paragraph-level text from a text frame or table."""
    if getattr(shape, "has_text_frame", False):
        for paragraph in shape.text_frame.paragraphs:
            if paragraph.text:
                yield paragraph.text

    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                for paragraph in cell.text_frame.paragraphs:
                    if paragraph.text:
                        yield paragraph.text


def _shape_text_as_block(shape: BaseShape) -> str:
    """Return all text-frame paragraphs from a shape as one normalized block."""
    if not getattr(shape, "has_text_frame", False):
        return ""

    paragraphs = [
        _normalize_text(paragraph.text)
        for paragraph in shape.text_frame.paragraphs
        if _normalize_text(paragraph.text)
    ]
    return " ".join(paragraphs)


def _clean_instructional_text(text: str) -> str:
    """Remove metadata-only text and strip URLs from otherwise useful text."""
    normalized = _normalize_text(text)
    if not normalized:
        return ""

    if (
        _CREDIT_PATTERN.search(normalized)
        or _LICENSE_PATTERN.search(normalized)
        or _COPYRIGHT_PATTERN.search(normalized)
        or _DOI_PATTERN.search(normalized)
        or _ATTRIBUTION_SITE_PATTERN.search(normalized)
    ):
        return ""

    without_links = _URL_PATTERN.sub("", normalized)
    without_links = _EMAIL_PATTERN.sub("", without_links)
    cleaned = _normalize_text(without_links).strip(" -–—|,;:")

    # A line made entirely of a link or email becomes empty here. Very short
    # remnants such as "More information:" are also non-instructional.
    if not cleaned:
        return ""
    if len(cleaned.split()) <= 3 and re.fullmatch(
        r"(?:more\s+information|learn\s+more|read\s+more|website|link)\s*:?",
        cleaned,
        re.IGNORECASE,
    ):
        return ""

    return cleaned


def _normalize_text(text: str) -> str:
    """Normalize PowerPoint text without changing its substantive wording."""
    text = text.replace("\u00a0", " ").replace("\u200b", "")
    return re.sub(r"\s+", " ", text).strip()
