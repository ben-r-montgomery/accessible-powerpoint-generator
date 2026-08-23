"""Central configuration constants for Accessible PowerPoint Generator."""

from pathlib import Path

DEFAULT_MODEL = "gpt-5.5"
DEFAULT_MAX_OUTPUT_TOKENS = 300
DEFAULT_MAX_ALT_TEXT_WORDS = 50
DEFAULT_REQUEST_TIMEOUT_SECONDS = 60.0
DEFAULT_MAX_RETRIES = 3

SUPPORTED_PRESENTATION_EXTENSIONS = frozenset({".pptx"})
SUPPORTED_IMAGE_MIME_TYPES = frozenset(
    {"image/jpeg", "image/png", "image/gif", "image/webp"}
)

DEFAULT_OUTPUT_DIRECTORY = Path("output")
CSV_OUTPUT_SUFFIX = "_alt_text.csv"
LOG_LEVEL = "INFO"

CSV_FIELDNAMES = (
    "slide_number", "picture_number", "slide_title",
    "instructional_context", "generated_alt_text", "status", "error",
)
