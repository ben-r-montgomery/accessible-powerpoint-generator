# Accessible PowerPoint Generator — Version 3

## Purpose

Version 3 is a Python application that automatically generates instructional
alt text for images in Microsoft PowerPoint presentations using GPT-5.5
Vision. Slide titles and surrounding instructional text are supplied as
context.

The application should produce a new accessible PowerPoint presentation
automatically, with an Excel workbook serving as an audit artifact.

## V3 Goals

1. Primary output is `Lecture_accessible.pptx`.
2. Excel is an audit artifact, not an approval/input file.
3. Generate `.xlsx` rather than `.csv`.
4. Automatically write generated alt text into the new PowerPoint during
   generation.
5. Skip only images explicitly marked decorative.
6. If existing alt text is absent, empty, or whitespace-only, generate new
   alt text.
7. Existing nonblank alt text should be regenerated for nondecorative images.
8. Detect SVG images and convert them to PNG in memory for vision analysis.
9. Preserve the original SVG in the output PowerPoint.
10. Preserve the original PowerPoint; never overwrite the source file.
11. Support both macOS and Windows.
12. Keep the code modular, maintainable, and testable.
13. Continue processing when an individual image fails.
14. Record processing errors in the audit workbook.
15. Avoid intermediate image files whenever possible.

## Output

Given:

    Lecture.pptx

Produce:

    Lecture_accessible.pptx
    Lecture_accessibility_audit.xlsx

The output PowerPoint is the primary product.

## Image Processing Rules

| Condition | Behavior |
|---|---|
| Explicitly marked decorative | Skip model processing; do not add alt text |
| Missing alt text | Generate alt text |
| Empty alt text | Generate alt text |
| Whitespace-only alt text | Generate alt text |
| Existing nonblank alt text | Regenerate and replace it |
| SVG image | Convert SVG bytes to PNG bytes in memory for model input |
| SVG output | Preserve the original SVG in the PowerPoint |
| API/model failure | Continue processing and record error |

## Audit Workbook

The workbook should document what happened to every detected image.

Recommended columns:

- Slide number
- Shape ID
- Shape name
- Source format
- Decorative
- Existing alt text
- Generated alt text
- Written alt text
- Whether existing text was overwritten
- Status
- Error
- Slide title
- Instructional context

Recommended statuses:

- `written`
- `decorative`
- `error`

The workbook should also include a Run Summary sheet containing:

- Input filename
- Output filename
- Processing date
- Model
- Total images detected
- Alt text entries written
- Decorative images skipped
- SVG images converted
- Errors
- Application version

## Architecture

Keep responsibilities separated into modules.

Suggested modules:

- CLI and argument handling
- Pipeline/orchestration
- Presentation scanning
- PowerPoint accessibility XML handling
- Slide/context extraction
- Image extraction
- SVG rasterization
- Alt-text generation
- PowerPoint writing
- Audit workbook creation
- Data models
- Error handling
- Output path handling

The exact module names may change if a better architecture is demonstrated,
but responsibilities should remain separated.

## Data Model

Use a structured image record shared between processing stages.

A record should contain information such as:

- slide number
- shape ID
- shape name
- source format
- decorative status
- existing alt text
- slide title
- instructional context
- generated alt text
- written alt text
- status
- error

## Cross-Platform Requirements

- Use `pathlib.Path` for filesystem paths.
- Do not use macOS-specific or Windows-specific filesystem assumptions.
- Do not require Microsoft PowerPoint to be installed.
- Avoid COM automation.
- Avoid AppleScript.
- Process image data in memory whenever possible.
- Do not expose API keys in source code.
- Use environment variables for API credentials.

## Testing Requirements

V3 should include automated tests covering at least:

1. Raster image with no alt text.
2. Missing alt text.
3. Empty alt text.
4. Whitespace-only alt text.
5. Existing nonblank alt text.
6. Decorative image.
7. SVG image.
8. Multiple images on one slide.
9. Failure of one image without stopping the run.
10. Preservation of the original PowerPoint.
11. Successful reopening of the generated PowerPoint.
12. Successful creation and reopening of the audit workbook.

Unit tests should not make real API calls. Use a fake/mock alt-text
provider for normal tests.

## V2 Compatibility

V3 is a redesign of the existing Version 2 application.

Before changing behavior, inspect the existing V2 code and preserve useful
V2 functionality unless a V3 requirement explicitly changes it.

The existing Version 2 implementation is the baseline for understanding:

- current prompt construction
- slide context extraction
- model interaction
- PowerPoint image discovery
- alt-text writing
- command-line behavior

Do not rewrite the entire application without first understanding the current
implementation.

## Development Strategy

Implement V3 incrementally.

Recommended sequence:

1. Establish tests around current V2 behavior.
2. Introduce shared data models.
3. Implement `.xlsx` audit output.
4. Integrate PowerPoint writing into the generation pipeline.
5. Implement correct decorative/blank/nonblank alt-text handling.
6. Add SVG rasterization.
7. Add robust per-image error handling.
8. Implement final output naming and validation.
9. Test macOS and Windows compatibility.
10. Package as a standalone application only after the Python implementation
    is stable.

## Important Constraint

Do not modify `main` while developing V3.

All V3 development occurs on the `v3-development` branch.