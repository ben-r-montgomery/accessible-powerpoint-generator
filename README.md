# Accessible PowerPoint Generator

Accessible PowerPoint Generator is a Python application that automatically generates instructional alt text for images in Microsoft PowerPoint presentations using the OpenAI GPT-5.5 Vision API.

The program:

- Reads a `.pptx` presentation.
- Extracts images and instructional slide context.
- Generates concise instructional alt text.
- Produces a reviewable CSV file.
- Writes approved alt text into a new PowerPoint presentation without modifying the original.
---
This project is under active development. The current release is Version 2.
---

# Requirements

- Python 3.13 or later
- OpenAI API key
- Microsoft PowerPoint (.pptx)

Python packages:

- openai
- python-pptx
- pandas
- pillow

---

# Setup

Create and activate a virtual environment.

macOS/Linux

```bash
python3 -m venv .venv
source .venv/bin/activate
```

Windows

```cmd
python -m venv .venv
.venv\Scripts\activate
```

Install required packages:

```bash
pip install -r requirements.txt
```

Set your OpenAI API key:

macOS/Linux

```bash
export OPENAI_API_KEY="your_api_key"
```

Windows

```cmd
set OPENAI_API_KEY=your_api_key
```

---

# Workflow

## 1. Generate alt text

```bash
python3 process_presentation.py "Lecture.pptx"
```

This creates:s

- `Lecture_alt_text.csv`

The original PowerPoint is **not** modified.

---

## 2. Review the CSV

The CSV contains one row per image.

The `status` column determines how each image will be handled.

| Status | Meaning |
|---------|---------|
| success | Use the generated alt text (legacy value) |
| use | Use the generated alt text |
| revise | Use manually edited alt text |
| decorative | Clear the image alt text |
| skip | Leave the image unchanged |
| error | Do not modify the image |

---

## 3. Create an accessible PowerPoint

```bash
python3 update_powerpoint.py "Lecture.pptx" "Lecture_alt_text.csv"
```

This creates:

```
Lecture_accessible.pptx
```

The original presentation is preserved.

---

# Notes

- Use a copy of the presentation while testing.
- Review generated alt text before distributing slides.
- Keep your OpenAI API key private.
- The API key should be supplied using the `OPENAI_API_KEY` environment variable.

---

# Known Limitations

- Some SVG images embedded in PowerPoint cannot currently be extracted by `python-pptx` and are skipped.
- Alt text quality depends on the instructional context available on each slide.
- Decorative images may require manual review.
- Images are occassionally skipped or alt-text is applied to different image on same slide
- Windows support is experimental and has not yet been extensively tested. The core functionality is designed to be cross-platform, but installation instructions and workflows have primarily been validated on macOS.

---

# Planned Improvements (Version 3)

- Automatic handling of SVG images by converting them to PNG in memory.
- Generate the accessible PowerPoint automatically while still producing the CSV as an audit log.
- Open the generated PowerPoint automatically after processing.
- Improved detection of decorative images.
- Cross-platform refinements for Windows and macOS.