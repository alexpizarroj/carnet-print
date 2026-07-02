# Carnet Print

`carnet-print` turns scanned Bolivian ID card images into a clean, print-friendly one-page layout.

It takes a PDF scan containing the front and back of a carnet, extracts the card images, removes the gray corner background with transparent rounded masks, and writes both:

- a Word document (`.docx`)
- a sibling PDF (`.pdf`)

The output is designed for quick printing, sharing, and archiving.

## Install

After publication to PyPI:

```bash
pipx install carnet-print
```

or:

```bash
pip install carnet-print
```

From this source checkout:

```bash
uv run --project . carnet-print scan.pdf --output carnet.docx
```

The legacy local wrapper also works from this checkout:

```bash
uv run pdf_to_carnet_docx.py scan.pdf --output carnet.docx
```

## Usage

From this repository checkout, try the included fake sample:

```bash
carnet-print example.pdf --output sample-output.docx
```

```bash
carnet-print scan.pdf --output carnet.docx
```

This writes:

```text
carnet.docx
carnet.pdf
```

Use `--no-pdf` to write only the Word document:

```bash
carnet-print scan.pdf --output carnet.docx --no-pdf
```

## Options

```text
--max-image-width 1000
--colors 128
--front-corner-radius-ratio 0.052
--back-corner-radius-ratio 0.052
--corner-radius-ratio 0.052
--no-pdf
```

Notes:

- `--max-image-width` controls image downsampling before embedding.
- `--colors` controls PNG palette compression. Higher values can improve detail and increase file size.
- `--front-corner-radius-ratio` and `--back-corner-radius-ratio` tune the transparent rounded masks independently.
- `--corner-radius-ratio` applies one radius to both sides.
- Temporary files are created under `/tmp`.

## Input Expectations

The input PDF should contain at least two pages or two extractable images:

1. front of the ID card
2. back of the ID card

For each page, the tool extracts the largest embedded image. If a page has no embedded image, it renders the page and uses that raster image instead.

This repository includes `example.pdf`, a synthetic fixture with fake names, fake numbers, and visible sample markings. It is safe to use for demos and tests.

## Output Layout

The generated sheet is US Letter size with the two card images placed side by side. The Word document uses fixed dimensions for predictable printing, and the PDF is built directly from the same processed transparent images so rounded corners stay consistent.

## Development

Run from the project directory:

```bash
uv run --project . carnet-print scan.pdf --output output.docx
```

Build distribution artifacts:

```bash
uv build
```

Publish with Twine after checking the generated files:

```bash
uvx twine check dist/*
uvx twine upload dist/*
```

## Privacy

Scanned IDs contain sensitive personal information. Do not commit real scans or generated documents to a public repository. The repository ignores local `.pdf` and `.docx` files except for the synthetic `example.pdf` fixture.
