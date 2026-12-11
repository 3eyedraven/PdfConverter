# Offline PDF Converter

A lightweight, 100% offline Python CLI tool that converts Markdown (`.md`, `.markdown`) and Word (`.docx`, `.doc`) files into clean, mobile-readable PDFs using only local tools—no cloud APIs or external services.

## Features

- **100% Offline:** Uses `markdown` + `pygments` + `mammoth`, local Microsoft Word COM (on Windows when available), and local headless Microsoft Edge or Google Chrome.
- **Mobile-First Layout (Default):** A4 portrait, `14mm` margins, comfortable `15.5px` body text, crisp table borders, and wrapped `<pre><code>` blocks (`pre-wrap` / `break-word`) so code never overflows horizontally on phone screens.
- **Desktop Mode (`--desktop`):** Optional flag for standard desktop margins (`20mm`) and `12pt` typography.
- **Single File or Batch Directory:** Convert one file or an entire folder tree while preserving directory structure when `-o` / `--output` is specified.

## Requirements

- Python 3.8+
- Local **Microsoft Edge** or **Google Chrome** (used for headless HTML-to-PDF rendering)
- Optional on Windows: **Microsoft Word** (used first for `.docx` / `.doc` via COM; automatically falls back to `mammoth` + Edge/Chrome for `.docx` when Word is unavailable)

## Setup

```bash
pip install -r requirements.txt
```

## Usage

```bash
python converter.py <input_path> [-o OUTPUT_DIR] [--desktop]
```

### Examples

Convert a single Markdown file (saves `notes.pdf` next to `notes.md`):

```bash
python converter.py notes.md
```

Convert a single Word document to a specific output folder:

```bash
python converter.py resume.docx -o ./pdfs
```

Batch-convert an entire folder of interview notes (mobile-optimized by default):

```bash
python converter.py ./interview-notes -o ./interview-notes-pdf
```

Convert using standard desktop margins and font sizing:

```bash
python converter.py ./interview-notes --desktop
```

## Exit Codes

- `0` — All targeted files converted successfully.
- `1` — Invalid input path, missing local browser (Edge/Chrome), no supported files found, or one or more conversions failed.
