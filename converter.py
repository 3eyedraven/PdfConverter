#!/usr/bin/env python3
"""Offline CLI tool to convert Markdown and Word files into clean PDFs."""

import argparse
import html
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import List, Optional, Tuple

try:
    import markdown
    from pygments.formatters import HtmlFormatter
    import mammoth
except ImportError as exc:
    missing = getattr(exc, "name", str(exc))
    print(
        f"[ERROR] Missing required dependency '{missing}'. "
        "Install dependencies with: pip install -r requirements.txt",
        file=sys.stderr,
    )
    sys.exit(1)


MARKDOWN_EXTENSIONS = {".md", ".markdown"}
WORD_EXTENSIONS = {".docx", ".doc"}
SUPPORTED_EXTENSIONS = MARKDOWN_EXTENSIONS | WORD_EXTENSIONS

BROWSER_TIMEOUT_SECONDS = 90
WORD_COM_TIMEOUT_SECONDS = 90


def find_browser() -> Optional[Path]:
    """Locate a local Microsoft Edge or Google Chrome executable."""
    candidates: List[Path] = []

    if sys.platform == "win32":
        which_names = ["msedge", "msedge.exe", "chrome", "chrome.exe"]
        for name in which_names:
            found = shutil.which(name)
            if found:
                candidates.append(Path(found))

        local_app_data = os.environ.get("LOCALAPPDATA", "")
        program_files = os.environ.get("PROGRAMFILES", r"C:\Program Files")
        program_files_x86 = os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")

        candidates.extend([
            Path(program_files_x86) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
            Path(program_files) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
            Path(local_app_data) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
            Path(program_files) / "Google" / "Chrome" / "Application" / "chrome.exe",
            Path(program_files_x86) / "Google" / "Chrome" / "Application" / "chrome.exe",
            Path(local_app_data) / "Google" / "Chrome" / "Application" / "chrome.exe",
        ])
    elif sys.platform == "darwin":
        for name in ["microsoft-edge", "google-chrome", "chromium"]:
            found = shutil.which(name)
            if found:
                candidates.append(Path(found))

        home = Path.home()
        candidates.extend([
            Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
            Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
            home / "Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            home / "Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        ])
    else:
        which_names = [
            "microsoft-edge",
            "microsoft-edge-stable",
            "google-chrome",
            "google-chrome-stable",
            "chromium",
            "chromium-browser",
        ]
        for name in which_names:
            found = shutil.which(name)
            if found:
                candidates.append(Path(found))

        candidates.extend([
            Path("/usr/bin/microsoft-edge"),
            Path("/usr/bin/microsoft-edge-stable"),
            Path("/usr/bin/google-chrome"),
            Path("/usr/bin/google-chrome-stable"),
            Path("/usr/bin/chromium"),
            Path("/usr/bin/chromium-browser"),
            Path("/snap/bin/chromium"),
        ])

    for path in candidates:
        if path and path.is_file():
            return path
    return None


def browser_not_found_message() -> str:
    """Return a helpful error message when Edge or Chrome cannot be found."""
    if sys.platform == "win32":
        checked = (
            "Checked PATH and standard Windows locations:\n"
            r"  - C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe" "\n"
            r"  - C:\Program Files\Microsoft\Edge\Application\msedge.exe" "\n"
            r"  - C:\Program Files\Google\Chrome\Application\chrome.exe" "\n"
            r"  - %LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe / Google\Chrome\Application\chrome.exe"
        )
    elif sys.platform == "darwin":
        checked = (
            "Checked PATH and standard macOS locations:\n"
            "  - /Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge\n"
            "  - /Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
        )
    else:
        checked = (
            "Checked PATH and standard Linux locations:\n"
            "  - microsoft-edge / microsoft-edge-stable\n"
            "  - google-chrome / google-chrome-stable\n"
            "  - chromium / chromium-browser"
        )

    return (
        "Could not find Microsoft Edge or Google Chrome for offline HTML-to-PDF rendering.\n"
        f"{checked}\n"
        "Please install Microsoft Edge or Google Chrome, or add its executable to your PATH."
    )


def build_css(desktop: bool) -> str:
    """Generate embedded CSS optimized for mobile reading by default, or desktop."""
    if desktop:
        page_margin = "20mm"
        body_font_size = "12pt"
        line_height = "1.55"
        code_font_size = "9.5pt"
        table_font_size = "10.5pt"
        cell_padding = "6px 10px"
        h1_size = "1.9em"
        h2_size = "1.45em"
        h3_size = "1.2em"
    else:
        page_margin = "14mm"
        body_font_size = "15.5px"
        line_height = "1.65"
        code_font_size = "13.5px"
        table_font_size = "14px"
        cell_padding = "8px 10px"
        h1_size = "1.7em"
        h2_size = "1.35em"
        h3_size = "1.15em"

    pygments_css = HtmlFormatter(style="default").get_style_defs(".codehilite")

    return f"""
@page {{
    size: A4 portrait;
    margin: {page_margin};
}}

*, *::before, *::after {{
    box-sizing: border-box;
}}

html, body {{
    margin: 0;
    padding: 0;
    background: #ffffff;
    color: #1f2328;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
    font-size: {body_font_size};
    line-height: {line_height};
    -webkit-font-smoothing: antialiased;
    word-wrap: break-word;
    overflow-wrap: break-word;
}}

main {{
    width: 100%;
    max-width: 100%;
}}

h1, h2, h3, h4, h5, h6 {{
    color: #111827;
    font-weight: 600;
    line-height: 1.3;
    margin-top: 1.35em;
    margin-bottom: 0.55em;
    break-after: avoid;
    page-break-after: avoid;
}}

h1 {{
    font-size: {h1_size};
    margin-top: 0;
    padding-bottom: 0.28em;
    border-bottom: 1.5px solid #d0d7de;
}}

h2 {{
    font-size: {h2_size};
    padding-bottom: 0.22em;
    border-bottom: 1px solid #e5e7eb;
}}

h3 {{
    font-size: {h3_size};
}}

p {{
    margin: 0 0 0.85em 0;
}}

ul, ol {{
    margin: 0 0 0.9em 0;
    padding-left: 1.5em;
}}

li {{
    margin-bottom: 0.3em;
}}

li > p {{
    margin-bottom: 0.4em;
}}

a {{
    color: #0969da;
    text-decoration: underline;
    word-break: break-word;
}}

blockquote {{
    margin: 1em 0;
    padding: 0.5em 0.9em;
    color: #4b5563;
    background: #f9fafb;
    border-left: 4px solid #9ca3af;
}}

blockquote > :last-child {{
    margin-bottom: 0;
}}

hr {{
    border: none;
    border-top: 1px solid #d0d7de;
    margin: 1.4em 0;
}}

code {{
    font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace;
    font-size: {code_font_size};
    background-color: #f3f4f6;
    padding: 0.12em 0.35em;
    border-radius: 4px;
    word-break: break-word;
    overflow-wrap: anywhere;
}}

pre,
.codehilite {{
    max-width: 100%;
    background-color: #f6f8fa;
    border: 1px solid #d0d7de;
    border-radius: 6px;
    margin: 0.9em 0;
    overflow-x: hidden;
}}

pre,
pre code,
.codehilite pre,
.codehilite code {{
    font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace;
    font-size: {code_font_size};
    line-height: 1.5;
    background-color: transparent;
    padding: 0;
    border-radius: 0;
    white-space: pre-wrap;
    word-break: break-word;
    overflow-wrap: anywhere;
}}

pre,
.codehilite pre {{
    padding: 10px 12px;
    background-color: #f6f8fa;
}}

.codehilite pre {{
    margin: 0;
    border: none;
    background-color: transparent;
}}

table {{
    width: 100%;
    border-collapse: collapse;
    margin: 1em 0;
    font-size: {table_font_size};
}}

thead {{
    display: table-header-group;
}}

tr {{
    break-inside: avoid;
    page-break-inside: avoid;
}}

th, td {{
    border: 1px solid #d0d7de;
    padding: {cell_padding};
    text-align: left;
    vertical-align: top;
    word-break: break-word;
    overflow-wrap: break-word;
}}

th {{
    background-color: #f6f8fa;
    font-weight: 600;
}}

tr:nth-child(even) td {{
    background-color: #fcfcfd;
}}

img {{
    max-width: 100%;
    height: auto;
    display: block;
    margin: 0.8em 0;
}}

{pygments_css}
""".strip()


def build_html_document(body_html: str, title: str, source_path: Path, desktop: bool) -> str:
    """Wrap converted HTML content in a self-contained HTML5 document."""
    safe_title = html.escape(title)
    base_href = html.escape(source_path.parent.resolve().as_uri().rstrip("/") + "/")
    css = build_css(desktop=desktop)

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{safe_title}</title>
    <base href="{base_href}">
    <style>
{css}
    </style>
</head>
<body>
    <main>
{body_html}
    </main>
</body>
</html>
"""


def render_html_to_pdf(html_content: str, output_pdf: Path, browser_path: Path) -> None:
    """Write HTML to a temporary file, render to PDF via headless Edge/Chrome, and clean up."""
    output_pdf.parent.mkdir(parents=True, exist_ok=True)
    temp_html_path: Optional[Path] = None

    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            suffix=".html",
            encoding="utf-8",
            delete=False,
        ) as temp_file:
            temp_file.write(html_content)
            temp_html_path = Path(temp_file.name)

        cmd = [
            str(browser_path),
            "--headless",
            "--disable-gpu",
            "--no-pdf-header-footer",
            f"--print-to-pdf={output_pdf.resolve()}",
            temp_html_path.resolve().as_uri(),
        ]

        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=BROWSER_TIMEOUT_SECONDS,
            check=False,
        )

        if result.returncode != 0:
            details = (result.stderr or result.stdout or "").strip()
            raise RuntimeError(
                f"Browser exited with code {result.returncode}"
                + (f": {details}" if details else "")
            )

        if not output_pdf.is_file() or output_pdf.stat().st_size == 0:
            details = (result.stderr or result.stdout or "").strip()
            raise RuntimeError(
                "Browser finished without producing a valid PDF"
                + (f": {details}" if details else "")
            )
    finally:
        if temp_html_path is not None:
            try:
                temp_html_path.unlink(missing_ok=True)
            except OSError:
                pass


def convert_markdown_file(
    source_path: Path,
    output_pdf: Path,
    browser_path: Optional[Path],
    desktop: bool,
) -> None:
    """Convert a Markdown file to PDF via Python-Markdown + headless Edge/Chrome."""
    if browser_path is None:
        raise RuntimeError(browser_not_found_message())

    md_text = source_path.read_text(encoding="utf-8-sig")
    body_html = markdown.markdown(
        md_text,
        extensions=["tables", "fenced_code", "codehilite", "nl2br"],
    )
    full_html = build_html_document(
        body_html=body_html,
        title=source_path.stem,
        source_path=source_path,
        desktop=desktop,
    )
    render_html_to_pdf(full_html, output_pdf, browser_path)


def convert_word_via_com(source_path: Path, output_pdf: Path) -> Tuple[bool, str]:
    """Attempt silent Word COM conversion via PowerShell on Windows."""
    if sys.platform != "win32":
        return False, "Word COM is only available on Windows."

    output_pdf.parent.mkdir(parents=True, exist_ok=True)

    ps_script = r"""
$ErrorActionPreference = 'Stop'
$inputPath = $env:PDFCONV_INPUT
$outputPath = $env:PDFCONV_OUTPUT
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    try { $word.AutomationSecurity = 3 } catch {}
    $doc = $word.Documents.Open($inputPath, $false, $true, $false)
    $doc.ExportAsFixedFormat($outputPath, 17)
} finally {
    if ($null -ne $doc) {
        try { $doc.Close($false) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
    }
    if ($null -ne $word) {
        try { $word.Quit($false) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
""".strip()

    env = os.environ.copy()
    env["PDFCONV_INPUT"] = str(source_path.resolve())
    env["PDFCONV_OUTPUT"] = str(output_pdf.resolve())

    try:
        result = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                ps_script,
            ],
            env=env,
            capture_output=True,
            text=True,
            timeout=WORD_COM_TIMEOUT_SECONDS,
            check=False,
        )
    except FileNotFoundError:
        return False, "powershell executable not found."
    except subprocess.TimeoutExpired:
        return False, f"Word COM conversion timed out after {WORD_COM_TIMEOUT_SECONDS}s."

    if result.returncode == 0 and output_pdf.is_file() and output_pdf.stat().st_size > 0:
        return True, ""

    details = (result.stderr or result.stdout or "").strip()
    return False, details or f"PowerShell exited with code {result.returncode}."


def convert_word_via_mammoth(
    source_path: Path,
    output_pdf: Path,
    browser_path: Optional[Path],
    desktop: bool,
) -> None:
    """Convert a .docx file to HTML via mammoth and render to PDF via Edge/Chrome."""
    if browser_path is None:
        raise RuntimeError(browser_not_found_message())

    try:
        with source_path.open("rb") as docx_file:
            result = mammoth.convert_to_html(docx_file)
    except zipfile.BadZipFile as exc:
        if source_path.suffix.lower() == ".doc":
            raise RuntimeError(
                "Legacy binary .doc files require Microsoft Word on Windows; "
                "mammoth fallback only supports .docx (OOXML) files."
            ) from exc
        raise RuntimeError(f"Invalid or corrupted .docx file: {exc}") from exc

    full_html = build_html_document(
        body_html=result.value,
        title=source_path.stem,
        source_path=source_path,
        desktop=desktop,
    )
    render_html_to_pdf(full_html, output_pdf, browser_path)


def convert_word_file(
    source_path: Path,
    output_pdf: Path,
    browser_path: Optional[Path],
    desktop: bool,
) -> str:
    """Convert a Word file using Word COM on Windows with mammoth + browser fallback."""
    if sys.platform == "win32":
        ok, reason = convert_word_via_com(source_path, output_pdf)
        if ok:
            return "Word COM"
        print(f"       Word COM unavailable/failed ({reason}); falling back to mammoth + browser...")

    convert_word_via_mammoth(source_path, output_pdf, browser_path, desktop)
    return "mammoth + browser"


def is_hidden_relative(path: Path, root: Path) -> bool:
    """Return True if any path segment relative to root starts with a dot."""
    try:
        rel_parts = path.relative_to(root).parts
    except ValueError:
        return False
    return any(part.startswith(".") for part in rel_parts)


def is_within_directory(path: Path, parent: Path) -> bool:
    """Return True if path is equal to or inside parent."""
    try:
        path.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def collect_batch_files(input_dir: Path, output_dir: Optional[Path]) -> Tuple[List[Path], List[Tuple[Path, str]]]:
    """Collect supported files and skipped items from input_dir."""
    supported: List[Path] = []
    skipped: List[Tuple[Path, str]] = []

    resolved_output = output_dir.resolve() if output_dir else None

    for item in sorted(input_dir.rglob("*")):
        if not item.is_file():
            continue
        if is_hidden_relative(item, input_dir):
            continue
        if resolved_output is not None and is_within_directory(item, resolved_output):
            continue
        if item.name.startswith("~$"):
            skipped.append((item, "temporary Word lock file"))
            continue
        if item.suffix.lower() not in SUPPORTED_EXTENSIONS:
            skipped.append((item, f"unsupported extension '{item.suffix or '(none)'}'"))
            continue
        supported.append(item)

    return supported, skipped


def resolve_output_pdf(
    source_path: Path,
    input_root: Optional[Path],
    output_dir: Optional[Path],
) -> Path:
    """Determine the destination .pdf path for a source file."""
    if output_dir is None:
        return source_path.with_suffix(".pdf")
    if input_root is not None:
        rel_path = source_path.relative_to(input_root)
        return (output_dir / rel_path).with_suffix(".pdf")
    return (output_dir / source_path.name).with_suffix(".pdf")


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Offline CLI tool to convert Markdown (.md, .markdown) and Word (.docx, .doc) "
            "files into clean, mobile-readable PDF files."
        )
    )
    parser.add_argument(
        "input_path",
        type=Path,
        help="Path to a supported file (.md, .markdown, .docx, .doc) or a directory to batch-convert.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Optional output directory (defaults to saving the .pdf in each source file's folder).",
    )
    parser.add_argument(
        "--desktop",
        action="store_true",
        help="Use standard desktop margins (20mm) and font size (12pt) instead of mobile-optimized styling.",
    )
    return parser.parse_args(argv)


def main(argv: Optional[List[str]] = None) -> int:
    args = parse_args(argv)
    input_path: Path = args.input_path
    output_dir: Optional[Path] = args.output
    desktop: bool = args.desktop

    if not input_path.exists():
        print(f"[ERROR] Input path does not exist: {input_path}", file=sys.stderr)
        return 1

    if output_dir is not None and output_dir.exists() and not output_dir.is_dir():
        print(f"[ERROR] Output path exists and is not a directory: {output_dir}", file=sys.stderr)
        return 1

    browser_path = find_browser()

    if input_path.is_file():
        if input_path.name.startswith("~$"):
            print(f"[SKIP] {input_path} (temporary Word lock file)")
            return 0
        if input_path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            print(
                f"[ERROR] Unsupported file type '{input_path.suffix}' for {input_path}. "
                f"Supported: {', '.join(sorted(SUPPORTED_EXTENSIONS))}",
                file=sys.stderr,
            )
            return 1
        files_to_convert = [input_path]
        input_root: Optional[Path] = None
        skipped_items: List[Tuple[Path, str]] = []
    elif input_path.is_dir():
        files_to_convert, skipped_items = collect_batch_files(input_path, output_dir)
        input_root = input_path
    else:
        print(f"[ERROR] Input path is neither a regular file nor a directory: {input_path}", file=sys.stderr)
        return 1

    for skipped_path, reason in skipped_items:
        print(f"[SKIP] {skipped_path} ({reason})")

    if not files_to_convert:
        print(
            f"[ERROR] No supported files ({', '.join(sorted(SUPPORTED_EXTENSIONS))}) found in: {input_path}",
            file=sys.stderr,
        )
        return 1

    converted_count = 0
    error_count = 0

    for source_path in files_to_convert:
        target_pdf = resolve_output_pdf(source_path, input_root, output_dir)
        ext = source_path.suffix.lower()

        try:
            if ext in MARKDOWN_EXTENSIONS:
                convert_markdown_file(source_path, target_pdf, browser_path, desktop)
                method = "markdown + browser"
            else:
                method = convert_word_file(source_path, target_pdf, browser_path, desktop)

            print(f"[OK] {source_path} -> {target_pdf} ({method})")
            converted_count += 1
        except Exception as exc:
            print(f"[ERROR] {source_path}: {exc}", file=sys.stderr)
            error_count += 1

    print(
        f"Done: {converted_count} converted, {len(skipped_items)} skipped, {error_count} failed."
    )
    return 0 if error_count == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
