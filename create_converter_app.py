#!/usr/bin/env python3
"""
create_converter_app.py — scaffolds a ready-to-run file-conversion web app.

Usage:
    python3 create_converter_app.py [project_name] [--install] [--force]

    project_name   Folder to create (default: file-converter)
    --install      Also create a virtualenv (.venv) and install requirements
    --force        Write into an existing folder, overwriting template files

The generated app is a Flask server with a drag-and-drop UI and a pluggable
converter registry. Supported out of the box:

    Documents : docx -> pdf, txt, html     pdf -> txt, csv, docx
                txt  -> pdf, docx          md  -> html, pdf
    Data      : csv  <-> xlsx, csv <-> json, xlsx -> json
    Images    : png / jpg / webp / bmp / gif -> each other, and -> pdf
    Handwriting: photo or scan -> docx (reads the text with Claude; needs API access)

Add a new conversion by writing one decorated function in converters/.
"""

import argparse
import os
import subprocess
import sys
from pathlib import Path

# --------------------------------------------------------------------------- #
#  Template files. "__APP_NAME__" is replaced with a display name.
# --------------------------------------------------------------------------- #

FILES = {}

FILES["requirements.txt"] = r"""flask>=3.0
python-docx>=1.1
pypdf>=4.0
pdfplumber>=0.11
reportlab>=4.0; python_version >= "3.10"
reportlab>=4.0,<4.5; python_version < "3.10"
openpyxl>=3.1
Pillow>=10.0
markdown>=3.5
anthropic>=0.125
"""

FILES[".gitignore"] = r"""__pycache__/
*.pyc
.venv/
instance/
.DS_Store
"""

FILES["app.py"] = r'''"""__APP_NAME__ — Flask entry point."""

import os
import tempfile
from pathlib import Path

from flask import Flask, after_this_request, jsonify, render_template, request, send_file
from werkzeug.utils import secure_filename

from converters import ALIASES, ConversionError, available_targets, convert, supported_map
from converters.data import TABLE_FORMATS, read_table, write_table

MAX_UPLOAD_MB = int(os.environ.get("MAX_UPLOAD_MB", "50"))

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024


def upload_name(original: str, default: str) -> str:
    """A safe file name for an upload that keeps its extension, even when the name isn't ASCII
    (secure_filename("отчёт.csv") alone gives "csv", which loses the extension)."""
    name = (original or "").replace("\\", "/").rsplit("/", 1)[-1]
    stem, dot, ext = name.rpartition(".")
    if not dot:
        stem, ext = name, ""
    ext = "".join(ch for ch in ext.lower() if ch.isascii() and ch.isalnum())
    stem = secure_filename(stem) or default.rsplit(".", 1)[0]
    return f"{stem}.{ext}" if ext else (secure_filename(name) or default)


def unreadable(source: str) -> str:
    return (f"Couldn't read this file as .{source}. It may be empty, damaged, or not really a .{source} file."
            if source else "Couldn't read this file.")


@app.get("/")
def index():
    return render_template("index.html", app_name="__APP_NAME__", max_mb=MAX_UPLOAD_MB, page="convert")


@app.get("/editor")
def editor():
    return render_template("editor.html", app_name="__APP_NAME__", max_mb=MAX_UPLOAD_MB, page="editor")


@app.get("/api/formats")
def formats():
    """Return {formats: {source_ext: [target_ext, ...]}, aliases: {...}} for the UI."""
    return jsonify(formats=supported_map(), aliases=ALIASES)


@app.post("/api/convert")
def api_convert():
    upload = request.files.get("file")
    target = (request.form.get("target") or "").lower().lstrip(".")
    if not upload or not upload.filename:
        return jsonify(error="No file uploaded."), 400

    filename = upload_name(upload.filename, "upload")
    source = Path(filename).suffix.lower().lstrip(".")
    if target not in available_targets(source):
        return jsonify(error=f"Can't convert .{source} to .{target}."), 400

    workdir = Path(tempfile.mkdtemp(prefix="convert-"))
    in_path = workdir / filename
    out_path = workdir / f"{Path(filename).stem}.{target}"
    upload.save(in_path)

    @after_this_request
    def cleanup(response):
        response.call_on_close(lambda: _rmtree(workdir))
        return response

    try:
        convert(in_path, out_path, source, target)
    except ConversionError as exc:
        return jsonify(error=str(exc)), 422
    except Exception:  # almost always a damaged or mislabelled upload
        app.logger.exception("Conversion failed")
        return jsonify(error=unreadable(source)), 422

    return send_file(out_path, as_attachment=True, download_name=out_path.name)


@app.post("/api/table/load")
def table_load():
    """Parse an uploaded csv/xlsx/json file into {name, rows} for the table editor."""
    upload = request.files.get("file")
    if not upload or not upload.filename:
        return jsonify(error="No file uploaded."), 400
    filename = upload_name(upload.filename, "table.csv")
    with tempfile.TemporaryDirectory(prefix="table-") as tmp:
        path = Path(tmp) / filename
        upload.save(path)
        try:
            rows = read_table(path)
        except ConversionError as exc:
            return jsonify(error=str(exc)), 422
        except Exception:
            app.logger.exception("Could not read table")
            return jsonify(error=unreadable(Path(filename).suffix.lstrip("."))), 422
    return jsonify(name=Path(filename).stem, rows=rows)


@app.post("/api/table/export")
def table_export():
    """Turn {name, format, rows} from the table editor into a downloadable file."""
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        data = {}
    rows, fmt = data.get("rows"), str(data.get("format", "csv")).lower()
    name = secure_filename(str(data.get("name") or "table")) or "table"
    if fmt not in TABLE_FORMATS:
        return jsonify(error=f"Format must be one of: {', '.join(TABLE_FORMATS)}."), 400
    if not isinstance(rows, list) or not all(isinstance(r, list) for r in rows):
        return jsonify(error="rows must be a list of lists."), 400

    workdir = Path(tempfile.mkdtemp(prefix="table-"))
    out_path = workdir / f"{name}.{fmt}"

    @after_this_request
    def cleanup(response):
        response.call_on_close(lambda: _rmtree(workdir))
        return response

    write_table(rows, out_path)
    return send_file(out_path, as_attachment=True, download_name=out_path.name)


@app.errorhandler(413)
def too_large(_):
    return jsonify(error=f"File is larger than {MAX_UPLOAD_MB} MB."), 413


def _rmtree(path: Path):
    import shutil
    shutil.rmtree(path, ignore_errors=True)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    app.run(host="127.0.0.1", port=port, debug=True)
'''

FILES["converters/__init__.py"] = r'''"""Converter registry.

Register a conversion with the @converter decorator:

    @converter("csv", "xlsx")
    def csv_to_xlsx(src: Path, dst: Path) -> None: ...

Importing the modules at the bottom of this file registers everything.
"""

from pathlib import Path
from typing import Callable, Dict, Iterable, List, Tuple

ConverterFn = Callable[[Path, Path], None]
_REGISTRY: Dict[Tuple[str, str], ConverterFn] = {}

# File extensions that mean the same thing.
ALIASES = {"jpeg": "jpg", "htm": "html", "markdown": "md", "tif": "tiff"}


class ConversionError(Exception):
    """Raised for problems the user can fix (bad input, missing tool...)."""


def _norm(ext: str) -> str:
    ext = ext.lower().lstrip(".")
    return ALIASES.get(ext, ext)


def converter(sources: "str | Iterable[str]", targets: "str | Iterable[str]"):
    """Register fn for every (source, target) pair given."""
    sources = [sources] if isinstance(sources, str) else list(sources)
    targets = [targets] if isinstance(targets, str) else list(targets)

    def wrap(fn: ConverterFn) -> ConverterFn:
        for s in sources:
            for t in targets:
                if _norm(s) != _norm(t):
                    _REGISTRY[(_norm(s), _norm(t))] = fn
        return fn

    return wrap


def available_targets(source: str) -> List[str]:
    s = _norm(source)
    return sorted(t for (src, t) in _REGISTRY if src == s)


def supported_map() -> Dict[str, List[str]]:
    out: Dict[str, List[str]] = {}
    for s, t in _REGISTRY:
        out.setdefault(s, []).append(t)
    return {k: sorted(v) for k, v in sorted(out.items())}


def convert(src: Path, dst: Path, source: str, target: str) -> None:
    fn = _REGISTRY.get((_norm(source), _norm(target)))
    if fn is None:
        raise ConversionError(f"No converter for .{source} -> .{target}")
    fn(Path(src), Path(dst))
    if not Path(dst).exists():
        raise ConversionError("Converter did not produce an output file.")


# Register built-in converters (import for side effects).
from . import documents, data, images, handwriting  # noqa: E402,F401
'''

FILES["converters/documents.py"] = r'''"""Document conversions: docx, pdf, txt, md, html."""

import csv
import html
import shutil
import subprocess
import tempfile
from pathlib import Path

from . import ConversionError, converter

# Word documents are XML, which can't hold NUL or most other control characters.
_XML_BAD = dict.fromkeys(c for c in range(32) if c not in (9, 10, 13))


def _xml_safe(text: str) -> str:
    return text.translate(_XML_BAD)


# ---------- helpers ---------------------------------------------------------

def _text_to_pdf(paragraphs, dst: Path, headings=None):
    """Render a list of paragraphs to a simple, clean PDF with reportlab."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

    styles = getSampleStyleSheet()
    headings = headings or {}
    doc = SimpleDocTemplate(str(dst), pagesize=A4,
                            leftMargin=2 * cm, rightMargin=2 * cm,
                            topMargin=2 * cm, bottomMargin=2 * cm)
    story = []
    for i, para in enumerate(paragraphs):
        style = styles[headings.get(i, "BodyText")]
        if para.strip():
            story.append(Paragraph(html.escape(para).replace("\n", "<br/>"), style))
        else:
            story.append(Spacer(1, 8))
    if not story:
        story.append(Spacer(1, 8))
    doc.build(story)


def _libreoffice(src: Path, dst: Path, fmt: str) -> bool:
    """Convert with LibreOffice if installed (best fidelity). Returns success."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    mac = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if not exe and mac.exists():
        exe = str(mac)
    if not exe:
        return False
    with tempfile.TemporaryDirectory() as out_dir:
        result = subprocess.run(
            [exe, "--headless", "--convert-to", fmt, "--outdir", out_dir, str(src)],
            capture_output=True, timeout=120,
        )
        produced = Path(out_dir) / f"{src.stem}.{fmt}"
        if result.returncode == 0 and produced.exists():
            shutil.move(str(produced), dst)
            return True
    return False


def _docx_paragraphs(src: Path):
    from docx import Document
    doc = Document(str(src))
    paras, headings = [], {}
    for p in doc.paragraphs:
        name = (p.style.name or "").lower() if p.style is not None else ""
        if name.startswith("heading 1") or name == "title":
            headings[len(paras)] = "Heading1"
        elif name.startswith("heading"):
            headings[len(paras)] = "Heading2"
        paras.append(p.text)
    for table in doc.tables:
        for row in table.rows:
            paras.append(" | ".join(c.text for c in row.cells))
    return paras, headings


def _pdf_text(src: Path) -> str:
    from pypdf import PdfReader
    reader = PdfReader(str(src))
    pages = [(page.extract_text() or "") for page in reader.pages]
    text = "\n\n".join(pages).strip()
    if not text:
        raise ConversionError("No text found in this PDF (it may be a scanned image).")
    return text


# ---------- DOCX ------------------------------------------------------------

@converter("docx", "pdf")
def docx_to_pdf(src: Path, dst: Path):
    # LibreOffice keeps layout, images and styles; fall back to a text render.
    if _libreoffice(src, dst, "pdf"):
        return
    paras, headings = _docx_paragraphs(src)
    _text_to_pdf(paras, dst, headings)


@converter("docx", "txt")
def docx_to_txt(src: Path, dst: Path):
    paras, _ = _docx_paragraphs(src)
    dst.write_text("\n".join(paras), encoding="utf-8")


@converter("docx", "html")
def docx_to_html(src: Path, dst: Path):
    paras, headings = _docx_paragraphs(src)
    tags = {"Heading1": "h1", "Heading2": "h2"}
    body = "\n".join(
        f"<{tags.get(headings.get(i), 'p')}>{html.escape(p)}</{tags.get(headings.get(i), 'p')}>"
        for i, p in enumerate(paras) if p.strip()
    )
    dst.write_text(f"<!DOCTYPE html>\n<html><meta charset='utf-8'><body>\n{body}\n</body></html>",
                   encoding="utf-8")


# ---------- PDF -------------------------------------------------------------

@converter("pdf", "txt")
def pdf_to_txt(src: Path, dst: Path):
    dst.write_text(_pdf_text(src), encoding="utf-8")


@converter("pdf", "csv")
def pdf_to_csv(src: Path, dst: Path):
    """Extract tables; if none are detected, write one row per text line."""
    import pdfplumber

    rows = []
    with pdfplumber.open(str(src)) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                rows.extend([[(c or "").strip() for c in row] for row in table])
                rows.append([])  # blank line between tables
    if not any(rows):
        rows = [[line] for line in _pdf_text(src).splitlines() if line.strip()]
    with dst.open("w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(rows)


@converter("pdf", "docx")
def pdf_to_docx(src: Path, dst: Path):
    from docx import Document
    doc = Document()
    for block in _pdf_text(src).split("\n\n"):
        doc.add_paragraph(_xml_safe(block))
    doc.save(str(dst))


# ---------- TXT / MD --------------------------------------------------------

@converter("txt", "pdf")
def txt_to_pdf(src: Path, dst: Path):
    _text_to_pdf(src.read_text(encoding="utf-8", errors="replace").split("\n"), dst)


@converter("txt", "docx")
def txt_to_docx(src: Path, dst: Path):
    from docx import Document
    doc = Document()
    for line in src.read_text(encoding="utf-8", errors="replace").split("\n"):
        doc.add_paragraph(_xml_safe(line))
    doc.save(str(dst))


@converter("md", "html")
def md_to_html(src: Path, dst: Path):
    import markdown
    body = markdown.markdown(src.read_text(encoding="utf-8"), extensions=["tables", "fenced_code"])
    dst.write_text(f"<!DOCTYPE html>\n<html><meta charset='utf-8'><body>\n{body}\n</body></html>",
                   encoding="utf-8")


@converter("md", "pdf")
def md_to_pdf(src: Path, dst: Path):
    lines = src.read_text(encoding="utf-8").split("\n")
    headings, paras = {}, []
    for line in lines:
        if line.startswith("# "):
            headings[len(paras)] = "Heading1"
            line = line[2:]
        elif line.startswith("#"):
            headings[len(paras)] = "Heading2"
            line = line.lstrip("#").strip()
        paras.append(line)
    _text_to_pdf(paras, dst, headings)
'''

FILES["converters/data.py"] = r'''"""Tabular data conversions (csv, xlsx, json) and the table editor's read/write helpers."""

import csv
import json
from pathlib import Path

from . import ConversionError, converter

TABLE_FORMATS = ("csv", "xlsx", "json")


# ---------- readers / writers ----------------------------------------------

def _read_csv(src: Path):
    raw = src.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("latin-1")  # common for files exported from Excel
    try:  # detect ; or tab separated files
        delimiter = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|").delimiter
    except csv.Error:  # uneven rows confuse the sniffer: use the header line
        first = next((line for line in text.splitlines() if line.strip()), "")
        delimiter = max(",;\t|", key=first.count) if any(d in first for d in ";\t|") else ","
    return list(csv.reader(text.splitlines(), delimiter=delimiter))


def _write_csv(rows, dst: Path):
    with dst.open("w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(rows)


def _read_xlsx(src: Path):
    from openpyxl import load_workbook
    ws = load_workbook(str(src), read_only=True, data_only=True).active
    return [["" if v is None else v for v in row] for row in ws.iter_rows(values_only=True)]


def _write_xlsx(rows, dst: Path):
    from openpyxl import Workbook
    wb = Workbook()
    for row in rows:
        wb.active.append([_maybe_number(v) if isinstance(v, str) else v for v in row])
    wb.save(str(dst))


def _read_json(src: Path):
    data = json.loads(src.read_text(encoding="utf-8"))
    if isinstance(data, dict):
        data = [data]
    if not isinstance(data, list) or not all(isinstance(r, dict) for r in data):
        raise ConversionError("JSON must be an object or a list of objects.")
    header = list(dict.fromkeys(k for r in data for k in r))

    def cell(v):
        return v if isinstance(v, (int, float, str)) or v is None else json.dumps(v)

    return [header] + [[cell(r.get(k, "")) for k in header] for r in data]


def _rows_to_records(rows):
    if not rows:
        return []
    header = [str(h) for h in rows[0]]
    return [dict(zip(header, r)) for r in rows[1:]]


def _maybe_number(v: str):
    try:
        return int(v)
    except ValueError:
        try:
            return float(v)
        except ValueError:
            return v


# ---------- table editor helpers ------------------------------------------

def read_table(src: Path):
    """Load csv/xlsx/json into a list of rows of strings (row 0 = header)."""
    ext = src.suffix.lower().lstrip(".")
    readers = {"csv": _read_csv, "xlsx": _read_xlsx, "json": _read_json}
    if ext not in readers:
        raise ConversionError(f"The table editor opens {', '.join(TABLE_FORMATS)} files, not .{ext}.")
    rows = [["" if v is None else str(v) for v in r] for r in readers[ext](src)]
    rows = [r for r in rows if any(c.strip() for c in r)] or [["Column 1"]]
    width = max(len(r) for r in rows)
    return [r + [""] * (width - len(r)) for r in rows]


def write_table(rows, dst: Path):
    """Write rows (row 0 = header) as csv, xlsx or json based on dst's extension."""
    ext = dst.suffix.lower().lstrip(".")
    rows = [["" if v is None else str(v) for v in r] for r in rows]
    if ext == "csv":
        _write_csv(rows, dst)
    elif ext == "xlsx":
        _write_xlsx(rows, dst)
    elif ext == "json":
        dst.write_text(json.dumps(_rows_to_records(rows), indent=2), encoding="utf-8")
    else:
        raise ConversionError(f"Can't save a table as .{ext}.")


# ---------- converters -----------------------------------------------------

@converter("csv", "xlsx")
def csv_to_xlsx(src: Path, dst: Path):
    _write_xlsx(_read_csv(src), dst)


@converter("xlsx", "csv")
def xlsx_to_csv(src: Path, dst: Path):
    _write_csv(_read_xlsx(src), dst)


@converter("csv", "json")
def csv_to_json(src: Path, dst: Path):
    dst.write_text(json.dumps(_rows_to_records(_read_csv(src)), indent=2), encoding="utf-8")


@converter("xlsx", "json")
def xlsx_to_json(src: Path, dst: Path):
    dst.write_text(json.dumps(_rows_to_records(_read_xlsx(src)), indent=2, default=str),
                   encoding="utf-8")


@converter("json", ["csv", "xlsx"])
def json_to_table(src: Path, dst: Path):
    rows = _read_json(src)
    if dst.suffix == ".csv":
        _write_csv(rows, dst)
    else:
        _write_xlsx(rows, dst)
'''

FILES["converters/images.py"] = r'''"""Image conversions using Pillow."""

from pathlib import Path

from . import converter

IMAGE_FORMATS = ["png", "jpg", "webp", "bmp", "gif", "tiff"]
PIL_NAMES = {"jpg": "JPEG", "tiff": "TIFF"}


@converter(IMAGE_FORMATS, IMAGE_FORMATS + ["pdf"])
def convert_image(src: Path, dst: Path):
    from PIL import Image

    target = dst.suffix.lower().lstrip(".")
    with Image.open(src) as img:
        # Formats without alpha need RGB.
        if target in ("jpg", "pdf", "bmp") and img.mode not in ("RGB", "L"):
            background = Image.new("RGB", img.size, "white")
            rgba = img.convert("RGBA")
            background.paste(rgba, mask=rgba.split()[-1])
            img = background
        img.save(dst, PIL_NAMES.get(target, target.upper()))
'''

FILES["converters/handwriting.py"] = r'''"""Photo of handwriting (or printed text) -> editable Word document, using Claude's vision.

Needs Claude API access: run `ant auth login`, or set ANTHROPIC_API_KEY. Each image is
one API request (billed to that account). The image is sent to Anthropic's API to be read.
"""

import base64
import io
import os
from pathlib import Path

from . import ConversionError, converter
from .images import IMAGE_FORMATS

MODEL = os.environ.get("HANDWRITING_MODEL", "claude-opus-5-5")
MAX_EDGE = 2000  # px; larger photos are scaled down (enough to read handwriting, keeps uploads small)
NO_TEXT = "[no text found]"

PROMPT = f"""Transcribe all the handwritten and printed text in this image, exactly as written.

- Keep the original wording, spelling, punctuation and line breaks. Put a blank line between paragraphs.
- Write lists as lists, one item per line, keeping any numbers or bullets.
- Don't correct, summarise, translate or add anything, and don't describe the image.
- Write [illegible] in place of any word you can't make out.
- Reply with the transcription only. If the image has no text, reply with exactly: {NO_TEXT}"""

SETUP_HELP = ("Reading handwriting needs Claude API access. On the computer running this app, "
              "run `ant auth login` (or set the ANTHROPIC_API_KEY environment variable), then restart the app.")

# Word documents are XML, which can't hold NUL or most other control characters.
_XML_BAD = dict.fromkeys(c for c in range(32) if c not in (9, 10, 13))


def _prepare_image(src: Path) -> str:
    """Upright, RGB, at most MAX_EDGE px, JPEG, base64."""
    from PIL import Image, ImageOps, UnidentifiedImageError

    try:
        with Image.open(src) as img:
            img = ImageOps.exif_transpose(img)  # phone photos are often stored sideways
            if img.mode != "RGB":
                rgba = img.convert("RGBA")
                img = Image.new("RGB", rgba.size, "white")
                img.paste(rgba, mask=rgba.split()[-1])
            img.thumbnail((MAX_EDGE, MAX_EDGE))
            buf = io.BytesIO()
            img.save(buf, "JPEG", quality=90)
    except (UnidentifiedImageError, OSError) as exc:
        raise ConversionError("Couldn't open that image. It may be damaged or not really an image.") from exc
    return base64.standard_b64encode(buf.getvalue()).decode("ascii")


def transcribe(src: Path, client=None) -> str:
    """Return the text Claude reads from the image at src."""
    try:
        import anthropic
    except ImportError as exc:
        raise ConversionError("Reading handwriting needs the anthropic package: pip install anthropic") from exc

    image = _prepare_image(src)
    try:
        client = client or anthropic.Anthropic()
        response = client.beta.messages.create(
            model=MODEL,
            max_tokens=16000,
            output_config={"effort": "medium"},
            # If the model declines, the API retries the request on a fallback model.
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",
            messages=[{
                "role": "user",
                "content": [
                    {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": image}},
                    {"type": "text", "text": PROMPT},
                ],
            }],
        )
    except anthropic.AuthenticationError as exc:
        raise ConversionError("The Claude API key or sign-in was rejected. " + SETUP_HELP) from exc
    except anthropic.PermissionDeniedError as exc:
        raise ConversionError("This Claude API account isn't allowed to use that model.") from exc
    except anthropic.RateLimitError as exc:
        raise ConversionError("The Claude API is busy or this account hit its limit. Try again in a minute.") from exc
    except anthropic.BadRequestError as exc:
        raise ConversionError(f"The Claude API couldn't process that image: {exc.message}") from exc
    except anthropic.APIStatusError as exc:
        raise ConversionError(f"The Claude API returned an error ({exc.status_code}). Try again shortly.") from exc
    except anthropic.APIConnectionError as exc:
        raise ConversionError("Couldn't reach the Claude API. Check this computer's internet connection.") from exc
    except TypeError as exc:  # raised by the SDK when no API key or sign-in is configured
        if "authentication" in str(exc).lower():
            raise ConversionError(SETUP_HELP) from exc
        raise

    if response.stop_reason == "refusal":
        raise ConversionError("Claude declined to read this image.")
    text = "".join(block.text for block in response.content if block.type == "text").strip()
    if not text or text == NO_TEXT:
        raise ConversionError("No text was found in this image.")
    return text


def write_docx(text: str, dst: Path) -> None:
    """One Word paragraph per blank-line-separated block; single line breaks are kept inside it."""
    from docx import Document

    doc = Document()
    for block in text.translate(_XML_BAD).replace("\r\n", "\n").split("\n\n"):
        lines = block.strip("\n").split("\n")
        para = doc.add_paragraph()
        for i, line in enumerate(lines):
            run = para.add_run(line)
            if i < len(lines) - 1:
                run.add_break()
    doc.save(str(dst))


@converter(IMAGE_FORMATS, "docx")
def image_to_docx(src: Path, dst: Path):
    write_docx(transcribe(src), dst)
'''

FILES["templates/index.html"] = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{{ app_name }}</title>
  <link rel="stylesheet" href="{{ url_for('static', filename='style.css') }}">
</head>
<body>
  <main class="card">
    {% include "_nav.html" %}
    <header>
      <div class="logo" aria-hidden="true">⇄</div>
      <h1>{{ app_name }}</h1>
      <p class="subtitle">Convert documents, spreadsheets and images right in your browser.</p>
    </header>

    <form id="form">
      <label id="drop" class="drop" for="file">
        <input id="file" type="file" name="file" hidden>
        <div class="drop-empty">
          <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v3a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-3"/></svg>
          <strong>Drop a file here</strong>
          <span>or click to browse · up to {{ max_mb }} MB</span>
        </div>
        <div class="drop-file" hidden>
          <span class="badge" id="src-badge"></span>
          <span id="file-name"></span>
          <button type="button" id="clear" class="link">Change</button>
        </div>
      </label>

      <div class="row">
        <label for="target">Convert to</label>
        <select id="target" name="target" disabled>
          <option>Choose a file first</option>
        </select>
      </div>

      <button id="go" class="primary" type="submit" disabled>Convert</button>
      <p id="status" class="status" role="status"></p>
    </form>

    <details class="formats">
      <summary>Supported conversions</summary>
      <ul id="format-list"></ul>
    </details>
  </main>

  <script src="{{ url_for('static', filename='app.js') }}"></script>
</body>
</html>
"""

FILES["static/style.css"] = r""":root {
  --bg: #f4f5fb;
  --card: #ffffff;
  --text: #1c1e2b;
  --muted: #6b6f85;
  --border: #e2e4ee;
  --accent: #5b5bd6;
  --accent-hover: #4949c4;
  --accent-soft: #eeeefc;
  --error: #c62f3b;
  --ok: #1f8a5b;
  --radius: 14px;
}
@media (prefers-color-scheme: dark) {
  :root {
    --bg: #11121a; --card: #1a1c27; --text: #ecedf5; --muted: #9a9db3;
    --border: #2b2e3d; --accent-soft: #24253a;
  }
}
* { box-sizing: border-box; }
[hidden] { display: none !important; }
body {
  margin: 0; min-height: 100vh; display: grid; place-items: center; padding: 24px;
  font: 16px/1.5 system-ui, -apple-system, "Segoe UI", Roboto, sans-serif;
  background: var(--bg); color: var(--text);
}
.card {
  width: 100%; max-width: 520px; background: var(--card);
  border: 1px solid var(--border); border-radius: 20px; padding: 32px;
  box-shadow: 0 10px 40px rgba(20, 20, 60, .08);
}
header { text-align: center; margin-bottom: 24px; }
.logo {
  width: 48px; height: 48px; margin: 0 auto 12px; border-radius: 12px;
  display: grid; place-items: center; font-size: 24px; color: #fff; background: var(--accent);
}
h1 { margin: 0; font-size: 24px; }
.subtitle { margin: 6px 0 0; color: var(--muted); font-size: 14px; }

.drop {
  display: block; border: 2px dashed var(--border); border-radius: var(--radius);
  padding: 28px 16px; text-align: center; cursor: pointer;
  transition: border-color .15s, background .15s;
}
.drop:hover, .drop.over { border-color: var(--accent); background: var(--accent-soft); }
.drop-empty { display: flex; flex-direction: column; align-items: center; gap: 4px; color: var(--muted); }
.drop-empty svg { color: var(--accent); margin-bottom: 4px; }
.drop-empty strong { color: var(--text); }
.drop-empty span { font-size: 13px; }
.drop-file { display: flex; align-items: center; gap: 10px; justify-content: center; word-break: break-all; }
.badge {
  text-transform: uppercase; font-size: 11px; font-weight: 700; letter-spacing: .04em;
  padding: 3px 8px; border-radius: 6px; background: var(--accent-soft); color: var(--accent);
}

.row { display: flex; align-items: center; gap: 12px; margin: 20px 0; }
.row label { font-weight: 600; white-space: nowrap; }
select {
  flex: 1; padding: 10px 12px; border-radius: 10px; font: inherit;
  border: 1px solid var(--border); background: var(--card); color: var(--text);
}
button { font: inherit; cursor: pointer; }
.primary {
  width: 100%; padding: 12px; border: 0; border-radius: 10px;
  background: var(--accent); color: #fff; font-weight: 600; transition: background .15s;
}
.primary:hover:not(:disabled) { background: var(--accent-hover); }
.primary:disabled { opacity: .5; cursor: not-allowed; }
.link { border: 0; background: none; color: var(--accent); padding: 0; text-decoration: underline; }
.status { min-height: 1.5em; margin: 12px 0 0; text-align: center; font-size: 14px; }
.status.error { color: var(--error); }
.status.ok { color: var(--ok); }

.formats { margin-top: 20px; font-size: 14px; color: var(--muted); }
.formats summary { cursor: pointer; }
.formats ul { margin: 8px 0 0; padding-left: 18px; columns: 2; }
.formats b { color: var(--text); text-transform: uppercase; font-size: 12px; }

.spinner {
  display: inline-block; width: 14px; height: 14px; margin-right: 8px; vertical-align: -2px;
  border: 2px solid rgba(255,255,255,.4); border-top-color: #fff; border-radius: 50%;
  animation: spin .7s linear infinite;
}
@keyframes spin { to { transform: rotate(360deg); } }

/* ---- nav ---- */
.nav {
  display: flex; gap: 4px; width: fit-content; margin: -8px auto 20px; padding: 4px;
  background: var(--accent-soft); border-radius: 10px;
}
.card.wide .nav { margin-left: 0; }
.nav a {
  padding: 6px 14px; border-radius: 8px; color: var(--muted);
  text-decoration: none; font-size: 14px; font-weight: 600;
}
.nav a.active { background: var(--card); color: var(--text); box-shadow: 0 1px 3px rgba(0,0,0,.12); }

/* ---- table editor ---- */
.card.wide { max-width: 1200px; }
.row-header { text-align: left; }
.drop .link { margin-top: 10px; font-size: 14px; }
.toolbar { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; margin-bottom: 12px; }
.toolbar .spacer { flex: 1; }
.name {
  font: inherit; font-weight: 700; width: 14em; padding: 6px 8px; color: var(--text);
  border: 1px solid transparent; border-radius: 8px; background: transparent;
}
.name:hover, .name:focus { border-color: var(--border); outline: none; }
.meta { color: var(--muted); font-size: 13px; }
.dirty { font-size: 12px; color: #b26b00; background: rgba(255, 170, 0, .14); padding: 2px 8px; border-radius: 6px; }
.toolbar input[type=search], .toolbar select {
  flex: none; font: inherit; font-size: 14px; padding: 7px 10px; color: var(--text);
  border: 1px solid var(--border); border-radius: 8px; background: var(--card);
}
.ghost {
  padding: 7px 12px; font-size: 14px; color: var(--text); background: var(--card);
  border: 1px solid var(--border); border-radius: 8px;
}
.ghost:hover { border-color: var(--accent); color: var(--accent); }
.split { display: inline-flex; }
.split select { border-radius: 8px 0 0 8px; border-right: 0; }
.primary.small { width: auto; padding: 8px 14px; font-size: 14px; border-radius: 0 8px 8px 0; }

.table-wrap { overflow: auto; max-height: 65vh; border: 1px solid var(--border); border-radius: 10px; }
#grid { border-collapse: separate; border-spacing: 0; width: 100%; font-size: 14px; }
#grid th, #grid td {
  position: relative; padding: 0; min-width: 120px; vertical-align: top; text-align: left;
  border-right: 1px solid var(--border); border-bottom: 1px solid var(--border);
}
#grid thead th { position: sticky; top: 0; z-index: 1; background: var(--accent-soft); }
#grid .cell { padding: 8px 10px; min-height: 1.5em; outline: none; white-space: pre-wrap; word-break: break-word; }
#grid thead .cell { font-weight: 700; padding-right: 28px; }
#grid .cell:focus { background: var(--card); box-shadow: inset 0 0 0 2px var(--accent); }
#grid tbody tr:hover td { background: rgba(91, 91, 214, .05); }
#grid .idx {
  position: sticky; left: 0; z-index: 1; width: 44px; min-width: 44px; text-align: center;
  color: var(--muted); font-size: 12px; background: var(--bg);
}
#grid thead .idx { z-index: 2; }
#grid td.idx span { display: inline-block; padding-top: 9px; }
.x {
  position: absolute; top: 6px; right: 4px; width: 20px; height: 20px; padding: 0;
  border: 0; border-radius: 5px; background: transparent; color: var(--muted);
  font-size: 15px; line-height: 1; opacity: 0;
}
#grid td.idx .x { left: 50%; right: auto; transform: translateX(-50%); top: 7px; }
#grid th:hover .x, #grid tr:hover td.idx .x, .x:focus { opacity: 1; }
#grid tr:hover td.idx span { visibility: hidden; }
.x:hover { background: var(--error); color: #fff; }
.hint { margin: 8px 0 0; font-size: 12px; color: var(--muted); }
"""

FILES["static/app.js"] = r"""const $ = (id) => document.getElementById(id);
const form = $("form"), drop = $("drop"), fileInput = $("file");
const target = $("target"), go = $("go"), status = $("status");
let formats = {}, aliases = {};
let file = null;

const ext = (name) => {
  const e = name.includes(".") ? name.split(".").pop().toLowerCase() : "";
  return aliases[e] || e;
};

function setStatus(msg, kind = "") {
  status.textContent = msg;
  status.className = "status " + kind;
}

async function loadFormats() {
  ({ formats, aliases } = await (await fetch("/api/formats")).json());
  $("format-list").innerHTML = Object.entries(formats)
    .map(([src, dsts]) => `<li><b>${src}</b> → ${dsts.join(", ")}</li>`)
    .join("");
}

function pick(f) {
  file = f;
  setStatus("");
  const empty = drop.querySelector(".drop-empty"), info = drop.querySelector(".drop-file");
  if (!f) {
    empty.hidden = false; info.hidden = true;
    target.innerHTML = "<option>Choose a file first</option>";
    target.disabled = go.disabled = true;
    fileInput.value = "";
    return;
  }
  empty.hidden = true; info.hidden = false;
  const src = ext(f.name);
  $("src-badge").textContent = src || "?";
  $("file-name").textContent = f.name;
  const targets = formats[src] || [];
  if (!targets.length) {
    target.innerHTML = "<option>Unsupported file type</option>";
    target.disabled = go.disabled = true;
    setStatus(`Sorry, .${src || "unknown"} files aren't supported yet.`, "error");
    return;
  }
  const IMAGES = ["png", "jpg", "webp", "bmp", "gif", "tiff"];
  const label = (t) => (t === "docx" && IMAGES.includes(src) ? "DOCX (read handwriting / text)" : t.toUpperCase());
  target.innerHTML = targets.map((t) => `<option value="${t}">${label(t)}</option>`).join("");
  target.disabled = go.disabled = false;
}

fileInput.addEventListener("change", () => pick(fileInput.files[0] || null));
$("clear").addEventListener("click", (e) => { e.preventDefault(); pick(null); fileInput.click(); });

["dragenter", "dragover"].forEach((ev) =>
  drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
["dragleave", "drop"].forEach((ev) =>
  drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
drop.addEventListener("drop", (e) => { if (e.dataTransfer.files[0]) pick(e.dataTransfer.files[0]); });

form.addEventListener("submit", async (e) => {
  e.preventDefault();
  if (!file) return;
  const body = new FormData();
  body.append("file", file);
  body.append("target", target.value);

  go.disabled = true;
  go.innerHTML = '<span class="spinner"></span>Converting…';
  setStatus("");
  try {
    const res = await fetch("/api/convert", { method: "POST", body });
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      throw new Error(err.error || `Server error (${res.status})`);
    }
    const blob = await res.blob();
    const name = file.name.replace(/\.[^.]+$/, "") + "." + target.value;
    const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: name });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    setStatus(`Done! Downloaded ${name}`, "ok");
  } catch (err) {
    setStatus(err.message, "error");
  } finally {
    go.disabled = false;
    go.textContent = "Convert";
  }
});

loadFormats().catch(() => setStatus("Couldn't reach the server.", "error"));
"""

FILES["templates/_nav.html"] = r"""<nav class="nav">
  <a href="{{ url_for('index') }}" class="{{ 'active' if page == 'convert' }}">Convert</a>
  <a href="{{ url_for('editor') }}" class="{{ 'active' if page == 'editor' }}">Table editor</a>
</nav>
"""

FILES["templates/editor.html"] = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Table editor · {{ app_name }}</title>
  <link rel="stylesheet" href="{{ url_for('static', filename='style.css') }}">
</head>
<body>
  <main class="card wide">
    {% include "_nav.html" %}
    <header class="row-header">
      <div>
        <h1>Table editor</h1>
        <p class="subtitle">Open a CSV, Excel or JSON file, edit it, then download it in any of those formats.</p>
      </div>
    </header>

    <label id="drop" class="drop" for="file">
      <input id="file" type="file" accept=".csv,.xlsx,.json" hidden>
      <div class="drop-empty">
        <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v3a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-3"/></svg>
        <strong>Drop a CSV, XLSX or JSON file here</strong>
        <span>or click to browse · up to {{ max_mb }} MB</span>
        <button type="button" id="blank" class="link">or start with a blank table</button>
      </div>
    </label>

    <section id="editor" hidden>
      <div class="toolbar">
        <input id="name" class="name" aria-label="File name" spellcheck="false">
        <span id="meta" class="meta"></span>
        <span id="dirty" class="dirty" hidden>Unsaved changes</span>
        <span class="spacer"></span>
        <input id="search" type="search" placeholder="Filter rows…" aria-label="Filter rows">
        <button type="button" id="add-row" class="ghost">+ Row</button>
        <button type="button" id="add-col" class="ghost">+ Column</button>
        <button type="button" id="open" class="ghost">Open…</button>
        <span class="split">
          <select id="format" aria-label="Download format">
            <option value="csv">CSV</option>
            <option value="xlsx">XLSX</option>
            <option value="json">JSON</option>
          </select>
          <button type="button" id="download" class="primary small">Download</button>
        </span>
      </div>
      <div id="table-wrap" class="table-wrap">
        <table id="grid"></table>
      </div>
      <p class="hint">Click a cell to edit · Enter moves down · Tab moves right · the first row is the header</p>
    </section>

    <p id="status" class="status" role="status"></p>
  </main>

  <script src="{{ url_for('static', filename='editor.js') }}"></script>
</body>
</html>
"""

FILES["static/editor.js"] = r"""// Table editor: rows[0] is the header row; every row has the same length.
const $ = (id) => document.getElementById(id);
const grid = $("grid"), status = $("status");
let rows = [];
let dirty = false;

const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

function setStatus(msg, kind = "") {
  status.textContent = msg;
  status.className = "status " + kind;
}

function setDirty(value) {
  dirty = value;
  $("dirty").hidden = !value;
}

function width() {
  return Math.max(1, ...rows.map((r) => r.length));
}

function updateMeta() {
  $("meta").textContent = `${rows.length - 1} rows × ${width()} columns`;
}

function render() {
  const w = width();
  rows.forEach((r) => { while (r.length < w) r.push(""); });
  const [header, ...body] = rows;
  const del = (attr, i, title) => `<button type="button" class="x" ${attr}="${i}" title="${title}" tabindex="-1">×</button>`;
  grid.innerHTML =
    "<thead><tr><th class=\"idx\"></th>" +
    header.map((h, c) =>
      `<th><div class="cell" contenteditable="plaintext-only" data-r="0" data-c="${c}">${esc(h)}</div>${del("data-del-col", c, "Delete column")}</th>`
    ).join("") +
    "</tr></thead><tbody>" +
    body.map((r, i) =>
      `<tr><td class="idx"><span>${i + 1}</span>${del("data-del-row", i + 1, "Delete row")}</td>` +
      r.map((v, c) => `<td><div class="cell" contenteditable="plaintext-only" data-r="${i + 1}" data-c="${c}">${esc(v)}</div></td>`).join("") +
      "</tr>"
    ).join("") +
    "</tbody>";
  updateMeta();
  applyFilter();
}

function show(table, name) {
  rows = table.map((r) => r.map(String));
  $("name").value = name || "table";
  $("drop").hidden = true;
  $("editor").hidden = false;
  $("search").value = "";
  setDirty(false);
  render();
}

function focusCell(r, c) {
  const el = grid.querySelector(`.cell[data-r="${r}"][data-c="${c}"]`);
  if (!el) return;
  el.focus();
  const range = document.createRange();
  range.selectNodeContents(el);
  range.collapse(false);
  const sel = getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
}

// ---- editing --------------------------------------------------------------

grid.addEventListener("input", (e) => {
  const cell = e.target.closest(".cell");
  if (!cell) return;
  rows[+cell.dataset.r][+cell.dataset.c] = cell.innerText.replace(/\n$/, "");
  setDirty(true);
});

grid.addEventListener("keydown", (e) => {
  const cell = e.target.closest(".cell");
  if (!cell || e.key !== "Enter" || e.shiftKey) return;
  e.preventDefault();
  const r = +cell.dataset.r + 1, c = +cell.dataset.c;
  if (r >= rows.length) addRow();
  focusCell(r, c);
});

// Browsers without contenteditable="plaintext-only": paste as plain text.
grid.addEventListener("paste", (e) => {
  if (!e.target.closest(".cell")) return;
  e.preventDefault();
  document.execCommand("insertText", false, e.clipboardData.getData("text/plain"));
});

grid.addEventListener("click", (e) => {
  const btn = e.target.closest("button.x");
  if (!btn) return;
  if (btn.dataset.delRow) {
    rows.splice(+btn.dataset.delRow, 1);
  } else if (width() > 1) {
    const c = +btn.dataset.delCol;
    rows.forEach((r) => r.splice(c, 1));
  } else {
    return setStatus("A table needs at least one column.", "error");
  }
  setDirty(true);
  render();
});

function addRow() {
  rows.push(new Array(width()).fill(""));
  setDirty(true);
  render();
}

$("add-row").addEventListener("click", () => { addRow(); focusCell(rows.length - 1, 0); });
$("add-col").addEventListener("click", () => {
  const w = width();
  rows.forEach((r, i) => r.push(i === 0 ? `Column ${w + 1}` : ""));
  setDirty(true);
  render();
  focusCell(0, w);
});
$("name").addEventListener("input", () => setDirty(true));

// ---- filter ---------------------------------------------------------------

function applyFilter() {
  const q = $("search").value.trim().toLowerCase();
  grid.querySelectorAll("tbody tr").forEach((tr, i) => {
    tr.hidden = q && !rows[i + 1].some((v) => v.toLowerCase().includes(q));
  });
}
$("search").addEventListener("input", applyFilter);

// ---- open -----------------------------------------------------------------

async function open(file) {
  if (dirty && !confirm("Discard your unsaved changes?")) return;
  setStatus("Opening…");
  const body = new FormData();
  body.append("file", file);
  try {
    const res = await fetch("/api/table/load", { method: "POST", body });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.error || `Server error (${res.status})`);
    show(data.rows, data.name);
    setStatus(`Opened ${file.name}`, "ok");
  } catch (err) {
    setStatus(err.message, "error");
  }
}

const fileInput = $("file"), drop = $("drop");
fileInput.addEventListener("change", () => { if (fileInput.files[0]) open(fileInput.files[0]); fileInput.value = ""; });
$("open").addEventListener("click", () => fileInput.click());
$("blank").addEventListener("click", (e) => {
  e.preventDefault();
  show([["Column 1", "Column 2", "Column 3"], ["", "", ""]], "table");
  focusCell(0, 0);
});

["dragenter", "dragover"].forEach((ev) =>
  document.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
["dragleave", "drop"].forEach((ev) =>
  document.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
document.addEventListener("drop", (e) => { if (e.dataTransfer.files[0]) open(e.dataTransfer.files[0]); });

// ---- download -------------------------------------------------------------

$("download").addEventListener("click", async () => {
  const format = $("format").value;
  const name = $("name").value.trim() || "table";
  const btn = $("download");
  btn.disabled = true;
  try {
    const res = await fetch("/api/table/export", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name, format, rows }),
    });
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      throw new Error(err.error || `Server error (${res.status})`);
    }
    const blob = await res.blob();
    const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: `${name}.${format}` });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    setDirty(false);
    setStatus(`Downloaded ${name}.${format}`, "ok");
  } catch (err) {
    setStatus(err.message, "error");
  } finally {
    btn.disabled = false;
  }
});

addEventListener("beforeunload", (e) => { if (dirty) e.preventDefault(); });
"""

FILES["tests/test_converters.py"] = r'''"""Smoke tests: python -m pytest  (or: python tests/test_converters.py)"""

import csv
import json
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from converters import convert  # noqa: E402


def test_round_trips():
    tmp = Path(tempfile.mkdtemp())
    (tmp / "a.csv").write_text("name,age\nAda,36\nAlan,41\n")
    convert(tmp / "a.csv", tmp / "a.xlsx", "csv", "xlsx")
    convert(tmp / "a.xlsx", tmp / "b.csv", "xlsx", "csv")
    assert list(csv.reader((tmp / "b.csv").open()))[1] == ["Ada", "36"]

    convert(tmp / "a.csv", tmp / "a.json", "csv", "json")
    assert json.loads((tmp / "a.json").read_text())[0]["name"] == "Ada"

    (tmp / "n.txt").write_text("Hello\nWorld")
    convert(tmp / "n.txt", tmp / "n.pdf", "txt", "pdf")
    convert(tmp / "n.pdf", tmp / "back.txt", "pdf", "txt")
    assert "Hello" in (tmp / "back.txt").read_text()

    convert(tmp / "n.txt", tmp / "n.docx", "txt", "docx")
    convert(tmp / "n.docx", tmp / "d.pdf", "docx", "pdf")
    assert (tmp / "d.pdf").stat().st_size > 0


def test_table_editor_helpers():
    from converters.data import read_table, write_table
    tmp = Path(tempfile.mkdtemp())
    (tmp / "semi.csv").write_text("name;city\nZanele;Durban\nPieter\n", encoding="latin-1")
    rows = read_table(tmp / "semi.csv")
    assert rows == [["name", "city"], ["Zanele", "Durban"], ["Pieter", ""]]
    for fmt in ("csv", "xlsx", "json"):
        write_table(rows, tmp / f"out.{fmt}")
        assert read_table(tmp / f"out.{fmt}") == rows


def test_handwriting_to_docx():
    """Image -> Word via a stand-in for the Claude API client (no network, no key needed)."""
    from types import SimpleNamespace

    from docx import Document
    from PIL import Image

    import converters.handwriting as hw
    from converters import ConversionError

    def fake_client(reply=None, stop="end_turn", error=None):
        def create(**kwargs):
            if error:
                raise error
            assert kwargs["messages"][0]["content"][0]["source"]["media_type"] == "image/jpeg"
            return SimpleNamespace(stop_reason=stop, content=[SimpleNamespace(type="text", text=reply)])
        return SimpleNamespace(beta=SimpleNamespace(messages=SimpleNamespace(create=create)))

    tmp = Path(tempfile.mkdtemp())
    Image.new("RGBA", (3000, 1200), (255, 255, 255, 0)).save(tmp / "note.png")

    real = hw.transcribe
    try:
        hw.transcribe = lambda src: real(src, client=fake_client("Dear Ada,\nSee you at 3.\n\nThanks\x07"))
        convert(tmp / "note.png", tmp / "note.docx", "png", "docx")
    finally:
        hw.transcribe = real
    paras = [p.text for p in Document(str(tmp / "note.docx")).paragraphs]
    assert paras == ["Dear Ada,\nSee you at 3.", "Thanks"], paras

    for client, message in [
        (fake_client(hw.NO_TEXT), "No text"),
        (fake_client("x", stop="refusal"), "declined"),
        (fake_client(error=TypeError("Could not resolve authentication method.")), "ant auth login"),
    ]:
        try:
            real(tmp / "note.png", client=client)
            raise AssertionError("expected ConversionError")
        except ConversionError as exc:
            assert message in str(exc), exc


if __name__ == "__main__":
    test_round_trips()
    test_table_editor_helpers()
    test_handwriting_to_docx()
    print("All conversions OK")
'''

FILES["README.md"] = r"""# __APP_NAME__

A small web app that converts files from one format to another.

## Run it

```bash
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install --upgrade pip
pip install --prefer-binary -r requirements.txt
python app.py
```

Open http://127.0.0.1:5000, drop a file in, pick the output format, and click **Convert**.

## Supported conversions

| From | To |
|------|----|
| docx | pdf, txt, html |
| pdf  | txt, csv, docx |
| txt  | pdf, docx |
| md   | html, pdf |
| csv  | xlsx, json |
| xlsx | csv, json |
| json | csv, xlsx |
| png / jpg / webp / bmp / gif / tiff | each other, pdf, docx (reads handwriting) |

**Better DOCX → PDF:** if [LibreOffice](https://www.libreoffice.org/) is installed, it is used
automatically and keeps layout, images and styling. Without it, the app renders the text and headings.

**PDF → CSV** extracts tables it detects; if there are none, it writes one text line per row.
Scanned PDFs (images with no text layer) need OCR, which isn't included.

**Handwriting → Word:** convert a photo or scan (png, jpg, webp, bmp, gif, tiff) to **docx** and
the app reads the handwritten or printed text with Claude's vision and puts it in an editable
Word document. This needs Claude API access: on the computer running the app, run
`ant auth login` (or set `ANTHROPIC_API_KEY`) and restart the app. Each image is one API request,
billed to that account, and the image is sent to Anthropic's API to be read. Set
`HANDWRITING_MODEL` to use a different Claude model (default `claude-opus-5-5`).

## Table editor

The **Table editor** page (`/editor`) opens a CSV, XLSX or JSON file as an editable table:
edit cells in place, rename columns, add or delete rows and columns, filter rows, then
download the result as CSV, XLSX or JSON. Semicolon- and tab-separated CSVs are detected
automatically. You can also start from a blank table.

## Add a conversion

Write one function in any module under `converters/` (or a new module imported in
`converters/__init__.py`):

```python
from pathlib import Path
from . import converter

@converter("html", "txt")
def html_to_txt(src: Path, dst: Path):
    ...  # read src, write dst
```

It shows up in the UI's dropdown automatically.

## Project layout

```
app.py                 Flask server: pages (/ and /editor) and the JSON API
converters/            Converter registry + document, data and image converters
templates/             index.html (converter), editor.html (table editor), _nav.html
static/                CSS, app.js (converter page), editor.js (table editor)
tests/                 Smoke tests
```

## Settings

| Env var | Default | Meaning |
|---------|---------|---------|
| `PORT` | 5000 | Port to listen on |
| `MAX_UPLOAD_MB` | 50 | Largest file accepted |
"""


# --------------------------------------------------------------------------- #
#  Generator
# --------------------------------------------------------------------------- #

def display_name(folder: str) -> str:
    return " ".join(w.capitalize() for w in folder.replace("_", "-").split("-") if w) or "File Converter"


def main():
    parser = argparse.ArgumentParser(description="Create a file-converter web app.")
    parser.add_argument("name", nargs="?", default="file-converter", help="project folder to create")
    parser.add_argument("--install", action="store_true", help="create .venv and install requirements")
    parser.add_argument("--force", action="store_true", help="write into an existing folder, overwriting template files")
    args = parser.parse_args()

    root = Path(args.name).resolve()
    if root.exists() and any(root.iterdir()):
        if not args.force:
            sys.exit(f"'{root}' already exists and is not empty. Use --force to overwrite.")
        print("  --force: overwriting template files (other files are kept)")

    app_name = display_name(root.name)
    for rel, content in FILES.items():
        path = root / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(content.replace("__APP_NAME__", app_name).lstrip("\n"), encoding="utf-8")
        print(f"  created {rel}")

    if args.install:
        print("\nCreating virtualenv and installing requirements…")
        subprocess.check_call([sys.executable, "-m", "venv", str(root / ".venv")])
        py = root / ".venv" / ("Scripts" if os.name == "nt" else "bin") / "python"
        # Old bundled pips can't find prebuilt wheels and try to compile deps.
        subprocess.check_call([str(py), "-m", "pip", "install", "-q", "--upgrade", "pip"])
        subprocess.check_call([str(py), "-m", "pip", "install", "-q", "--prefer-binary", "-r",str(root / "requirements.txt")])

    activate = r".venv\Scripts\activate" if os.name == "nt" else "source .venv/bin/activate"
    print(f"\n✔ {app_name} created in {root}\n\nNext steps:")
    print(f"  cd {root.name}")
    if not args.install:
        print("  python3 -m venv .venv")
        print(f"  {activate}")
        print("  pip install --upgrade pip")
        print("  pip install --prefer-binary -r requirements.txt")
    else:
        print(f"  {activate}")
    print("  python app.py        # then open http://127.0.0.1:5000")


if __name__ == "__main__":
    main()
