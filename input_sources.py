"""input_sources.py -- paper input dispatch and case.json resolution.

Text papers keep the historical Markdown/plain-text parser. PDF and DOCX
inputs are converted into the same document structure as `pptlib.parse_paper`:

* PDF text extraction order: PyMuPDF/fitz -> `pdftotext -layout` ->
  a command declared in environment/resources.yaml (pdf-text-tool /
  pdf-render-tool) -> pypdf. A PDF without a text layer raises a structured
  `NO_TEXT_LAYER` error instead of pretending to succeed.
* DOCX is read directly from the OOXML zip (`word/document.xml`), using
  `w:pStyle` Heading1/2/3 and `w:t` runs; `word/media/*.png|jpg` may be
  extracted into the run's work directory only when a one-to-one mapping to
  Figure captions is unambiguous.

Extraction metadata is cached at `<out_dir>/work/paper_source.json` with
method, source_sha256, pages, warnings and limits. Source binaries are never
copied into the package or the final output directory.
"""

from __future__ import annotations

import copy
import hashlib
import json
import os
import re
import shlex
import shutil
import subprocess
import tempfile
import zipfile
from collections import Counter
from xml.etree import ElementTree as ET

TEXT_EXTENSIONS = {".md", ".markdown", ".txt", ".tex"}
PDF_EXTENSIONS = {".pdf"}
DOCX_EXTENSIONS = {".docx"}
PAPER_EXTENSIONS = TEXT_EXTENSIONS | PDF_EXTENSIONS | DOCX_EXTENSIONS

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS

FIGURE_CAPTION = re.compile(
    r"^\s*(?:Figure|Fig\.?|图)\s*([0-9]+[A-Za-z]?)\s*[:：.\-—]?\s*(.+?)\s*$",
    re.I)
TABLE_CAPTION = re.compile(
    r"^\s*(?:Table|表)\s*([0-9]+[A-Za-z]?)\s*[:：.\-—]?\s*(.+?)\s*$",
    re.I)
NUMBERED_HEADING = re.compile(
    r"^\s*(\d+(?:\.\d+){0,2})[.、)．]?\s+(\S.*)$")
CHAPTER_HEADING = re.compile(
    r"^\s*(?:第[一二三四五六七八九十百0-9]+[章节部分]|[一二三四五六七八九十]+[、.．])\s*\S.*$")
SENTENCE_END = re.compile(r"[。.!?；;]\s*$")
BULLET_LINE = re.compile(r"^\s*(?:[-*+•●▪◦·]|\d+[.)])\s+(.*)$")
PDF_HEADER_LINE = re.compile(r"^\s*(?:page\s+)?\d{1,3}(?:\s*/\s*\d{1,3})?\s*$", re.I)


class PaperSourceError(Exception):
    """Structured input failure for PDF/DOCX extraction."""

    def __init__(self, code, detail, metadata=None):
        super().__init__(detail)
        self.code = code
        self.detail = detail
        self.metadata = metadata or {}


class CaseResolutionError(Exception):
    """Structured failure while reading/auto-discovering a --case file."""

    def __init__(self, code, detail, field=None, candidates=None):
        super().__init__(detail)
        self.code = code
        self.detail = detail
        self.field = field
        self.candidates = list(candidates or [])


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _write_json(path, payload):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2, sort_keys=True)
        handle.write("\n")


def default_out_dir(environ=None):
    """Explicit --out-dir wins at the CLI layer; otherwise env then /app/output."""
    env = os.environ if environ is None else environ
    for key in ("PPT_FITTER_OUT_DIR", "OUT_DIR"):
        value = env.get(key)
        if value and str(value).strip():
            return os.path.abspath(os.path.expanduser(str(value).strip()))
    return "/app/output"


# ----------------------------------------------------------- PDF extraction

def _clean_lines(raw_lines):
    cleaned = []
    previous = None
    for item in raw_lines:
        text = re.sub(r"\s+", " ", str(item.get("text") or "")).strip()
        if not text:
            continue
        if PDF_HEADER_LINE.match(text):
            continue
        if text == previous:
            continue
        previous = text
        entry = {"text": text, "size": item.get("size"), "bold": bool(item.get("bold")),
                 "page": int(item.get("page") or 1)}
        cleaned.append(entry)
    return cleaned


def _extract_pdf_fitz(path):
    try:
        try:
            import pymupdf as fitz
        except Exception:
            import fitz
    except Exception as exc:
        return None, {"method": "pymupdf", "error": f"import failed: {exc}"}
    doc = None
    try:
        doc = fitz.open(path)
        page_count = len(doc)
        raw = []
        for page_index, page in enumerate(doc):
            payload = page.get_text("dict")
            for block in payload.get("blocks", []):
                if block.get("type") not in (0, None):
                    continue
                for line in block.get("lines", []):
                    spans = [span for span in line.get("spans", [])
                             if str(span.get("text") or "").strip()]
                    if not spans:
                        continue
                    text = "".join(str(span.get("text") or "") for span in spans)
                    sizes = []
                    bold = False
                    for span in spans:
                        try:
                            sizes.append(float(span.get("size") or 0))
                        except (TypeError, ValueError):
                            pass
                        font = str(span.get("font") or "").lower()
                        flags = int(span.get("flags") or 0)
                        if "bold" in font or "black" in font or "heavy" in font or (flags & 16):
                            bold = True
                    raw.append({"text": text, "size": round(max(sizes), 2) if sizes else None,
                                "bold": bold, "page": page_index + 1})
        lines = _clean_lines(raw)
        if not lines:
            return None, {"method": "pymupdf", "page_count": page_count,
                          "error": "no text in PDF text layer"}
        return lines, {"method": "pymupdf", "page_count": page_count, "error": None}
    except Exception as exc:
        return None, {"method": "pymupdf", "error": str(exc)}
    finally:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass


def _lines_from_plain_text(text):
    lines, page = [], 1
    for page_chunk in str(text or "").split("\f"):
        for raw_line in page_chunk.splitlines():
            stripped = raw_line.rstrip()
            if stripped.strip():
                lines.append({"text": stripped.strip(), "size": None, "bold": False,
                              "page": page})
        page += 1
    return _clean_lines(lines)


def _extract_pdf_pdftotext(path):
    binary = shutil.which("pdftotext")
    if not binary:
        return None, {"method": "pdftotext", "error": "pdftotext not found"}
    try:
        completed = subprocess.run([binary, "-layout", path, "-"], capture_output=True,
                                   timeout=60, check=False)
        stdout = completed.stdout.decode("utf-8", "replace")
        if completed.returncode != 0:
            return None, {"method": "pdftotext",
                          "error": (completed.stderr or b"").decode("utf-8", "replace")[:300]}
        lines = _lines_from_plain_text(stdout)
        if not lines:
            return None, {"method": "pdftotext", "error": "no text from pdftotext"}
        page_count = max((line.get("page") or 1) for line in lines)
        return lines, {"method": "pdftotext", "page_count": page_count, "error": None}
    except Exception as exc:
        return None, {"method": "pdftotext", "error": str(exc)}


def _manifest_entries():
    """Read resources.yaml without requiring PyYAML or importing render_diff."""
    candidates = []
    env_file = os.environ.get("PPT_FITTER_RESOURCES")
    if env_file:
        candidates.append(env_file)
    roots = [os.getcwd()]
    for env_name in ("PPT_FITTER_APP_ROOT", "PPT_FITTER_SKILLS_ROOT"):
        if os.environ.get(env_name):
            roots.append(os.environ[env_name])
    for root in roots:
        candidates.append(os.path.join(root, "environment", "resources.yaml"))
        candidates.append(os.path.join(root, "resources.yaml"))
    found = next((path for path in candidates if os.path.isfile(path)), None)
    if not found:
        return None, [], None
    try:
        text = open(found, "r", encoding="utf-8").read()
    except OSError as exc:
        return found, [], str(exc)
    try:
        import yaml
        data = yaml.safe_load(text)
    except Exception:
        data = []
        current = None
        for raw in text.splitlines():
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            start = re.match(r"^-\s+([A-Za-z0-9_]+):\s*(.*)$", line)
            if start:
                current = {start.group(1): start.group(2).strip().strip("\"'")}
                data.append(current)
                continue
            pair = re.match(r"^([A-Za-z0-9_]+):\s*(.*)$", line)
            if pair and current is not None:
                current[pair.group(1)] = pair.group(2).strip().strip("\"'")
    if isinstance(data, dict):
        entries = data.get("resources") or data.get("items") or data.get("tools") or []
    else:
        entries = data if isinstance(data, list) else []
    return found, entries, None


def _run_manifest_text_tool(path):
    manifest, entries, read_error = _manifest_entries()
    if not manifest:
        return None, {"method": "manifest", "error": "resources.yaml not found"}
    if read_error:
        return None, {"method": "manifest", "error": read_error}
    for entry in entries:
        if not isinstance(entry, dict):
            continue
        name = str(entry.get("name") or entry.get("id") or "").lower()
        if not any(token in name for token in ("pdf-text", "pdf_text", "pdf-render", "pdf_render")):
            continue
        base = (entry.get("command") or entry.get("entry") or entry.get("exec") or entry.get("path"))
        if isinstance(base, str):
            tokens = shlex.split(base)
        elif isinstance(base, (list, tuple)):
            tokens = [str(item) for item in base]
        else:
            continue
        if not tokens:
            continue
        if os.path.isabs(tokens[0]) is False and manifest:
            for folder in (os.path.dirname(manifest), os.path.dirname(os.path.dirname(manifest))):
                candidate = os.path.join(folder, tokens[0])
                if os.path.isfile(candidate):
                    tokens[0] = candidate
                    break
        args = entry.get("args") or entry.get("arguments") or entry.get("parameters") or []
        if isinstance(args, str):
            args = shlex.split(args)
        args = [str(item) for item in args]
        temp_dir = tempfile.mkdtemp(prefix="ppt-pdf-tool-")
        temp_out = os.path.join(temp_dir, "extracted.txt")
        replacements = {
            "{input}": path, "{in}": path, "{file}": path, "{subject}": path,
            "{output}": temp_out, "{out}": temp_out, "{format}": "txt",
            "{output_dir}": temp_dir, "{dir}": temp_dir,
        }
        expanded = []
        has_input = False
        has_output = False
        for arg in args:
            value = arg
            if any(marker in value for marker in ("{input}", "{in}", "{file}", "{subject}")):
                has_input = True
            if any(marker in value for marker in ("{output}", "{out}")):
                has_output = True
            for marker, replacement in replacements.items():
                value = value.replace(marker, replacement)
            expanded.append(value)
        variants = []
        if has_input:
            variants.append(tokens + expanded)
        else:
            variants.append(tokens + expanded + [path])
            variants.append(tokens + expanded + [path, "-"])
        last_error = None
        for command in variants:
            try:
                completed = subprocess.run(command, capture_output=True, timeout=60, check=False)
            except Exception as exc:
                last_error = str(exc)
                continue
            if completed.returncode != 0:
                last_error = (completed.stderr or completed.stdout or b"").decode("utf-8", "replace")[:300]
                continue
            stdout = completed.stdout.decode("utf-8", "replace")
            if not stdout.strip() and has_output and os.path.isfile(temp_out):
                stdout = open(temp_out, "r", encoding="utf-8", errors="replace").read()
            lines = _lines_from_plain_text(stdout)
            if lines:
                shutil.rmtree(temp_dir, ignore_errors=True)
                page_count = max((line.get("page") or 1) for line in lines)
                return lines, {"method": f"manifest:{entry.get('name') or entry.get('id')}",
                               "page_count": page_count, "manifest": manifest, "error": None}
            last_error = "manifest tool returned no text"
        shutil.rmtree(temp_dir, ignore_errors=True)
        if last_error:
            return None, {"method": "manifest", "manifest": manifest, "error": last_error}
    return None, {"method": "manifest", "manifest": manifest, "error": "no matching pdf text tool"}


def _extract_pdf_pypdf(path):
    try:
        import pypdf
    except Exception as exc:
        return None, {"method": "pypdf", "error": f"import failed: {exc}"}
    try:
        reader = pypdf.PdfReader(path)
        page_count = len(reader.pages)
        raw = []
        for index, page in enumerate(reader.pages):
            text = page.extract_text() or ""
            for line in text.splitlines():
                if line.strip():
                    raw.append({"text": line.strip(), "size": None, "bold": False,
                                "page": index + 1})
        lines = _clean_lines(raw)
        if not lines:
            return None, {"method": "pypdf", "page_count": page_count,
                          "error": "no text in PDF text layer"}
        return lines, {"method": "pypdf", "page_count": page_count, "error": None}
    except Exception as exc:
        return None, {"method": "pypdf", "error": str(exc)}


def _extract_pdf_lines(path):
    attempts = []
    page_count = 0
    order = (_extract_pdf_fitz, _extract_pdf_pdftotext, _run_manifest_text_tool,
             _extract_pdf_pypdf)
    for extractor in order:
        lines, info = extractor(path)
        attempts.append(info)
        if info.get("page_count"):
            page_count = max(page_count, int(info.get("page_count") or 0))
        if lines:
            return lines, info["method"], page_count or int(info.get("page_count") or 0), attempts
    return None, "none", page_count, attempts


def _caption_match(text):
    figure = FIGURE_CAPTION.match(text)
    if figure:
        return "figure", figure.group(1), figure.group(2).strip()
    table = TABLE_CAPTION.match(text)
    if table:
        return "table", table.group(1), table.group(2).strip()
    return None


def _body_font_size(lines):
    sizes = [round(float(item["size"]), 1) for item in lines
             if item.get("size") not in (None, 0)]
    if not sizes:
        return None
    return Counter(sizes).most_common(1)[0][0]


def _pdf_heading_level(text, size, bold, title_size, body_size):
    if _caption_match(text):
        return None
    if len(text) > 120:
        return None
    markdown = re.match(r"^(#{1,6})\s+(.*)$", text)
    if markdown:
        return max(1, min(3, len(markdown.group(1))))
    if SENTENCE_END.search(text):
        return None
    if CHAPTER_HEADING.match(text):
        return 1
    numbered = NUMBERED_HEADING.match(text)
    if numbered and len(text) <= 100:
        depth = numbered.group(1).count(".")
        tail = numbered.group(2).strip()
        if tail and not tail[0].isdigit():
            return 1 if depth == 0 else 2
    letters = re.sub(r"[^A-Za-z]", "", text)
    if len(letters) >= 3 and letters.isupper() and len(text) <= 80:
        return 1
    if size is not None and body_size is not None:
        delta = float(size) - float(body_size)
        if delta >= 1.0 and len(text) <= 100:
            return 1 if delta >= 3.0 else 2
        if (bold or delta >= 0.5) and len(text) <= 80:
            words = text.split()
            if len(words) <= 20 and "," not in text and "，" not in text:
                return 1 if delta >= 2.0 else 2
        return None
    # No font metrics (pdftotext/pypdf): numbered/full-caps handled above;
    # accept short standalone title-case/CJK lines as H2 candidates.
    words = text.split()
    if (len(text) <= 36 and len(words) <= 8 and len(text) >= 2
            and "," not in text and "，" not in text and ":" not in text
            and "：" not in text and not text.startswith(("(", "（"))):
        return 2
    return None


def _pdf_blocks(lines):
    if not lines:
        return [], {}
    title_line = lines[0]
    title_size = title_line.get("size")
    rest = lines[1:]
    body_size = _body_font_size(rest) or _body_font_size(lines)
    blocks = [{"kind": "title", "text": title_line["text"], "page": title_line.get("page", 1)}]
    subtitle_ready = bool(
        rest and len(rest[0]["text"]) <= 120
        and (
            (rest[0].get("size") is not None and title_size is not None
             and float(rest[0]["size"]) < float(title_size) - 1.0
             and not _pdf_heading_level(rest[0]["text"], rest[0].get("size"),
                                        rest[0].get("bold"), title_size, body_size))
            or (rest[0].get("size") is None
                and re.match(r"^(?:authors?\b|by\b|作者[:：]?)", rest[0]["text"], re.I))
        )
    )
    if subtitle_ready:
        subtitle = rest.pop(0)
        blocks.append({"kind": "subtitle", "text": subtitle["text"],
                       "page": subtitle.get("page", 1)})
    for index, item in enumerate(rest):
        text = item["text"]
        size = item.get("size")
        bold = item.get("bold")
        caption = _caption_match(text)
        if caption:
            blocks.append({"kind": "caption", "caption_kind": caption[0],
                           "number": caption[1], "text": text,
                           "caption": caption[2], "page": item.get("page", 1)})
            continue
        level = _pdf_heading_level(text, size, bold, title_size, body_size)
        if level is not None:
            heading_text = re.sub(r"^#{1,6}\s+", "", text).strip()
            blocks.append({"kind": "heading", "text": heading_text, "level": level,
                           "page": item.get("page", 1)})
            continue
        bullet = BULLET_LINE.match(text)
        if bullet:
            blocks.append({"kind": "bullet", "text": bullet.group(1).strip(),
                           "page": item.get("page", 1)})
        else:
            blocks.append({"kind": "paragraph", "text": text,
                           "page": item.get("page", 1)})
    return blocks, {"title_size": title_size, "body_size": body_size}


def _extract_pdf_source(path):
    lines, method, page_count, attempts = _extract_pdf_lines(path)
    warnings = []
    limits = []
    if not lines:
        metadata = {"method": method, "pages": int(page_count or 0), "warnings": warnings,
                    "limits": ["NO_TEXT_LAYER: PDF has no extractable text layer or is empty"],
                    "attempts": attempts, "page_anchors": []}
        raise PaperSourceError(
            "NO_TEXT_LAYER",
            "PDF has no extractable text layer or is empty; refusing to fabricate content "
            f"(pages={int(page_count or 0)}, attempts={len(attempts)})",
            metadata=metadata)
    if method != "pymupdf":
        warnings.append(f"pdf_text_method={method}; PyMuPDF text extraction unavailable or empty")
    blocks, metrics = _pdf_blocks(lines)
    doc, anchors = _document_from_blocks(path, blocks, source_kind="pdf")
    figure_anchors = [anchor for anchor in anchors if anchor["kind"] == "figure"]
    table_anchors = [anchor for anchor in anchors if anchor["kind"] == "table"]
    doc["figure_anchors"] = figure_anchors
    doc["table_anchors"] = table_anchors
    if figure_anchors:
        page_list = sorted({anchor["source_page"] for anchor in figure_anchors})
        warning = ("source_has_figures_unavailable: figure captions recorded as text anchors only; "
                   f"source pages {page_list}; no PDF image was fabricated")
        warnings.append(warning)
        limits.append(warning)
    metadata = {"method": method, "pages": int(page_count or max((l.get("page") or 1) for l in lines)),
                "warnings": warnings, "limits": limits, "attempts": attempts,
                "page_anchors": [{"label": anchor["label"], "kind": anchor["kind"],
                                  "source_page": anchor["source_page"], "line": anchor["line"]}
                                 for anchor in figure_anchors + table_anchors],
                "metrics": metrics}
    return doc, metadata


# ---------------------------------------------------------- DOCX extraction

def _docx_style_level(style):
    if not style:
        return None
    norm = re.sub(r"[\s_-]+", "", str(style).strip().lower())
    if norm in ("title", "标题"):
        return "title"
    if norm in ("subtitle", "副标题"):
        return "subtitle"
    match = re.match(r"^(?:heading|标题)([1-6])$", norm)
    if match:
        return int(match.group(1))
    match = re.match(r"^h([1-6])$", norm)
    if match:
        return int(match.group(1))
    return None


def _extract_docx_blocks(path):
    try:
        archive = zipfile.ZipFile(path, "r")
    except Exception as exc:
        raise PaperSourceError("DOCX_UNREADABLE", f"DOCX is not a readable zip: {exc}",
                               metadata={"method": "docx_xml", "pages": 0,
                                         "warnings": [], "limits": [str(exc)]})
    with archive:
        try:
            xml_bytes = archive.read("word/document.xml")
        except KeyError as exc:
            raise PaperSourceError("DOCX_UNREADABLE", f"word/document.xml missing: {exc}",
                                   metadata={"method": "docx_xml", "pages": 0,
                                             "warnings": [], "limits": ["word/document.xml missing"]})
        media = []
        for name in sorted(archive.namelist()):
            if name.lower().startswith("word/media/") and name.lower().endswith(
                    (".png", ".jpg", ".jpeg")):
                media.append((name, archive.read(name)))
    try:
        root = ET.fromstring(xml_bytes)
    except Exception as exc:
        raise PaperSourceError("DOCX_UNREADABLE", f"word/document.xml is not valid XML: {exc}",
                               metadata={"method": "docx_xml", "pages": 0,
                                         "warnings": [], "limits": [str(exc)]})
    blocks = []
    for paragraph in root.iter(W + "p"):
        chunks = []
        for node in paragraph.iter():
            if node.tag == W + "t":
                chunks.append(node.text or "")
            elif node.tag == W + "tab":
                chunks.append(" ")
            elif node.tag == W + "br":
                chunks.append(" ")
        text = re.sub(r"\s+", " ", "".join(chunks)).strip()
        if not text:
            continue
        style_node = paragraph.find("./" + W + "pPr/" + W + "pStyle")
        style = style_node.get(W + "val") if style_node is not None else None
        style_key = _docx_style_level(style)
        has_numbering = paragraph.find("./" + W + "pPr/" + W + "numPr") is not None
        if style_key == "title":
            blocks.append({"kind": "title_style", "text": text, "page": 1})
        elif style_key == "subtitle":
            blocks.append({"kind": "subtitle", "text": text, "page": 1})
        elif isinstance(style_key, int):
            blocks.append({"kind": "heading", "text": text, "level": min(3, style_key), "page": 1})
        elif has_numbering:
            blocks.append({"kind": "bullet", "text": text, "page": 1})
        else:
            caption = _caption_match(text)
            if caption:
                blocks.append({"kind": "caption", "caption_kind": caption[0],
                               "number": caption[1], "caption": caption[2],
                               "text": text, "page": 1})
            else:
                blocks.append({"kind": "paragraph", "text": text, "page": 1})
    if not blocks:
        raise PaperSourceError("EMPTY_PAPER", "DOCX has no non-empty paragraphs in word/document.xml",
                               metadata={"method": "docx_xml", "pages": 1,
                                         "warnings": [], "limits": ["DOCX body is empty"]})
    # Resolve title/subtitle conventions: explicit Title style wins; otherwise
    # the first non-empty paragraph or first Heading1 acts as the cover title.
    title_index = next((i for i, b in enumerate(blocks) if b["kind"] == "title_style"), None)
    if title_index is not None:
        blocks[title_index]["kind"] = "title"
    else:
        first_index = next((i for i, b in enumerate(blocks) if b["kind"] not in ("subtitle",)), None)
        if first_index is not None:
            first = blocks[first_index]
            if first["kind"] == "heading" and first.get("level") == 1:
                first["kind"] = "title"
            elif first["kind"] == "paragraph":
                first["kind"] = "title"
    # Only keep the first subtitle before the first heading as cover subtitle;
    # later Subtitle-styled lines become normal paragraphs.
    seen_heading = False
    seen_subtitle = False
    for block in blocks:
        if block["kind"] == "title":
            continue
        if block["kind"] == "heading":
            seen_heading = True
            continue
        if block["kind"] == "subtitle":
            if seen_heading or seen_subtitle:
                block["kind"] = "paragraph"
            seen_subtitle = True
        if block["kind"] == "bullet" and not seen_heading:
            block["kind"] = "paragraph"
    for block in blocks:
        if block["kind"] == "title_style":
            block["kind"] = "paragraph"
    return blocks, media


def _extract_docx_source(path, work_dir=None):
    blocks, media = _extract_docx_blocks(path)
    warnings, limits = [], []
    doc, anchors = _document_from_blocks(path, blocks, source_kind="docx")
    figure_anchors = [anchor for anchor in anchors if anchor["kind"] == "figure"]
    table_anchors = [anchor for anchor in anchors if anchor["kind"] == "table"]
    doc["figure_anchors"] = figure_anchors
    doc["table_anchors"] = table_anchors
    if not any(block["kind"] == "heading" for block in blocks):
        warnings.append("DOCX_NO_HEADINGS: no Heading1/2/3 style found; one body section was synthesized")
    if media:
        if work_dir and figure_anchors and len(media) == len(figure_anchors):
            assets_dir = os.path.join(work_dir, "assets")
            os.makedirs(assets_dir, exist_ok=True)
            for index, ((name, blob), anchor) in enumerate(zip(media, figure_anchors), start=1):
                extension = os.path.splitext(name)[1].lower()
                if extension == ".jpeg":
                    extension = ".jpg"
                asset_path = os.path.abspath(os.path.join(assets_dir, f"docx_media_{index}{extension}"))
                with open(asset_path, "wb") as handle:
                    handle.write(blob)
                anchor["asset_path"] = asset_path
                anchor["mapped_asset"] = True
                section = doc["sections"][anchor["section_index"]]
                figure = {
                    "path": asset_path,
                    "alt": anchor["caption"],
                    "caption": anchor["caption"],
                    "number": anchor["number"],
                    "line": anchor["line"],
                    "source_page": anchor["source_page"],
                    "extracted_from": "docx_media",
                    "source_media": name,
                }
                section["figures"].append(figure)
                doc["figures"].append(figure)
            # A mapped figure is no longer an unavailable-source anchor.
            doc["figure_anchors"] = [anchor for anchor in figure_anchors
                                     if not anchor.get("mapped_asset")]
            doc["figure_anchors"] = []
        elif not work_dir:
            message = ("DOCX_MEDIA_UNEXTRACTED: media present but no work directory was supplied "
                       f"for {len(media)} image(s); no image was guessed")
            warnings.append(message)
            limits.append(message)
        else:
            message = (f"DOCX_MEDIA_UNMAPPED: {len(media)} image(s) and {len(figure_anchors)} "
                       "figure caption(s) are not one-to-one; no image was guessed")
            warnings.append(message)
            limits.append(message)
    if doc.get("figure_anchors"):
        warning = ("source_has_figures_unavailable: DOCX figure captions recorded as text anchors; "
                   "images are embedded only when media-to-caption mapping is one-to-one")
        warnings.append(warning)
        limits.append(warning)
    metadata = {"method": "docx_xml", "pages": 1, "warnings": warnings, "limits": limits,
                "attempts": [{"method": "docx_xml", "error": None}],
                "page_anchors": [{"label": anchor["label"], "kind": anchor["kind"],
                                  "source_page": anchor["source_page"], "line": anchor["line"]}
                                 for anchor in figure_anchors + table_anchors],
                "media_extracted": len(media) if any(anchor.get("mapped_asset")
                                                     for anchor in figure_anchors) else 0}
    return doc, metadata


# ------------------------------------------------------ document assembly

def _document_from_blocks(path, blocks, source_kind):
    """Build the same document dict shape as pptlib.parse_paper."""
    document = {
        "path": os.path.abspath(path),
        "title": None,
        "subtitle": None,
        "sections": [],
        "figures": [],
        "tables": [],
        "source_lines": max(1, len(blocks)),
        "source_kind": source_kind,
    }
    anchors = []
    current = None
    synthesized = False

    def new_section(heading, level, line, inferred=False):
        return {"heading": heading, "level": level, "paragraphs": [], "bullets": [],
                "figures": [], "tables": [], "line": line, "anchors": [],
                "heading_inferred": bool(inferred)}

    for index, block in enumerate(blocks, start=1):
        kind = block.get("kind")
        text = str(block.get("text") or "").strip()
        if not text:
            continue
        line = index
        page = block.get("page", 1)
        if kind == "title" and document["title"] is None:
            document["title"] = text
            continue
        if kind == "subtitle" and document["subtitle"] is None and not document["sections"]:
            document["subtitle"] = text
            continue
        if kind == "heading":
            current = new_section(text, int(block.get("level") or 1), line, inferred=False)
            document["sections"].append(current)
            synthesized = False
            continue
        if kind == "caption":
            if current is None:
                current = new_section("正文", 1, line, inferred=True)
                document["sections"].append(current)
                synthesized = True
            anchor = {
                "kind": block.get("caption_kind") or "figure",
                "label": text,
                "number": block.get("number"),
                "caption": block.get("caption") or text,
                "text": text,
                "source_page": page,
                "line": line,
                "section_index": len(document["sections"]) - 1,
            }
            current["anchors"].append(anchor)
            anchors.append(anchor)
            continue
        if current is None:
            current = new_section("正文", 1, line, inferred=True)
            document["sections"].append(current)
            synthesized = True
        if kind == "bullet":
            current["bullets"].append({"text": text, "line": line, "source_page": page})
        else:
            current["paragraphs"].append({"text": text, "line": line, "source_page": page})
    if document["title"] is None and document["sections"]:
        document["title"] = document["sections"][0]["heading"]
    if synthesized and document["sections"]:
        document["sections"][0]["heading_inferred"] = True
    return document, anchors


# ------------------------------------------------------------ public API

def load_paper_source(path, work_dir=None):
    """Extract a paper of any supported type and cache metadata in work_dir."""
    absolute = os.path.abspath(path)
    extension = os.path.splitext(absolute)[1].lower()
    if extension not in PDF_EXTENSIONS | DOCX_EXTENSIONS:
        raise ValueError(f"load_paper_source only handles PDF/DOCX: {path}")
    digest = sha256_file(absolute)
    cache_path = os.path.join(work_dir, "paper_source.json") if work_dir else None
    if cache_path and os.path.isfile(cache_path):
        try:
            cached = json.load(open(cache_path, "r", encoding="utf-8"))
            if (cached.get("source_sha256") == digest
                    and cached.get("source_path") == absolute
                    and isinstance(cached.get("document"), dict)):
                document = copy.deepcopy(cached["document"])
                document["source_extraction"] = {
                    key: copy.deepcopy(cached.get(key))
                    for key in ("method", "source_sha256", "pages", "warnings", "limits",
                                "attempts", "page_anchors", "media_extracted",
                                "source_kind", "source_path") if key in cached
                }
                return document
        except Exception:
            pass
    try:
        if extension in PDF_EXTENSIONS:
            document, metadata = _extract_pdf_source(absolute)
        else:
            document, metadata = _extract_docx_source(absolute, work_dir=work_dir)
    except PaperSourceError as exc:
        metadata = dict(exc.metadata or {})
        metadata.setdefault("method", "none")
        metadata.setdefault("pages", 0)
        metadata.setdefault("warnings", [])
        metadata.setdefault("limits", [])
        metadata["source_sha256"] = digest
        metadata["source_path"] = absolute
        metadata["source_kind"] = extension.lstrip(".")
        metadata["error"] = {"code": exc.code, "detail": exc.detail}
        if cache_path:
            _write_json(cache_path, {
                "schema": "ppt-template-fitter/paper-source-v1",
                "source_path": absolute,
                "source_kind": extension.lstrip("."),
                "source_sha256": digest,
                **metadata,
            })
        exc.metadata = metadata
        raise
    metadata = dict(metadata)
    metadata["source_sha256"] = digest
    metadata["source_path"] = absolute
    metadata["source_kind"] = extension.lstrip(".")
    document["source_extraction"] = {key: copy.deepcopy(metadata.get(key))
                                     for key in ("method", "source_sha256", "pages", "warnings",
                                                 "limits", "attempts", "page_anchors",
                                                 "media_extracted", "source_kind",
                                                 "source_path")}
    if cache_path:
        record = {
            "schema": "ppt-template-fitter/paper-source-v1",
            "source_path": absolute,
            "source_kind": extension.lstrip("."),
            "method": metadata.get("method"),
            "source_sha256": digest,
            "pages": metadata.get("pages", 0),
            "warnings": metadata.get("warnings", []),
            "limits": metadata.get("limits", []),
            "attempts": metadata.get("attempts", []),
            "page_anchors": metadata.get("page_anchors", []),
            "media_extracted": metadata.get("media_extracted", 0),
            "document": copy.deepcopy(document),
        }
        _write_json(cache_path, record)
    return document


def source_metadata(path, work_dir=None):
    """Return the metadata record for a paper source (writing cache if needed)."""
    absolute = os.path.abspath(path)
    extension = os.path.splitext(absolute)[1].lower()
    if extension in PDF_EXTENSIONS | DOCX_EXTENSIONS:
        document = load_paper_source(absolute, work_dir=work_dir)
        return document.get("source_extraction") or {}
    digest = sha256_file(absolute)
    metadata = {"method": "text", "source_sha256": digest, "pages": 1,
                "warnings": [], "limits": [], "source_path": absolute,
                "source_kind": extension.lstrip(".") or "text"}
    if work_dir:
        cache_path = os.path.join(work_dir, "paper_source.json")
        if not os.path.isfile(cache_path):
            _write_json(cache_path, {
                "schema": "ppt-template-fitter/paper-source-v1",
                "source_path": absolute,
                "source_kind": metadata["source_kind"],
                "method": "text",
                "source_sha256": digest,
                "pages": 1,
                "warnings": [],
                "limits": [],
                "attempts": [{"method": "text", "error": None}],
                "page_anchors": [],
            })
    return metadata


# ----------------------------------------------------------- case.json

def discover_case_path():
    """Probe the explicit env var and the conventional fixed input paths."""
    candidates = []
    if os.environ.get("PPT_FITTER_CASE"):
        candidates.append(os.environ["PPT_FITTER_CASE"])
    candidates.extend(["/input/input/case.json", "/input/case.json"])
    for candidate in candidates:
        if candidate and os.path.isfile(candidate):
            return os.path.abspath(candidate)
    return None


def _first_value(mapping, names):
    for name in names:
        if name in mapping and mapping[name] not in (None, "", []):
            return mapping[name]
    return None


def _path_from_value(value, base_dir):
    if value is None:
        return None
    if isinstance(value, (list, tuple)):
        for item in value:
            resolved = _path_from_value(item, base_dir)
            if resolved:
                return resolved
        return None
    if isinstance(value, dict):
        for key in ("path", "file", "pptx", "pdf", "md", "docx", "material", "src", "input", "name"):
            if value.get(key) not in (None, "", [], {}):
                resolved = _path_from_value(value.get(key), base_dir)
                if resolved:
                    return resolved
        return None
    if not isinstance(value, (str, os.PathLike)):
        return None
    text = os.path.expanduser(str(value).strip())
    if not text:
        return None
    if not os.path.isabs(text):
        text = os.path.join(base_dir, text)
    return os.path.normpath(os.path.abspath(text))


def _candidate_files(base_dir, extensions, field):
    ignored_dirs = {".git", "__pycache__", "work", "out", "output", "quarantine",
                    "render", "assets", "_tmp", ".tmp", "node_modules"}
    found = []
    for root, dirs, names in os.walk(base_dir):
        dirs[:] = sorted(d for d in dirs if d.lower() not in ignored_dirs)
        for name in sorted(names):
            extension = os.path.splitext(name)[1].lower()
            if extension not in extensions:
                continue
            full = os.path.join(root, name)
            rel = os.path.relpath(full, base_dir).replace("\\", "/").lower()
            parts = rel.split("/")
            if field == "template":
                if any(part in ("starting_deck", "adapt") or "adapt" in part for part in parts):
                    continue
                if any(token in name.lower() for token in ("starting_deck", "adapt")):
                    continue
            found.append(os.path.abspath(full))
    return found


def _select_candidate(candidates, field):
    if not candidates:
        raise CaseResolutionError("MISSING_INPUT", f"no candidate {field} file found in case directory",
                                  field=field, candidates=[])
    if len(candidates) == 1:
        return candidates[0]
    keywords = (("template", "slide", "deck") if field == "template"
                else ("paper", "material", "article", "manuscript", "论文"))
    preferred = [path for path in candidates
                 if any(keyword in os.path.basename(path).lower() for keyword in keywords)]
    if len(preferred) == 1:
        return preferred[0]
    listed = ", ".join(os.path.basename(path) for path in candidates)
    raise CaseResolutionError(
        "AMBIGUOUS_INPUT",
        f"multiple {field} candidates found ({listed}); name a candidate containing "
        f"{'/'.join(keywords)} or pass the path explicitly",
        field=field, candidates=candidates)


def resolve_case(case_path):
    """Read case.json, resolve aliases/relative paths, and auto-discover inputs."""
    absolute = os.path.abspath(case_path)
    try:
        with open(absolute, "r", encoding="utf-8") as handle:
            data = json.load(handle)
    except Exception as exc:
        raise CaseResolutionError("BAD_CASE", f"case JSON is not readable: {case_path}: {exc}")
    if not isinstance(data, dict):
        raise CaseResolutionError("BAD_CASE", "case JSON must be an object")
    base_dir = os.path.dirname(absolute)
    discovered = []
    template_path = _path_from_value(
        _first_value(data, ("template_path", "template_pptx", "template")), base_dir)
    paper_path = _path_from_value(
        _first_value(data, ("paper_path", "paper_pdf", "paper_md", "paper_docx",
                            "paper", "material")), base_dir)
    if not template_path:
        template_path = _select_candidate(
            _candidate_files(base_dir, {".pptx"}, "template"), "template")
        discovered.append("template")
    if not paper_path:
        paper_path = _select_candidate(
            _candidate_files(base_dir, PAPER_EXTENSIONS, "paper"), "paper")
        discovered.append("paper")
    contract_path = None
    contract_inline = None
    contract_value = _first_value(data, ("contract_file", "contract", "output_contract"))
    for key in ("contract_file", "contract", "output_contract"):
        value = data.get(key)
        if value in (None, "", [], {}):
            continue
        if isinstance(value, (list, tuple)):
            contract_inline = value
            break
        if isinstance(value, dict):
            contract_inline = value
            break
        if isinstance(value, str):
            contract_path = _path_from_value(value, base_dir)
            break
    deck = data.get("deck") if isinstance(data.get("deck"), dict) else {}
    slide_value = _first_value(deck, ("max_pages", "target_pages", "slide_count"))
    if slide_value is None:
        slide_value = _first_value(data, ("max_pages", "target_pages", "slide_count"))
    slide_count = None
    if slide_value not in (None, ""):
        try:
            slide_count = int(slide_value)
            if slide_count <= 0:
                slide_count = None
        except (TypeError, ValueError):
            slide_count = None
    out_dir = _path_from_value(_first_value(data, ("out_dir", "output_dir")), base_dir)
    case_id = _first_value(data, ("case_id", "id"))
    return {
        "case_path": absolute,
        "case_dir": base_dir,
        "case_id": str(case_id) if case_id not in (None, "") else None,
        "template": template_path,
        "paper": paper_path,
        "contract_path": contract_path,
        "contract_inline": contract_inline,
        "contract_value": contract_value,
        "slide_count": slide_count,
        "out_dir": out_dir,
        "discovered": discovered,
        "raw": data,
    }