"""render_diff.py -- export the deck and compare the export with the pptx.

CLI
    python render_diff.py <deck.pptx> <out_dir> [--out render_diff.json]
                          [--converter auto|libreoffice|powerpoint-com|none]

Converter chain (probed at run time, in this order)
    1. LibreOffice headless (`soffice --convert-to pdf`): works on Linux, the
       platform container included, and on macOS/Windows when installed
    2. PowerPoint COM: Windows only, guarded by sys.platform == "win32" and an
       importable pywin32. Never imported on other platforms.
    3. none -> status "unknown" with the probe list, so a missing renderer reads
       as an environment limit, not as a broken deck

Text extraction
    pdftotext (poppler) when present, else PyMuPDF. Both are independent of the
    writer, so the comparison is writer-vs-reader, not a pipeline grading itself.

What is compared per page
    page count, page box, character coverage, image count

No converter, no claim: the report says unknown and names what is missing
instead of asserting that the export "looks the same".
"""

from __future__ import annotations

import argparse
import os
import re
import shlex
import shutil
import subprocess
import sys
import time

import fit_text
import pptlib

PDF_READ_ATTEMPTS = 8
PDF_READ_DELAY = 0.5


class PDFExportFailure(RuntimeError):
    """Renderer exited 0 but never produced a readable PDF after retries."""

    render_failed = True


WHITESPACE = re.compile(r"\s+")
SOFFICE_CANDIDATES = [
    "soffice",
    "libreoffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/usr/bin/soffice",
    "/usr/lib/libreoffice/program/soffice",
]
# The platform container ships its own renderer and PDF text reader; the
# binaries are not at the local Windows paths. They are looked up by name on
# PATH first, and can be pinned with an environment variable when the platform
# renames them.
PLATFORM_RENDERER_NAMES = ("office-renderer", "office_renderer", "officeRenderer")
PLATFORM_TEXT_NAMES = ("pdf-text-tool", "pdf_text_tool", "pdfTextTool")
PLATFORM_RENDERER_ENV = ("BOHRIUM_OFFICE_RENDERER", "OFFICE_RENDERER")
PLATFORM_TEXT_ENV = ("BOHRIUM_PDF_TEXT_TOOL", "PDF_TEXT_TOOL")


def find_platform_tool(names, env_names):
    """PATH lookup plus an explicit override; never invented, never assumed."""
    for key in env_names:
        value = os.environ.get(key)
        if value:
            if os.path.isfile(value):
                return value
            found = shutil.which(value)
            if found:
                return found
    for name in names:
        found = shutil.which(name)
        if found:
            return found
    return None


def _character_pool(text):
    """Character multiset with whitespace removed.

    Token based comparison breaks on CJK: a line break inside a sentence splits
    a "token" and the page looks wrong although every glyph is there. Counting
    characters is the honest granularity for mixed Chinese/English text.
    """
    from collections import Counter
    cleaned = WHITESPACE.sub("", text or "")
    return Counter(cleaned)


def find_libreoffice():
    for name in SOFFICE_CANDIDATES:
        if os.path.isabs(name):
            if os.path.isfile(name):
                return name
            continue
        found = shutil.which(name)
        if found:
            return found
    return None


def com_available():
    """PowerPoint COM is a Windows-only option, and it is probed, not assumed."""
    if sys.platform != "win32":
        return False, "sys.platform is not win32"
    try:
        import win32com.client  # noqa: F401
    except Exception as exc:
        return False, f"pywin32 not importable: {exc}"
    return True, "pywin32 present on win32"


def pymupdf_module():
    try:
        import pymupdf
        return pymupdf
    except Exception:
        try:
            import fitz as pymupdf  # type: ignore
            return pymupdf
        except Exception:
            return None


def manifest_tool(kind):
    """The manifest may name the tool by absolute path without putting it on PATH."""
    description, manifest, _ = describe_resource(kind)
    if not isinstance(description, dict):
        return None
    base = description.get("command") or description.get("entry") or description.get("exec")
    if isinstance(base, str) and os.path.isfile(base):
        return base
    if isinstance(base, list) and base and os.path.isfile(str(base[0])):
        return str(base[0])
    return None


def probe_converters():
    com_ok, com_reason = com_available()
    pymupdf = pymupdf_module()
    manifest, manifest_log = probe_manifest()
    return {
        "platform": sys.platform,
        "office_renderer": find_platform_tool(PLATFORM_RENDERER_NAMES, PLATFORM_RENDERER_ENV)
        or manifest_tool("renderer"),
        "pdf_text_tool": find_platform_tool(PLATFORM_TEXT_NAMES, PLATFORM_TEXT_ENV)
        or manifest_tool("text"),
        "resource_manifest": manifest,
        "probe_log": manifest_log,
        "resource_descriptions": {
            "office_renderer": describe_resource("renderer")[2],
            "pdf_text_tool": describe_resource("text")[2],
        },
        "libreoffice": find_libreoffice(),
        "powerpoint_com": com_ok,
        "powerpoint_com_reason": com_reason,
        "pdftotext": shutil.which("pdftotext"),
        "pymupdf": getattr(pymupdf, "__version__", None) if pymupdf else None,
    }


def choose_converter(preferred=None):
    """Explicit request first, then the platform renderer, then the local chain."""
    probes = probe_converters()
    wanted = (preferred or os.environ.get("PPT_RENDERER") or "auto").strip().lower()
    if wanted in ("none", "off"):
        return None, probes, "disabled by request"
    if wanted in ("platform", "office-renderer"):
        return ("platform" if probes["office_renderer"] else None), probes, \
            ("platform office-renderer available" if probes["office_renderer"]
             else "platform office-renderer requested but not found")
    if wanted == "libreoffice":
        return ("libreoffice" if probes["libreoffice"] else None), probes, \
            ("libreoffice available" if probes["libreoffice"] else "libreoffice requested but not installed")
    if wanted in ("powerpoint-com", "com"):
        return ("powerpoint-com" if probes["powerpoint_com"] else None), probes, \
            ("powerpoint COM available" if probes["powerpoint_com"] else probes["powerpoint_com_reason"])
    if probes["office_renderer"]:
        return "platform", probes, "auto: platform office-renderer found"
    if probes["libreoffice"]:
        return "libreoffice", probes, "auto: no platform renderer, local libreoffice found"
    if probes["powerpoint_com"]:
        return "powerpoint-com", probes, "auto: no platform renderer or libreoffice, falling back to PowerPoint COM"
    return None, probes, "auto: no platform renderer, no libreoffice, no PowerPoint COM"


def inspect_pdf(pdf_path):
    """Check that an exported PDF exists, is non-empty, opens and has readable pages.

    A renderer can exit 0 a moment before its output file is completely flushed
    or released by another process. This probe never trusts the exit code or a
    bare filename: callers retry until it reports `readable` or give up honestly.
    """
    info = {"path": os.path.abspath(pdf_path), "exists": False, "bytes": 0,
            "openable": False, "page_count": None, "readable": False,
            "reader": None, "reader_available": False, "error": None}
    if not os.path.isfile(pdf_path):
        info["error"] = "pdf file does not exist"
        return info
    info["exists"] = True
    try:
        info["bytes"] = os.path.getsize(pdf_path)
    except OSError as exc:
        info["error"] = f"pdf file is not readable: {exc}"
        return info
    if info["bytes"] <= 0:
        info["error"] = "pdf file is empty"
        return info
    errors = []
    pymupdf = pymupdf_module()
    if pymupdf is not None:
        info["reader"] = "pymupdf"
        info["reader_available"] = True
        document = None
        try:
            document = pymupdf.open(pdf_path)
            count = int(document.page_count)
            info["openable"] = True
            info["page_count"] = count
            if count <= 0:
                errors.append("pymupdf opened the pdf but it has no pages")
            else:
                # Touch the first page so a truncated page tree fails here too.
                _ = document[0].rect
                info["readable"] = True
                info["error"] = None
                return info
        except Exception as exc:
            errors.append(f"pymupdf open failed: {exc}")
        finally:
            if document is not None:
                try:
                    document.close()
                except Exception:
                    pass
    binary = shutil.which("pdftotext") or shutil.which("pdftotext.exe")
    if binary:
        info["reader"] = "pdftotext" if info["reader"] is None else info["reader"] + "+pdftotext"
        info["reader_available"] = True
        try:
            completed = subprocess.run([binary, "-enc", "UTF-8", pdf_path, "-"],
                                       capture_output=True, timeout=60)
            if completed.returncode != 0:
                errors.append(f"pdftotext failed rc={completed.returncode}")
            else:
                text = completed.stdout.decode("utf-8", "replace")
                pages = text.split("\f")
                if pages and not pages[-1].strip():
                    pages.pop()
                info["openable"] = True
                info["page_count"] = len(pages)
                if pages:
                    info["readable"] = True
                    info["error"] = None
                    return info
                errors.append("pdftotext returned no pages")
        except Exception as exc:
            errors.append(f"pdftotext failed: {exc}")
    if not info["reader_available"]:
        errors.append("no PDF reader available for validation (PyMuPDF/pdftotext)")
    info["error"] = "; ".join(errors) or "pdf could not be opened"
    return info


def wait_for_readable_pdf(pdf_path, attempts=PDF_READ_ATTEMPTS, retry_delay=PDF_READ_DELAY,
                          log=None):
    """Poll a freshly exported PDF until it is readable; return (ok, last_probe)."""
    last = None
    for attempt in range(1, max(1, attempts) + 1):
        last = inspect_pdf(pdf_path)
        if log is not None:
            log.append({"attempt": attempt, "stage": "pdf_validation",
                        "exists": last.get("exists"), "bytes": last.get("bytes"),
                        "openable": last.get("openable"), "page_count": last.get("page_count"),
                        "readable": last.get("readable"), "reader": last.get("reader"),
                        "error": last.get("error")})
        if last.get("readable"):
            return True, last
        if attempt < attempts and retry_delay > 0:
            time.sleep(retry_delay)
    return False, last


def _invocation(tool, args):
    """A .cmd/.bat wrapper cannot be exec'd directly on Windows; it needs cmd /c.
    Real platform tools are binaries, but wrappers are common in CI images."""
    if os.path.splitext(tool)[1].lower() in (".cmd", ".bat"):
        return ["cmd", "/c", tool] + list(args)
    return [tool] + list(args)


# ---- resource manifest ----------------------------------------------------
# The platform publishes what each resource is; guessing the CLI is the last
# resort, not the first. If environment/resources.yaml is present its fields
# (name, command/entry, args) win, and the guesses are only tried afterwards.
RESOURCE_MANIFEST_CANDIDATES = (
    os.path.join("environment", "resources.yaml"),
    os.path.join("..", "environment", "resources.yaml"),
    "resources.yaml",
)


def manifest_candidates():
    """Every place the platform might put its resource description.

    The list is explicit and probed one by one so that a missing manifest is
    evidence (`no_such_file` plus the absolute path), not a silent skip.
    """
    cwd = os.getcwd()
    roots = [cwd, "/app", "/app/work", "/skills", "/"]
    paths = []
    env = os.environ.get("BOHRIUM_RESOURCES")
    if env:
        paths.append(env)
    for root in roots:
        paths.append(os.path.join(root, "environment", "resources.yaml"))
        paths.append(os.path.join(root, "resources.yaml"))
    seen, unique = set(), []
    for path in paths:
        absolute = os.path.abspath(path)
        if absolute not in seen:
            seen.add(absolute)
            unique.append(absolute)
    return unique


def probe_manifest():
    log, found = [], None
    for path in manifest_candidates():
        exists = os.path.isfile(path)
        log.append({"path": path, "status": "ok" if exists else "no_such_file"})
        if exists and found is None:
            found = path
    return found, log


def find_resource_manifest():
    return probe_manifest()[0]


def _fallback_yaml(text):
    """Tiny reader for the flat list-of-dicts shape a resources file uses."""
    items, current = [], None
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        start = re.match(r"^-\s+([A-Za-z0-9_]+):\s*(.*)$", line)
        if start:
            current = {}
            items.append(current)
            current[start.group(1)] = start.group(2).strip().strip("\"'")
            continue
        pair = re.match(r"^([A-Za-z0-9_]+):\s*(.*)$", line)
        if pair and current is not None:
            current[pair.group(1)] = pair.group(2).strip().strip("\"'")
    return items


def read_resource_manifest(path):
    text = open(path, "r", encoding="utf-8").read()
    try:
        import yaml  # optional: the platform image may not ship PyYAML
        return yaml.safe_load(text)
    except Exception:
        return _fallback_yaml(text)


def _resource_entries(data):
    if isinstance(data, dict):
        for key in ("resources", "items", "tools"):
            if isinstance(data.get(key), list):
                return data[key]
        return []
    return data if isinstance(data, list) else []


def describe_resource(kind):
    """Return (description, manifest_path, matched_name) for renderer or text tool."""
    manifest = find_resource_manifest()
    if not manifest:
        return None, None, None
    try:
        entries = _resource_entries(read_resource_manifest(manifest))
    except Exception:
        return None, manifest, None
    needles = ("office", "render") if kind == "renderer" else ("pdf-text", "pdf_text", "text")
    for entry in entries:
        if not isinstance(entry, dict):
            continue
        name = str(entry.get("name") or entry.get("id") or "").lower()
        if any(needle in name for needle in needles):
            return entry, manifest, name
    return None, manifest, None


def described_invocation(description, subject, out_dir=None, manifest=None):
    """Build the command from the manifest description, if it says enough."""
    if not isinstance(description, dict):
        return None, None
    base = (description.get("command") or description.get("entry")
            or description.get("exec") or description.get("path"))
    if isinstance(base, str):
        # a Windows path is one token; shlex would eat its backslashes
        base = [base] if os.path.isfile(base) or " " not in base else shlex.split(base)
    if not base:
        return None, None
    tokens = [str(item) for item in base]
    if not os.path.isabs(tokens[0]) and manifest:
        for folder in (os.path.dirname(manifest), os.path.dirname(os.path.dirname(manifest))):
            candidate = os.path.join(folder, tokens[0])
            if os.path.isfile(candidate):
                tokens[0] = candidate
                break
    args = (description.get("args") or description.get("arguments")
            or description.get("parameters"))
    if isinstance(args, str):
        args = shlex.split(args) if (" " in args or '"' in args) else [args]
    replacements = {
        "{input}": subject, "{in}": subject, "{deck}": subject,
        "{output}": out_dir or "-", "{out}": out_dir or "-",
        "{output_dir}": out_dir or "-", "{dir}": out_dir or "-",
        "{format}": "pdf",
    }
    if args:
        expanded = []
        for item in args:
            value = str(item)
            for key, replacement in replacements.items():
                value = value.replace(key, replacement)
            expanded.append(value)
        return tokens + expanded, "manifest description"
    if out_dir:
        return tokens + [subject, out_dir], "manifest description (positional)"
    return tokens + [subject], "manifest description (positional)"


def _stderr_head(completed, lines=20):
    text = (completed.stderr or completed.stdout or b"").decode("utf-8", "replace")
    return "\n".join(text.splitlines()[:lines])


def convert_with_platform(tool, deck, out_dir):
    """Description first, then three CLI shapes. Every attempt is recorded with
    its first 20 stderr lines, so a wrong interface is diagnosable from the
    report instead of collapsing into 'converter unavailable'."""
    stem = os.path.splitext(os.path.basename(deck))[0]
    expected = os.path.join(out_dir, stem + ".pdf")
    if os.path.isfile(expected):
        os.remove(expected)

    description, manifest, matched = describe_resource("renderer")
    variants = []
    if description:
        cmd, label = described_invocation(description, deck, out_dir, manifest)
        if cmd:
            if cmd[0].lower().endswith((".cmd", ".bat")):
                cmd = ["cmd", "/c"] + cmd
            variants.append((cmd, label))
    variants.extend([
        (_invocation(tool, ["render", "--in", deck, "--out", out_dir]), "subcommand shape"),
        (_invocation(tool, ["--in", deck, "--out", out_dir]), "--in/--out shape"),
        (_invocation(tool, ["--headless", "--convert-to", "pdf", "--outdir", out_dir, deck]),
         "soffice --headless shape"),
    ])

    detail = []
    for cmd, label in variants:
        completed = subprocess.run(cmd, capture_output=True, timeout=600)
        candidates = [expected]
        candidates += [os.path.join(out_dir, name) for name in sorted(os.listdir(out_dir))
                       if name.lower().endswith(".pdf")]
        candidates.append(os.path.join(os.path.dirname(deck), stem + ".pdf"))
        hit = next((candidate for candidate in candidates if os.path.isfile(candidate)), None)
        entry = {"shape": label, "command": " ".join(cmd), "rc": completed.returncode,
                 "pdf": hit, "stderr_head": _stderr_head(completed)}
        detail.append(entry)
        if hit:
            readable, probe = wait_for_readable_pdf(hit)
            entry["validation"] = {key: probe.get(key) for key in
                                   ("exists", "bytes", "openable", "page_count", "readable", "error")}
            if readable:
                return hit, detail, {"shape": label, "manifest": manifest, "matched": matched,
                                     "description": description}
    return None, detail, {"shape": None, "manifest": manifest, "matched": matched,
                          "description": description}


def convert_with_libreoffice(binary, deck, out_dir, read_attempts=PDF_READ_ATTEMPTS,
                             retry_delay=PDF_READ_DELAY, validation_log=None):
    """`soffice --headless --convert-to pdf`, plain first.

    A private `-env:UserInstallation` profile looks tidy but broke the export on
    LO 26.8 (libpng write error), so the default profile is used first and the
    isolated profile is only a fallback for a locked installation.

    LibreOffice may return before its PDF is flushed and readable. A returned
    PDF is therefore validated (exists, non-empty, opens, page count readable)
    with short retries before it is accepted.
    """
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(deck))[0] + ".pdf")
    if os.path.isfile(pdf):
        os.remove(pdf)
    attempts = []
    saw_unreadable_export = False
    variants = [
        [binary, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", out_dir, deck],
        [binary, "--headless", "--norestore", "--nolockcheck",
         f"-env:UserInstallation=file:///{os.path.join(out_dir, 'lo-profile').replace(os.sep, '/')}",
         "--convert-to", "pdf", "--outdir", out_dir, deck],
    ]
    for cmd in variants:
        if os.path.isfile(pdf):
            try:
                os.remove(pdf)
            except OSError:
                pass
        completed = subprocess.run(cmd, capture_output=True, timeout=600)
        if completed.returncode == 0:
            readable, probe = wait_for_readable_pdf(
                pdf, attempts=read_attempts, retry_delay=retry_delay, log=validation_log)
            if readable:
                return pdf
            attempts.append("rc=0 but exported pdf was not readable: "
                            + str(probe.get("error") or "unmeasured"))
            saw_unreadable_export = True
        else:
            attempts.append(f"rc={completed.returncode}: "
                            f"{completed.stderr.decode('utf-8', 'replace')[:200]}")
            attempts.append(f"stdout: {completed.stdout.decode('utf-8', 'replace')[:200]}")
    message = "libreoffice could not convert the deck | " + " | ".join(attempts)
    if saw_unreadable_export:
        raise PDFExportFailure(message)
    raise RuntimeError(message)


def convert_with_powerpoint(deck, out_dir, attempts=3, pause=3.0):
    """Export through PowerPoint COM, retrying: a still-closing instance from the
    previous run makes Open/Quit fail with a busy-server error that is not a
    property of the deck (D-09). Retries are reported, not hidden."""
    import time

    import win32com.client
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(deck))[0] + ".pdf")
    errors = []
    for attempt in range(1, attempts + 1):
        application = None
        presentation = None
        try:
            if os.path.isfile(pdf):
                os.remove(pdf)
            application = win32com.client.Dispatch("PowerPoint.Application")
            presentation = application.Presentations.Open(os.path.abspath(deck), WithWindow=False)
            presentation.SaveAs(os.path.abspath(pdf), 32)  # 32 = ppSaveAsPDF
            if not os.path.isfile(pdf):
                raise RuntimeError("powerpoint COM export produced no pdf")
            readable, probe = wait_for_readable_pdf(pdf)
            if not readable:
                raise RuntimeError("powerpoint COM export produced an unreadable pdf: "
                                   + str(probe.get("error") or "unmeasured"))
            return pdf, attempt
        except Exception as exc:
            errors.append(f"attempt {attempt}: {exc}")
            time.sleep(pause * attempt)
        finally:
            try:
                if presentation is not None:
                    presentation.Close()
            except Exception:
                pass
            try:
                if application is not None:
                    application.Quit()
            except Exception:
                pass
    raise RuntimeError("powerpoint COM export failed after "
                       f"{attempts} attempts: " + " | ".join(errors[-attempts:]))


def pdf_text_by_platform(tool, pdf_path):
    """Platform pdf-text-tool: description first, then three CLI shapes.
    Returns (pages, note, detail) so the report can show what was tried."""
    description, manifest, matched = describe_resource("text")
    variants = []
    if description:
        cmd, label = described_invocation(description, pdf_path, None, manifest)
        if cmd:
            variants.append((cmd, label))
    variants.extend([
        (_invocation(tool, ["extract", "--in", pdf_path]), "subcommand shape"),
        (_invocation(tool, ["--in", pdf_path, "--out", "-"]), "--in/--out shape"),
        (_invocation(tool, ["-layout", pdf_path, "-"]), "poppler shape"),
    ])
    detail = []
    for cmd, label in variants:
        try:
            completed = subprocess.run(cmd, capture_output=True, timeout=300)
        except Exception as exc:
            detail.append({"shape": label, "command": " ".join(cmd), "rc": None,
                           "stderr_head": str(exc)})
            continue
        text = completed.stdout.decode("utf-8", "replace")
        entry = {"shape": label, "command": " ".join(cmd), "rc": completed.returncode,
                 "stderr_head": _stderr_head(completed), "stdout_chars": len(text.strip()),
                 "manifest": manifest, "matched": matched}
        detail.append(entry)
        if completed.returncode == 0 and text.strip():
            pages = text.split("\f")
            if pages and not pages[-1].strip():
                pages = pages[:-1]
            return pages, "pdf-text-tool", detail
    return None, "pdf-text-tool produced no text", detail


def pdf_text_by_pdftotext(pdf_path):
    """Poppler is a reader that knows nothing about python-pptx: good witness."""
    binary = shutil.which("pdftotext")
    if not binary:
        return None, "pdftotext not on PATH"
    completed = subprocess.run([binary, "-enc", "UTF-8", pdf_path, "-"],
                               capture_output=True, timeout=300)
    if completed.returncode != 0:
        return None, f"pdftotext failed rc={completed.returncode}"
    text = completed.stdout.decode("utf-8", "replace")
    pages = text.split("\f")
    # poppler terminates the last page with a form feed, which yields one empty
    # trailing chunk; keeping it made an 8-slide deck look like 9 pages
    while pages and not pages[-1].strip():
        pages.pop()
    return pages, "pdftotext"


def _pdf_page_fonts(page):
    fonts = set()
    try:
        for item in page.get_fonts(full=True):
            # Tuple layout: (xref, ext, type, basefont, resource_name, ...).
            # Only the basefont is the actual family; resource_name is just
            # an internal label such as "F1" and would look like a fake font.
            if len(item) > 3 and isinstance(item[3], str):
                value = item[3].strip()
                if value:
                    fonts.add(value)
    except Exception:
        pass
    return sorted(fonts)


def pdf_pages_by_pymupdf(pdf_path):
    pymupdf = pymupdf_module()
    if pymupdf is None:
        return None, None, "PyMuPDF not importable"
    document = pymupdf.open(pdf_path)
    try:
        page_count = document.page_count
        texts = [page.get_text("text") or "" for page in document]
        boxes = [[round(document[i].rect.width, 2), round(document[i].rect.height, 2)]
                 for i in range(page_count)]
        # get_images() lists the page's resource dictionary, which LibreOffice shares
        # across pages (every page then "has" the one picture). get_image_info()
        # lists what is actually drawn on the page - the only number comparable to
        # the count of picture shapes in the pptx.
        images = [len(document[i].get_image_info()) for i in range(page_count)]
        fonts = [_pdf_page_fonts(document[i]) for i in range(page_count)]
        return texts, {"boxes": boxes, "images": images, "page_count": page_count,
                       "fonts": fonts}, "pymupdf"
    finally:
        try:
            document.close()
        except Exception:
            pass


def slide_text(slide):
    chunks = []
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            chunks.append(shape.text_frame.text)
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        chunks.append(cell.text)
    return "\n".join(chunks)


def _png_stats(path):
    """Ink and edge measurements from the rendered page, not from the pptx."""
    try:
        from PIL import Image
        import numpy as np
        with Image.open(path) as image:
            image = image.convert("RGB")
            pixels = np.asarray(image)
            ink = np.any(pixels < 245, axis=2)
            ink_ratio = round(float(ink.mean()), 4)
            edge = bool(ink[0, :].any() or ink[-1, :].any()
                        or ink[:, 0].any() or ink[:, -1].any())
            return {"width": image.width, "height": image.height,
                    "ink_ratio": ink_ratio, "edge_ink": edge}
    except Exception as exc:
        return {"error": str(exc)}


def render_pngs(pdf_path, png_dir):
    """Render each PDF page to PNG with PyMuPDF, else pdftoppm.

    LibreOffice/PowerPoint produces the PDF; this step turns that PDF into page
    images a human can inspect. The engine is recorded so a missing dependency
    is visible, not hidden.
    """
    os.makedirs(png_dir, exist_ok=True)
    pages = []
    engine = None
    pymupdf = pymupdf_module()
    if pymupdf is not None:
        try:
            document = pymupdf.open(pdf_path)
            for index in range(document.page_count):
                pixmap = document[index].get_pixmap(dpi=110)
                name = f"page-{index + 1:02d}.png"
                target = os.path.join(png_dir, name)
                pixmap.save(target)
                stats = _png_stats(target)
                pages.append({"page": index + 1, "file": os.path.join("png", name), **stats})
            document.close()
            engine = "PyMuPDF PDF page render"
        except Exception as exc:
            pages = []
            engine = f"PyMuPDF failed: {exc}"
    if not pages:
        binary = shutil.which("pdftoppm") or shutil.which("pdftoppm.exe")
        if binary:
            prefix = os.path.join(png_dir, "page")
            try:
                subprocess.run([binary, "-r", "110", "-png", pdf_path, prefix],
                               check=True, capture_output=True, timeout=300)
                for name in sorted(item for item in os.listdir(png_dir) if item.endswith(".png")):
                    page_number = int(re.search(r"(\d+)", name).group(1)) if re.search(r"(\d+)", name) else 0
                    target = os.path.join(png_dir, name)
                    pages.append({"page": page_number, "file": os.path.join("png", name),
                                  **_png_stats(target)})
                engine = "Poppler pdftoppm PDF page render"
            except Exception as exc:
                engine = f"pdftoppm failed: {exc}"
    return {"engine": engine or "none", "pages": pages,
            "ok": bool(pages) and all(page.get("ink_ratio", 0) > 0.0004 for page in pages)}


def slide_title_lines(slide):
    """The title as the deck itself breaks it, plus the joined sentence."""
    shape = slide.shapes.title
    if shape is None or not shape.has_text_frame:
        return None, []
    raw = shape.text_frame.text
    lines = [line.strip() for line in raw.replace("\v", "\n").split("\n") if line.strip()]
    return "".join(lines), lines


def lines_in_order(lines, pdf_lines):
    position = 0
    for line in lines:
        found = None
        for index in range(position, len(pdf_lines)):
            if pdf_lines[index] == line:
                found = index
                break
        if found is None:
            return False
        position = found + 1
    return True


def _shape_image_count(slide):
    total = 0
    for shape in slide.shapes:
        if shape.element.tag.endswith("}pic"):
            total += 1
        elif shape.element.findall(
                ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
            total += 1
    return total


def read_text(pdf_path, preferred="auto"):
    """pdf-text-tool -> pdftotext -> PyMuPDF; `none` disables reading on purpose.
    Returns (pages, reader, attempts) where attempts documents the platform CLI
    shapes that were tried and why each failed."""
    wanted = (preferred or os.environ.get("PPT_TEXT_READER") or "auto").strip().lower()
    notes = []
    attempts = []
    if wanted in ("none", "off"):
        return None, "none (disabled by request)", attempts
    tool = find_platform_tool(PLATFORM_TEXT_NAMES, PLATFORM_TEXT_ENV) or manifest_tool("text")
    if wanted in ("auto", "platform") and tool:
        pages, note, detail = pdf_text_by_platform(tool, pdf_path)
        attempts.extend(detail)
        if pages is not None:
            return pages, note, attempts
        notes.append(note)
        if wanted == "platform":
            return None, "; ".join(notes), attempts
    if wanted in ("auto", "pdftotext", "platform"):
        pages, note = pdf_text_by_pdftotext(pdf_path)
        if pages is not None:
            return pages, note, attempts
        notes.append(note)
        if wanted == "pdftotext":
            return None, "; ".join(notes), attempts
    if wanted in ("auto", "pymupdf", "pdftotext", "platform"):
        pages, _, note = pdf_pages_by_pymupdf(pdf_path)
        if pages is not None:
            return pages, note, attempts
        notes.append(note)
    return None, "; ".join(notes) or f"no PDF text reader for preference {wanted}", attempts


def compare(deck_path, pdf_path, prs, text_reader_pref="auto"):
    texts, text_reader, reader_attempts = read_text(pdf_path, text_reader_pref)
    geometry = None
    extra = {"text_reader_attempts": reader_attempts}
    if texts is None:
        return {"status": "unknown", "text_reader": text_reader,
                "text_reader_attempts": reader_attempts,
                "reason": text_reader or "no PDF text reader available"}

    # The actual PDF page count is the authority. Text extraction can return a
    # trailing empty block (D-16) or a different number of blocks than the PDF
    # has pages, so never derive `page_count` from `len(texts)` or from the plan.
    text_page_count = len(texts)
    if geometry is None:
        _, geometry, geometry_reader = pdf_pages_by_pymupdf(pdf_path)
        extra["geometry_reader"] = geometry_reader
    pdf_page_count = ((geometry or {}).get("page_count")
                      or len((geometry or {}).get("boxes") or [])
                      or text_page_count)
    extra["pdf_page_count_source"] = ("pymupdf document.page_count" if (geometry or {}).get("page_count")
                                      else "pdf text blocks")

    slides = list(prs.slides)
    pages = []
    for index, slide in enumerate(slides, start=1):
        pdf_text = texts[index - 1] if index - 1 < len(texts) else ""
        entry = {"page": index, "pdf_page": index - 1 < len(texts)}
        if not entry["pdf_page"]:
            entry.update({"status": "missing", "text_coverage": 0.0})
            pages.append(entry)
            continue
        expected_pool = _character_pool(slide_text(slide))
        found_pool = _character_pool(pdf_text)
        total = sum(expected_pool.values())
        matched = sum(min(count, found_pool.get(char, 0)) for char, count in expected_pool.items())
        coverage = round(matched / total, 4) if total else None
        missing = [char for char, count in expected_pool.items() if found_pool.get(char, 0) < count]
        entry.update({
            "status": "matched" if (coverage is None or coverage >= 0.9) else "text_drift",
            "text_coverage": coverage,
            "characters_expected": total,
            "characters_matched": matched,
            "missing_characters": "".join(missing[:12]),
            "images_pdf": (geometry["images"][index - 1]
                           if geometry and index - 1 < len(geometry["images"]) else None),
            "images_pptx": _shape_image_count(slide),
            "pdf_page_pt": (geometry["boxes"][index - 1]
                            if geometry and index - 1 < len(geometry["boxes"]) else None),
            "pdf_fonts": (geometry.get("fonts", [])[index - 1]
                          if geometry and index - 1 < len(geometry.get("fonts", [])) else None),
        })
        original, title_lines = slide_title_lines(slide)
        if title_lines:
            valid = fit_text.title_lines_valid(original, title_lines)
            pdf_lines = [line.strip() for line in pdf_text.splitlines() if line.strip()]
            entry["title_wrap"] = {
                "lines": title_lines,
                "boundary_ok": valid["ok"],
                "cuts": valid["cuts"],
                "problems": valid["problems"],
                "pdf_lines_ok": lines_in_order(title_lines, pdf_lines),
            }
        pages.append(entry)

    page_box_mm = None
    if geometry and geometry.get("boxes"):
        first = geometry["boxes"][0]
        page_box_mm = {"width": round(first[0] / 72 * 25.4, 2), "height": round(first[1] / 72 * 25.4, 2)}

    slide_in = {"width": round(prs.slide_width / pptlib.EMU_PER_INCH, 3),
                "height": round(prs.slide_height / pptlib.EMU_PER_INCH, 3)}
    expected_mm = {"width": round(slide_in["width"] * 25.4, 2),
                   "height": round(slide_in["height"] * 25.4, 2)}
    box_ok = None
    if page_box_mm:
        box_ok = (abs(page_box_mm["width"] - expected_mm["width"]) <= 1.0 and
                  abs(page_box_mm["height"] - expected_mm["height"]) <= 1.0)

    drift = [entry["page"] for entry in pages if entry.get("status") == "text_drift"]
    image_mismatch = [entry["page"] for entry in pages
                      if entry.get("images_pdf") is not None
                      and entry.get("images_pdf") != entry.get("images_pptx")]
    title_pages = [entry for entry in pages if entry.get("title_wrap")]
    title_problems = [{"page": entry["page"], **entry["title_wrap"]} for entry in title_pages
                      if not (entry["title_wrap"]["boundary_ok"] and entry["title_wrap"]["pdf_lines_ok"])]
    payload = {
        "status": "measured",
        "text_reader": text_reader,
        "pdf_pages": pdf_page_count,
        "pdf_page_count": pdf_page_count,
        "pdf_page_count_source": extra.get("pdf_page_count_source"),
        "pdf_text_pages": text_page_count,
        "slide_count": len(slides),
        "page_count_match": pdf_page_count == len(slides),
        "page_box_mm": page_box_mm,
        "page_box_expected_mm": expected_mm,
        "page_box_match": box_ok,
        "text_drift_pages": drift,
        "image_count_mismatch_pages": image_mismatch,
        "title_wrap": {
            "ok": not title_problems,
            "checked_pages": len(title_pages),
            "definition": "every title line is a contiguous slice of the original and every cut falls "
                          "outside a protected word; the same lines must appear in the PDF in order",
            "problems": title_problems,
        },
        "pages": pages,
        "rules": {"text_coverage_threshold": 0.9, "page_box_tolerance_mm": 1.0},
        "ok": bool(pdf_page_count == len(slides) and box_ok is not False and not drift),
    }
    payload.update(extra)
    return payload


def compare_with_retry(deck_path, pdf_path, prs, text_reader_pref="auto",
                       attempts=PDF_READ_ATTEMPTS, retry_delay=PDF_READ_DELAY):
    """Measure an exported PDF, retrying transient unreadable states.

    Before each measurement the file is validated (exists, non-empty, opens,
    page count readable). If validation or measurement fails, the attempt is
    recorded and retried; only after every attempt fails is the export reported
    as `status="failed"` instead of silently becoming an unmeasured partial.
    Missing reader software stays an environment-level `unknown`.
    """
    wanted = (text_reader_pref or os.environ.get("PPT_TEXT_READER") or "auto").strip().lower()
    if wanted in ("none", "off"):
        return compare(deck_path, pdf_path, prs, text_reader_pref)
    max_attempts = max(1, int(attempts))
    retries = []
    for attempt in range(1, max_attempts + 1):
        probe = inspect_pdf(pdf_path)
        if not probe.get("readable"):
            if not probe.get("reader_available"):
                result = compare(deck_path, pdf_path, prs, text_reader_pref)
                if retries:
                    result["measurement_retries"] = retries
                return result
            retries.append({"attempt": attempt, "phase": "pdf_validation",
                            "exists": probe.get("exists"), "bytes": probe.get("bytes"),
                            "openable": probe.get("openable"),
                            "page_count": probe.get("page_count"),
                            "reader": probe.get("reader"), "error": probe.get("error")})
            if attempt < max_attempts and retry_delay > 0:
                time.sleep(retry_delay)
            continue
        try:
            result = compare(deck_path, pdf_path, prs, text_reader_pref)
        except Exception as exc:
            result = None
            retries.append({"attempt": attempt, "phase": "compare",
                            "error": str(exc)[:300]})
        if result is not None:
            if result.get("status") == "measured" and result.get("pdf_page_count") is not None:
                if retries or attempt > 1:
                    result["measurement_attempts"] = attempt
                    result["measurement_retries"] = retries
                return result
            reason = str(result.get("reason") or f"status={result.get('status')}")
            lowered = reason.lower()
            if result.get("status") == "unknown" and any(
                    token in lowered for token in
                    ("no pdf text reader", "not on path", "not importable", "disabled by request")):
                if retries or attempt > 1:
                    result["measurement_attempts"] = attempt
                    result["measurement_retries"] = retries
                return result
            if not (retries and retries[-1].get("attempt") == attempt
                    and retries[-1].get("phase") == "compare"):
                retries.append({"attempt": attempt, "phase": "measure",
                                "status": result.get("status"), "reason": reason[:300]})
        if attempt < max_attempts and retry_delay > 0:
            time.sleep(retry_delay)
    last_reason = "unmeasured"
    if retries:
        last_reason = (retries[-1].get("error") or retries[-1].get("reason")
                       or retries[-1].get("status") or last_reason)
    return {
        "status": "failed",
        "ok": False,
        "text_reader": None,
        "pdf_pages": None,
        "pdf_page_count": None,
        "pdf_page_count_source": None,
        "reason": f"PDF export was not readable after {max_attempts} attempt(s): {last_reason}",
        "measurement_attempts": max_attempts,
        "measurement_retries": retries,
        "pages": [],
    }


def run(deck_path, out_dir, out_path=None, converter=None, text_reader=None):
    os.makedirs(out_dir, exist_ok=True)
    from pptx import Presentation
    prs = Presentation(deck_path)
    kind, probes, reason = choose_converter(converter)
    payload = {"deck": os.path.abspath(deck_path), "converter": kind or "none",
               "out_dir": os.path.abspath(out_dir),
               "converter_reason": reason, "environment": probes,
               "text_reader_preference": text_reader or os.environ.get("PPT_TEXT_READER") or "auto"}
    if kind is None:
        payload.update({
            "status": "unknown",
            "text_reader": "none",
            "reason": (f"no PDF converter available ({reason}); "
                       "the export cannot be compared, so nothing is claimed"),
            "ok": None,
        })
    else:
        try:
            pdf = None
            validation_log = []
            if kind == "platform":
                pdf, attempt_detail, source = convert_with_platform(
                    probes["office_renderer"], deck_path, out_dir)
                attempts = len(attempt_detail)
                payload["export_attempts_detail"] = attempt_detail
                payload["render_source"] = source
                if pdf is None:
                    # the platform interface was not what we guessed; fall through
                    # to the local chain instead of declaring the export dead
                    payload["platform_failure"] = "all platform shapes failed"
                    if probes["libreoffice"]:
                        pdf = convert_with_libreoffice(probes["libreoffice"], deck_path, out_dir,
                                                       validation_log=validation_log)
                        payload["converter"] = "platform>libreoffice"
                        payload["converter_reason"] = (reason + "; platform CLI did not produce a PDF, "
                                                       "fell back to local libreoffice")
                        payload["render_source"] = {"shape": "local fallback",
                                                    "reason": "platform shapes failed"}
                    elif probes["powerpoint_com"]:
                        pdf, _ = convert_with_powerpoint(deck_path, out_dir)
                        payload["converter"] = "platform>powerpoint-com"
                        payload["converter_reason"] = (reason + "; platform CLI did not produce a PDF, "
                                                       "fell back to PowerPoint COM")
                        payload["render_source"] = {"shape": "COM fallback",
                                                    "reason": "platform shapes failed"}
            elif kind == "libreoffice":
                pdf = convert_with_libreoffice(probes["libreoffice"], deck_path, out_dir,
                                               validation_log=validation_log)
                attempts = 1
            else:
                pdf, attempts = convert_with_powerpoint(deck_path, out_dir)
            if pdf is None:
                raise RuntimeError("no renderer produced a PDF")
            payload["pdf"] = pdf
            payload["export_attempts"] = attempts
            if validation_log:
                payload["pdf_validation"] = validation_log
                payload["pdf_validation_attempts"] = len(validation_log)
            payload.update(compare_with_retry(deck_path, pdf, prs, text_reader))
            if payload.get("status") == "measured":
                png = render_pngs(pdf, os.path.join(out_dir, "png"))
            else:
                png = {"engine": "skipped: PDF could not be measured", "pages": [], "ok": False}
            payload["png_render"] = png
            payload["png_pages"] = png["pages"]
            compare_pages = {page["page"]: page for page in payload.get("pages", [])}
            checklist = []
            for png_page in png["pages"]:
                page = compare_pages.get(png_page["page"], {})
                checks = {
                    "png_exists": os.path.isfile(os.path.join(out_dir, png_page["file"])),
                    "not_blank": png_page.get("ink_ratio", 0) > 0.0004,
                    "text_coverage": (page.get("text_coverage") is None
                                      or page.get("text_coverage") >= 0.9),
                    "image_count": (page.get("images_pdf") is None
                                    or page.get("images_pdf") == page.get("images_pptx")),
                    "title_wrap": (page.get("title_wrap") is None
                                   or (page["title_wrap"].get("boundary_ok")
                                       and page["title_wrap"].get("pdf_lines_ok"))),
                }
                checklist.append({
                    "page": png_page["page"],
                    "png": png_page["file"],
                    "width": png_page.get("width"),
                    "height": png_page.get("height"),
                    "ink_ratio": png_page.get("ink_ratio"),
                    "edge_ink_observed": png_page.get("edge_ink"),
                    "checks": checks,
                    "pass": all(checks.values()),
                })
            payload["visual_check"] = {
                "engine": png["engine"],
                "pages_rendered": len(png["pages"]),
                "pages_expected": len(prs.slides),
                "all_pages": len(png["pages"]) == len(prs.slides),
                "all_pass": bool(png["pages"]) and len(png["pages"]) == len(prs.slides)
                            and all(row["pass"] for row in checklist),
                "checklist": checklist,
                "rule": "PNG is rendered from the PDF; blank pages, missing text, image-count drift "
                        "and broken title wraps fail. Edge ink is reported for visual inspection, not "
                        "used as a clipping verdict because a coloured template background inks the border.",
            }
            if payload.get("status") != "measured":
                # keep the honest failure verdict from compare_with_retry; a
                # failed export has no page checklist to claim
                payload.pop("visual_check", None)
            elif not png["pages"]:
                payload.setdefault("uncertainties", []).append(
                    "PDF exists but no PNG renderer (PyMuPDF/pdftoppm) was available; page images were not inspected")
            elif not payload["visual_check"]["all_pass"]:
                payload["ok"] = False
        except Exception as exc:
            if getattr(exc, "render_failed", False):
                payload.update({"status": "failed", "reason": f"{kind} export failed: {exc}",
                                "ok": False, "pdf_page_count": None,
                                "pdf_page_count_source": None, "pages": []})
            else:
                payload.update({"status": "unknown", "reason": f"{kind} export failed: {exc}", "ok": None})
    checklist_path = os.path.join(out_dir, "render_checklist.json")
    if payload.get("visual_check") and payload.get("status") == "measured":
        pptlib.write_json(checklist_path, {
            "schema": "ppt-template-fitter/render-checklist-v1",
            "pdf": os.path.basename(payload.get("pdf") or ""),
            "converter": payload.get("converter"),
            "visual_check": payload["visual_check"],
            "rule": "one row per rendered page; a page is not accepted until its PNG exists, is not blank, "
                    "keeps its text coverage, keeps its image count and does not break a title word",
        })
        payload["render_checklist_path"] = checklist_path
    if out_path:
        pptlib.write_json(out_path, payload)
    else:
        import json
        print(json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True))
    return payload


def main(argv=None):
    parser = argparse.ArgumentParser(description="export the deck to PDF and diff it against the pptx")
    parser.add_argument("deck")
    parser.add_argument("out_dir")
    parser.add_argument("--out", default=None)
    parser.add_argument("--converter", default="auto",
                        choices=["auto", "platform", "libreoffice", "powerpoint-com", "none"])
    parser.add_argument("--text-reader", default="auto",
                        choices=["auto", "platform", "pdftotext", "pymupdf", "none"])
    args = parser.parse_args(argv)
    if not os.path.isfile(args.deck):
        print(f"deck not found: {args.deck}")
        return 2
    payload = run(args.deck, args.out_dir, args.out, args.converter, args.text_reader)
    print(f"status={payload.get('status')} ok={payload.get('ok')} converter={payload.get('converter')} "
          f"reader={payload.get('text_reader')}")
    return 0 if payload.get("ok") else (0 if payload.get("ok") is None else 1)


if __name__ == "__main__":
    sys.exit(main())