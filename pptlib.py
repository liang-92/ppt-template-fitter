"""pptlib.py -- shared helpers for ppt-template-fitter.

Everything here is measurable or parseable: no magic numbers about "how much
text fits" without a documented model behind it.
"""

from __future__ import annotations

import hashlib
import json
import os
import re

from pptx.util import Emu, Inches, Pt

EMU_PER_INCH = 914400

# ---------------------------------------------------------------- json & misc


def plain_text(value):
    """Drop in-paragraph line breaks before comparing text.

    A title written as 'line1\vline2' still reads as the same sentence in the
    deck and in the PDF, so comparisons strip the break marker instead of
    treating it as content (defect D-27).
    """
    return (value or "").replace("\v", "").replace("\u000b", "")


def read_json(path):
    with open(path, "r", encoding="utf-8") as handle:
        return json.load(handle)


def write_json(path, payload):
    parent = os.path.dirname(os.path.abspath(path))
    if parent and not os.path.isdir(parent):
        os.makedirs(parent, exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2, sort_keys=True)
        handle.write("\n")
    return path


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def inches(emu_value):
    if emu_value is None:
        return None
    return round(float(emu_value) / EMU_PER_INCH, 3)


def read_text(path):
    with open(path, "r", encoding="utf-8") as handle:
        return handle.read()


# ------------------------------------------------------------- theme reading

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def _xml_root(blob):
    from lxml import etree
    return etree.fromstring(blob)


def theme_fonts(prs):
    """Read major/minor typefaces for latin/ea/cs from theme1.xml.

    `major` and `minor` keep their old meaning (the latin face) so existing
    callers do not break. `major_families` / `minor_families` carry all three
    script slots; an empty ea/cs slot is reported as empty and filled from latin
    only at run level, never by editing the theme part.
    """
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    result = {"major": None, "minor": None,
              "major_families": {"latin": None, "ea": None, "cs": None},
              "minor_families": {"latin": None, "ea": None, "cs": None},
              "source": "theme1.xml a:fontScheme"}
    try:
        master = prs.slide_masters[0]
        theme_part = master.part.part_related_by(RT.THEME)
        root = _xml_root(theme_part.blob)
        for key, tag in (("major", "majorFont"), ("minor", "minorFont")):
            node = root.find(f".//a:fontScheme/a:{tag}", NS)
            families = {}
            for slot in ("latin", "ea", "cs"):
                element = node.find(f"a:{slot}", NS) if node is not None else None
                families[slot] = element.get("typeface") if element is not None else None
            result[f"{key}_families"] = families
            result[key] = families["latin"]
    except Exception as exc:  # pragma: no cover - exotic packages
        result["error"] = str(exc)
        result["source"] = "unavailable"
    return result


def theme_colors(prs):
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    result = {"scheme": {}, "source": "theme1.xml a:clrScheme"}
    try:
        master = prs.slide_masters[0]
        theme_part = master.part.part_related_by(RT.THEME)
        root = _xml_root(theme_part.blob)
        scheme = root.find(".//a:clrScheme", NS)
        if scheme is None:
            return result
        for child in scheme:
            name = child.tag.split("}")[-1]
            value = None
            for grandchild in child:
                value = grandchild.get("val") or grandchild.get("lastClr")
                break
            result["scheme"][name] = value
    except Exception as exc:  # pragma: no cover
        result["error"] = str(exc)
        result["source"] = "unavailable"
    return result


# ------------------------------------------------------------- paper parsing

FIGURE_PATTERN = re.compile(r"!\[(?P<alt>[^\]]*)\]\((?P<path>[^)]+)\)")
CAPTION_PATTERN = re.compile(
    r"^\s*(?:\*\*)?\s*(?:图|Figure|Fig\.?)\s*(?P<num>\d+)\s*[\.:：]?\s*(?P<text>.*?)\s*(?:\*\*)?\s*$")
TABLE_CAPTION_PATTERN = re.compile(
    r"^\s*(?:\*\*)?\s*(?:表|Table)\s*(?P<num>\d+)?\s*[\.:：]?\s*(?P<text>.*?)\s*(?:\*\*)?\s*$")
HEADING_PATTERN = re.compile(r"^(?P<hashes>#{1,4})\s+(?P<title>.+)$")
BULLET_PATTERN = re.compile(r"^\s*(?:[-*+]|\d+[.、)])\s+(.*)$")


def _table_row(line):
    text = line.strip()
    if text.startswith("|"):
        text = text[1:]
    if text.endswith("|"):
        text = text[:-1]
    return [cell.strip().replace("\\|", "|") for cell in text.split("|")]


def _table_separator(line):
    if "|" not in line:
        return False
    cells = _table_row(line)
    return bool(cells) and all(re.match(r"^:?-{3,}:?$", cell) for cell in cells)


def parse_paper(path):
    """Split a markdown paper into a title, sections, bullets, figures and tables.

    Every returned node keeps the source line numbers so any page in the deck
    can be traced back to the sentence it came from. Pipe tables are parsed as
    structured rows rather than flattened into bullet paragraphs.
    """
    lines = read_text(path).splitlines()
    document = {"path": os.path.abspath(path), "title": None, "subtitle": None,
                "sections": [], "figures": [], "tables": [], "source_lines": len(lines)}

    current = {"heading": None, "level": 0, "paragraphs": [], "bullets": [],
               "figures": [], "tables": [], "line": 0}
    pending_caption = None

    def flush():
        if (current["heading"] or current["paragraphs"] or current["bullets"]
                or current["figures"] or current["tables"]):
            document["sections"].append({
                "heading": current["heading"] or "untitled",
                "level": current["level"],
                "paragraphs": list(current["paragraphs"]),
                "bullets": list(current["bullets"]),
                "figures": list(current["figures"]),
                "tables": list(current["tables"]),
                "line": current["line"],
            })

    index = 0
    while index < len(lines):
        number = index + 1
        raw = lines[index]
        line = raw.rstrip()
        heading = HEADING_PATTERN.match(line)
        if heading:
            flush()
            level = len(heading.group("hashes"))
            text = heading.group("title").strip()
            if level == 1 and document["title"] is None:
                document["title"] = text
                current = {"heading": None, "level": 0, "paragraphs": [], "bullets": [],
                           "figures": [], "tables": [], "line": number}
                index += 1
                continue
            current = {"heading": text, "level": level, "paragraphs": [], "bullets": [],
                       "figures": [], "tables": [], "line": number}
            index += 1
            continue

        if not line.strip():
            index += 1
            continue

        if (line.strip().startswith("|") and index + 1 < len(lines)
                and _table_separator(lines[index + 1])):
            header = _table_row(line)
            rows = []
            table_end = index + 2
            while table_end < len(lines) and lines[table_end].strip().startswith("|"):
                rows.append(_table_row(lines[table_end]))
                table_end += 1
            width = len(header)
            rows = [(row + [""] * width)[:width] for row in rows]
            entry = {"header": header, "rows": rows, "line": number,
                     "caption": None, "caption_line": None,
                     "source_lines": [number, table_end]}
            if table_end < len(lines) and lines[table_end].strip():
                caption = TABLE_CAPTION_PATTERN.match(lines[table_end])
                if caption and caption.group("text").strip():
                    entry["caption"] = re.sub(r"\*{1,2}", "", caption.group("text")).strip()
                    entry["caption_number"] = caption.group("num")
                    entry["caption_line"] = table_end + 1
                    table_end += 1
            current["tables"].append(entry)
            document["tables"].append(entry)
            index = table_end
            continue

        figure = FIGURE_PATTERN.search(line)
        if figure:
            entry = {"path": figure.group("path"), "alt": figure.group("alt"),
                     "caption": None, "line": number}
            current["figures"].append(entry)
            document["figures"].append(entry)
            pending_caption = entry
            index += 1
            continue

        caption = CAPTION_PATTERN.match(line)
        if caption:
            target = pending_caption
            if target is None and document["figures"]:
                target = document["figures"][-1]
            if target is not None:
                target["caption"] = re.sub(r"\*{1,2}", "", caption.group("text")).strip()
                target["number"] = caption.group("num")
                target["caption_line"] = number
            pending_caption = None
            index += 1
            continue

        bullet = BULLET_PATTERN.match(line)
        if bullet:
            current["bullets"].append({"text": bullet.group(1).strip(), "line": number})
            index += 1
            continue

        if document["title"] and document["subtitle"] is None and not current["heading"]:
            document["subtitle"] = line.strip()
            index += 1
            continue

        current["paragraphs"].append({"text": line.strip(), "line": number})
        index += 1

    flush()
    return document


def empty_paper_reason(document):
    """Return (check, detail) when a parsed paper has no usable content.

    A title-only markdown file must not silently become an "untitled" cover.
    Headings without any body text are also rejected rather than filled with
    invented placeholder text. Returns (None, None) for a usable paper.
    """
    sections = document.get("sections") or []
    if not document.get("title") and not sections:
        return ("EMPTY_PAPER", "paper has no title, section or body text")
    if not sections:
        return ("EMPTY_PAPER", "paper has no section or body text; refusing to invent an untitled cover")
    has_body = any(section.get("paragraphs") or section.get("bullets")
                   or section.get("figures") or section.get("tables")
                   for section in sections)
    if not has_body:
        return ("NO_SECTION", "paper headings contain no body paragraphs, bullets, figures or tables")
    explicit_headings = [section for section in sections
                         if section.get("heading") and section.get("heading") != "untitled"]
    if not explicit_headings:
        return ("NO_SECTION", "paper has body text but no explicit markdown section heading")
    return (None, None)


# --------------------------------------------------------- text size model

CJK_PATTERN = re.compile(r"[\u3000-\u9fff\uff00-\uffef]")


def text_width_em(text):
    """Rough width of a string in em units: CJK 1.0, latin 0.52, digits 0.55."""
    width = 0.0
    for char in text:
        if CJK_PATTERN.match(char):
            width += 1.0
        elif char.isupper():
            width += 0.62
        elif char.isdigit():
            width += 0.55
        elif char in " .,:;'|":
            width += 0.28
        else:
            width += 0.52
    return width


def wrap_lines(text, width_in, size_pt):
    """How many rendered lines a paragraph needs inside a given box width."""
    usable_pt = max(width_in * 72.0 - 14.4, 12.0)  # 0.2 in of internal padding
    line_em = usable_pt / max(size_pt, 1.0)
    total = 0
    for chunk in text.split("\n"):
        em = text_width_em(chunk)
        total += max(1, int(em / line_em) + (1 if em % line_em else 0))
    return total


LINE_FACTOR = 1.22  # single spacing plus a little, matches PowerPoint defaults


def block_height_in(paragraphs, width_in, size_pt, bullet_gap=0.35):
    lines = sum(wrap_lines(text, width_in, size_pt) for text in paragraphs)
    return (lines * size_pt * LINE_FACTOR + max(0, len(paragraphs) - 1) * bullet_gap * size_pt) / 72.0


def fit_size(paragraphs, width_in, height_in, ladder, minimum=10):
    """Largest rung of the ladder whose rendered block fits the box."""
    for size in ladder:
        if size < minimum:
            break
        if block_height_in(paragraphs, width_in, size) <= height_in:
            return {"size_pt": size, "fits": True,
                    "estimated_height_in": round(block_height_in(paragraphs, width_in, size), 3)}
    smallest = min(ladder[-1], minimum)
    return {"size_pt": smallest, "fits": False,
            "estimated_height_in": round(block_height_in(paragraphs, width_in, smallest), 3)}
FIXED_STAMP = "2020-01-01T00:00:00Z"


def normalise_package(path, stamp=FIXED_STAMP):
    """Rewrite the .pptx zip with fixed member timestamps and fixed core dates.

    python-pptx stamps the zip with the packing time, so two identical decks
    differ byte for byte. Re-packing with a constant date_time and pinning the
    document properties makes the file reproducible: same input, same sha256.
    """
    import zipfile
    from datetime import datetime, timezone

    prs_stamp = datetime(2020, 1, 1, tzinfo=timezone.utc)
    try:
        from pptx import Presentation
        prs = Presentation(path)
        props = prs.core_properties
        props.created = prs_stamp
        props.modified = prs_stamp
        props.last_modified_by = "ppt-template-fitter"
        props.revision = 1
        prs.save(path)
    except Exception:
        # a package that cannot be opened is left as it is: byte identity is a
        # nice property, not a reason to break a deliverable
        return path

    with zipfile.ZipFile(path, "r") as source:
        members = [(info, source.read(info.filename)) for info in source.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
        for info, blob in members:
            fresh = zipfile.ZipInfo(info.filename, date_time=(1980, 1, 1, 0, 0, 0))
            fresh.compress_type = zipfile.ZIP_DEFLATED
            fresh.external_attr = info.external_attr
            target.writestr(fresh, blob)
    return path


def ensure_picture_placeholder(slide):
    """Return the slide's picture placeholder, cloning it from the layout if absent.

    python-pptx only clones title/body-ish placeholders when a slide is created,
    so a layout's PICTURE placeholder never reaches the slide and
    `placeholder.insert_picture()` has nothing to fill (defect D-22). The layout
    element is deep-copied into the slide's shape tree, keeping its idx so the
    inheritance still points at the layout.
    """
    import copy
    from pptx import Presentation  # noqa: F401  (kept for symmetry with callers)

    for shape in slide.placeholders:
        if "PICTURE" in str(shape.placeholder_format.type):
            return shape
    layout = slide.slide_layout
    for placeholder in layout.placeholders:
        if "PICTURE" not in str(placeholder.placeholder_format.type):
            continue
        element = copy.deepcopy(placeholder._element)
        slide.shapes._spTree.append(element)
        index = placeholder.placeholder_format.idx
        return next(item for item in slide.placeholders
                    if item.placeholder_format.idx == index)
    return None


def deck_fingerprint(path):
    """What the deck *says and where it puts it*, ignoring zip/XML timestamps.

    Byte equality is unreliable for pptx (the package is a zip and writers may
    stamp metadata), so idempotency is judged on layout name, shape geometry and
    text for every slide.
    """
    from pptx import Presentation
    prs = Presentation(path)
    parts = [f"size:{prs.slide_width}x{prs.slide_height}"]
    for slide in prs.slides:
        parts.append(f"layout:{slide.slide_layout.name}")
        for shape in slide.shapes:
            text = shape.text_frame.text.replace("\n", "\\n") if shape.has_text_frame else ""
            parts.append(f"{shape.shape_id}|{shape.left}|{shape.top}|{shape.width}|{shape.height}|{text}")
    return hashlib.sha256("\n".join(parts).encode("utf-8")).hexdigest()
