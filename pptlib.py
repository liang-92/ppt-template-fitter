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


def parse_paper(path, cache_dir=None):
    """Parse a paper source into the shared document structure.

    Markdown/plain-text inputs keep the historical parser. PDF and DOCX inputs
    are dispatched to `input_sources`, which extracts text (and, for DOCX,
    unambiguously mapped media) into the same title/sections/paragraphs/bullets
    shape and caches extraction metadata in `cache_dir/paper_source.json`.
    """
    extension = os.path.splitext(str(path))[1].lower()
    if extension in (".pdf", ".docx"):
        import input_sources
        return input_sources.load_paper_source(path, work_dir=cache_dir)
    return parse_paper_text(read_text(path), path)


def parse_paper_text(text, path):
    """Split markdown/plain text into a title, sections, bullets, figures and tables.

    Every returned node keeps the source line numbers so any page in the deck
    can be traced back to the sentence it came from. Pipe tables are parsed as
    structured rows rather than flattened into bullet paragraphs.
    """
    lines = text.splitlines()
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
FONT_CACHE = {}
FONT_LOOKUP_CACHE = {}
WINDOWS_FONT_CACHE = None


def _fc_match(query):
    """Ask fontconfig which file and family resolve a requested family."""
    try:
        import subprocess
        completed = subprocess.run(
            ["fc-match", "-f", "%{family}|%{file}\n", query],
            capture_output=True, timeout=5, text=True, check=False)
        line = (completed.stdout or "").strip().splitlines()[0] if (completed.stdout or "").strip() else ""
        if "|" not in line:
            return None, None, "fc-match returned no family/file"
        family, path = line.split("|", 1)
        return family.strip(), path.strip(), None
    except Exception as exc:
        return None, None, str(exc)


def _strip_windows_font_face(name):
    """Turn a registry display value such as 'Arial Bold (TrueType)' into faces."""
    cleaned = re.sub(
        r"\s*\((?:TrueType|OpenType|Type 1|All res|Vector|Bitmap|Scalable|PostScript)\)\s*$",
        "", str(name or "").strip(), flags=re.I)
    return [part.strip() for part in cleaned.split("&") if part.strip()]


def _windows_font_entries():
    """Read installed font faces from the Windows font registry (cached)."""
    global WINDOWS_FONT_CACHE
    if WINDOWS_FONT_CACHE is not None:
        return WINDOWS_FONT_CACHE
    entries = []
    if os.name != "nt":
        WINDOWS_FONT_CACHE = entries
        return entries
    try:
        import winreg
        windir = os.environ.get("WINDIR") or os.environ.get("SystemRoot") or r"C:\Windows"
        font_dirs = [os.path.join(windir, "Fonts")]
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            font_dirs.append(os.path.join(local_app, "Microsoft", "Windows", "Fonts"))
        keys = [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        ]
        for hive, subkey in keys:
            try:
                with winreg.OpenKey(hive, subkey) as handle:
                    index = 0
                    while True:
                        try:
                            display, value, _ = winreg.EnumValue(handle, index)
                        except OSError:
                            break
                        index += 1
                        if not isinstance(value, str) or not value.strip():
                            continue
                        aliases = _strip_windows_font_face(display)
                        if not aliases or any(alias.startswith("@") for alias in aliases):
                            continue
                        path = value.strip()
                        if not os.path.isabs(path):
                            path = next((os.path.join(folder, path) for folder in font_dirs
                                         if os.path.isfile(os.path.join(folder, path))), path)
                        if not os.path.isfile(path):
                            continue
                        entries.append({"aliases": aliases, "path": path,
                                        "display": str(display)})
            except OSError:
                continue
    except Exception:
        entries = []
    WINDOWS_FONT_CACHE = entries
    return entries


def _windows_font_match(query):
    """Resolve an exact family name against the Windows font registry."""
    target = str(query or "").strip().lower()
    if not target:
        return None, None, "empty font family"
    for entry in _windows_font_entries():
        for alias in entry["aliases"]:
            if alias.strip().lower() == target:
                return alias.strip(), entry["path"], None
    return None, None, f"requested '{query}' not found in Windows font registry"


def font_availability(family):
    """Resolve one requested family; report substitution instead of hiding it."""
    key = str(family or "").strip()
    if key in FONT_LOOKUP_CACHE:
        return dict(FONT_LOOKUP_CACHE[key])
    if not key:
        result = {"requested": "", "resolved_family": None, "font_file": None,
                  "available": False, "exact": False, "substituted": True,
                  "engine": "windows-font-registry" if os.name == "nt" else "fontconfig",
                  "reason": "empty font family"}
        FONT_LOOKUP_CACHE[key] = result
        return dict(result)
    if os.name == "nt":
        resolved, path, error = _windows_font_match(key)
        engine = "windows-font-registry"
    else:
        resolved, path, error = _fc_match(key)
        engine = "fontconfig"
    if error:
        result = {"requested": key, "resolved_family": resolved, "font_file": path,
                  "available": bool(path and os.path.isfile(path)), "exact": False,
                  "substituted": False if engine == "windows-font-registry" else None,
                  "engine": engine,
                  "reason": (error if engine == "windows-font-registry"
                             else f"font lookup unavailable: {error}")}
    elif engine == "windows-font-registry":
        result = {"requested": key, "resolved_family": resolved, "font_file": path,
                  "available": bool(path and os.path.isfile(path)), "exact": True,
                  "substituted": False, "engine": engine, "reason": None}
    else:
        names = [item.strip().lower() for item in (resolved or "").split(",") if item.strip()]
        exact = key.lower() in names
        result = {"requested": key, "resolved_family": resolved, "font_file": path,
                  "available": bool(path and os.path.isfile(path)), "exact": exact,
                  "substituted": not exact, "engine": engine,
                  "reason": None if exact else f"requested '{key}' resolved to '{resolved}'"}
    FONT_LOOKUP_CACHE[key] = result
    return dict(result)


def _cjk_font_info():
    key = "__cjk_fallback__"
    if key not in FONT_LOOKUP_CACHE:
        resolved, path, error = _fc_match("sans-serif:lang=zh-cn")
        if os.name == "nt" or not (path and os.path.isfile(path)):
            for candidate in ("Microsoft YaHei", "DengXian", "SimSun", "SimHei",
                              "Microsoft JhengHei", "Noto Sans CJK SC"):
                win_resolved, win_path, win_error = _windows_font_match(candidate)
                if win_path and os.path.isfile(win_path):
                    resolved, path, error = win_resolved, win_path, None
                    break
        FONT_LOOKUP_CACHE[key] = {"requested": key, "resolved_family": resolved,
                                  "font_file": path, "available": bool(path and os.path.isfile(path)),
                                  "reason": error}
    return dict(FONT_LOOKUP_CACHE[key])


def _load_font(path, size):
    from PIL import ImageFont
    key = (path, size)
    if key not in FONT_CACHE:
        FONT_CACHE[key] = ImageFont.truetype(path, size)
    return FONT_CACHE[key]


def font_measurement_metadata(family):
    """Describe whether metric measurement uses the requested face or a fallback."""
    info = font_availability(family)
    if not family:
        return {"font_family": None, "engine": "em_estimate", "confidence": "model_only",
                "font_missing": True, "font_substituted": False,
                "reason": "no font family supplied; em width model only"}
    if info.get("available") and info.get("exact"):
        return {"font_family": family, "resolved_family": info["resolved_family"],
                "font_file": info["font_file"], "engine": "freetype_advance",
                "confidence": "measured", "font_missing": False,
                "font_substituted": False, "reason": None}
    if info.get("available"):
        return {"font_family": family, "resolved_family": info["resolved_family"],
                "font_file": info["font_file"], "engine": "freetype_advance_fallback_font",
                "confidence": "partial_font_substitution", "font_missing": True,
                "font_substituted": True,
                "reason": info.get("reason") or "requested font not installed"}
    return {"font_family": family, "resolved_family": info.get("resolved_family"),
            "font_file": info.get("font_file"), "engine": "em_estimate",
            "confidence": "model_only", "font_missing": True,
            "font_substituted": bool(info.get("substituted")),
            "reason": info.get("reason") or "font file unavailable"}


def text_width_em(text, family=None):
    """Width in em: real FreeType advance when a font resolves, else documented model.

    The model fallback (CJK 1.0, latin 0.52, digits 0.55) is retained only when
    no font resolver/file is available; callers receive a measurement block
    stating which engine was used. CJK glyphs use the requested face when it can
    render them, otherwise the system zh-cn fallback.
    """
    if family:
        info = font_availability(family)
        primary_path = info.get("font_file") if info.get("available") else None
        if primary_path:
            try:
                primary = _load_font(primary_path, 1000)
                cjk_info = _cjk_font_info()
                primary_names = (info.get("resolved_family") or "").lower()
                primary_is_cjk = any(token in primary_names or token in primary_path.lower()
                                     for token in ("cjk", "noto sans sc", "wqy", "wenquanyi",
                                                   "source han", "simsun", "simhei", "yahei",
                                                   "dengxian", "jhenghei"))
                cjk_fallback = (_load_font(cjk_info["font_file"], 1000)
                                if cjk_info.get("available") and cjk_info.get("font_file") else primary)
                width = 0.0
                segment = ""
                segment_cjk = None
                for char in text:
                    is_cjk = bool(CJK_PATTERN.match(char))
                    if segment and is_cjk != segment_cjk:
                        font = cjk_fallback if segment_cjk else primary
                        width += float(font.getlength(segment)) / 1000.0
                        segment = ""
                    segment_cjk = is_cjk
                    segment += char
                if segment:
                    font = cjk_fallback if segment_cjk else primary
                    width += float(font.getlength(segment)) / 1000.0
                return width
            except Exception:
                pass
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


def _font_paths_for_text(family, text=None):
    """Return (primary_path, line_path) honoring the CJK fallback renderer face."""
    info = font_availability(family)
    path = info.get("font_file") if info.get("available") else None
    if not path:
        return None, None
    cjk_info = _cjk_font_info()
    primary_names = (info.get("resolved_family") or "").lower()
    primary_is_cjk = any(token in primary_names or token in path.lower()
                         for token in ("cjk", "noto sans sc", "wqy", "wenquanyi", "source han",
                                       "simsun", "simhei", "yahei", "dengxian", "jhenghei"))
    has_cjk = bool(text and CJK_PATTERN.search(text))
    line_path = path
    if has_cjk and not primary_is_cjk and cjk_info.get("available") and cjk_info.get("font_file"):
        line_path = cjk_info["font_file"]
    elif text is None and not primary_is_cjk and cjk_info.get("available") and cjk_info.get("font_file"):
        line_path = cjk_info["font_file"]
    return path, line_path


def ink_height_em(family=None, text=None):
    """Ink bbox height of one rendered line as a multiple of font size."""
    if not family:
        return 1.22
    try:
        primary_path, line_path = _font_paths_for_text(family, text)
        if not line_path:
            return 1.22
        font = _load_font(line_path, 1000)
        bbox = font.getbbox("国Ag")
        ratio = max(0.8, float(bbox[3] - bbox[1]) / 1000.0)
        return round(max(1.05, min(1.25, ratio * 1.10)), 3)
    except Exception:
        return 1.22


def line_factor_em(family=None, text=None):
    """Baseline advance multiple of font size from actual ascent+descent metrics."""
    if not family:
        return 1.22
    try:
        primary_path, line_path = _font_paths_for_text(family, text)
        if not line_path:
            return 1.22
        font = _load_font(line_path, 1000)
        ascent, descent = font.getmetrics()
        metrics_ratio = (float(ascent) + float(descent)) / 1000.0
        # LibreOffice/PowerPoint use slightly less than raw hhea line gap;
        # 0.97 keeps the estimate close to observed baselines while staying conservative
        # for multi-line blocks. Single-line ink fits use ink_height_em instead.
        return round(max(1.22, min(1.48, metrics_ratio * 0.97)), 3)
    except Exception:
        return 1.22


LINE_FACTOR = 1.22  # legacy default; real callers use line_factor_em(family)


def wrap_lines(text, width_in, size_pt, family=None):
    """How many rendered lines a paragraph needs inside a given box width."""
    usable_pt = max(width_in * 72.0 - 14.4, 12.0)  # 0.2 in of internal padding
    line_em = usable_pt / max(size_pt, 1.0)
    total = 0
    for chunk in text.split("\n"):
        em = text_width_em(chunk, family=family)
        total += max(1, int(em / line_em) + (1 if em % line_em else 0))
    return total


def block_height_in(paragraphs, width_in, size_pt, family=None, bullet_gap=0.35):
    joined = "".join(str(item) for item in paragraphs)
    lines = sum(wrap_lines(text, width_in, size_pt, family=family) for text in paragraphs)
    if lines <= 1:
        return (size_pt * ink_height_em(family, joined)) / 72.0
    advance = line_factor_em(family, joined)
    ink = ink_height_em(family, joined)
    # First-to-last ink height: baseline advances between lines plus one ink box,
    # plus explicit paragraph gaps.
    return (((lines - 1) * size_pt * advance + size_pt * ink)
            + max(0, len(paragraphs) - 1) * bullet_gap * size_pt) / 72.0


def fit_size(paragraphs, width_in, height_in, ladder, minimum=10, family=None):
    """Largest rung of the ladder whose rendered block fits the box."""
    measurement = font_measurement_metadata(family)
    for size in ladder:
        if size < minimum:
            break
        if block_height_in(paragraphs, width_in, size, family=family) <= height_in:
            return {"size_pt": size, "fits": True,
                    "estimated_height_in": round(block_height_in(paragraphs, width_in, size, family=family), 3),
                    "measurement": measurement}
    smallest = min(ladder[-1], minimum)
    return {"size_pt": smallest, "fits": False,
            "estimated_height_in": round(block_height_in(paragraphs, width_in, smallest, family=family), 3),
            "measurement": measurement}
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


def picture_crop_info(shape):
    """Describe an OOXML a:srcRect crop on a picture or filled placeholder.

    DrawingML stores each side crop in 1/1000 of a percent (100000 == 100%).
    python-pptx's placeholder.insert_picture() adds a crop to fill the
    placeholder box; if the picture is later resized to contain-fit without
    removing that crop, the visible image is cut and stretched (visual defect).
    """
    rect = shape.element.find(
        ".//{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect")
    raw = {"l": 0, "t": 0, "r": 0, "b": 0}
    if rect is not None:
        for key in raw:
            try:
                raw[key] = int(rect.get(key, "0") or 0)
            except (TypeError, ValueError):
                raw[key] = 0
    fraction = {key: round(value / 100000.0, 6) for key, value in raw.items()}
    visible_w = max(0.0, min(1.0, 1.0 - fraction["l"] - fraction["r"]))
    visible_h = max(0.0, min(1.0, 1.0 - fraction["t"] - fraction["b"]))
    return {
        "applied": any(value != 0 for value in raw.values()),
        "raw_1000th_percent": raw,
        "fraction": fraction,
        "visible_width_fraction": round(visible_w, 6),
        "visible_height_fraction": round(visible_h, 6),
    }


def clear_picture_crop(picture):
    """Remove a placeholder-insert auto-crop so contain-fit shows the full image."""
    info = picture_crop_info(picture)
    rect = picture.element.find(
        ".//{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect")
    if rect is not None:
        parent = rect.getparent()
        if parent is not None:
            parent.remove(rect)
    info["cleared"] = bool(rect is not None)
    return info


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
