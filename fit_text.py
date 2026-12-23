"""fit_text.py -- decide the font size for a text block, and say why.

CLI
    python fit_text.py --width 6.0 --height 3.8 --text "第一行" "第二行"
    python fit_text.py --width 3.2 --height 2.0 --text "..." --ladder 24,20,18,16,14 --minimum 12

Model (documented, not magic): a paragraph is wrapped by em width where CJK
counts 1.0 em, latin 0.52 em, digits 0.55 em; line height is 1.22 x size; a
bullet gap of 0.35 x size is added between paragraphs. A block "fits" when the
estimated height is within the placeholder box minus internal padding. This is
an estimate - the authoritative check is batch_check.py on the produced deck and
render_diff.py on the exported PDF - but it is a *stated* estimate, so a wrong
call is traceable to this file.
"""

from __future__ import annotations

import argparse
import json
import re
import sys

import pptlib

DEFAULT_LADDER = [24, 22, 20, 18, 16, 14, 12]
TITLE_LADDER = [36, 32, 30, 28, 26, 24, 22]
MINIMUM_BODY = 12
MINIMUM_TITLE = 20

# Words a title break must not cut through. The list is deliberately small and
# domain-flavoured: it covers the words this package's papers actually use, and
# latin/number runs are protected separately by a regex. A break that is not in
# the list is still allowed, but only at a position the layout check does not penalise.
TITLE_WORD_GUARD = [
    "微流控", "芯片", "细菌", "趋化", "行为", "定量", "表征", "分析", "检测",
    "方法", "结果", "讨论", "结论", "背景", "研究", "实验", "数据", "模型",
    "特征", "结构", "性能", "系统", "设计", "材料", "器件", "信号", "图像",
    "算法", "体系", "机制", "影响", "应用", "进展", "综述", "报告",
]
LATIN_RUN = re.compile(r"[A-Za-z0-9]+(?:[.．×xX][0-9]+)?")


def protected_spans(text):
    """Character ranges a line break must not fall inside."""
    spans = []
    for word in TITLE_WORD_GUARD:
        start = 0
        while True:
            index = text.find(word, start)
            if index < 0:
                break
            spans.append((index, index + len(word)))
            start = index + 1
    for match in LATIN_RUN.finditer(text):
        spans.append((match.start(), match.end()))
    return sorted(set(spans))


def cut_allowed(text, cut, spans):
    return not any(start < cut < end for start, end in spans)


def wrap_title(text, width_in, size_pt, family=None):
    """Greedy wrap that never cuts inside a protected word.

    Width comes from real FreeType advance for the resolved font family; the
    legacy em model is only used when no font can be resolved. The usable width
    keeps a 5 % safety margin so a just-fitting line is not re-broken by the
    renderer.
    """
    usable = max((width_in * 72.0 - 14.4) * 0.95, 12.0)
    spans = protected_spans(text)
    lines, current, consumed = [], "", 0
    for char in text:
        candidate = current + char
        if not current or pptlib.text_width_em(candidate, family=family) * size_pt <= usable:
            current = candidate
            continue
        cut = len(current)
        while cut > 1 and not cut_allowed(text, consumed + cut, spans):
            cut -= 1
        if cut <= 1:
            cut = len(current)
        lines.append(current[:cut])
        consumed += cut
        current = current[cut:] + char
    if current:
        lines.append(current)
    return lines


def title_layout(text, width_in, height_in, ladder=None, family=None):
    """Largest title size that keeps the title on one line, else a legal wrap."""
    ladder = ladder or TITLE_LADDER
    usable_height = max(height_in * 72.0 - 7.2, 12.0)
    factor = pptlib.line_factor_em(family, text=text)
    ink_factor = pptlib.ink_height_em(family, text=text)
    single = None
    for size in ladder:
        lines = wrap_title(text, width_in, size, family=family)
        if len(lines) == 1:
            single = {"size_pt": size, "lines": lines, "total_lines": 1}
            break
    if single is None:
        for size in ladder:
            lines = wrap_title(text, width_in, size, family=family)
            if len(lines) <= max(2, int(usable_height // (size * factor))):
                single = {"size_pt": size, "lines": lines, "total_lines": len(lines)}
                break
    if single is None:
        size = ladder[-1]
        lines = wrap_title(text, width_in, size, family=family)
        single = {"size_pt": size, "lines": lines, "total_lines": len(lines)}
    spans = protected_spans(text)
    cuts, offset = [], 0
    for line in single["lines"][:-1]:
        offset += len(line)
        cuts.append(offset)
    single.update({
        "cuts": cuts,
        "cuts_ok": all(cut_allowed(text, cut, spans) for cut in cuts),
        "guard": [text[start:end] for start, end in spans],
        "box_in": {"width": round(width_in, 3), "height": round(height_in, 3)},
        "fits": (((single["total_lines"] - 1) * single["size_pt"] * factor
                  + single["size_pt"] * ink_factor) <= usable_height + 0.01),
        "minimum_pt": ladder[-1],
        "line_factor": factor,
        "ink_factor": ink_factor,
        "measurement": pptlib.font_measurement_metadata(family),
        "font_family": family,
    })
    return single


def title_lines_valid(original, lines):
    """Assertion: every line is a contiguous slice of the original and no cut
    falls inside a protected word."""
    lines = [line for line in lines if line is not None]
    joined = "".join(lines)
    spans = protected_spans(original)
    cuts, offset = [], 0
    for line in lines[:-1]:
        offset += len(line)
        cuts.append(offset)
    problems = []
    if joined != original:
        problems.append("lines do not concatenate to the original title")
    for cut in cuts:
        if not cut_allowed(original, cut, spans):
            problems.append(f"cut at {cut} splits '{original[max(0, cut - 1):cut + 1]}'")
    for line in lines:
        if line and line not in original:
            problems.append(f"line '{line}' is not a substring of the title")
    return {"ok": not problems, "cuts": cuts, "problems": problems,
            "spans": [[start, end] for start, end in spans]}


def choose(texts, width_in, height_in, ladder=None, minimum=MINIMUM_BODY, family=None):
    ladder = ladder or DEFAULT_LADDER
    result = pptlib.fit_size(texts, width_in, height_in, ladder, minimum=minimum, family=family)
    lines = [pptlib.wrap_lines(text, width_in, result["size_pt"], family=family) for text in texts]
    result.update({
        "lines_per_paragraph": lines,
        "total_lines": int(sum(lines)),
        "box_in": {"width": round(width_in, 3), "height": round(height_in, 3)},
        "ladder": ladder,
        "minimum_pt": minimum,
        "font_family": family,
        "line_factor": pptlib.line_factor_em(family, "".join(str(item) for item in texts)),
        "ink_factor": pptlib.ink_height_em(family, "".join(str(item) for item in texts)),
        "model": "real font advance wrap (fallback em model) + real ascent/descent advance + ink bbox + "
                 "0.35 em bullet gap + 0.2 in internal padding",
    })
    return result


def choose_title(text, width_in, height_in, ladder=None, family=None):
    decision = title_layout(text, width_in, height_in, ladder, family=family)
    decision["lines_per_paragraph"] = [len(decision["lines"])]
    decision["ladder"] = ladder or TITLE_LADDER
    decision["model"] = ("one line first, else legal wrap at word boundaries; real font advance "
                         "and font bbox line factor (em model only if font unavailable)")
    return decision


def main(argv=None):
    parser = argparse.ArgumentParser(description="estimate the largest font size that fits")
    parser.add_argument("--width", type=float, required=True, help="box width in inches")
    parser.add_argument("--height", type=float, required=True, help="box height in inches")
    parser.add_argument("--text", nargs="+", required=True)
    parser.add_argument("--ladder", default=None, help="comma separated point sizes, largest first")
    parser.add_argument("--minimum", type=int, default=MINIMUM_BODY)
    args = parser.parse_args(argv)

    ladder = [float(item) for item in args.ladder.split(",")] if args.ladder else None
    ladder = [int(size) if float(size).is_integer() else size for size in ladder] if ladder else None
    print(json.dumps(choose(args.text, args.width, args.height, ladder, args.minimum),
                     ensure_ascii=False, indent=2, sort_keys=True))
    return 0


if __name__ == "__main__":
    sys.exit(main())