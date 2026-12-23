"""compliance_check.py -- the six scans a submission package must survive.

CLI
    python compliance_check.py <package_root> [--report compliance_report.json] [--max-files 50]
                               [--max-file-kb 500] [--max-total-kb 2048] [--skill-md-kb 8]
                               [--json]

Scans
    file_count     number of UTF-8 text files in the package
    file_size      every file under the per-file ceiling, whole package under the total
    binary         no NUL bytes, no non-UTF-8 payload, no base64 blobs
    symlink        no symbolic links and no junctions
    credentials    no tokens, private keys, passwords, personal paths
    frontmatter    SKILL.md carries YAML frontmatter with exactly name + description

Exit codes: 0 clean, 1 violations, 2 package root missing.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys

import pptlib

CREDENTIAL_PATTERNS = [
    (r"sk-[A-Za-z0-9]{16,}", "openai-style secret key"),
    (r"AKIA[0-9A-Z]{12,}", "aws access key id"),
    (r"ghp_[A-Za-z0-9]{20,}", "github personal access token"),
    (r"xox[baprs]-[A-Za-z0-9-]{10,}", "slack token"),
    (r"-----BEGIN (RSA |EC |OPENSSH )?PRIVATE KEY-----", "private key block"),
    (r"(?i)(password|passwd|token|secret)\s*[:=]\s*['\"][^'\"\s]{6,}['\"]", "inline credential"),
    (r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", "email address"),
    (r"C:\\\\Users\\\\[A-Za-z0-9_.-]+", "absolute windows user path"),
    (r"/Users/[A-Za-z0-9_.-]+/", "absolute unix user path"),
]

# patterns that are legitimate prose in a document about credentials
CREDENTIAL_ALLOWLIST = [
    r"sk-\[A-Za-z0-9\]",            # the pattern definition itself
    r"AKIA\[0-9A-Z\]",
    r"ghp_\[A-Za-z0-9\]",
]

TEXT_EXTENSIONS = {".md", ".py", ".json", ".yaml", ".yml", ".txt", ".svg", ".csv", ".cfg", ".toml"}

# built at runtime so this file does not match its own rule
_DATA_URI_PREFIX = "data:application/octet-stream;" + "base64,"
BLOB_PATTERN = re.compile(_DATA_URI_PREFIX + r"|[A-Za-z0-9+/]{%d,}={0,2}" % 400)


def iter_files(root):
    for folder, _dirs, names in os.walk(root):
        for name in sorted(names):
            yield os.path.join(folder, name)


def scan(root, max_files=50, max_file_kb=500, max_total_kb=2048, skill_md_kb=12):
    violations, warnings, info = [], [], {}
    files = list(iter_files(root))
    info["file_count"] = len(files)
    info["total_kb"] = round(sum(os.path.getsize(path) for path in files) / 1024.0, 2)

    if len(files) > max_files:
        violations.append({"scan": "file_count", "detail": f"{len(files)} files > {max_files} allowed"})
    if info["total_kb"] > max_total_kb:
        violations.append({"scan": "file_size", "detail": f"package total {info['total_kb']} KB > {max_total_kb} KB"})

    binary_hits, size_hits, symlinks, credential_hits, md_oversize = [], [], [], [], []
    for path in files:
        rel = os.path.relpath(path, root).replace("\\", "/")
        size_kb = round(os.path.getsize(path) / 1024.0, 2)
        if size_kb > max_file_kb:
            size_hits.append({"file": rel, "kb": size_kb})
        if os.path.islink(path) or getattr(os.path, "isjunction", lambda _: False)(path):
            symlinks.append(rel)
        if rel.endswith("SKILL.md") and size_kb > skill_md_kb:
            md_oversize.append({"file": rel, "kb": size_kb})

        extension = os.path.splitext(path)[1].lower()
        if extension not in TEXT_EXTENSIONS:
            binary_hits.append({"file": rel, "reason": f"extension {extension or '(none)'} is not a text artefact"})
            continue
        try:
            with open(path, "rb") as handle:
                raw = handle.read()
        except OSError as exc:
            binary_hits.append({"file": rel, "reason": f"unreadable: {exc}"})
            continue
        if b"\x00" in raw:
            binary_hits.append({"file": rel, "reason": "NUL byte present (binary payload)"})
            continue
        try:
            text = raw.decode("utf-8")
        except UnicodeDecodeError as exc:
            binary_hits.append({"file": rel, "reason": f"not valid UTF-8: {exc}"})
            continue
        if BLOB_PATTERN.search(text):
            binary_hits.append({"file": rel, "reason": "long base64-looking blob"})

        for line_no, line in enumerate(text.splitlines(), start=1):
            stripped = line
            if any(re.search(pattern, stripped) for pattern in CREDENTIAL_ALLOWLIST):
                continue
            for pattern, label in CREDENTIAL_PATTERNS:
                if re.search(pattern, stripped):
                    credential_hits.append({"file": rel, "line": line_no, "kind": label,
                                            "excerpt": stripped.strip()[:80]})
                    break

    if size_hits:
        violations.append({"scan": "file_size", "detail": size_hits})
    if binary_hits:
        violations.append({"scan": "binary", "detail": binary_hits})
    if symlinks:
        violations.append({"scan": "symlink", "detail": symlinks})
    if credential_hits:
        violations.append({"scan": "credentials", "detail": credential_hits})
    if md_oversize:
        # a readability suggestion must never decide `ok`; only the package
        # hard limits (50 files, 500 KB each, 2 MB total) can fail the scan
        warnings.append({"scan": "skill_md_suggestion",
                         "detail": {"skill_md_size_kb": md_oversize, "suggested_kb": skill_md_kb,
                                    "effect": "warning only"}})

    # frontmatter scan
    skill_md = os.path.join(root, "SKILL.md")
    if not os.path.isfile(skill_md):
        violations.append({"scan": "frontmatter", "detail": "SKILL.md missing at package root"})
        info["frontmatter"] = None
    else:
        with open(skill_md, "r", encoding="utf-8") as handle:
            head = handle.read(1200)
        match = re.match(r"^---\n(.*?)\n---\n", head, re.S)
        if not match:
            violations.append({"scan": "frontmatter", "detail": "SKILL.md has no YAML frontmatter block"})
            info["frontmatter"] = None
        else:
            keys = [line.split(":", 1)[0].strip() for line in match.group(1).splitlines()
                    if line.strip() and not line.startswith(" ")]
            info["frontmatter"] = keys
            if set(keys) != {"name", "description"}:
                violations.append({"scan": "frontmatter",
                                   "detail": f"frontmatter keys {keys} != ['name', 'description']"})

    if not os.path.isfile(os.path.join(root, "SKILL.md")):
        warnings.append("entry point SKILL.md is required by the package contract")

    report = {
        "package": root.replace("\\", "/"),
        "limits": {"max_files": max_files, "max_file_kb": max_file_kb,
                   "max_total_kb": max_total_kb, "skill_md_kb": skill_md_kb,
                   "skill_md_note": "self-imposed readability suggestion; not an external hard limit"},
        "info": info,
        "violations": violations,
        "warnings": warnings,
        "ok": not violations,
        "scans": ["file_count", "file_size", "binary", "symlink", "credentials", "frontmatter"],
    }
    return report


def main(argv=None):
    parser = argparse.ArgumentParser(description="six-scan compliance check for a skill package")
    parser.add_argument("root")
    parser.add_argument("--report", default=None)
    parser.add_argument("--max-files", type=int, default=50)
    parser.add_argument("--max-file-kb", type=int, default=500)
    parser.add_argument("--max-total-kb", type=int, default=2048)
    parser.add_argument("--skill-md-kb", type=int, default=12,
                        help="self-imposed readability suggestion; single-file limit is 500 KB per file")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args(argv)

    if not os.path.isdir(args.root):
        print(json.dumps({"ok": False, "error": f"not a directory: {args.root}"}, ensure_ascii=False))
        return 2
    report = scan(args.root, args.max_files, args.max_file_kb, args.max_total_kb, args.skill_md_kb)
    if args.report:
        pptlib.write_json(args.report, report)
    payload = json.dumps(report, ensure_ascii=False, indent=2, sort_keys=True)
    print(payload)
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
