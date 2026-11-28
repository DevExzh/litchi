#!/usr/bin/env python3
"""Check the repository's documentation rules (AGENTS.md).

The checks run over tracked files only (`git ls-files`), skipping vendored
code, test data and upstream checkouts:

- readme: the root `README.md` and each `crates/<name>/README.md` stay
  concise: at most one fenced code block, which must be an install snippet,
  and at most a fixed number of lines.
- matrix: `FEATURE_MATRIX.md` tables have only a feature column and status
  columns (`Status`, `Read`, `Write`); the index also links matrices.
- links: relative links in Markdown point to a tracked file or directory,
  and `#anchor` fragments to a heading of the linked Markdown file.
- records: no internal record, design or milestone citation (`ADR 0034`,
  `design §12`, `record 0351`, `wave 3`, ...) in any tracked text file.
- trees: nothing is tracked under `docs/adr`, `docs/performance`,
  `docs/report` or `docs/unified-ops`.

Usage:
    python3 tools/check_docs_policy.py [--only CHECK[,CHECK...]]

Exit status: 0 when every selected check passes, 1 when any finding is
reported, 2 on a usage error.
"""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

#: Path prefixes no check reads: vendored code and test data. Untracked
#: upstream checkouts are never listed by `git ls-files`.
EXCLUDED_PREFIXES = ("vendor/", "test-data/")

#: Files that name the forbidden patterns on purpose.
RECORD_EXEMPT = frozenset(
    {
        "AGENTS.md",
        "tools/check_docs_policy.py",
        "tools/test_check_docs_policy.py",
    }
)

FORBIDDEN_TREES = ("docs/adr", "docs/performance", "docs/report", "docs/unified-ops")

ROOT_README_MAX_LINES = 120
CRATE_README_MAX_LINES = 40
INSTALL_LANGUAGES = frozenset({"toml", "sh", "shell", "bash", "console"})

MATRIX_FEATURE_COLUMNS = frozenset({"Feature"})
MATRIX_STATUS_COLUMNS = frozenset({"Status", "Read", "Write"})
MATRIX_INDEX = "docs/FEATURE_MATRIX.md"
MATRIX_INDEX_COLUMNS = frozenset({"Crate", "Format", "Matrix"})

#: Internal record, design and milestone citations (AGENTS.md "No internal
#: record numbers"). Specification citations and file-format record numbers
#: (`BIFF record 0x0809`) do not match.
RECORD_PATTERNS = (
    ("ADR number", re.compile(r"\bADR[ -]?\d{4}\b")),
    ("ADR path", re.compile(r"docs/adr\b")),
    ("design section", re.compile(r"\bdesign §")),
    ("design document", re.compile(r"UNIFIED_OPS_API_DESIGN")),
    ("record number", re.compile(r"\brecord[ -]0\d{3}\b")),
    ("change number", re.compile(r"\bchange-\d{4}\b")),
    ("wave number", re.compile(r"\b[Ww]ave \d+\b")),
    ("owner decision", re.compile(r"\bowner(?:'s)?[ -](?:decision|approved|approval)\b", re.I)),
    ("milestone id", re.compile(r"\bM\d+ R\d+[a-z]?\b")),
    ("priority label", re.compile(r"\bP[0-3] (?:set|scope)\b")),
)

FENCE = re.compile(r"^\s*(```+|~~~+)\s*([^\s`]*)")
INLINE_LINK = re.compile(r"(?<!\!)\[[^\]]*\]\(\s*<?([^)\s>]+)>?(?:\s+\"[^\"]*\")?\s*\)")
IMAGE_LINK = re.compile(r"!\[[^\]]*\]\(\s*<?([^)\s>]+)>?(?:\s+\"[^\"]*\")?\s*\)")
REFERENCE_DEFINITION = re.compile(r"^\s{0,3}\[[^\]]+\]:\s*<?(\S+?)>?(?:\s+.*)?$")
HTML_SOURCE = re.compile(r"""<(?:img|a)\b[^>]*?\b(?:src|href)=["']([^"']+)["']""")
INLINE_CODE = re.compile(r"`+[^`]*`+")
HEADING = re.compile(r"^\s{0,3}#{1,6}\s+(.*?)\s*#*\s*$")


@dataclass(frozen=True)
class Finding:
    check: str
    path: str
    line: int
    message: str

    def __str__(self) -> str:
        location = f"{self.path}:{self.line}" if self.line else self.path
        return f"{location}: [{self.check}] {self.message}"


def tracked_files(root: Path = ROOT) -> list[str]:
    output = subprocess.check_output(["git", "ls-files", "-z"], cwd=root)
    return [
        name
        for name in output.decode("utf-8").split("\0")
        if name and not name.startswith(EXCLUDED_PREFIXES)
    ]


def read_text(root: Path, name: str) -> str | None:
    """The file's text, or None for a missing, binary or non-UTF-8 file."""
    try:
        data = (root / name).read_bytes()
    except OSError:
        return None
    if b"\0" in data:
        return None
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return None


def prose_lines(text: str) -> list[tuple[int, str]]:
    """Lines outside fenced code blocks, with inline code removed."""
    lines: list[tuple[int, str]] = []
    fence: str | None = None
    for number, line in enumerate(text.splitlines(), 1):
        match = FENCE.match(line)
        if match:
            marker = match.group(1)
            if fence is None:
                fence = marker
                continue
            if marker.startswith(fence[0]) and len(marker) >= len(fence):
                fence = None
                continue
        if fence is None:
            lines.append((number, INLINE_CODE.sub("", line)))
    return lines


def code_blocks(text: str) -> list[tuple[int, str, str]]:
    """Fenced code blocks as (first line, language, body)."""
    blocks: list[tuple[int, str, str]] = []
    fence: str | None = None
    start = 0
    language = ""
    body: list[str] = []
    for number, line in enumerate(text.splitlines(), 1):
        match = FENCE.match(line)
        if match and fence is None:
            fence, start, language, body = match.group(1), number, match.group(2).lower(), []
            continue
        if match and fence is not None and match.group(1).startswith(fence[0]):
            blocks.append((start, language, "\n".join(body)))
            fence = None
            continue
        if fence is not None:
            body.append(line)
    return blocks


def is_link_checked(name: str) -> bool:
    """Markdown read by people on the repository host.

    Rustdoc sources under `src/` use intra-doc links, and Markdown test
    fixtures are inputs, not documentation; both are skipped.
    """
    if "/src/" in f"/{name}":
        return False
    if re.search(r"/tests?/(?:data|fixtures)/", f"/{name}"):
        return Path(name).name in ("README.md", "PROVENANCE.md")
    return True


def is_policy_readme(name: str) -> bool:
    parts = name.split("/")
    return name == "README.md" or (len(parts) == 3 and parts[0] == "crates" and parts[2] == "README.md")


def is_install_snippet(language: str, body: str) -> bool:
    if language not in INSTALL_LANGUAGES:
        return False
    if language == "toml":
        return "[dependencies]" in body
    return bool(re.search(r"\b(?:pip|cargo|uv|brew)\s+(?:install|add)\b", body))


def check_readme(name: str, text: str) -> list[Finding]:
    findings: list[Finding] = []
    budget = ROOT_README_MAX_LINES if name == "README.md" else CRATE_README_MAX_LINES
    count = len(text.splitlines())
    if count > budget:
        findings.append(
            Finding("readme", name, 0, f"{count} lines; a README stays within {budget} lines")
        )
    blocks = code_blocks(text)
    for index, (line, language, body) in enumerate(blocks):
        if index == 0 and is_install_snippet(language, body):
            continue
        findings.append(
            Finding(
                "readme",
                name,
                line,
                "code block in a README; only one install snippet is allowed, "
                "usage examples belong in docs/",
            )
        )
    return findings


def table_headers(text: str) -> list[tuple[int, list[str]]]:
    """Header rows of the Markdown tables outside code blocks."""
    lines = prose_lines(text)
    headers: list[tuple[int, list[str]]] = []
    for (number, line), (_, following) in zip(lines, lines[1:]):
        if line.lstrip().startswith("|") and re.fullmatch(r"\s*\|?[\s:|-]+\|?\s*", following) and "-" in following:
            cells = [cell.strip() for cell in line.strip().strip("|").split("|")]
            headers.append((number, cells))
    return headers


def check_matrix(name: str, text: str) -> list[Finding]:
    findings: list[Finding] = []
    for line, cells in table_headers(text):
        if name == MATRIX_INDEX and set(cells) <= MATRIX_INDEX_COLUMNS:
            continue
        first, rest = cells[0], cells[1:]
        if first not in MATRIX_FEATURE_COLUMNS or not rest or not set(rest) <= MATRIX_STATUS_COLUMNS:
            findings.append(
                Finding(
                    "matrix",
                    name,
                    line,
                    f"columns {cells}; a feature matrix has a Feature column and only "
                    "Status, Read and Write columns",
                )
            )
    return findings


def slug(heading: str) -> str:
    """GitHub's anchor for a heading."""
    text = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", heading)
    text = text.replace("`", "").strip().lower()
    text = re.sub(r"[^\w\- ]", "", text)
    return text.replace(" ", "-")


def anchors(text: str) -> set[str]:
    seen: dict[str, int] = {}
    result: set[str] = set()
    for _, line in prose_lines(text):
        match = HEADING.match(line)
        if not match:
            continue
        base = slug(match.group(1))
        count = seen.get(base, 0)
        seen[base] = count + 1
        result.add(base if count == 0 else f"{base}-{count}")
    return result


def link_targets(text: str) -> list[tuple[int, str]]:
    targets: list[tuple[int, str]] = []
    for number, line in prose_lines(text):
        for pattern in (INLINE_LINK, IMAGE_LINK, HTML_SOURCE):
            targets.extend((number, match.group(1)) for match in pattern.finditer(line))
        match = REFERENCE_DEFINITION.match(line)
        if match:
            targets.append((number, match.group(1)))
    return targets


def check_links(name: str, text: str, tracked: set[str], directories: set[str], root: Path) -> list[Finding]:
    findings: list[Finding] = []
    base = Path(name).parent
    for line, target in link_targets(text):
        if re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*:", target) or target.startswith("//"):
            continue
        path_part, _, fragment = target.partition("#")
        if not path_part:
            resolved = name
        else:
            joined = (base / path_part).as_posix()
            parts: list[str] = []
            escaped = False
            for part in joined.split("/"):
                if part in ("", "."):
                    continue
                if part == "..":
                    if not parts:
                        escaped = True
                        break
                    parts.pop()
                else:
                    parts.append(part)
            resolved = "/".join(parts)
            if escaped or (resolved not in tracked and resolved not in directories):
                findings.append(Finding("links", name, line, f"broken relative link {target!r}"))
                continue
        if fragment and resolved.endswith(".md") and resolved in tracked:
            linked = text if resolved == name else read_text(root, resolved) or ""
            if fragment.lower() not in anchors(linked):
                findings.append(Finding("links", name, line, f"no heading for anchor {target!r}"))
    return findings


def check_records(name: str, text: str) -> list[Finding]:
    findings: list[Finding] = []
    for number, line in enumerate(text.splitlines(), 1):
        for label, pattern in RECORD_PATTERNS:
            match = pattern.search(line)
            if match:
                findings.append(
                    Finding(
                        "records",
                        name,
                        number,
                        f"internal {label} {match.group(0)!r}; state the reason instead of "
                        "where it was decided",
                    )
                )
    return findings


def check_trees(files: list[str]) -> list[Finding]:
    return [
        Finding("trees", name, 0, "tracked file in a tree that must not exist")
        for name in files
        if any(name == tree or name.startswith(tree + "/") for tree in FORBIDDEN_TREES)
    ]


CHECKS = ("readme", "matrix", "links", "records", "trees")


def run(root: Path = ROOT, only: tuple[str, ...] = CHECKS, files: list[str] | None = None) -> list[Finding]:
    names = tracked_files(root) if files is None else files
    tracked = set(names)
    directories = {str(Path(name).parent.as_posix()) for name in names}
    for name in list(directories):
        parent = Path(name)
        while parent.as_posix() not in ("", "."):
            directories.add(parent.as_posix())
            parent = parent.parent
    findings: list[Finding] = []
    if "trees" in only:
        findings.extend(check_trees(names))
    for name in names:
        is_markdown = name.endswith(".md")
        wants_records = "records" in only and name not in RECORD_EXEMPT
        if not (is_markdown or wants_records):
            continue
        text = read_text(root, name)
        if text is None:
            continue
        if is_markdown and "readme" in only and is_policy_readme(name):
            findings.extend(check_readme(name, text))
        if is_markdown and "matrix" in only and name.endswith("FEATURE_MATRIX.md"):
            findings.extend(check_matrix(name, text))
        if is_markdown and "links" in only and is_link_checked(name):
            findings.extend(check_links(name, text, tracked, directories, root))
        if wants_records:
            findings.extend(check_records(name, text))
    return findings


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--only", default=",".join(CHECKS), help="comma-separated checks to run")
    args = parser.parse_args(argv)
    only = tuple(check for check in args.only.split(",") if check)
    unknown = sorted(set(only) - set(CHECKS))
    if unknown:
        parser.error(f"unknown check(s): {', '.join(unknown)}; choose from {', '.join(CHECKS)}")
    findings = run(only=only)
    for finding in findings:
        print(finding)
    if findings:
        print(f"{len(findings)} documentation policy finding(s)", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
