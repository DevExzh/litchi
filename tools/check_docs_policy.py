#!/usr/bin/env python3
"""Check the repository's documentation rules (AGENTS.md).

The checks run over tracked files only (`git ls-files`), skipping vendored
code, test data and upstream checkouts:

- readme: every tracked `README.md`. The root and `crates/<name>/README.md`
  stay concise: at most one fenced code block, an install snippet, and a
  line budget. A fuzz package's README lists its targets in plain language
  with one generic `cargo fuzz run` block and names no internal API. A
  `docs/` index has no code. Any other README is refused: fixture and asset
  notes are `PROVENANCE.md` files.
- matrix: `FEATURE_MATRIX.md` tables have only a feature column and status
  columns (`Status`, `Read`, `Write`); the index also links matrices.
- links: relative links in Markdown point to a tracked file or directory,
  `#anchor` fragments to a heading of the linked Markdown file, and links to
  this repository's host (`https://github.com/DevExzh/litchi/blob/main/...`)
  to a path that exists in the tree.
- records: no internal record, design or milestone citation (`ADR 0034`,
  `design §12`, a bare `§13`, `record 0351`, `wave 3`, `Phase 2 (P1)`, ...)
  in any tracked text file, also when wrapped across a line break.
- guide: every page of `docs/guide/` and `docs/getting-started.md` is
  included by the facade's doc-test module, so its examples are compiled.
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
FUZZ_README_MAX_LINES = 80
INSTALL_LANGUAGES = frozenset({"toml", "sh", "shell", "bash", "console"})

MATRIX_FEATURE_COLUMNS = frozenset({"Feature"})
MATRIX_STATUS_COLUMNS = frozenset({"Status", "Read", "Write"})
MATRIX_INDEX = "docs/FEATURE_MATRIX.md"
MATRIX_INDEX_COLUMNS = frozenset({"Crate", "Format", "Matrix"})

#: Internal record, design and milestone citations (AGENTS.md "No internal
#: record numbers"). Lines are matched together with the next line, with that
#: line's comment marker removed, so a citation wrapped across a line break is
#: still found. Specification citations and file-format record numbers
#: (`BIFF record 0x0809`) do not match, nor do the OfficeCLI priority-tier
#: data values (`P0`, `v1`, `P1`, `P2`, `deferred-P1`, `deferred-P2`).
RECORD_PATTERNS = (
    ("ADR number", re.compile(r"\bADR[ -]?\d{4}\b", re.I)),
    ("ADR path", re.compile(r"docs/adr\b")),
    ("design section", re.compile(r"\bdesign\s*(?:§|section\s+\d)", re.I)),
    ("design record", re.compile(r"\bdesign\s+(?:record|note|document|consensus)\b", re.I)),
    ("design document", re.compile(r"UNIFIED_OPS_API_DESIGN")),
    ("record number", re.compile(r"\brecord[ -]0\d{3}\b")),
    ("change number", re.compile(r"\bchange-\d{4}\b")),
    # A milestone wave starts a clause or follows a preposition or article
    # ("in wave 3", "Wave 2:"); a "sine wave 2" is not one.
    (
        "wave number",
        re.compile(
            r"(?:^\s*|[^\w\s]\s*|\b(?:in|of|from|during|for|by|until|after|before|the|next|later)\s+)"
            r"wave\s+\d+\b",
            re.I,
        ),
    ),
    ("owner decision", re.compile(r"\bowner(?:'s)?[ -](?:decision|approved|approval)\b", re.I)),
    ("milestone id", re.compile(r"\bM\d+ R\d+[a-z]?\b")),
    ("milestone label", re.compile(r"\bphase[- ]?\d+\s*\(P\d\)|\bP[0-3] (?:set|scope|milestone)\b", re.I)),
)

#: A bare single-level section reference (`§13`) that no specification name
#: precedes: a citation of a design document's section.
BARE_SECTION = re.compile(r"(?<![\w§])§\s?\d+(?![.\d\w])")
SPECIFICATION = re.compile(
    r"ECMA|\[?MS-[A-Z]|ISO|IEC|ODF|OpenDocument|OpenFormula|MathML|XML|RFC|Part \d|"
    r"[Ss]pecification|spec\b|[Cc]lause|W3C|XSD|OASIS|Unicode|EMF|WMF|PICT|CommonMark|GFM"
)
COMMENT_MARKER = re.compile(r"^\s*(?://[/!]?|#+|\*+|--|;+|<!--)?\s*")

#: A link into this repository on its host, checked against the tree offline.
REPOSITORY_URL = re.compile(r"^https://github\.com/DevExzh/litchi/(?:blob|tree)/main/(\S*)$")

#: The doc-test module that compiles the guide's examples, and the pages it
#: must include.
GUIDE_HARNESS = "crates/litchi/src/lib.rs"
GUIDE_PAGES = re.compile(r"^docs/(?:getting-started\.md|guide/(?!README\.md$)[^/]+\.md)$")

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


def readme_kind(name: str) -> str | None:
    """The README rule set a tracked `README.md` falls under, or None."""
    parts = name.split("/")
    if parts[-1] != "README.md":
        return None
    if name == "README.md" or (len(parts) == 3 and parts[0] == "crates"):
        return "product"
    if len(parts) == 4 and parts[0] == "crates" and parts[2] == "fuzz":
        return "fuzz"
    if parts[0] == "docs":
        return "docs"
    return "other"


def is_install_snippet(language: str, body: str) -> bool:
    if language not in INSTALL_LANGUAGES:
        return False
    if language == "toml":
        return "[dependencies]" in body
    return bool(re.search(r"\b(?:pip|cargo|uv|brew)\s+(?:install|add)\b", body))


def check_readme(name: str, text: str) -> list[Finding]:
    kind = readme_kind(name)
    if kind == "fuzz":
        return check_fuzz_readme(name, text)
    if kind == "docs":
        return [
            Finding("readme", name, line, "code block in a documentation index")
            for line, _, _ in code_blocks(text)
        ]
    if kind == "other":
        return [
            Finding(
                "readme",
                name,
                0,
                "README outside a crate root, a fuzz package or docs/; fixture and asset "
                "notes carry provenance only and are named PROVENANCE.md",
            )
        ]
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


#: Inline code in a fuzz README that names an internal API or type.
API_NAME = re.compile(r"::|\(|\b[A-Z][a-z0-9]+[A-Z][A-Za-z0-9]*\b")


def check_fuzz_readme(name: str, text: str) -> list[Finding]:
    """A fuzz README lists targets in plain language and one generic run command."""
    findings: list[Finding] = []
    count = len(text.splitlines())
    if count > FUZZ_README_MAX_LINES:
        findings.append(
            Finding("readme", name, 0, f"{count} lines; a fuzz README stays within {FUZZ_README_MAX_LINES} lines")
        )
    for index, (line, language, body) in enumerate(code_blocks(text)):
        if index == 0 and language in INSTALL_LANGUAGES and re.search(r"\bfuzz run\b", body):
            continue
        findings.append(
            Finding("readme", name, line, "a fuzz README has one code block: the generic `cargo fuzz run` command")
        )
    for number, line in enumerate(text.splitlines(), 1):
        for code in re.findall(r"`([^`]+)`", line):
            if API_NAME.search(code):
                findings.append(
                    Finding("readme", name, number, f"internal API name {code!r}; describe it in plain words")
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
        own = REPOSITORY_URL.match(target)
        if own:
            path = own.group(1).split("#", 1)[0].rstrip("/")
            if path and path not in tracked and path not in directories:
                findings.append(Finding("links", name, line, f"repository URL to a missing path {target!r}"))
            continue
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
    lines = text.splitlines()
    for index, line in enumerate(lines):
        found = len(findings)
        head = line.rstrip()
        following = COMMENT_MARKER.sub("", lines[index + 1], count=1) if index + 1 < len(lines) else ""
        joined = f"{head} {following}"
        for label, pattern in RECORD_PATTERNS:
            match = next((m for m in pattern.finditer(joined) if m.start() < len(head)), None)
            if match:
                findings.append(
                    Finding(
                        "records",
                        name,
                        index + 1,
                        f"internal {label} {' '.join(match.group(0).split())!r}; state the reason "
                        "instead of where it was decided",
                    )
                )
        for match in BARE_SECTION.finditer(head) if len(findings) == found else ():
            context = " ".join(lines[max(0, index - 3) : index]) + " " + head[: match.start()]
            if not SPECIFICATION.search(context[-300:]):
                findings.append(
                    Finding(
                        "records",
                        name,
                        index + 1,
                        f"bare section reference {match.group(0)!r}; name the specification or "
                        "state the reason",
                    )
                )
    return findings


def check_guide(files: list[str], root: Path) -> list[Finding]:
    """Every guide page is included by the facade's doc-test module."""
    harness = read_text(root, GUIDE_HARNESS) or ""
    included = set(re.findall(r'include_str!\("\.\./\.\./\.\./([^"]+)"\)', harness))
    return [
        Finding(
            "guide",
            name,
            0,
            f"guide page not compiled: add it to the `user_guide` module in {GUIDE_HARNESS}",
        )
        for name in files
        if GUIDE_PAGES.match(name) and name not in included
    ]


def check_trees(files: list[str]) -> list[Finding]:
    return [
        Finding("trees", name, 0, "tracked file in a tree that must not exist")
        for name in files
        if any(name == tree or name.startswith(tree + "/") for tree in FORBIDDEN_TREES)
    ]


CHECKS = ("readme", "matrix", "links", "records", "trees", "guide")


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
    if "guide" in only:
        findings.extend(check_guide(names, root))
    for name in names:
        is_markdown = name.endswith(".md")
        wants_records = "records" in only and name not in RECORD_EXEMPT
        if not (is_markdown or wants_records):
            continue
        text = read_text(root, name)
        if text is None:
            continue
        if is_markdown and "readme" in only and readme_kind(name):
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
