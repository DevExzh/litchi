#!/usr/bin/env python3
"""Render every clean Word export in an input TSV and check every refusal.

The TSV needs source and ext columns. Source paths are relative to one of
--root's directories, or the last three path components of tracked fixtures.
A --renderer command takes an absolute input path and a PDF output path.
"""
import argparse
import csv
import filecmp
import json
import subprocess
import tempfile
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from xml.etree import ElementTree


def run(*args):
    return subprocess.run(args, capture_output=True, timeout=120, check=True).stdout


def cases(manifest, roots):
    fixtures = defaultdict(list)
    for raw in run("git", "ls-files", "-z").decode().split("\0"):
        path = Path(raw)
        if path.suffix.lower() in (".rtf", ".odt", ".fodt"):
            fixtures[Path(*path.parts[-3:])].append(path)
    with manifest.open(encoding="utf-8", newline="") as file:
        for row in csv.DictReader(file, delimiter="\t"):
            name = Path(row["source"])
            target = row["ext"]
            if target not in ("doc", "docx") or name.is_absolute() or ".." in name.parts:
                raise ValueError(f"Invalid case {name} {target}")
            paths = [root / name for root in roots if (root / name).is_file()]
            if not paths:
                paths = fixtures[name]
            if len(paths) != 1:
                raise ValueError(f"Expected one source for {name}, found {paths}")
            yield paths[0].resolve(), target, row.get("code")


def render(source, directory, renderer):
    directory.mkdir()
    pdf = directory / (source.stem + ".pdf")
    if renderer:
        run(renderer, source, pdf)
    else:
        profile = (directory / "profile").as_uri()
        run("soffice", "-env:UserInstallation=" + profile, "--headless",
            "--convert-to", "pdf", "--outdir", directory, source)
    text = run("pdftotext", "-layout", pdf, "-").decode()
    root = ElementTree.fromstring(run("pdftotext", "-bbox", pdf, "-"))
    words = []
    for word in root.iter("{*}word"):
        x, y, bottom = (float(word.get(a)) for a in ("xMin", "yMin", "yMax"))
        words.append((x, y, bottom - y))
    return "".join(text.split()), text.count("\f"), words


def compare(before, after):
    if before[:2] != after[:2]:
        return "text or page count"
    if len(before[2]) != len(after[2]):
        return "word count"
    for index, (a, b) in enumerate(zip(before[2][:100], after[2][:100])):
        if any(abs(x-y) > tol for x, y, tol in zip(a, b, (1.5, 1.5, 1.0))):
            return f"word {index} position or height {a} -> {b}"
    return None


def convert(cli, source, destination, strict=False):
    args = [cli, "--json", "convert"]
    if strict:
        args.append("--fail-on-loss")
    result = subprocess.run([*args, source, destination], capture_output=True, timeout=120)
    return result.returncode, json.loads(result.stderr if result.returncode else result.stdout)


def check(case, args):
    source, target, previous = case
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp).resolve()
        normal = root / ("normal." + target)
        strict = root / ("strict." + target)
        sentinel = b"untouched destination"
        strict.write_bytes(sentinel)
        rc, report = convert(args.cli, source, normal)
        failed, result = convert(args.cli, source, strict, strict=True)
        if failed and strict.read_bytes() != sentinel:
            raise ValueError("strict refusal replaced an existing file")
        if rc:
            if not failed or normal.exists() or previous == "ok":
                raise ValueError(f"unexpected publication failure {report}")
            if report.get("code") not in {
                "limit_exceeded", "unsupported_capability", "unsupported_format",
                "corrupt_file", "document_protected",
            }:
                raise ValueError(f"unexpected input error {report}")
            return report["code"]
        if report["findings_retained"] + report["findings_omitted"]:
            if not failed or not result.get("error", "").startswith("conversion refused a loss"):
                raise ValueError(f"expected loss refusal, received {result}")
            return "loss"
        if failed or not filecmp.cmp(strict, normal, shallow=False):
            raise ValueError("clean exports differ or strict mode failed")
        difference = compare(render(source, root / "source", args.renderer),
                             render(strict, root / "target", args.renderer))
        if difference:
            raise ValueError(difference)
        return "rendered"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", type=Path)
    parser.add_argument("--root", action="append", type=Path, default=[])
    parser.add_argument("--cli", default="litchi")
    parser.add_argument("--renderer")
    parser.add_argument("-j", type=int, default=1)
    args = parser.parse_args()

    def attempt(case):
        try:
            return check(case, args)
        except (ValueError, KeyError, OSError, ElementTree.ParseError, subprocess.SubprocessError) as exc:
            print(case[0], case[1], exc, flush=True)
            return "failed"

    inputs = list(cases(args.manifest, args.root))
    with ThreadPoolExecutor(max_workers=args.j) as workers:
        totals = Counter(workers.map(attempt, inputs))
    print(dict(totals))
    return int(not inputs or not totals["rendered"] or totals["failed"] > 0)


if __name__ == "__main__":
    raise SystemExit(main())
