"""Generate deterministic stored OOXML packages and run the edit profiling rows.

Build litchi-cli (--bin litchi) and litchi-bench (--example edit_scaling)
together in release mode. Pass their paths via --cli and --ops. With neither,
just generate inputs. Use an empty scratch directory outside the checkout.
Linux perf stat measures user instructions, task clock and elapsed time.
RssAnon is sampled every millisecond. Each CSV row describes one process.
An unsuccessful edit has a nonzero rc and no saved digest.
"""
import argparse
import csv
import hashlib
import json
from pathlib import Path
import subprocess
import sys
import time
import tempfile
import zipfile

OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006"
WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
MIME = "application/vnd.openxmlformats-officedocument."


def relationships(items):
    rows = "".join(
        f'<Relationship Id="rId{i}" Type="{OFFICE}/{kind}" Target="{path}"/>'
        for i, (kind, path) in enumerate(items, 1)
    )
    return f'<Relationships xmlns="{PACKAGE}/relationships">{rows}</Relationships>'


def word(mb):
    main = "word/document.xml"
    types = {main: "wordprocessingml.document.main"}
    parts = {}
    rels = []
    body = [f'<w:document xmlns:w="{WORD}" xmlns:r="{OFFICE}"><w:body>']
    for section in range(1, 4 * mb + 1):
        header = f"header{section}.xml"
        rels.append(("header", header))
        types["word/" + header] = "wordprocessingml.header"
        lines = []
        for i in range(250):
            text = f"Section {section} line {i} " + "A paragraph with several words. " * 8
            para = f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"
            body.append(para)
            lines.append(para.replace("</w:t>", "Header text. " * 25 + "</w:t>"))
            if i % 10 == 0:
                cell = "<w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc>"
                body.append(f"<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr>{cell}</w:tr></w:tbl>")
        parts["word/" + header] = f'<w:hdr xmlns:w="{WORD}">{"".join(lines)}</w:hdr>'
        props = f'<w:sectPr><w:headerReference w:type="default" r:id="rId{section}"/></w:sectPr>'
        body.append(props if section == 4 * mb else f"<w:p><w:pPr>{props}</w:pPr></w:p>")
    parts["word/_rels/document.xml.rels"] = relationships(rels)
    parts[main] = "".join(body) + "</w:body></w:document>"
    return main, types, parts


def workbook(mb):
    main = "xl/workbook.xml"
    types = {main: "spreadsheetml.sheet.main", "xl/styles.xml": "spreadsheetml.styles",
             "xl/sharedStrings.xml": "spreadsheetml.sharedStrings"}
    parts = {}
    sheets = []
    rels = []
    strings = []
    for sheet in range(1, 2 * mb + 1):
        name = f"worksheets/sheet{sheet}.xml"
        rels.append(("worksheet", name))
        types["xl/" + name] = "spreadsheetml.worksheet"
        sheets.append(f'<sheet name="Sheet{sheet}" sheetId="{sheet}" r:id="rId{sheet}"/>')
        rows = []
        for i in range(2000):
            row = i * 2 + 1  # Even rows are holes for the insertion workload.
            cells = "".join(
                f'<c r="{col}{row}" t="s" s="{(i + j) % 128}"><v>{len(strings) + j}</v></c>'
                for j, col in enumerate("ABCD")
            )
            rows.append(f'<row r="{row}">{cells}</row>')
            if i % 10 == 9:
                strings.extend(f"<si><t>Label {sheet}-{i}-{j}</t></si>" for j in range(4))
        parts["xl/" + name] = f'<worksheet xmlns="{SHEET}"><sheetData>{"".join(rows)}</sheetData></worksheet>'
    rels.extend([("styles", "styles.xml"), ("sharedStrings", "sharedStrings.xml")])
    parts["xl/_rels/workbook.xml.rels"] = relationships(rels)
    parts[main] = f'<workbook xmlns="{SHEET}" xmlns:r="{OFFICE}"><sheets>{"".join(sheets)}</sheets></workbook>'
    parts["xl/sharedStrings.xml"] = (
        f'<sst xmlns="{SHEET}" count="{10 * len(strings)}" uniqueCount="{len(strings)}">'
        + "".join(strings) + "</sst>"
    )
    fonts = "".join(f'<font><sz val="{8 + i / 2}"/></font>' for i in range(128))
    formats = "".join(f'<xf numFmtId="0" fontId="{i}" fillId="0" borderId="0" xfId="0" applyFont="1"/>' for i in range(128))
    parts["xl/styles.xml"] = (
        f'<styleSheet xmlns="{SHEET}"><fonts count="128">{fonts}</fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        f'<cellXfs count="128">{formats}</cellXfs></styleSheet>'
    )
    return main, types, parts


def generate(path, mb):
    main, types, parts = (word if path.suffix == ".docx" else workbook)(mb)
    overrides = "".join(
        f'<Override PartName="/{name}" ContentType="{MIME}{kind}+xml"/>'
        for name, kind in types.items()
    )
    parts["[Content_Types].xml"] = (
        f'<Types xmlns="{PACKAGE}/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        f'<Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>'
    )
    parts["_rels/.rels"] = relationships([("officeDocument", main)])
    # Stored ZIP, without extras. Fill the remaining space with text, keeping
    # each XML part within the editor's per-part limits at every size.
    size = 22 + sum(76 + 2 * len(name) + len(xml) for name, xml in parts.items())
    remaining = mb * 1_000_000 - size
    if remaining < 0:
        raise ValueError((path, remaining))
    if path.suffix == ".docx":
        names, token = [k for k in parts if k.startswith("word/header")], "</w:t>"
    else:
        names, token = ["xl/sharedStrings.xml"], "</t>"
    for i, name in enumerate(names):
        size = remaining // (len(names) - i)
        remaining -= size
        pieces = parts[name].split(token)
        length, extra = divmod(size, len(pieces) - 1)
        parts[name] = token.join(
            p + "a" * (length + (j < extra)) for j, p in enumerate(pieces[:-1])
        ) + token + pieces[-1]
    with zipfile.ZipFile(path, "w") as archive:
        for name, xml in parts.items():
            archive.writestr(zipfile.ZipInfo(name), xml)
    assert path.stat().st_size == mb * 1_000_000


def commands(op, n):
    for i in range(n):
        value = f"Edited {i}"
        if op == "insert":
            yield dict(command="add", parent="/body", type="paragraph", props=dict(text=value))
        elif op == "remove":
            yield dict(command="remove", path="/body/p[1]")
        else:
            path, props = {
                "cell": (f"/Sheet1/A{2*i+1}", dict(value=value)),
                "row": (f"/Sheet1/A{2*i+2}", dict(value=i+1)),
                "style": (f"/Sheet1/B{2*i+1}", dict(bold=True)),
                "paragraph": (f"/body/p[{i+1}]", dict(text=value)),
                "table": (f"/body/tbl[{i+1}]/tr[1]/tc[1]", dict(text=value)),
                "property": ("/metadata", dict(title=value)),
            }[op]
            yield dict(command="set", path=path, props=props)


def rows(scratch):
    for mb in (1, 10, 50):
        for ext, ops in [("docx", ("paragraph", "insert", "remove", "table", "property")),
                         ("xlsx", ("cell", "row", "style", "property"))]:
            path = scratch / f"{mb}.{ext}"
            generate(path, mb)
            for op in ops:
                for n in (1, 100):
                    spec = scratch / f"{op}-{n}.json"
                    spec.write_text(json.dumps(list(commands(op, n))))
                    yield ext, op, mb, n, path, spec


def measure(command, scratch):
    log = scratch / "perf.txt"
    errors = tempfile.TemporaryFile(mode="w+", dir=scratch)
    proc = subprocess.Popen(
        ["perf", "stat", "-x,", "-o", log, "-e", "instructions:u,task-clock,duration_time", "--", *command],
        stdout=subprocess.DEVNULL, stderr=errors, text=True,
    )
    children = Path(f"/proc/{proc.pid}/task/{proc.pid}/children")
    peak = 0
    pid = None
    while proc.poll() is None:
        try:
            if pid is None:
                ids = children.read_text().split()
                if ids:
                    pid = ids[0]
            if pid:
                status = Path(f"/proc/{pid}/status").read_text()
                for line in status.splitlines():
                    if line.startswith("RssAnon:"):
                        peak = max(peak, int(line.split()[1]))
                        break
        except (FileNotFoundError, ProcessLookupError):
            pass
        time.sleep(0.001)
    with errors:
        errors.seek(0)
        error = errors.read()
    with log.open() as f:
        metrics = {r[2]: r[0] for r in csv.reader(f) if len(r) > 2}
    if not all(k in metrics for k in ("task-clock", "instructions:u", "duration_time")):
        raise RuntimeError(f"perf stat failed: {error}")
    wall = float(metrics["duration_time"]) / 1e6
    return proc.returncode, metrics["task-clock"], metrics["instructions:u"], peak, error, wall


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("scratch", type=Path)
    parser.add_argument("--ops", type=Path)
    parser.add_argument("--cli", type=Path)
    parser.add_argument("--reps", type=int, default=1)
    args = parser.parse_args()
    if args.reps < 1:
        parser.error("--reps must be positive")
    args.scratch.mkdir(parents=True, exist_ok=True)
    writer = csv.writer(sys.stdout)
    writer.writerow(("route", "fmt", "op", "mb", "edits", "rc", "cpu_ms",
                     "instructions", "anon_kib", "wall_ms", "sha256"))
    for ext, op, mb, n, path, spec in rows(args.scratch):
        out = args.scratch / f"edited.{ext}"
        for route, binary in (("ops", args.ops), ("cli", args.cli)):
            if binary is None:
                continue
            cmd = ([binary, path, spec, out] if route == "ops" else
                   [binary, "batch", path, "--input", spec, "--out", out])
            for _ in range(args.reps):
                rc, cpu, ins, peak, error, wall = measure(cmd, args.scratch)
                digest = ""
                if rc:
                    print(path, route, spec, error, file=sys.stderr)
                else:
                    with out.open("rb") as f:
                        digest = hashlib.file_digest(f, "sha256").hexdigest()
                out.unlink(missing_ok=True)
                writer.writerow((route, ext, op, mb, n, rc, cpu, ins, peak, wall, digest))
                sys.stdout.flush()


if __name__ == "__main__":
    main()
