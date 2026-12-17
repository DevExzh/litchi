"""Compare OOXML edits across two directories containing litchi and edit_observables.

Build litchi-cli and the same edit_observables example against each revision with the
same features. Pass both directories and a scratch directory outside the repo.
Each case uses the same input and output paths on both runs. Failure output
includes the seed, commands, and first differing result for reproduction.
"""
import argparse
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
import json
from pathlib import Path
from random import Random
import subprocess
import tempfile
import zipfile

import edit_scaling as g

Command = dict[str, object]


@dataclass
class Case:
    document: str
    items: list[Command]
    snapshots: int = 1 << 28
    operations: int = 10000
    staged: int = 1 << 24
    expanded: int = 1 << 16
    target_count: int | None = None
    dump_warning: bool | None = None


def put(path: str, **values: object) -> Command:
    return dict(command="set", path=path, props=values)


def cell(table: int, text: str) -> Command:
    return put(f"/body/tbl[{table}]/tr[1]/tc[1]", text=text)


def fixtures(root: Path) -> None:
    def write(name: str, source: Path, updates: dict[str, str]) -> None:
        with zipfile.ZipFile(source) as src, zipfile.ZipFile(root / name, "w") as dst:
            for key in src.namelist():
                dst.writestr(zipfile.ZipInfo(key), updates[key] if key in updates else src.read(key))
            for key in updates.keys() - set(src.namelist()):
                dst.writestr(zipfile.ZipInfo(key), updates[key])

    doc = root / "1.docx"
    book = root / "1.xlsx"
    g.generate(doc, 1)
    g.generate(book, 1)
    with zipfile.ZipFile(doc) as src:
        types = src.read("[Content_Types].xml").decode()
        rels = src.read("word/_rels/document.xml.rels").decode()
    table = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
    for name in ("mixed", "protected", "plain", "multi", "warning"):
        blocks = []
        for i in range(1, 9):
            extra = "<w:r><w:t>more</w:t></w:r>" if name == "multi" else ""
            blocks.append(f"<w:p><w:r><w:t>p{i}</w:t></w:r>{extra}</w:p>")
            if name != "plain":
                if name == "warning" and i == 1:
                    # A dump keeps the cell text and warns about the unreadable alignment.
                    props = '<w:tcPr><w:vAlign w:val="unknown"/></w:tcPr>'
                    blocks.append(table.replace("<w:tc>", "<w:tc>" + props))
                else:
                    blocks.append(table)
        parts = {
            "word/document.xml": f'<w:document xmlns:w="{g.WORD}"><w:body>{"".join(blocks)}'
                                 '<w:sectPr/></w:body></w:document>',
            **{f"word/header{i}.xml": f'<w:hdr xmlns:w="{g.WORD}"><w:p/></w:hdr>' for i in range(1, 5)},
        }
        if name == "protected":
            parts["[Content_Types].xml"] = types.replace(
                "</Types>", f'<Override PartName="/word/settings.xml" ContentType="{g.MIME}'
                'wordprocessingml.settings+xml"/></Types>')
            parts["word/_rels/document.xml.rels"] = rels.replace(
                "</Relationships>", f'<Relationship Id="settings" Type="{g.OFFICE}/settings" '
                'Target="settings.xml"/></Relationships>')
            parts["word/settings.xml"] = (
                f'<w:settings xmlns:w="{g.WORD}"><w:documentProtection w:edit="readOnly" '
                'w:enforcement="1"/></w:settings>')
        write(name + ".docx", doc, parts)

    with zipfile.ZipFile(book) as src:
        styles = src.read("xl/styles.xml").decode()
    for name in ("normal", "default", "protected", "limit", "full", "rich"):
        fmt = styles
        if name in ("default", "protected"):
            fmt = styles.replace("<font>", "<font><b/><i/><strike/>", 1)
        if name in ("limit", "full"):
            capacity = 65429 if name == "limit" else 65430
            fmt = styles.replace('<cellXfs count="128">', f'<cellXfs count="{capacity}">')
            fmt = fmt.replace("</cellXfs>", '<xf fontId="0"/>' * (capacity - 128) + "</cellXfs>")
        rows = []
        for row in (1, 3, 5):
            cells = "".join(f'<c r="{col}{row}" s="{i}" t="s"><v>{i}</v></c>'
                            for i, col in enumerate("ABCD"))
            rows.append(f'<row r="{row}">{cells}</row>')
        protection = '<sheetProtection sheet="1"/>' if name == "protected" else ""
        sheet = f'<worksheet xmlns="{g.SHEET}"><sheetData>{"".join(rows)}</sheetData>{protection}</worksheet>'
        strings = "".join(f"<si><t>old{i}</t></si>" for i in range(4))
        if name == "rich":
            strings = strings.replace("<t>old1</t>", "<r><t>old1</t></r>")
        strings += "<si><t>" + "X" * 17000 + "</t></si>"
        write(name + ".xlsx", book, {
            "xl/styles.xml": fmt,
            "xl/sharedStrings.xml": f'<sst xmlns="{g.SHEET}" count="24" uniqueCount="5">{strings}</sst>',
            "xl/worksheets/sheet1.xml": sheet,
            "xl/worksheets/sheet2.xml": sheet,
        })


def cases() -> list[Case]:
    cases = [Case("full.xlsx", [put("/Sheet1/A1", bold=True), put("/Sheet1/B1", bold="bad")])]
    for limit in (11, 12):
        cases.append(Case("normal.xlsx", [put("/Sheet1/A1:C4", bold=True)],
                          expanded=limit, target_count=12))
    for name in ("warning", "plain"):
        cases.append(Case(name + ".docx", [put("/body/p[1]", text="dump me")],
                          dump_warning=name == "warning"))
    for i in range(6):
        # Exercise each failure at the beginning, middle and end. A second,
        # different failure must never mask an earlier deferred one.
        for later in ("new", "bad\ttext", "bad\x01text"):
            commands = [cell(j + 1, "cell" if j < i else "new" if j == i else later)
                        for j in range(6)]
            cases.append(Case("protected.docx", commands))
        for ext in ("docx", "xlsx"):
            commands = ([cell(j + 1, f"cell{j}") for j in range(6)] if ext == "docx"
                        else [put(f"/Sheet1/{col}1", bold=True) for col in "ABCDEF"])
            invalid = cell(i+1, "x\ty") if ext == "docx" else put("/Sheet1/A1", bold="invalid")
            cases.append(Case("mixed.docx" if ext == "docx" else "normal.xlsx",
                              [*commands[:i], invalid, *commands[i+1:]]))
            cases.append(Case("mixed.docx" if ext == "docx" else "normal.xlsx",
                              commands, operations=i+1))
        prefix = [put("/metadata", title=f"title{j}") for j in range(i)]
        cases.append(Case("protected.xlsx", [*prefix, put("/Sheet1/B1", bold=True)]))
        cases.append(Case("limit.xlsx", [*prefix, put("/Sheet1/A1", bold=True),
                                         put("/Sheet1/B1", bold=True), put("/Sheet1/C1", bold="bad")]))
    for name in ("bold", "strike", "italic"):
        for sequence in ("F", "FF", "BF", "FB", "ABF", "ABCDEF"):
            cases.append(Case("default.xlsx", [put(f"/Sheet1/{col}1", **{name: True}) for col in sequence]))
    for seed in range(640):
        rng = Random(seed)
        def value() -> str:
            return rng.choice(["", "雪 & ice", "<hi>", " space ", "old1", str(seed), "_x0041_"])
        for word in (True, False):
            meta = [put("/metadata", title=v) for v in ("one", "one", value())]
            groups: list[list[Command]]
            if word:
                doc = rng.choice(["mixed", "multi", "plain", "protected"]) + ".docx"
                groups = [
                    [put(f"/body/p[{j}]", text=rng.choice([f"p{j}", value()])) for j in (1, 2, 3, 1)],
                    [dict(command="add", parent="/body", type="paragraph", props=dict(text=value()))
                     for _ in range(2)],
                    [dict(command="remove", path="/body/p[1]") for _ in range(2)],
                    [put("/body/p[1]", align="right"), put("/body/p[1]/r[1]", bold=True)],
                    meta,
                ]
                if doc != "plain.docx":
                    groups.append([cell(j, rng.choice(["cell", value()])) for j in (1, 2, 3)])
                bad = rng.choice([cell(1, "bad\ttext"), put("/body/p[2]", align="invalid"),
                                  put("/body/p[99]", text="missing")])
            else:
                doc = rng.choice(["normal", "rich", "default", "protected"]) + ".xlsx"
                flag = {rng.choice(["bold", "italic", "strike"]): rng.choice([True, False])}
                groups = [
                    [put(f"/Sheet1/{addr}", **flag) for addr in ("A1", "B1", "F1", "F1")],
                    [put(f"/Sheet1/{addr}", value=value()) for addr in ("A1", "A2", "B1")],
                    [put("/Sheet1/A2", value=seed), put("/Sheet1/A2", value=seed)],
                    [put("/Sheet2/C3", italic=True), put("/Sheet2/D3", italic=True)],
                    meta,
                ]
                bad = rng.choice([put("/Sheet1/C1", italic="notbool"),
                                  put("/Sheet1/A1", value="bad\x01"), put("/Missing/A1", value=42)])
            items = [item for group in rng.sample(groups, 3) for item in group]
            if seed % 3 == 1:
                items.insert(rng.randrange(len(items)+1), bad)
            case = Case(doc, items)
            if seed % 7 == 2:
                case.operations = rng.randrange(1, len(items))
            elif seed % 7 == 4:
                case.snapshots = rng.choice([1, 2000, 4000, 10000] if word else [1, 120000, 200000, 400000])
            elif seed % 7 == 6:
                case.staged = rng.choice([1, 128, 512])
            cases.append(case)
    return cases


def compare(root: Path, binaries: tuple[Path, Path], case: Case) -> tuple[int, str]:
    with tempfile.TemporaryDirectory(dir=root) as tmp:
        folder = Path(tmp)
        batch = folder / "items.json"
        batch.write_text(json.dumps(case.items))
        source = root / case.document
        output = folder / ("result" + source.suffix)
        results = []
        for binary in binaries:
            probe = subprocess.run(
                [binary / "edit_observables", source, batch, folder,
                 str(case.snapshots), str(case.operations), str(case.staged), str(case.expanded)],
                capture_output=True, timeout=120, check=True,
            )
            outputs = {"probe.stdout": probe.stdout, "probe.stderr": probe.stderr}
            for path in folder.iterdir():
                if path != batch:
                    outputs[path.name] = path.read_bytes()
                    path.unlink()
            if case.target_count is not None:
                admitted = case.target_count <= case.expanded
                if not admitted and b"ExpandedTargets limit exceeded" not in probe.stdout:
                    raise AssertionError((case, probe.stdout))
                for owner in ("Auto", "Eager"):
                    for mode in ("Atomic", "edit"):
                        if (f"{owner}-{mode}" in outputs) != admitted:
                            raise AssertionError((case, owner, mode, probe.stdout))
            # The CLI has its own default limits. Reuse the same destination
            # across revisions so that all JSON fields compare literally.
            cli = subprocess.run(
                [binary / "litchi", "batch", source, "--input", batch, "--out", output, "--json"],
                capture_output=True, timeout=120,
            )
            if cli.returncode < 0 or case.dump_warning is not None or case.target_count is not None:
                cli.check_returncode()
            outputs["batch.stdout"] = cli.stdout
            outputs["batch.stderr"] = cli.stderr
            if output.exists():
                outputs["cli"] = output.read_bytes()
                dump = subprocess.run([binary / "litchi", "dump", output],
                                      capture_output=True, timeout=120, check=True)
                outputs["dump.stdout"] = dump.stdout
                outputs["dump.stderr"] = dump.stderr
                if case.dump_warning is not None:
                    # Warnings belong on stderr. The batch must remain readable on stdout.
                    items = json.loads(dump.stdout)
                    if not isinstance(items, list) or not items or bool(dump.stderr) != case.dump_warning:
                        raise AssertionError((case, dump.stdout, dump.stderr))
                    if case.dump_warning:
                        kept_cell = any(
                            item.get("parent") == "/body/tbl[1]/tr[1]/tc[1]/p[1]"
                            and item.get("props", {}).get("text") == "cell" for item in items
                        )
                        if not kept_cell or b"warning[unsupported_property]" not in dump.stderr:
                            raise AssertionError((case, dump.stdout, dump.stderr))
                output.unlink()
            elif cli.returncode == 0:
                raise AssertionError("successful CLI batch omitted its output")
            results.append((outputs, cli.returncode))
        (old, old_rc), (new, rc) = results
        differences = sorted(key for key in old.keys() | new.keys() if old.get(key) != new.get(key))
        if not differences and old_rc == rc:
            return rc, ""
        diff = f"{case!r}\nbatch exit {old_rc} -> {rc}, differences: {differences}"
        for key in differences:
            if key in old and key in new:
                a, b = old[key], new[key]
                pos = next((i for i, (x, y) in enumerate(zip(a, b)) if x != y), min(len(a), len(b)))
                diff += f"\n{key} byte {pos}: {a[pos:pos+128]!r} -> {b[pos:pos+128]!r}"
        return rc, diff


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("baseline", type=Path)
    parser.add_argument("candidate", type=Path)
    parser.add_argument("scratch", type=Path)
    parser.add_argument("--jobs", type=int, default=4)
    args = parser.parse_args()
    suite = cases()
    failed = refused = 0
    with tempfile.TemporaryDirectory(dir=args.scratch) as tmp:
        root = Path(tmp)
        fixtures(root)
        with ThreadPoolExecutor(max_workers=args.jobs) as pool:
            for index, (rc, diff) in enumerate(pool.map(
                lambda case: compare(root, (args.baseline, args.candidate), case), suite
            )):
                refused += int(rc != 0)
                if diff:
                    failed += 1
                    print(index, diff, flush=True)
    print(f"{len(suite)} batches, {refused} CLI refusals, {failed} differences")
    if failed:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
