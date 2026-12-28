"""Review the paths returned by query through the CLI and Python entry points."""

import io
import json
import os
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path

from _support import L
from litchi_py import BatchMode, File, FileFormat
from litchi_py.types import SetItem

CLI = os.environ.get("LITCHI_CLI")


def document() -> File:
    """All reviewable marker kinds, each with an independent position."""
    def mark(tag: str, number: int, content: str = "", extra: str = "") -> str:
        head = f'<w:{tag} w:id="{number}" w:author="Ada" w:date="2025-06-01T12:00:00Z"{extra}'
        return f"{head}>{content}</w:{tag}>" if content else f"{head}/>"

    def move(tag: str, number: int) -> str:
        start = mark(tag + "RangeStart", number, extra=' w:name="step"')
        wrapper = mark(tag, number + 1, "<w:r><w:t>move</w:t></w:r>")
        return start + wrapper + f'<w:{tag}RangeEnd w:id="{number}"/>'

    def row(tag: str, number: int) -> str:
        return f'<w:tr><w:trPr>{mark(tag, number)}</w:trPr><w:tc><w:p/></w:tc></w:tr>'

    def cell(tag: str, number: int) -> str:
        return f'<w:tc><w:tcPr>{mark(tag, number)}</w:tcPr><w:p/></w:tc>'

    body = f'''<w:p>{mark("ins", 1, "<w:r><w:t>new</w:t></w:r>")}
        {mark("del", 2, "<w:r><w:delText>old</w:delText></w:r>")}</w:p>
        <w:p><w:pPr><w:rPr>{mark("ins", 3)}</w:rPr></w:pPr></w:p><w:p/>
        <w:p><w:pPr><w:rPr>{mark("del", 4)}</w:rPr></w:pPr></w:p><w:p/>
        <w:p><w:pPr>{mark("pPrChange", 5, "<w:pPr/>")}</w:pPr>
        <w:r><w:rPr>{mark("rPrChange", 6, "<w:rPr/>")}</w:rPr><w:t>word</w:t></w:r></w:p>
        <w:p>{move("moveFrom", 7)}{move("moveTo", 9)}</w:p>
        <w:p><w:pPr><w:numPr><w:numId w:val="1"/>{mark("ins", 11)}</w:numPr></w:pPr>
        <w:r><w:fldChar w:fldCharType="begin">{mark("numberingChange", 12, extra=' w:original="1."')}</w:fldChar></w:r>
        <w:r><w:instrText> LISTNUM </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>2.</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
        <w:tbl><w:tblPr>{mark("tblPrChange", 13, "<w:tblPr/>")}</w:tblPr>
        <w:tblGrid><w:gridCol w:w="2000"/><w:tblGridChange w:id="14"><w:tblGrid/></w:tblGridChange></w:tblGrid>
        {row("ins", 15)}{row("del", 16)}<w:tr>
        <w:tblPrEx>{mark("tblPrExChange", 17, "<w:tblPrEx/>")}</w:tblPrEx>
        <w:trPr>{mark("trPrChange", 18, "<w:trPr/>")}</w:trPr>
        {cell("cellIns", 19)}{cell("cellDel", 20)}
        <w:tc><w:tcPr>{mark("cellMerge", 21, extra=' w:vMerge="rest" w:vMergeOrig="cont"')}
        {mark("tcPrChange", 22, "<w:tcPr/>")}</w:tcPr><w:p/></w:tc></w:tr></w:tbl>
        <w:sectPr>{mark("sectPrChange", 23, "<w:sectPr/>")}</w:sectPr>'''
    xml = (f'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
           f'<w:body>{body}</w:body></w:document>')
    data = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(L.create(FileFormat.Docx).to_bytes())) as source, \
            zipfile.ZipFile(data, "w") as target:
        for name in source.namelist():
            target.writestr(name, xml if name == "word/document.xml" else source.read(name))
    return L.open_bytes(data.getvalue())


def review(path: str) -> SetItem:
    return {"command": "set", "path": path, "props": {"action": "accept"}}


class RevisionPaths(unittest.TestCase):
    def test_python_native_paths(self) -> None:
        file = document()
        markers = file.query("revision")
        self.assertEqual(len(markers), 21)
        for marker in markers:
            path = str(marker["format"]["nativePath"])
            with self.subTest(path=path):
                self.assertEqual(file.get(path, 0), marker)
                expected = file.set(marker["path"], {"action": "accept"}).to_bytes()
                self.assertEqual(file.set(path, {"action": "accept"}).to_bytes(), expected)
                for mode in (BatchMode.Atomic, BatchMode.BestEffort):
                    commit = file.batch([review(path)], mode=mode)
                    self.assertEqual(commit.file.to_bytes(), expected)
                    assert commit.patch is not None
                    self.assertEqual(commit.patch.inverse().apply(commit.file).to_bytes(), file.to_bytes())
                with file.edit() as tx:
                    self.assertEqual(tx.get(path, 0), marker)
                    tx.set(path, {"action": "accept"})
                self.assertEqual(tx.commit().file.to_bytes(), expected)

    def test_stale_path_reports_the_failed_item(self) -> None:
        file = document()
        first = "/body/p[1]/ins[1]"
        items = [review(first), review(first), review("/body/p[1]/del[1]")]
        with self.assertRaises(L.PathError) as failure:
            file.batch(items)
        self.assertEqual(failure.exception.item, 1)
        self.assertIn(first, str(failure.exception))
        result = file.batch(items, mode=BatchMode.BestEffort)
        assert result.results is not None
        self.assertEqual([r.success for r in result.results], [True, False, True])
        self.assertIn(first, result.results[1].error or "")
        self.assertEqual(len(result.file.query("revision")), 19)

    @unittest.skipUnless(CLI, "set LITCHI_CLI to check native paths in the CLI")
    def test_cli_native_paths(self) -> None:
        assert CLI
        file = document()
        with tempfile.TemporaryDirectory() as directory:
            original = Path(directory) / "original.docx"
            original.write_bytes(file.to_bytes())
            edited = Path(directory) / "edited.docx"
            markers = json.loads(subprocess.check_output([CLI, "query", original, "revision", "--json"]))["results"]
            self.assertEqual(len(markers), 21)
            for marker in markers:
                path = marker["format"]["nativePath"]
                with self.subTest(path=path):
                    node = subprocess.check_output([CLI, "get", original, path, "--depth", "0", "--json"])
                    self.assertEqual(json.loads(node), marker)
                    expected = file.set(marker["path"], {"action": "accept"}).to_bytes()
                    for command in (["set", str(original), path, "--prop", "revision.action=accept"],
                                    ["batch", str(original), "--commands", json.dumps([review(path)])],
                                    ["batch", str(original), "--commands", json.dumps([review(path)]), "--best-effort"]):
                        subprocess.run([CLI, *command, "--out", edited], check=True, capture_output=True)
                        self.assertEqual(edited.read_bytes(), expected)
