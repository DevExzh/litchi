"""Check RTF edits using LibreOffice's DOCX export as an independent reader.

Set LITCHI_CLI and SOFFICE to the executables to use. Run with
python3 -m unittest tools.test_rtf_hyperlink_reopen.
"""

import itertools
import json
import os
import re
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

CLI = os.environ.get("LITCHI_CLI") or shutil.which("litchi")
OFFICE = os.environ.get("SOFFICE") or shutil.which("soffice")
URL = "https://old.example/test"
LINK = "/body/p[1]/hyperlink[1]"
WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def exported_link(path):
    with ZipFile(path) as doc:
        tree = ET.fromstring(doc.read("word/document.xml"))
        relationships = ET.fromstring(doc.read("word/_rels/document.xml.rels"))
    targets = {item.get("Id"): item.get("Target") for item in relationships}
    link = tree.find(f".//{WORD}hyperlink")
    if link is None:
        # Writer sometimes retains an address and bookmark as a field.
        instruction = "".join(node.text or "" for node in tree.iter(WORD + "instrText"))
        match = re.search(r'HYPERLINK\s+"([^"]+)"', instruction)
        if match is None:
            raise AssertionError(f"missing exported hyperlink in {path}")
        operands = dict(re.findall(r'\\([lot])\s+"([^"]*)"', instruction))
        return {
            "url": match[1],
            "anchor": operands.get("l"),
            "tooltip": operands.get("o"),
            "tgtFrame": operands.get("t"),
            "label": "".join(node.text or "" for node in tree.iter(WORD + "t")).removeprefix("X").removesuffix("Y"),
        }
    return {
        "url": targets[link.attrib[REL + "id"]],
        "anchor": link.get(WORD + "anchor"),
        "tooltip": link.get(WORD + "tooltip"),
        "tgtFrame": link.get(WORD + "tgtFrame"),
        "label": "".join(link.itertext()),
    }


def cases():
    for address in (URL, f'"{URL}"'):
        for line_break in ("\r", "\n", "\r\n", "\r\n\r\n"):
            for controls in (r"\uc2", "\\uc0\r\n\\uc2"):
                yield address + line_break + controls, "tooltip", "Café", False
        for controls in (r"\uc2", r"\uc0\uc3", r"\uc2 \uc1"):
            yield address + controls, "tooltip", "Café", False
    for tail in (r"\uc2", r"\uc2 ", r"\uc0\uc3", r" \uc2", r" \uc2\uc1  "):
        for old_tip in ('"Old"', "Old"):
            yield f'"{URL}"' + r' \\o ' + old_tip + tail, "tooltip", "Café", False
    for control in (r"\uc0 ", r"\uc2 ", r"\uc1\uc3 "):
        for position in range(3):
            words = [f'"{URL}"', r"\\o", '"Old"']
            words[position] = control + words[position]
            yield " ".join(words), "tooltip", "Café", False
    for separator in ("\t", " \t", "\t ", " \t "):
        yield f'"{URL}"{separator}' + r'\\o "Old"', "tooltip", "New tip", False
        yield f'"{URL}"' + r' \\o' + separator + '"Old"', "tooltip", "New tip", False
    for padding in (" ", "  ", "\r\n", " \r\n "):
        for tip in ("", r' \\o "Old"', r" \\o Old"):
            yield f'"{URL}"{tip}{padding}', "tooltip", "New tip", False
    yield f'"{URL}"' + r' \\o "Old"' + "\t", "tooltip", "New tip", False
    for pad in ("\t", "\t ", " \t \r\n "):
        yield f'"{URL}"' + r' \\o "Old"' + pad, "tooltip", "", False
    for switch in "OTL":
        yield f'"{URL}" \\\\{switch} "{URL}"', "tooltip", "Private tip", False
    yield f'"{URL}"', "tooltip", "New tip", True
    yield f'"{URL}" \\\\o "Keep"', "url", "https://new.example/test", True
    yield f'"{URL}" \\\\o "Keep" \\\\l "Anchor"', "anchor", "New", False
    yield f'"{URL}" \\\\o "Keep"', "anchor", "New", False
    yield f'"{URL}" \\\\o "Keep"', "tgtFrame", "Other", False
    yield f'"{URL}" \\\\l "Mark" \\\\t "Frame"', "tgtFrame", "Other", True
    for quote in ('"', ""):
        def operand(value):
            return quote + value + quote

        switches = [r"\\l " + operand("Mark"), r"\\t " + operand("Frame"),
                    r"\\n", r"\\o " + operand("Keep")]
        for order in itertools.permutations(switches):
            yield " ".join([operand(URL), *order]), "anchor", "New", False


    for gap in (r"\uc2 ", r"\uc0 ", r"\uc1", r"\uc2  ", "\r\n", "  "):
        yield f'"{URL}"{gap}' + r'\\o "Old"', "tooltip", "New", False
    for suffix in ("", r' \\l "Mark"', r' \\o "Keep"'):
        for value in ("https://new.example/y#Part", "https://new.example/a "):
            yield f'"{URL}"{suffix}', "url", value, False
    for value in (" leading", "trailing ", "one  two", 'a"b', "a\\b", "a\tb"):
        yield f'"{URL}"', "tooltip", value, False
    yield f'"{URL}"', "anchor", "Mark", True
    yield f'"{URL}"', "tgtFrame", "_blank", True
    yield f'"{URL}"', "tooltip", "Café", True
    yield f'"{URL}"' + r' \\o "Old"', "tooltip", "", True
    yield f'"{URL}"' + r' \\l "Mark"', "anchor", "New", True
    yield f'"{URL}"' + r' \\l "Mark" \\t "Frame"', "anchor", "New", True
    for address in (
        "page.rtf?download=1", "page.rtf%3Fdownload=1", "../page.rtf",
        "file:///docs/page.rtf?download=1", "file:///docs/page.rtf%3Fdownload=1",
        "file:///docs/page.rtf", "ftp://example.org/doc", "//example.org/doc",
    ):
        yield f'"{URL}"', "url", address, False
    for address in (
        "http://example.org/doc", "mailto:fred@example.org?subject=One%20Two",
        "https://safe.example/page.rtf?download=1", "https://safe.example/page.rtf%3Fdownload=1",
    ):
        yield f'"{URL}"', "url", address, True
    yield f'"{URL}"', "anchor", "A" * 41, False
    for invalid in ("\ufffe", "\uffff"):
        yield f'"{URL}"', "tooltip", "T" + invalid, False


@unittest.skipUnless(CLI and OFFICE, "requires the Litchi CLI and LibreOffice")
class HyperlinkReopen(unittest.TestCase):
    def test_operands_and_effective_destination(self):
        cli, office = CLI, OFFICE
        if cli is None or office is None:
            self.skipTest("requires the Litchi CLI and LibreOffice")
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp).resolve()
            pairs = []
            for index, (code, key, value, writable) in enumerate(cases()):
                before = folder / f"before{index}.rtf"
                after = folder / f"after{index}.rtf"
                before.write_text(r"{\rtf1\ansi\pard X{\field{\*\fldinst HYPERLINK "
                                  + code + r"}{\fldrslt Label}}Y\par}", encoding="ascii")
                shutil.copyfile(before, after)
                result = subprocess.run(
                    [cli, "--json", "set", after, LINK, "--prop", f"{key}={value}"],
                    capture_output=True, timeout=120,
                )
                with self.subTest(instruction=code):
                    if writable:
                        self.assertEqual(result.returncode, 0, result.stderr)
                    else:
                        self.assertNotEqual(result.returncode, 0)
                        self.assertIn(b"unsupported_capability", result.stdout + result.stderr)
                        self.assertEqual(before.read_bytes(), after.read_bytes())
                    # Also check operands which Writer can omit on export.
                    def native(path):
                        return json.loads(subprocess.check_output(
                            [cli, "--json", "get", path, LINK], timeout=120
                        ))["format"]

                    expected = native(before)
                    if writable:
                        if value:
                            expected[key] = value
                        else:
                            expected.pop(key, None)
                    self.assertEqual(native(after), expected)
                pairs.append((before, after, key, value, writable, URL))

            subprocess.run(
                [office, "--headless", "-env:UserInstallation=" + (folder / "profile").as_uri(),
                 "--convert-to", "docx", "--outdir", folder, *folder.glob("*.rtf")],
                check=True, capture_output=True, timeout=120,
            )
            for before, after, key, value, writable, address in pairs:
                with self.subTest(source=before.name):
                    expected = exported_link(before.with_suffix(".docx"))
                    if writable:
                        self.assertEqual(expected["url"], address)
                        expected[key] = value or None
                    self.assertEqual(exported_link(after.with_suffix(".docx")), expected)


    def test_fixed_clock_fields_and_recalculated_fields(self):
        cli, office = CLI, OFFICE
        if cli is None or office is None:
            self.skipTest("requires the Litchi CLI and LibreOffice")
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp).resolve()
            fixed = {"DATE": "7/7/07", "TIME": "23:51:32"}
            for name in (*fixed, "PAGE", "NUMPAGES", "SECTIONPAGES", "CREATEDATE",
                         "SAVEDATE", "PRINTDATE", "UNKNOWN"):
                with self.subTest(field=name):
                    path = folder / f"{name}.rtf"
                    source = (r"{\rtf1\ansi\lang1033\pard A{\field{\*\fldinst " + name
                              + r"}{\fldrslt " + fixed.get(name, "7") + r"}}B\par}")
                    path.write_text(source, encoding="ascii")
                    result = subprocess.run(
                        [cli, "--json", "set", path, "/field[1]", "--prop", "fldLock=true"],
                        capture_output=True, timeout=120,
                    )
                    if name in fixed:
                        self.assertEqual(result.returncode, 0, result.stderr)
                    else:
                        self.assertNotEqual(result.returncode, 0)
                        self.assertIn(b"unsupported_capability", result.stdout + result.stderr)
                        self.assertEqual(path.read_text(encoding="ascii"), source)
            subprocess.run(
                [office, "--headless", "-env:UserInstallation=" + (folder / "profile").as_uri(),
                 "--convert-to", "docx", "--outdir", folder, *folder.glob("*.rtf")],
                check=True, capture_output=True, timeout=120,
            )
            for name, value in fixed.items():
                with self.subTest(export=name), ZipFile(folder / f"{name}.docx") as doc:
                    tree = ET.fromstring(doc.read("word/document.xml"))
                    locks = [node.get(WORD + "fldLock") for node in tree.iter(WORD + "fldChar")
                             if node.get(WORD + "fldCharType") == "begin"]
                    self.assertEqual(locks, ["true"])
                    text = "".join(node.text or "" for node in tree.iter(WORD + "t"))
                    self.assertEqual(text, "A" + value + "B")
