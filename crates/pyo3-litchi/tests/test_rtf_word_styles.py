"""Check Word's RTF paragraph styles against their WordprocessingML twins."""

from __future__ import annotations

import unittest
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

from _support import L, TEST_DATA

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def word_styles(path: Path) -> dict[str, dict[str, str]]:
    with ZipFile(path) as archive:
        root = ET.fromstring(archive.read("word/styles.xml"))
    styles = {s.attrib[W + "styleId"]: s for s in root.findall(W + "style")}
    result: dict[str, dict[str, str]] = {}
    for style in styles.values():
        if style.get(W + "type") != "paragraph":
            continue
        chain = [style]
        while (parent := chain[-1].find(W + "basedOn")) is not None:
            chain.append(styles[parent.attrib[W + "val"]])
        props: dict[str, str] = {}
        for node in [*root.findall(W + "docDefaults/*"), *reversed(chain)]:
            for group in ("pPr", "rPr"):
                for item in node.findall(W + group + "/*"):
                    name = item.tag.removeprefix(W)
                    if group == "pPr" and name in ("spacing", "ind"):
                        props.update((k.removeprefix(W), v) for k, v in item.attrib.items())
                    else:
                        props[name] = item.attrib.get(W + "val", "1")
        name_tag = style.find(W + "name")
        assert name_tag is not None
        result[name_tag.attrib[W + "val"]] = props
    return result


def normal_paragraph(path: Path) -> bytes:
    # Give every original stylesheet the same editable target. The source
    # bodies include protected content, tables and multi-paragraph groups.
    raw = path.read_bytes().replace(b"\r", b"").replace(b"\n", b"")
    start = raw.index(br"{\stylesheet{") + len(br"{\stylesheet{")
    end = raw.index(br"}}{\*", start) + 2
    normal = raw[start:raw.index(br"\snext", start)]
    return raw[:end] + br"\pard\plain" + normal + br" Sample\par}"


def twips(value: object) -> int:
    return round(float(str(value).removesuffix("pt")) * 20)


class WordParagraphStyles(unittest.TestCase):
    def test_all_paragraph_styles(self) -> None:
        pairs = 0
        for path in sorted((TEST_DATA / "microsoft-office/word").glob("*.rtf")):
            twin = path.with_suffix(".docx")
            if not twin.is_file():
                continue
            pairs += 1
            source = L.open_bytes(normal_paragraph(path))
            for name, expected in word_styles(twin).items():
                with self.subTest(document=path.stem, style=name):
                    changed = source.set("/body/p[1]", {"style": name})
                    p = changed.get("/body/p[1]")["format"]
                    r = changed.get("/body/p[1]/r[1]")["format"]
                    for key, attr in (("spaceBefore", "before"), ("spaceAfter", "after"),
                                      ("indent", "left"), ("rightIndent", "right"),
                                      ("firstLineIndent", "firstLine")):
                        self.assertEqual(twips(p.get(key, 0)), int(expected.get(attr, "0")), key)
                    line = float(str(p.get("lineSpacing", "1x")).removesuffix("x"))
                    self.assertEqual(round(line * 240), int(expected.get("line", "240")))
                    self.assertEqual(p.get("outlineLvl", 9), int(expected.get("outlineLvl", "9")))
                    self.assertEqual(p["align"], expected.get("jc", "left"))
                    self.assertEqual("tabs" in p, "tabs" in expected)
                    self.assertEqual(any(k.startswith("border.") for k in p), "pBdr" in expected)
                    for key in ("keepNext", "keepLines", "pageBreakBefore", "contextualSpacing"):
                        self.assertEqual(p.get(key, False), expected.get(key) == "1", key)
                    for key, attr in (("bold", "b"), ("italic", "i"), ("bold.cs", "bCs"),
                                      ("italic.cs", "iCs"), ("noproof", "noProof")):
                        self.assertEqual(r.get(key, False), expected.get(attr) == "1", key)
                    self.assertEqual(r.get("kern", 0), int(expected.get("kern", "0")))
                    self.assertEqual(twips(r["size"]), 10 * int(expected["sz"]))
                    self.assertEqual(twips(r["size.cs"]), 10 * int(expected["szCs"]))
                    self.assertEqual(twips(r["charSpacing"]), int(expected.get("spacing", "0")))
        self.assertGreaterEqual(pairs, 12)
