# pyright: reportPrivateUsage=false
# The sync checks read the private Rust tables and enum registry on purpose.
"""The Python vocabularies equal their Rust sources.

* Every ``enum.Enum`` of ``litchi_py._enums`` has exactly the values, in the
  same order, of the Rust table the extension converts it with
  (``_native._vocabularies()``). The ``ErrorCode`` and ``ViewMode`` tables
  come from ``litchi::Code::ALL`` and ``litchi::view::Mode::ALL``, so a code
  or mode Rust adds fails here until Python has it.
* ``ErrorCode`` also equals the wire spellings ``Code::as_str`` writes in
  ``crates/litchi-ops/src/error.rs``, read from the source.
* ``ErrorCodeName``, ``FormatName`` and ``ViewModeName`` (the ``Literal``
  aliases of JSON results) have their enum's values.
* ``litchi_py/vocabulary.py`` and the generated ``add`` overloads of
  ``_native.pyi`` are what ``scripts/generate_vocabulary.py`` writes from
  the registry today.
"""

from __future__ import annotations

import enum
import importlib.util
import re
import sys
import typing
import unittest
from types import ModuleType

from _support import CRATE_DIR, REPO_ROOT, L
from litchi_py import _enums, types

GENERATOR = CRATE_DIR / "scripts" / "generate_vocabulary.py"
ERROR_RS = REPO_ROOT / "crates" / "litchi-ops" / "src" / "error.rs"


def generator() -> ModuleType:
    spec = importlib.util.spec_from_file_location("generate_vocabulary", GENERATOR)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


class EnumSyncTests(unittest.TestCase):
    def test_every_enum_equals_its_rust_table(self) -> None:
        tables = L._native._vocabularies()
        self.assertEqual(
            set(tables) - {"VerbName"}, {vocabulary.__name__ for vocabulary in _enums.ENUMS}
        )
        for vocabulary in _enums.ENUMS:
            with self.subTest(enum=vocabulary.__name__):
                values = [member.value for member in vocabulary]
                self.assertEqual(values, tables[vocabulary.__name__])

    def test_error_codes_equal_the_rust_source(self) -> None:
        source = ERROR_RS.read_text(encoding="utf-8")
        body = source.split("pub const fn as_str(self) -> &'static str {", 1)[1].split("\n    }", 1)[0]
        spellings = re.findall(r'Self::\w+ => "(\w+)"', body)
        self.assertGreater(len(spellings), 30)
        self.assertEqual([code.value for code in L.ErrorCode], spellings)

    def test_verb_names_equal_the_rust_verbs(self) -> None:
        verbs = L._native._vocabularies()["VerbName"]
        self.assertEqual(sorted(typing.get_args(types.VerbName)), sorted(verbs))

    def test_wire_literals_equal_their_enums(self) -> None:
        pairs: tuple[tuple[object, type[enum.Enum]], ...] = (
            (types.ErrorCodeName, L.ErrorCode),
            (types.FormatName, L.FileFormat),
            (types.ViewModeName, L.ViewMode),
        )
        for alias, vocabulary in pairs:
            with self.subTest(enum=vocabulary.__name__):
                values = [member.value for member in vocabulary]
                self.assertEqual(list(typing.get_args(alias)), values)


class GeneratedVocabularyTests(unittest.TestCase):
    def test_word_cell_borders_keep_spreadsheet_style_literals(self) -> None:
        from litchi_py import vocabulary

        style = typing.get_type_hints(vocabulary.CellProps)["border.all"]
        self.assertIs(typing.get_origin(style), typing.Literal)
        self.assertIn("thin", typing.get_args(style))
        self.assertIs(typing.get_type_hints(vocabulary.DocxCellProps)["border.all"], str)
        writer = typing.get_type_hints(vocabulary.OdfCellProps)
        self.assertIs(writer["border.all"], str)
        self.assertIs(writer["underline"], bool)
        self.assertIn(L.RGBColor, typing.get_args(writer["highlight"]))

    def test_run_highlight_keeps_the_published_literal_type(self) -> None:
        from litchi_py import vocabulary
        published = typing.get_type_hints(vocabulary.RunProps)["highlight"]
        self.assertIs(typing.get_origin(published), typing.Literal)
        self.assertIn("darkMagenta", typing.get_args(published))
        pptx = typing.get_type_hints(vocabulary.PptxRunProps)["highlight"]
        self.assertIn(L.RGBColor, typing.get_args(pptx))

    def test_odf_text_has_rgb_highlights_and_boolean_underlines(self) -> None:
        from litchi_py import vocabulary

        for common, odf in (
            (vocabulary.ParagraphProps, vocabulary.OdfParagraphProps),
            (vocabulary.RunProps, vocabulary.OdfRunProps),
        ):
            published = typing.get_type_hints(common)
            self.assertIs(typing.get_origin(published["highlight"]), typing.Literal)
            self.assertIs(typing.get_origin(published["underline"]), typing.Literal)
            formatting = typing.get_type_hints(odf)
            self.assertIn(L.RGBColor, typing.get_args(formatting["highlight"]))
            self.assertIs(formatting["underline"], bool)

    def test_rtf_highlights_accept_rgb_without_widening_paragraph_props(self) -> None:
        from litchi_py import vocabulary
        published = typing.get_type_hints(vocabulary.ParagraphProps)["highlight"]
        self.assertIs(typing.get_origin(published), typing.Literal)
        for props in (vocabulary.RtfRunProps, vocabulary.RtfParagraphProps):
            highlight = typing.get_type_hints(props)["highlight"]
            self.assertIn(L.RGBColor, typing.get_args(highlight))

    def test_filter_criteria_have_a_key_for_every_xls_column(self) -> None:
        from litchi_py import vocabulary

        props = typing.get_type_hints(vocabulary.AutofilterProps)
        keys = typing.get_args(vocabulary.PropertyKey)
        for column in (0, 1, 255):
            self.assertIs(props[f"criteria{column}"], str)
            self.assertIn(f"criteria{column}", keys)

    def test_generated_files_match_the_registry(self) -> None:
        module = generator()
        stub = module.NATIVE_STUB.read_text(encoding="utf-8")
        vocabulary, regenerated = module.render(module.runtime_schemas(), stub)
        self.assertEqual(
            module.VOCABULARY.read_text(encoding="utf-8"),
            vocabulary,
            "vocabulary.py is stale: run scripts/generate_vocabulary.py",
        )
        self.assertEqual(stub, regenerated, "_native.pyi's add overloads are stale")

    def test_every_registry_element_is_an_element_kind(self) -> None:
        kinds = {kind.value for kind in L.ElementKind}
        for format in L.FileFormat:
            with self.subTest(format=format):
                elements = {element["element"] for element in L.schema(format)["elements"]}
                self.assertEqual(elements - kinds, set())


if __name__ == "__main__":
    unittest.main()
