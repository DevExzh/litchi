"""Check that moving a wire codec never opens a semantic API boundary."""

import importlib
import inspect
import re
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from tools.crate_boundaries import common, iwa_codecs, keynote, numbers
from tools.crate_boundary_fixtures import copy_numbers_table_merge_reader_fixture


class IwaCodecBoundaryTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)

    def copy_sources(self, *paths):
        for path in paths:
            destination = self.root / path
            destination.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(common.ROOT / path, destination)

    def assert_rejected(self, audit, path, declaration, reason):
        self.assertEqual(audit(self.root), [])
        with (self.root / path).open("a", encoding="utf-8") as source:
            source.write(f"\n{declaration}\n")
        failures = audit(self.root)
        self.assertTrue(any(reason in msg for msg in failures), failures)

    def test_numbers_names_facade_rejects_grouped_metadata_reexport(self):
        library = self.root / numbers.NUMBERS_NAMES_EXPORT_SOURCES[0]
        library.parent.mkdir(parents=True)
        library.write_text(
            "pub use litchi_iwa_codecs::{package::media::DecodeOptions, "
            "package::metadata::Batch};\n",
            encoding="utf-8",
        )
        failures = numbers.audit_numbers_names_facade_source_topology(self.root)
        self.assertTrue(
            any("package-metadata codec type Batch" in msg for msg in failures), failures
        )

    def test_numbers_names_require_plain_metadata_imports(self):
        owner = self.root / numbers.NUMBERS_NAMES_PACKAGE_SOURCE
        owner.parent.mkdir(parents=True)
        route = (
            "use litchi_iwa_codecs::package::metadata::rewrite_package_metadata_save_tokens;\n"
            "fn rewrite_names() { rewrite_package_metadata_save_tokens(); }\n"
        )
        for extra in [
            "use litchi_iwa_codecs::package::metadata as reg;\n"
            "pub use self::{reg::Batch, reg::RemovalBatch};",
            "use litchi_iwa_codecs::package::metadata as reg;\n"
            "use reg::Batch as Inner;\npub type Exposed<'a> = Inner<'a>;",
            "use litchi_iwa_codecs::package::metadata::*;\npub type Exposed<'a> = Batch<'a>;",
            "use litchi_iwa_codecs::package::metadata::Batch;\npub use self::Batch;",
            "use litchi_iwa_codecs::package::metadata::Batch;\nuse self::Batch as Inner;",
            "use litchi_iwa_codecs::package::metadata::{self as registry, SaveTokenBatch};",
            "use litchi_iwa_codecs::package::metadata::Batch as _;",
            "use litchi_iwa_codecs::package::metadata;",
            "use litchi_iwa_codecs::package::*;",
            "use litchi_iwa_codecs as codecs;\nuse codecs::package::metadata as reg;",
            "pub(crate) use litchi_iwa_codecs::package::metadata::Batch;",
            "mod child {\nuse litchi_iwa_codecs::package::metadata::Batch;\n}",
            "fn helper() { use litchi_iwa_codecs::package::metadata::Batch; }",
            "use litchi_iwa_codecs :: r#package :: metadata :: Batch as Other;",
            "fn helper() { let rewrite_package_metadata_save_tokens = || (); }",
            "fn helper() { fn rewrite_package_metadata_save_tokens() {} }",
        ]:
            owner.write_text(extra + "\n" + route, encoding="utf-8")
            for audit in (
                numbers.audit_numbers_names_facade_source_topology,
                numbers.audit_numbers_names_save_token_publication_source_topology,
            ):
                with self.subTest(extra=extra, audit=audit.__name__):
                    errors = audit(self.root)
                    self.assertIn("use litchi_iwa_codecs::package::metadata::Item;", " ".join(errors))

    def test_numbers_names_require_a_direct_save_token_call(self):
        owner = self.root / numbers.NUMBERS_NAMES_PACKAGE_SOURCE
        owner.parent.mkdir(parents=True)
        rewrite = "rewrite_package_metadata_save_tokens"
        for imports, call in [
            ("use litchi_iwa_codecs::{numbers::names as names_codec, "
             "package::metadata::{SaveTokenBatch, rewrite_package_metadata_save_tokens}};", rewrite),
            ("use litchi_iwa_codecs::package::metadata as registry;", f"metadata::{rewrite}"),
            (f"use litchi_iwa_codecs::package::metadata as reg; use reg::{rewrite} as save;", "save"),
            ("fn helper() { use litchi_iwa_codecs::{package::media::DecodeOptions, "
             "package::metadata::rewrite_package_metadata_save_tokens as save}; "
             "let _ = save; }\nfn save() {}", "save"),
            ("use litchi_iwa_codecs::{package::media::DecodeOptions, package::metadata::*};\n"
             "fn rewrite_package_metadata_save_tokens() {}", rewrite),
            (f"use litchi_iwa_codecs::package::metadata::*; use other::{rewrite};", rewrite),
            (f"make!({rewrite}() => use litchi_iwa_codecs::package::metadata::{rewrite};);", rewrite),
            (f"make![x use litchi_iwa_codecs::package::metadata::{rewrite};];", rewrite),
        ]:
            with self.subTest(imports=imports):
                owner.write_text(
                    f"{imports}\nfn rewrite_names() {{ {call}(); }}\n", encoding="utf-8"
                )
                errors = numbers.audit_numbers_names_save_token_publication_source_topology(self.root)
                self.assertTrue(any("does not call" in msg for msg in errors), errors)
                self.assertIn("use litchi_iwa_codecs::package::metadata::Item;", " ".join(errors))

    def test_numbers_names_ignore_test_only_metadata_imports(self):
        owner = self.root / numbers.NUMBERS_NAMES_PACKAGE_SOURCE
        owner.parent.mkdir(parents=True)
        owner.write_text(
            "#[cfg(test)]\nmod tests { use litchi_iwa_codecs::package::metadata::Batch as Document; }\n"
            "pub struct Document;\n"
            "use litchi_iwa_codecs::package::metadata::rewrite_package_metadata_save_tokens;\n"
            "fn rewrite_names() { rewrite_package_metadata_save_tokens(); }\n",
            encoding="utf-8",
        )
        self.assertEqual(numbers.audit_numbers_names_facade_source_topology(self.root), [])
        self.assertEqual(
            numbers.audit_numbers_names_save_token_publication_source_topology(self.root), []
        )

    def test_numbers_names_publication_does_not_borrow_another_files_import(self):
        owner = self.root / numbers.NUMBERS_NAMES_PACKAGE_SOURCE
        helper = self.root / numbers.NUMBERS_NAMES_PUBLICATION_HELPER_ROOT / "other.rs"
        helper.parent.mkdir(parents=True)
        helper.write_text(
            "use litchi_iwa_codecs::package::metadata::rewrite_package_metadata_save_tokens;\n",
            encoding="utf-8",
        )
        owner.write_text(
            "fn rewrite_names() { rewrite_package_metadata_save_tokens(); }\n",
            encoding="utf-8",
        )
        failures = numbers.audit_numbers_names_save_token_publication_source_topology(self.root)
        self.assertTrue(any("does not call" in msg for msg in failures), failures)

    def test_numbers_merge_reader_rejects_codec_import(self):
        copy_numbers_table_merge_reader_fixture(self.root)
        self.assert_rejected(
            numbers.audit_numbers_table_merge_reader_source_topology,
            numbers.NUMBERS_TABLE_MERGE_READER_SOURCE,
            "use litchi_iwa_codecs::text::hyperlink;",
            "exact numbers_names_codec import",
        )

    def test_numbers_merge_writer_rejects_codec_import(self):
        self.copy_sources(
            numbers.IWA_NUMBERS_WIRE_TABLE_MERGES_SOURCE,
            numbers.IWA_NUMBERS_WIRE_TABLE_MERGE_WRITER_SOURCE,
        )
        self.assert_rejected(
            numbers.audit_iwa_numbers_wire_table_merge_writer_source_topology,
            numbers.IWA_NUMBERS_WIRE_TABLE_MERGE_WRITER_SOURCE,
            "use litchi_iwa_codecs::text::hyperlink;",
            "only the narrow formula codec",
        )

    def test_keynote_physical_sort_rejects_codec_glob(self):
        self.copy_sources(
            keynote.KEYNOTE_SLIDE_TABLE_PHYSICAL_SORT_OWNER_SOURCE,
            keynote.KEYNOTE_SLIDE_TABLE_PHYSICAL_SORT_SEMANTIC_SOURCE,
            keynote.KEYNOTE_SLIDE_TABLE_SORT_SELECTOR_SOURCE,
            *keynote.KEYNOTE_SLIDE_TABLE_PHYSICAL_SORT_EXPORT_SOURCES,
        )
        self.assert_rejected(
            keynote.audit_keynote_slide_table_physical_sort_facade_source_topology,
            keynote.KEYNOTE_SLIDE_TABLE_PHYSICAL_SORT_EXPORT_SOURCES[1],
            "pub use litchi_iwa_codecs::*;",
            "glob re-export",
        )

    def test_schema_crate_denials_cover_the_codec_crate(self):
        # Probe crate-wide rules. Exact required imports of individual schema
        # items still have to name their real owner.
        for source in Path(common.__file__).parent.glob("*.py"):
            module = importlib.import_module(f"tools.crate_boundaries.{source.stem}")
            for name, rule in vars(module).items():
                with self.subTest(module=source.stem, rule=name):
                    if isinstance(rule, re.Pattern):
                        for probe in ("{}", "{}::Item", "use {}::text::hyperlink;", "pub use {}::*;"):
                            if rule.search(probe.format("litchi_iwa_protos")):
                                self.assertRegex(probe.format("litchi_iwa_codecs"), rule)
                    elif isinstance(rule, (tuple, list, set, frozenset)):
                        for separator in ("-", "_"):
                            prefix = f"litchi{separator}iwa{separator}"
                            if prefix + "protos" in rule:
                                self.assertIn(prefix + "codecs", rule)

    def test_all_views_from_each_role_are_reviewed(self):
        roles = (
            "src/lib.rs structural\n"
            "src/one.rs lazy buffa_a_generated buffa_b_generated\n"
            "src/two.rs bounded buffa_b_generated\n"
        )
        self.assertEqual(common.iwa_codec_views(roles), {"buffa_a_generated", "buffa_b_generated"})

    def test_codec_checks_follow_shared_leaf_modules(self):
        codec = self.root / "codec.rs"
        codec.write_text('#[path = "shared.rs"]\nmod wire;\n', encoding="utf-8")
        (self.root / "shared.rs").write_text("fn read_wire() {}", encoding="utf-8")
        self.assertIn("fn read_wire()", common.iwa_codec_source(codec))

    def test_codec_checks_follow_the_common_input_reader(self):
        family = self.root / "pages"
        family.mkdir()
        codec = family / "body.rs"
        codec.write_text('#[path = "../input.rs"]\nmod input;\n', encoding="utf-8")
        (self.root / "input.rs").write_text("fn take_varint() {}", encoding="utf-8")
        self.assertIn("fn take_varint()", common.iwa_codec_source(codec))

    def test_codec_checks_follow_crate_wire_readers_used_by_children(self):
        root = self.root / "src"
        family = root / "pages"
        (family / "body").mkdir(parents=True)
        codec = family / "body.rs"
        codec.write_text("mod wire;", encoding="utf-8")
        (family / "body" / "wire.rs").write_text(
            "use crate::input::take_varint;\nuse crate::scalar::canonical_bool;", encoding="utf-8"
        )
        (root / "input.rs").write_text("fn take_varint() {}", encoding="utf-8")
        (root / "scalar.rs").write_text("fn canonical_bool() {}", encoding="utf-8")
        source = common.iwa_codec_source(codec)
        self.assertEqual(source.count("fn take_varint()"), 1)
        self.assertEqual(source.count("fn canonical_bool()"), 1)

    def test_split_codec_checks_include_children_and_keep_oracles_gated(self):
        codec = self.root / "codec.rs"
        codec.write_text("mod read;\n#[cfg(test)]\nmod tests;\n", encoding="utf-8")
        children = self.root / "codec"
        children.mkdir()
        (children / "read.rs").write_text("fn read_payload() {}", encoding="utf-8")
        (children / "tests.rs").write_text("fn oracle() {}", encoding="utf-8")
        source = common.iwa_codec_source(codec)
        self.assertIn("fn oracle()", source)
        production = common._mask_rust_cfg_test_items(source)
        self.assertIn("fn read_payload()", production)
        self.assertNotIn("fn oracle()", production)

    def test_comment_reply_coverage_survives_line_comments_in_sibling_tests(self):
        self.assertEqual(
            numbers.audit_numbers_table_cell_comment_reply_codec_rewrite_source_topology(), []
        )

    def test_only_schema_and_codec_crates_can_import_generated_views(self):
        view = min(common.IWA_CODEC_EXPOSED_VIEWS)
        statement = f"use litchi_iwa_protos::{view} as projection;\n"
        forbidden = [
            "litchi-iwa-text-wire/src/text/number_attachment.rs",
            "litchi-pages/tests/document.rs",
            "litchi-numbers/benches/read.rs",
            "litchi-keynote/examples/drawable.rs",
            "litchi-keynote/fuzz/fuzz_targets/drawable.rs",
            "litchi/build.rs",
            "pyo3-litchi/src/lib.rs",
        ]
        for path in forbidden + ["litchi-iwa-codecs/src/lib.rs", "litchi-iwa-protos/src/lib.rs"]:
            source = self.root / "crates" / path
            source.parent.mkdir(parents=True, exist_ok=True)
            source.write_text(statement, encoding="utf-8")
        violations = iwa_codecs.audit_iwa_generated_view_imports(self.root)
        self.assertEqual(len(violations), len(forbidden), violations)
        for path in forbidden:
            self.assertTrue(any(str(Path(path)) in message for message in violations), path)

    def test_schema_projections_are_checked_without_a_formula_codec(self):
        from tools import check_crate_boundaries as boundaries

        self.assertIn("+ audit_iwa_schema_projections()", inspect.getsource(boundaries.main))
        self.copy_sources(common.IWA_PROTOS_FACADE_SOURCE)
        audit = iwa_codecs.audit_iwa_schema_projections
        self.assertEqual(audit(self.root), [])
        schema = self.root / common.IWA_PROTOS_FACADE_SOURCE
        source = schema.read_text(encoding="utf-8")
        for extra in (
            "#[doc(hidden)]\npub mod buffa_unlisted_generated {}",
            "pub use buffa_formula_generated as projection;",
        ):
            schema.write_text(source + extra, encoding="utf-8")
            self.assertTrue(audit(self.root), extra)

    def test_schema_rejects_grouped_projection_exports(self):
        self.copy_sources(common.IWA_PROTOS_FACADE_SOURCE)
        schema = self.root / common.IWA_PROTOS_FACADE_SOURCE
        source = schema.read_text(encoding="utf-8")
        for export in (
            "pub use self::{\n    buffa_archive_header_generated as archive,\n"
            "    buffa_formula_generated as projection,\n};",
            "pub use self::{Message as Other, /* ; } */ buffa_formula_generated::{\n"
            "    self as projection, // ;\n    LitchiIwaFormulaProjection::{FormulaArchive},\n}};",
            "pub use {crate::{Message as Other, r#buffa_formula_generated as view}};",
        ):
            with self.subTest(export=export):
                schema.write_text(source + export, encoding="utf-8")
                line = source.count("\n") + 1
                self.assertEqual(
                    iwa_codecs.audit_iwa_schema_projections(self.root),
                    [f"schema re-exports a generated view: {common.IWA_PROTOS_FACADE_SOURCE}:{line}"],
                )

    def test_projection_imports_track_only_the_generated_branches(self):
        imports = (
            "use self::{buffa_formula_generated::{self as inner,\n"
            "    LitchiIwaFormulaProjection::{FormulaArchive as Record}},\n"
            "    Message as Ordinary};\n"
        )
        views = common.IWA_CODEC_EXPOSED_VIEWS
        leaks = common._rust_root_generated_public_leaks
        for export in (
            "pub use self::{inner as exposed};",
            "pub type Exposed = Record;",
            "use inner as next; pub use next as exposed;",
        ):
            with self.subTest(export=export):
                self.assertEqual(leaks(imports + export, views), (4,))
        self.assertEqual(leaks("pub use self::Record as Exposed;\n" + imports, views), (1,))
        safe = imports + (
            "pub use self::{Ordinary as Public, /* inner */ DecodeError};\n"
            "pub fn helper() { let _ = inner::LitchiIwaFormulaProjection::FormulaArchive::default(); }"
        )
        self.assertEqual(leaks(safe, views), ())

    def test_schema_accepts_crate_private_projection_import(self):
        self.copy_sources(common.IWA_PROTOS_FACADE_SOURCE)
        schema = self.root / common.IWA_PROTOS_FACADE_SOURCE
        with schema.open("a", encoding="utf-8") as source:
            source.write(
                "pub(crate) use buffa_formula_generated as internal;\n"
                "const _: usize = std::mem::size_of::<"
                "internal::LitchiIwaFormulaProjection::FormulaArchive>();\n"
            )
        self.assertEqual(iwa_codecs.audit_iwa_schema_projections(self.root), [])

    def test_restricted_projection_aliases_still_reveal_public_exports(self):
        views = common.IWA_CODEC_EXPOSED_VIEWS
        leaks = common._rust_root_generated_public_leaks
        message = "internal::LitchiIwaFormulaProjection::FormulaArchive"
        for visibility in ("pub(crate)", "pub(self)", "pub(super)", "pub(in crate::codec)"):
            with self.subTest(visibility=visibility):
                source = (
                    f"{visibility} use self::"
                    "{buffa_formula_generated as internal, Message as Other};\n"
                    f"{visibility} type Local = {message};\n"
                    f"{visibility} fn read() -> {message} {{ todo!() }}\n"
                )
                self.assertEqual(leaks(source, views), ())
                self.assertEqual(
                    leaks(source + "pub use internal::{LitchiIwaFormulaProjection as view};", views),
                    (4,),
                )
                self.assertEqual(leaks(source + f"pub type Exposed = {message};", views), (4,))

    def test_duration_facade_rejects_grouped_transaction_exports(self):
        semantic = numbers.NUMBERS_TABLE_CELL_DURATION_FORMAT_SEMANTIC_SOURCE
        self.copy_sources(
            semantic,
            numbers.NUMBERS_TABLE_CELL_DURATION_FORMAT_OWNER_SOURCE,
            numbers.NUMBERS_PACKAGE_SOURCE,
            numbers.NUMBERS_SOURCE_ROOT / "cell/data_format.rs",
            Path("crates/litchi-iwa-common/src/table/cell/data_format/duration.rs"),
        )
        self.assert_rejected(
            numbers.audit_numbers_table_cell_duration_format_facade_source_topology,
            semantic,
            "pub use self::{transaction::{Edit, Error as TransactionError}};",
            "flat transaction export Edit",
        )

    def test_each_codec_view_requires_one_hidden_inline_projection(self):
        self.copy_sources(common.IWA_PROTOS_FACADE_SOURCE)
        schema = self.root / common.IWA_PROTOS_FACADE_SOURCE
        for name in common.IWA_CODEC_EXPOSED_VIEWS:
            declaration = (
                f"pub mod {name} {{\n"
                '    include!(concat!(env!("OUT_DIR"), "/buffa-view/generated.rs"));\n}'
            )
            hidden = "#[doc(hidden)]\n" + declaration
            with self.subTest(view=name), patch.object(
                iwa_codecs, "IWA_CODEC_EXPOSED_VIEWS", frozenset([name])
            ):
                schema.write_text(hidden, encoding="utf-8")
                self.assertEqual(iwa_codecs.audit_iwa_schema_projections(self.root), [])
                for invalid in (
                    declaration, hidden + "\n" + hidden, "#[cfg(test)]\n" + hidden,
                    "mod nested {\n" + hidden + "\n}", hidden.replace("include!", "fake!"),
                ):
                    schema.write_text(invalid, encoding="utf-8")
                    self.assertTrue(iwa_codecs.audit_iwa_schema_projections(self.root), invalid)

    def test_provenance_checks_require_definition_and_call_in_their_own_sources(self):
        base = common.IWA_SCHEMA_BUILD / "provenance"
        for module, projection in (
            ("drawables", "drawable_container"),
            ("media", "keynote_media_creation"),
            ("charts", "keynote_chart_axis_value_settings"),
        ):
            for target in ("mod.rs", f"{module}.rs"):
                self.copy_sources(base / "mod.rs", base / f"{module}.rs")
                check = common._check_projection_provenance
                self.assertEqual(check(self.root, module, projection, projection), [])
                path = self.root / base / target
                source = path.read_text(encoding="utf-8")
                path.write_text("/*" + source + "*/", encoding="utf-8")
                (self.root / "crates/litchi-iwa-protos/build.rs").write_text(source, encoding="utf-8")
                failures = check(self.root, module, projection, projection)
                self.assertTrue(any(target in msg for msg in failures), failures)

    def test_chart_view_is_hidden_in_schema_and_never_reexported(self):
        self.copy_sources(common.IWA_PROTOS_FACADE_SOURCE)
        schema = self.root / common.IWA_PROTOS_FACADE_SOURCE
        view = common.IWA_CHART_DATA_CODEC_GENERATED_MODULE
        self.assertEqual(common._chart_generated_view(self.root, "", view), [])
        export = f"pub use litchi_iwa_protos::{view} as projection;"
        violations = common._chart_generated_view(self.root, export, view)
        self.assertTrue(any("re-export" in message for message in violations), violations)
        source = schema.read_text(encoding="utf-8")
        schema.write_text(
            source.replace(f"#[doc(hidden)]\npub mod {view}", f"pub mod {view}"),
            encoding="utf-8",
        )
        violations = common._chart_generated_view(self.root, "", view)
        self.assertTrue(any("hidden" in message for message in violations), violations)

    def test_chart_data_rewrite_checks_nested_production_sources(self):
        codec = common.IWA_CHART_DATA_CODEC_SOURCE
        rewrite = codec.with_suffix("") / "rewrite"
        self.copy_sources(codec, rewrite / "emit.rs", codec.with_suffix("") / "rewrite_tests.rs")
        sources = dict(common._chart_data_codec_production_sources(self.root))
        self.assertEqual(set(sources), {self.root / codec, self.root / rewrite / "emit.rs"})
