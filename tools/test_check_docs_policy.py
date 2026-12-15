"""Tests for tools/check_docs_policy.py."""
from __future__ import annotations

import contextlib
import io
import subprocess
import tempfile
import unittest
from pathlib import Path

from tools import check_docs_policy as policy


class RepositoryFixture:
    """A throwaway git repository holding the given files."""

    def __init__(self, files: dict[str, str]) -> None:
        self._scratch = tempfile.TemporaryDirectory()
        self.root = Path(self._scratch.name)
        for name, text in files.items():
            path = self.root / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(text, encoding="utf-8")
        subprocess.run(["git", "init", "-q"], cwd=self.root, check=True)
        subprocess.run(["git", "add", "-A"], cwd=self.root, check=True)

    def run(self, *checks: str) -> list[policy.Finding]:
        return policy.run(self.root, only=checks or policy.CHECKS)

    def close(self) -> None:
        self._scratch.cleanup()


def messages(findings: list[policy.Finding]) -> list[str]:
    return [f"{finding.check}:{finding.path}:{finding.line}" for finding in findings]


INSTALL = "```toml\n[dependencies]\nlitchi = \"0\"\n```\n"


class ReadmeTests(unittest.TestCase):
    def check(self, files: dict[str, str]) -> list[str]:
        repo = RepositoryFixture(files)
        try:
            return messages(repo.run("readme"))
        finally:
            repo.close()

    def test_a_concise_readme_with_one_install_snippet_passes(self) -> None:
        self.assertEqual(self.check({"README.md": "# x\n\n" + INSTALL}), [])
        self.assertEqual(self.check({"crates/a/README.md": "# a\n\n```sh\npip install a\n```\n"}), [])

    def test_a_usage_example_fails(self) -> None:
        text = "# x\n\n" + INSTALL + "\n```rust\nlet x = 1;\n```\n"
        self.assertEqual(self.check({"README.md": text}), ["readme:README.md:8"])

    def test_a_first_block_that_is_not_an_install_snippet_fails(self) -> None:
        text = "# a\n\n```sh\nlitchi get file.docx /\n```\n"
        self.assertEqual(self.check({"crates/a/README.md": text}), ["readme:crates/a/README.md:3"])

    def test_the_line_budget(self) -> None:
        long = "# a\n" + "line\n" * policy.CRATE_README_MAX_LINES
        self.assertEqual(self.check({"crates/a/README.md": long}), ["readme:crates/a/README.md:0"])
        root = "# x\n" + "line\n" * (policy.CRATE_README_MAX_LINES + 1)
        self.assertEqual(self.check({"README.md": root}), [])

    def test_a_fuzz_readme_lists_targets_and_one_run_command(self) -> None:
        text = "# a fuzzing\n\n| Target | Purpose |\n|---|---|\n| `parse_a` | Reads bytes. |\n\n" \
            "```sh\ncargo +nightly fuzz run parse_a\n```\n"
        self.assertEqual(self.check({"crates/a/fuzz/README.md": text}), [])

    def test_a_fuzz_readme_with_two_blocks_or_api_names_fails(self) -> None:
        text = "# a\n\n```sh\ncargo fuzz run a\n```\n\n```sh\ncargo fuzz run b\n```\n"
        self.assertEqual(self.check({"crates/a/fuzz/README.md": text}), ["readme:crates/a/fuzz/README.md:7"])
        for code in ("`litchi::open_bytes`", "`PathArg`", "`parse()`"):
            text = f"# a\n\nFeeds {code}.\n"
            self.assertEqual(self.check({"crates/a/fuzz/README.md": text}), ["readme:crates/a/fuzz/README.md:3"], code)

    def test_fixture_and_asset_readmes_must_be_provenance_files(self) -> None:
        for name in ("crates/a/tests/data/README.md", "crates/a/assets/README.md", "crates/a/fuzz/corpus/x/README.md"):
            self.assertEqual(self.check({name: "# x\n"}), [f"readme:{name}:0"])
        self.assertEqual(self.check({"crates/a/tests/data/PROVENANCE.md": "# x\n"}), [])

    def test_docs_indexes_have_no_code(self) -> None:
        self.assertEqual(self.check({"docs/guide/README.md": "# g\n\n- [a](a.md)\n"}), [])
        self.assertEqual(self.check({"docs/README.md": "# d\n\n```sh\nls\n```\n"}), ["readme:docs/README.md:3"])


class MatrixTests(unittest.TestCase):
    def check(self, files: dict[str, str]) -> list[str]:
        repo = RepositoryFixture(files)
        try:
            return messages(repo.run("matrix"))
        finally:
            repo.close()

    def test_feature_and_status_columns_pass(self) -> None:
        text = "# M\n\n| Feature | Status | Read | Write |\n|---|---|---|---|\n| A | ✅ | ✅ | ❌ |\n"
        self.assertEqual(self.check({"crates/a/docs/FEATURE_MATRIX.md": text}), [])

    def test_a_notes_column_fails(self) -> None:
        text = "# M\n\n| Feature | Status | Notes |\n|---|---|---|\n| A | ✅ | tested |\n"
        self.assertEqual(
            self.check({"crates/a/docs/FEATURE_MATRIX.md": text}),
            ["matrix:crates/a/docs/FEATURE_MATRIX.md:3"],
        )

    def test_the_index_may_link_matrices(self) -> None:
        text = "| Crate | Format | Matrix |\n|---|---|---|\n| a | A | [m](m.md) |\n"
        self.assertEqual(self.check({"docs/FEATURE_MATRIX.md": text}), [])
        self.assertEqual(
            self.check({"crates/a/docs/FEATURE_MATRIX.md": text}),
            ["matrix:crates/a/docs/FEATURE_MATRIX.md:1"],
        )


class LinkTests(unittest.TestCase):
    def check(self, files: dict[str, str]) -> list[str]:
        repo = RepositoryFixture(files)
        try:
            return messages(repo.run("links"))
        finally:
            repo.close()

    def test_existing_targets_and_anchors_pass(self) -> None:
        files = {
            "docs/a.md": "# A\n\n[b](b.md#second-part) [dir](../crates) [self](#a) "
            "[web](https://example.com) ![logo](../media/logo.png)\n\n[ref]: b.md\n",
            "docs/b.md": "# B\n\n## Second part\n",
            "crates/x/lib.rs": "",
            "media/logo.png": "png",
        }
        self.assertEqual(self.check(files), [])

    def test_missing_files_and_anchors_fail(self) -> None:
        files = {
            "docs/a.md": "# A\n\n[gone](gone.md)\n[anchor](b.md#nowhere)\n[up](../../outside.md)\n",
            "docs/b.md": "# B\n",
        }
        self.assertEqual(
            self.check(files),
            ["links:docs/a.md:3", "links:docs/a.md:4", "links:docs/a.md:5"],
        )

    def test_repository_urls_are_checked_against_the_tree(self) -> None:
        base = "https://github.com/DevExzh/litchi"
        files = {
            "crates/a/README.md": f"[d]({base}/blob/main/docs/b.md) [t]({base}/tree/main/crates) "
            f"[gone]({base}/blob/main/docs/gone.md) [home]({base})\n",
            "docs/b.md": "# B\n",
        }
        self.assertEqual(self.check(files), ["links:crates/a/README.md:1"])

    def test_links_in_code_are_ignored(self) -> None:
        files = {"a.md": "`[x](missing.md)`\n\n```md\n[y](missing.md)\n```\n"}
        self.assertEqual(self.check(files), [])

    def test_rustdoc_sources_and_fixtures_are_skipped(self) -> None:
        files = {
            "crates/a/src/api.md": "[f](mod@format)\n",
            "crates/a/tests/data/input.md": "[x](missing.png)\n",
            "crates/a/tests/data/PROVENANCE.md": "[x](missing.txt)\n",
        }
        self.assertEqual(self.check(files), ["links:crates/a/tests/data/PROVENANCE.md:1"])


class RecordTests(unittest.TestCase):
    def check(self, files: dict[str, str]) -> list[str]:
        repo = RepositoryFixture(files)
        try:
            return messages(repo.run("records"))
        finally:
            repo.close()

    def test_internal_citations_fail_anywhere(self) -> None:
        files = {
            "src/lib.rs": "// See ADR 0034.\n// design §12\n// fine\n",
            "notes.md": "Done in wave 3.\nThe owner-approved rule.\n",
            "data.json": '{"why": "ADR-0006"}\n',
        }
        self.assertEqual(
            sorted(self.check(files)),
            [
                "records:data.json:1",
                "records:notes.md:1",
                "records:notes.md:2",
                "records:src/lib.rs:1",
                "records:src/lib.rs:2",
            ],
        )

    def test_citations_wrapped_across_lines_and_any_case_fail(self) -> None:
        files = {
            "a.rs": "/// refused for a signed package (ADR\n/// 0006): remove it.\n",
            "b.py": '"""Design §13 binds the formats."""\n',
            "c.rs": "// closed by the design record.\n// used by the design note.\n",
            "d.rs": "//! Phase-2 (P1) leniency tests.\n// beyond the P0 set\n",
            "e.json": '{"basis": "§13 P0: basic CRUD"}\n',
        }
        self.assertEqual(
            sorted(self.check(files)),
            ["records:a.rs:1", "records:b.py:1", "records:c.rs:1", "records:c.rs:2",
             "records:d.rs:1", "records:d.rs:2", "records:e.json:1"],
        )

    def test_milestone_waves_fail_but_other_waves_pass(self) -> None:
        files = {
            "a.md": "Done in wave 3.\n",
            "b.rs": "// Wave 2: the next batch\n",
            "c.rs": "// Samples of a sine wave 2 periods long; a square wave 4 times.\n",
        }
        self.assertEqual(sorted(self.check(files)), ["records:a.md:1", "records:b.rs:1"])

    def test_priority_tier_data_values_and_spec_sections_pass(self) -> None:
        files = {
            "a.json": '{"tier": "P0", "disposition": "deferred-P1", "basis": "priority P2: pivots"}\n',
            "b.rs": "// The ODF specification: §2 (Documents), §3 (Metadata).\n"
                    "// OpenFormula §6.3.11 omission rules; ECMA-376 Part 2 §9 applies.\n",
            "c.rs": "// Phase 1: decompress every part.\n",
        }
        self.assertEqual(self.check(files), [])

    def test_specification_and_format_record_numbers_pass(self) -> None:
        files = {"a.rs": "// BIFF record 0x0809, [MS-XLS] 2.4.21, ECMA-376 §17.3\n"}
        self.assertEqual(self.check(files), [])

    def test_vendored_and_test_data_files_are_skipped(self) -> None:
        files = {"vendor/x/a.rs": "// ADR 0001\n", "test-data/a.md": "ADR 0001\n"}
        self.assertEqual(self.check(files), [])


class TreeTests(unittest.TestCase):
    def test_forbidden_trees_fail(self) -> None:
        repo = RepositoryFixture({"docs/adr/0001-x.md": "# x\n", "docs/guide/a.md": "# a\n"})
        try:
            self.assertEqual(messages(repo.run("trees")), ["trees:docs/adr/0001-x.md:0"])
        finally:
            repo.close()


class GuideTests(unittest.TestCase):
    def test_every_guide_page_is_compiled(self) -> None:
        harness = 'mod g {\n    #[doc = include_str!("../../../docs/guide/a.md")]\n    mod a {}\n}\n'
        repo = RepositoryFixture({
            "crates/litchi/src/lib.rs": harness,
            "docs/guide/a.md": "# A\n",
            "docs/guide/b.md": "# B\n",
            "docs/guide/README.md": "# Guide\n",
            "docs/getting-started.md": "# Start\n",
        })
        try:
            self.assertEqual(
                messages(repo.run("guide")),
                ["guide:docs/getting-started.md:0", "guide:docs/guide/b.md:0"],
            )
        finally:
            repo.close()


class WholeRepositoryTests(unittest.TestCase):
    def test_zlib_provenance_describes_both_local_changes(self) -> None:
        for package in ("allsorts", "zlib-rs"):
            with self.subTest(package=package):
                note = policy.ROOT / "vendor" / package / "PROVENANCE.md"
                text = note.read_text(encoding="utf-8")
                self.assertIn("inflate_workspace_size", text)
                self.assertIn("Deflate", text)

    def test_the_repository_has_no_findings(self) -> None:
        self.assertEqual([str(finding) for finding in policy.run()], [])


class CommandLineTests(unittest.TestCase):
    def test_an_unknown_check_is_a_usage_error(self) -> None:
        with self.assertRaises(SystemExit) as raised, contextlib.redirect_stderr(io.StringIO()):
            policy.main(["--only", "spelling"])
        self.assertEqual(raised.exception.code, 2)


if __name__ == "__main__":
    unittest.main()
