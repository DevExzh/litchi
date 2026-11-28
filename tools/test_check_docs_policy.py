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

    def test_nested_readmes_are_not_crate_readmes(self) -> None:
        text = "# fuzz\n\n```sh\ncargo fuzz run a\n```\n\n```sh\ncargo fuzz run b\n```\n"
        self.assertEqual(self.check({"crates/a/fuzz/README.md": text}), [])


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


class CommandLineTests(unittest.TestCase):
    def test_an_unknown_check_is_a_usage_error(self) -> None:
        with self.assertRaises(SystemExit) as raised, contextlib.redirect_stderr(io.StringIO()):
            policy.main(["--only", "spelling"])
        self.assertEqual(raised.exception.code, 2)


if __name__ == "__main__":
    unittest.main()
