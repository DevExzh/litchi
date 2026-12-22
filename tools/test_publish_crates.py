from __future__ import annotations

import json
import os
import re
import subprocess
import tempfile
import unittest
from contextlib import AbstractContextManager
from pathlib import Path
from typing import Any
from unittest.mock import patch

from tools import publish_crates as pc

SCHEMAS = {
    "protos/A.proto": b"message A {}\n",
    "protos/A.sos.proto": b"message B {}\n",
    "buffa-projections/C.proto": b"message C {}\n",
}
SCHEMA_DIGEST = "bfe1a89dc9c2ac25baadf3fb2f792476ffd7db0e580aab31389a30cb29f2c0ea"


def dep(name: str, kind: str | None = None, req: str = "^0.1.0", path: bool = True,
        source: str | None = None) -> dict[str, Any]:
    return {"name": name, "kind": kind, "req": req,
            "path": f"/ws/{name}" if path else None, "source": source}


def package(name: str, deps: list[dict[str, Any]], publish: list[str] | None = None,
            description: str | None = "d") -> dict[str, Any]:
    return {"id": name, "name": name, "version": "0.1.0", "manifest_path": f"/ws/{name}",
            "publish": publish, "description": description, "license": "MIT",
            "dependencies": deps}


def metadata(*packages: dict[str, Any]) -> dict[str, Any]:
    return {"workspace_members": [p["id"] for p in packages], "packages": list(packages)}


class PackageSources(unittest.TestCase):
    def staged(self, root: Path) -> AbstractContextManager[None]:
        event = {"reason": "build-script-executed", "out_dir": str(root / "out")}
        cargo = patch.object(subprocess, "check_output", return_value=json.dumps(event))
        self.addCleanup(cargo.stop)
        cargo.start()
        return pc.staged_iwa_sources(["--workspace"], allow_dirty=True, root=root)

    def crate_with_output(self) -> tuple[Path, Path]:
        """Lay out a crate whose output was generated from its schemas."""
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        root = Path(temporary.name)
        crate = root / "crates/litchi-iwa-protos"
        for name, content in SCHEMAS.items():
            (crate / "src" / name).parent.mkdir(parents=True, exist_ok=True)
            (crate / "src" / name).write_bytes(content)
        (root / "out").mkdir()
        (root / "out/iwa_protos.rs").write_text("messages")
        (root / "out/schemas.sha256").write_text(pc.schema_digest(crate) + "\n")
        return root, crate

    def test_schema_digest_matches_the_build_script(self) -> None:
        # `tests/prebuilt_sources.rs` expects the same value for these files.
        _, crate = self.crate_with_output()
        self.assertEqual(pc.schema_digest(crate), SCHEMA_DIGEST)
        (crate / "src/protos/A.proto").write_bytes(b"message A {}\r\n")
        (crate / "src/protos/notes.txt").write_text("not a schema")
        self.assertEqual(pc.schema_digest(crate), SCHEMA_DIGEST)

    def test_sources_older_than_a_schema_are_not_staged(self) -> None:
        root, crate = self.crate_with_output()
        with self.staged(root):
            self.assertTrue((crate / "prebuilt/schemas.sha256").is_file())
        schema = crate / "src/protos/A.proto"
        before = schema.stat()
        with schema.open("ab") as file:
            file.write(b"message Added {}\n")
        os.utime(schema, ns=(before.st_atime_ns, before.st_mtime_ns))
        with self.assertRaisesRegex(pc.StagingError, "cargo clean -p litchi-iwa-protos"):
            with self.staged(root):
                self.fail("stale sources were staged")
        self.assertFalse((crate / "prebuilt").exists())

    def test_sources_without_a_schema_digest_are_not_staged(self) -> None:
        root, crate = self.crate_with_output()
        (root / "out/schemas.sha256").unlink()
        with self.assertRaisesRegex(pc.StagingError, "do not match"):
            with self.staged(root):
                self.fail("sources of unknown origin were staged")
        self.assertFalse((crate / "prebuilt").exists())

    def test_left_over_staging_is_named_and_kept(self) -> None:
        root, crate = self.crate_with_output()
        staging = crate / "prebuilt"
        staging.mkdir()
        with self.assertRaisesRegex(pc.StagingError, f"{re.escape(str(staging))}.*delete"):
            with self.staged(root):
                self.fail("left-over sources were used")
        self.assertTrue(staging.is_dir())

    def test_iwa_sources_only_live_in_the_package_during_staging(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            staging = root / "crates/litchi-iwa-protos/prebuilt"
            staging.parent.mkdir(parents=True)
            out = root / "out"
            (out / "views").mkdir(parents=True)
            (out / "iwa_protos.rs").write_text("messages")
            (out / "views/view.rs").write_text("view")
            (out / "iwa.bin").write_bytes(b"descriptor")
            (out / "schemas.sha256").write_text(pc.schema_digest(staging.parent))
            event = json.dumps({"reason": "build-script-executed", "out_dir": str(out)})
            with (
                patch.object(subprocess, "check_output", return_value=event),
                patch.object(subprocess, "run") as check,
            ):
                with self.assertRaisesRegex(RuntimeError, "failed"):
                    with pc.staged_iwa_sources(["--workspace"], allow_dirty=False, root=root):
                        check.assert_called_once_with(
                            ["cargo", "package", "--list", "--workspace"],
                            cwd=root, stdout=subprocess.DEVNULL, check=True,
                        )
                        self.assertEqual((staging / "iwa_protos.rs").read_text(), "messages")
                        self.assertEqual((staging / "views/view.rs").read_text(), "view")
                        self.assertFalse((staging / "iwa.bin").exists())
                        raise RuntimeError("packaging failed")
            self.assertFalse(staging.exists())


class PublicationOrder(unittest.TestCase):
    def test_dependencies_come_first(self) -> None:
        packages = pc.parse_packages(metadata(
            package("facade", [dep("leaf"), dep("mid")]),
            package("mid", [dep("leaf", kind="build")]),
            package("leaf", []),
        ))
        self.assertEqual(pc.publication_order(packages), ["leaf", "mid", "facade"])

    def test_unversioned_dev_dependency_does_not_order(self) -> None:
        packages = pc.parse_packages(metadata(
            package("a", [dep("b", kind="dev", req="*")]),
            package("b", [dep("a")]),
        ))
        self.assertEqual(pc.publication_order(packages), ["a", "b"])

    def test_versioned_dev_dependency_orders_and_cycles_fail(self) -> None:
        packages = pc.parse_packages(metadata(
            package("a", [dep("b", kind="dev")]),
            package("b", [dep("a")]),
        ))
        with self.assertRaisesRegex(ValueError, "cycle"):
            pc.publication_order(packages)

    def test_unpublishable_crates_are_left_out(self) -> None:
        packages = pc.parse_packages(metadata(
            package("binding", [dep("lib", req="*")], publish=[]),
            package("lib", []),
        ))
        self.assertEqual(pc.publication_order(packages), ["lib"])


class ManifestCheck(unittest.TestCase):
    def test_ci_known_blockers_are_allowed_exactly(self) -> None:
        known, unexpected = pc.classify_ci_errors(pc.KNOWN_CI_MANIFEST_BLOCKERS)
        self.assertEqual(set(known), pc.KNOWN_CI_MANIFEST_BLOCKERS)
        self.assertEqual(unexpected, [])
        self.assertEqual(pc.report_check(pc.Report(errors=known), ci=True), 0)

    def test_ci_injected_error_fails(self) -> None:
        errors = list(pc.KNOWN_CI_MANIFEST_BLOCKERS) + ["new manifest error"]
        known, unexpected = pc.classify_ci_errors(errors)
        self.assertEqual(set(known), pc.KNOWN_CI_MANIFEST_BLOCKERS)
        self.assertEqual(unexpected, ["new manifest error"])
        self.assertEqual(pc.report_check(pc.Report(errors=errors), ci=True), 1)

    def test_strict_check_still_fails_for_known_blocker(self) -> None:
        report = pc.Report(errors=list(pc.KNOWN_CI_MANIFEST_BLOCKERS))
        self.assertEqual(pc.report_check(report), 1)

    def test_reports_blockers(self) -> None:
        packages = pc.parse_packages(metadata(
            package("a", [
                dep("b", req="*"),
                dep("private"),
                dep("remote", path=False, source="git+https://example.invalid/r"),
                dep("forked", path=False,
                    source="registry+https://github.com/rust-lang/crates.io-index"),
                dep("test-only", kind="dev", req="*"),
            ], description=None),
            package("b", []),
            package("private", [], publish=[]),
        ))
        errors = "\n".join(pc.check(packages, {"forked": "vendor/forked"}).errors)
        self.assertIn("a: `description` is required", errors)
        self.assertIn("path dependency `b` has no version requirement", errors)
        self.assertIn("depends on `private`", errors)
        self.assertIn("`remote` comes from git", errors)
        self.assertIn("`forked` is replaced by `[patch.crates-io]`", errors)
        self.assertNotIn("test-only", errors)

    def test_clean_workspace_passes(self) -> None:
        packages = pc.parse_packages(metadata(package("a", [dep("b")]), package("b", [])))
        self.assertEqual(pc.check(packages, {}).errors, [])

    def test_index_path(self) -> None:
        self.assertEqual(pc.index_path("a"), "1/a")
        self.assertEqual(pc.index_path("ab"), "2/ab")
        self.assertEqual(pc.index_path("abc"), "3/a/abc")
        self.assertEqual(pc.index_path("Litchi-Core"), "li/tc/litchi-core")


class Publish(unittest.TestCase):
    def setUp(self) -> None:
        self.packages = pc.parse_packages(metadata(package("a", []), package("b", [dep("a")])))
        self.commands: list[list[str]] = []

    def runner(self, outputs: list[tuple[int, str]]) -> Any:
        def run(command: list[str]) -> subprocess.CompletedProcess[str]:
            self.commands.append(command)
            code, out = outputs.pop(0)
            return subprocess.CompletedProcess(command, code, out)
        return run

    def publish(self, outputs: list[tuple[int, str]], published: set[str],
                skip: bool) -> int:
        return pc.run_publish(
            ["a", "b"], self.packages, skip_published=skip, allow_dirty=False,
            retry_wait=1, max_retries=2,
            versions=lambda name: {"0.1.0"} if name in published else set(),
            runner=self.runner(outputs), sleep=lambda _: None,
        )

    def test_publishes_in_order(self) -> None:
        self.assertEqual(self.publish([(0, ""), (0, "")], set(), skip=False), 0)
        self.assertEqual([c[-1] for c in self.commands], ["a", "b"])

    def test_existing_version_is_refused_unless_resuming(self) -> None:
        self.assertEqual(self.publish([], {"a"}, skip=False), 1)
        self.assertEqual(self.commands, [])
        self.assertEqual(self.publish([(0, "")], {"a"}, skip=True), 0)
        self.assertEqual([c[-1] for c in self.commands], ["b"])

    def test_all_existing_versions_are_checked_before_uploading(self) -> None:
        self.assertEqual(self.publish([(0, "")], {"b"}, skip=False), 1)
        self.assertEqual(self.commands, [])

    def test_rate_limit_is_retried(self) -> None:
        outputs = [(1, "error: 429 Too Many Requests"), (0, ""), (0, "")]
        self.assertEqual(self.publish(outputs, set(), skip=False), 0)
        self.assertEqual([c[-1] for c in self.commands], ["a", "a", "b"])

    def test_unrelated_429_diagnostic_is_not_retried(self) -> None:
        outputs = [(1, "error: source line 429 is malformed")]
        self.assertEqual(self.publish(outputs, set(), skip=False), 1)
        self.assertEqual([c[-1] for c in self.commands], ["a"])

    def test_other_failures_stop(self) -> None:
        self.assertEqual(self.publish([(1, "error: compile")], set(), skip=False), 1)
        self.assertEqual(len(self.commands), 1)


if __name__ == "__main__":
    unittest.main()
