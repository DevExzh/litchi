"""Tests for tools/sccache_env.py, with a stand-in for the sccache binary."""

from __future__ import annotations

import contextlib
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from tools import sccache_env

STAND_IN = """#!{python}
import os, sys
with open({log!r}, "a") as log:
    log.write(" ".join(sys.argv[1:]) + "|" + os.environ.get("SCCACHE_BASEDIRS", "") + "\\n")
if sys.argv[1] == "--version":
    print("sccache {version}")
elif sys.argv[1] == "--start-server" and {start!r}:
    sys.exit("sccache: error: " + {start!r})
elif sys.argv[1] == "--show-stats":
    print({stats!r})
"""


@unittest.skipIf(os.name == "nt", "the stand-in is a script")
class SccacheEnvironment(unittest.TestCase):
    def setUp(self) -> None:
        scratch = tempfile.TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.scratch = Path(scratch.name)
        self.log = self.scratch / "calls"

    def sccache(self, binary: str, start: str = "", **server: object) -> str:
        path = self.scratch / "sccache"
        stats = json.dumps({"version": binary, "cache_location": 'Local disk: "/cache"', **server})
        path.write_text(
            STAND_IN.format(
                python=sys.executable, log=str(self.log), version=binary, start=start, stats=stats
            )
        )
        path.chmod(0o755)
        return str(path)

    def prepare(self, sccache: str, command: tuple[str, ...] = (), **more: str) -> dict[str, str]:
        environ = {
            name: value
            for name, value in os.environ.items()
            if name not in ("CARGO_TARGET_DIR", "RUSTC_WRAPPER") and not name.startswith("SCCACHE_")
        }
        environ["SCCACHE_DIR"] = "/cache"
        environ["SCCACHE_PATH"] = sccache
        self.notes = io.StringIO()
        with contextlib.redirect_stderr(self.notes):
            return sccache_env.prepare({**environ, **more}, list(command))

    def test_a_current_version_gets_every_setting(self) -> None:
        values = self.prepare(self.sccache("0.22.0"), CARGO_TARGET_DIR="/elsewhere/target")
        directories = values["SCCACHE_BASEDIRS"].split(os.pathsep)
        self.assertIn(str(sccache_env.ROOT), directories)
        self.assertIn("/elsewhere/target", directories)
        self.assertEqual(
            values["SCCACHE_BASEDIRS_VERBATIM_ENV_DEPS"], "CARGO_MANIFEST_DIR,CARGO_MANIFEST_PATH"
        )
        self.assertEqual(values["SCCACHE_CACHE_PROC_MACROS"], "1")
        self.assertEqual(values["CARGO_INCREMENTAL"], "0")
        self.assertEqual(self.notes.getvalue(), "")

    def test_the_server_gets_no_base_directories(self) -> None:
        self.prepare(self.sccache("0.22.0"), SCCACHE_BASEDIRS="/another/checkout")
        self.assertIn("--start-server|\n", self.log.read_text())

    def test_an_old_version_says_what_is_lost(self) -> None:
        values = self.prepare(self.sccache("0.13.0"))
        self.assertIn("RUSTC_WRAPPER", values)
        self.assertNotIn("SCCACHE_BASEDIRS", values)
        self.assertNotIn("SCCACHE_CACHE_PROC_MACROS", values)
        self.assertIn("same checkout and target directory", self.notes.getvalue())
        self.assertIn("procedural macros", self.notes.getvalue())

    def test_versions_do_not_share_a_server_or_a_cache(self) -> None:
        old = self.prepare(self.sccache("0.21.0"), SCCACHE_DIR="")
        new = self.prepare(self.sccache("0.22.0"), SCCACHE_DIR="")
        for name in ("SCCACHE_DIR", "SCCACHE_SERVER_PORT"):
            self.assertNotEqual(old[name], new[name])

    def test_a_target_directory_option_is_a_base_directory(self) -> None:
        sccache = self.sccache("0.22.0")
        for option in (("--target-dir", "/option"), ("--target-dir=/option",)):
            values = self.prepare(sccache, ("cargo", "build", *option, "--", "--target-dir=/no"))
            self.assertIn("/option", values["SCCACHE_BASEDIRS"].split(os.pathsep))
            self.assertNotIn("/no", values["SCCACHE_BASEDIRS"].split(os.pathsep))

    def test_the_user_settings_win(self) -> None:
        chosen = {
            "SCCACHE_DIR": "/cache",
            "SCCACHE_CACHE_SIZE": "5G",
            "SCCACHE_SERVER_PORT": "4000",
            "SCCACHE_CLIENT_SIDE": "1",
        }
        values = self.prepare(self.sccache("0.22.0"), **chosen)
        self.assertEqual(chosen, {name: values[name] for name in chosen})
        self.assertEqual(self.prepare(self.sccache("0.22.0"))["SCCACHE_CLIENT_SIDE"], "0")

    def test_nothing_is_set_without_a_usable_sccache(self) -> None:
        self.assertEqual(self.prepare(str(self.scratch / "missing")), {})
        broken = self.scratch / "broken"
        broken.write_text("#!/bin/sh\nexit 1\n")
        broken.chmod(0o755)
        self.assertEqual(self.prepare(str(broken)), {})
        self.assertEqual(self.prepare(self.sccache("0.22.0", start="no permission")), {})
        self.assertIn("building without a cache", self.notes.getvalue())

    def test_a_running_server_is_used(self) -> None:
        self.assertTrue(self.prepare(self.sccache("0.22.0", start="Address in use")))
        self.assertEqual(self.notes.getvalue(), "")

    def test_a_server_of_another_version_is_noticed(self) -> None:
        for version in ("0.13.0", ""):
            sccache = self.sccache("0.22.0", start="Address in use", version=version)
            self.assertEqual(self.prepare(sccache), {})
            self.assertIn("another sccache version", self.notes.getvalue())

    def test_a_server_with_another_cache_is_noticed(self) -> None:
        sccache = self.sccache("0.22.0", start="in use", cache_location='Local disk: "/other"')
        self.assertTrue(self.prepare(sccache))
        self.assertIn('another cache: Local disk: "/other"', self.notes.getvalue())

    def test_fixed_base_directories_matter_only_before_each_compile_sets_them(self) -> None:
        for version, usable in (("0.20.0", False), ("0.22.0", True)):
            values = self.prepare(self.sccache(version, start="in use", basedirs=["/x"]))
            self.assertEqual(bool(values), usable)
            self.assertEqual("fixed base directories ['/x']" in self.notes.getvalue(), not usable)

    def test_another_wrapper_is_left_alone(self) -> None:
        self.assertEqual(self.prepare(self.sccache("0.22.0"), RUSTC_WRAPPER="/usr/bin/other"), {})

    def test_run_keeps_the_exit_status_without_sccache(self) -> None:
        tool = sccache_env.ROOT / "tools" / "sccache_env.py"
        environ = {**os.environ, "SCCACHE_PATH": str(self.scratch / "missing")}
        environ.pop("RUSTC_WRAPPER", None)
        script = "import os, sys; sys.exit(3 if 'RUSTC_WRAPPER' not in os.environ else 4)"
        done = subprocess.run(
            [sys.executable, str(tool), "run", "--", sys.executable, "-c", script],
            env=environ,
            capture_output=True,
        )
        self.assertEqual(done.returncode, 3)


if __name__ == "__main__":
    unittest.main()
