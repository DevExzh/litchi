"""Tests for the coordinator gate runner (tools/gate)."""
from __future__ import annotations

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import tomllib
import unittest
import zipfile

ROOT = Path(__file__).resolve().parents[1]
RUNNER = ROOT / "tools/gate/run_gate.sh"
SHIM = ROOT / "tools/gate/bin/cargo"


def site_packages(python: Path) -> Path:
    return Path(subprocess.check_output(
        [python, "-I", "-c", "import sysconfig; print(sysconfig.get_path('purelib'))"],
        text=True,
    ).strip())


def write_wheel(root: Path, *, typed: bool, declare_dependency: bool = True) -> Path:
    dist_info = "litchi_py-1.0.dist-info"
    files = {
        "litchi_py/__init__.py": "import typing_extensions\n",
        "litchi_py/_native.py": 'build = "fresh"\ndef identity(value): return value\n',
        f"{dist_info}/METADATA": "Metadata-Version: 2.1\nName: litchi-py\nVersion: 1.0\n",
        f"{dist_info}/WHEEL": "Wheel-Version: 1.0\nRoot-Is-Purelib: true\nTag: py3-none-any\n",
    }
    if declare_dependency:
        files[f"{dist_info}/METADATA"] += "Requires-Dist: typing-extensions>=4.7\n"
    if typed:
        files["litchi_py/py.typed"] = ""
        files["litchi_py/_native.pyi"] = "build: str\ndef identity(value: str) -> str: ...\n"
    record = f"{dist_info}/RECORD"
    files[record] = "".join(f"{name},,\n" for name in [*files, record])
    wheel = root / "litchi_py-1.0-py3-none-any.whl"
    with zipfile.ZipFile(wheel, "w") as archive:
        for name, data in files.items():
            archive.writestr(name, data)
    return wheel


def list_rows(env: dict[str, str] | None = None) -> list[str]:
    output = subprocess.check_output(
        ["/bin/bash", str(RUNNER), "--list"], cwd="/", env=env, text=True
    )
    return [line.split(" ", 1)[1] for line in output.splitlines()]


class GateRunnerTests(unittest.TestCase):
    def require_venv_bootstrap(self, python: str | Path) -> None:
        probe = subprocess.run(
            [python, "-I", "-c", "import ensurepip, venv; ensurepip.version()"], capture_output=True,
        )
        if probe.returncode:
            self.skipTest(f"wheel installation needs venv and ensurepip in {python}")

    def test_row_table_has_54_unique_rows_at_stable_indices(self) -> None:
        rows = list_rows()
        self.assertEqual(len(rows), 54)
        self.assertEqual(len(set(rows)), 54)
        expected = {
            0: "fmt",
            1: "clippy-all-features",
            3: "clippy-ops-none",
            24: "clippy-ops-numbers",
            25: "tests-ops",
            28: "clippy-leaves",
            38: "python-bindings",
            41: "fuzz",
            45: "api-glossary",
            46: "iwork-leaf-api",
            47: "tooling-unit",
            48: "crate-boundaries",
            49: "non-iwork-gate",
            50: "corpus-dispositions",
            51: "rustdoc-ops-no-default-features",
            52: "repository-policy",
            53: "python-typecheck",
        }
        for index, name in expected.items():
            self.assertEqual(rows[index], name, index)

    def test_runner_needs_no_login_environment(self) -> None:
        # A systemd scope may start with no HOME and a minimal PATH.
        self.assertEqual(len(list_rows(env={})), 54)

    def test_typecheck_installs_fresh_wheel_with_same_version_as_tools(self) -> None:
        self.require_venv_bootstrap(sys.executable)
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            tools, env = root / "tools", root / "typecheck"
            subprocess.run([sys.executable, "-m", "venv", "--without-pip", tools], check=True)
            tools_site = site_packages(tools / "bin/python")
            (tools_site / "typing_extensions.py").touch()
            dist = tools_site / "typing_extensions-4.7.dist-info"
            dist.mkdir()
            (dist / "METADATA").write_text(
                "Metadata-Version: 2.1\nName: typing-extensions\nVersion: 4.7\n"
            )
            (dist / "WHEEL").write_text("Wheel-Version: 1.0\nRoot-Is-Purelib: true\nTag: py3-none-any\n")
            wheel = write_wheel(root, typed=True)
            with zipfile.ZipFile(wheel) as archive:
                archive.extractall(tools_site)
            (tools_site / "litchi_py/_native.py").write_text('build = "stale"\n')

            subprocess.run(
                ["bash", RUNNER.with_name("install_typecheck_wheel.sh"), tools, env, wheel],
                check=True,
            )
            output = subprocess.check_output(
                [env / "bin/python", "-c", "from litchi_py import _native; print(_native.build)"],
                text=True,
            )
            self.assertEqual(output.strip(), "fresh")
            distributions = subprocess.check_output(
                [env / "bin/python", "-I", "-c",
                 "import importlib.metadata as m; print(*(d.metadata['Name'] for d in m.distributions()), sep='\\n')"],
                text=True,
            )
            self.assertCountEqual(distributions.splitlines(), ["litchi-py", "typing-extensions"])
            reused = subprocess.run(
                ["bash", RUNNER.with_name("install_typecheck_wheel.sh"), tools, env, wheel],
                capture_output=True, text=True,
            )
            self.assertNotEqual(reused.returncode, 0)
            self.assertIn("Expected an empty wheel installation directory", reused.stderr)

            undeclared = subprocess.run(
                ["bash", RUNNER.with_name("install_typecheck_wheel.sh"), tools, root / "undeclared",
                 write_wheel(root, typed=True, declare_dependency=False)],
                capture_output=True, text=True,
            )
            self.assertNotEqual(undeclared.returncode, 0)
            self.assertIn("No module named 'typing_extensions'", undeclared.stderr)

    @unittest.skipUnless(os.environ.get("GATE_PY_VENV"), "client regression needs mypy and Pyright")
    def test_client_checkers_reject_wheel_missing_typing_files(self) -> None:
        checkers = Path(os.environ["GATE_PY_VENV"]) / "bin/python"
        self.require_venv_bootstrap(checkers)
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            tools = root / "tools"
            subprocess.run([checkers, "-m", "venv", "--without-pip", tools], check=True)
            tools_site = site_packages(tools / "bin/python")
            (tools_site / "checkers.pth").write_bytes(subprocess.check_output(
                [checkers, "-I", "-c", "import sys; print(*sys.path, sep='\\n')"]
            ))
            with zipfile.ZipFile(write_wheel(root, typed=True)) as archive:
                archive.extractall(tools_site)

            client = root / "client.py"
            client.write_text(
                '# pyright: strict\nfrom litchi_py._native import identity\n'
                'assert identity("wheel") == "wheel"\n'
            )
            for typed in (True, False):
                with self.subTest(typed=typed):
                    env = root / ("complete" if typed else "incomplete")
                    subprocess.run(
                        ["bash", RUNNER.with_name("install_typecheck_wheel.sh"), tools, env,
                         write_wheel(root, typed=typed)], check=True,
                    )
                    result = subprocess.run(
                        ["bash", RUNNER.with_name("check_typecheck_client.sh"), tools, env, client],
                        stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                    )
                    if typed:
                        self.assertEqual(result.returncode, 0, result.stdout)
                    else:
                        self.assertNotEqual(result.returncode, 0)
                        self.assertIn("[import-untyped]", result.stdout)
                        self.assertIn("reportUnknownVariableType", result.stdout)

    def test_every_fuzz_workspace_has_a_tracked_lock(self) -> None:
        tracked = set(
            subprocess.check_output(
                ["git", "ls-files", "crates/*/fuzz/Cargo.toml", "crates/*/fuzz/Cargo.lock"],
                cwd=ROOT,
                text=True,
            ).split()
        )
        manifests = {p for p in tracked if p.endswith("Cargo.toml")}
        self.assertTrue(manifests)
        for manifest in manifests:
            self.assertIn(manifest.replace("Cargo.toml", "Cargo.lock"), tracked)

    def test_scheduled_fuzz_matrix_and_entry_points(self) -> None:
        listing = ROOT / "tools" / "fuzz_targets.py"
        crates = json.loads(subprocess.check_output([sys.executable, listing]))
        self.assertEqual(sorted(p.name for p in (ROOT / "crates").iterdir()
                                if (p / "fuzz/Cargo.toml").is_file()), crates)
        for crate in crates:
            package = ROOT / "crates" / crate / "fuzz"
            with (package / "Cargo.toml").open("rb") as stream:
                binaries = tomllib.load(stream)["bin"]
            expected = {
                b["name"]: package / b["path"]
                for b in binaries
                if "fuzz_target!(" in (package / b["path"]).read_text()
            }
            sources = {
                path for path in (package / "fuzz_targets").rglob("*.rs")
                if "#![no_main]" in (source := path.read_text()) and "fuzz_target!(" in source
            }
            self.assertEqual(set(expected.values()), sources, crate)
            actual = subprocess.check_output([sys.executable, listing, crate], text=True).split()
            self.assertCountEqual(actual, list(expected), crate)

    def test_shim_execs_the_configured_real_cargo(self) -> None:
        with tempfile.TemporaryDirectory() as scratch:
            fake = Path(scratch) / "cargo"
            fake.write_text('#!/bin/sh\necho "real:$*:${LITCHI_CAPPED-unset}"\n')
            fake.chmod(0o755)
            env = {"PATH": "/usr/bin:/bin", "LITCHI_REAL_CARGO": str(fake), "LITCHI_GATE_NO_SCOPE": "1"}
            output = subprocess.check_output([str(SHIM), "check", "--locked"], env=env, text=True)
            self.assertEqual(output.strip(), "real:check --locked:unset")
            env["LITCHI_REAL_CARGO"] = str(Path(scratch) / "missing")
            result = subprocess.run([str(SHIM), "-V"], env=env, capture_output=True, text=True)
            self.assertEqual(result.returncode, 127)
            self.assertIn("real cargo not found", result.stderr)

    def test_custom_target_dir_gets_a_gate_owned_target(self) -> None:
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            bin_dir = root / "cargo-home/bin"
            bin_dir.mkdir(parents=True)
            for tool in ("cargo", "rustc"):
                fake = bin_dir / tool
                fake.write_text("#!/bin/sh\nexit 0\n")
                fake.chmod(0o755)
            cases = [
                (f"{root}/build-cache", root / "build-cache/target"),
                (f"{root}/slash-cache/", root / "slash-cache/target"),
                (f"{root}/kept/target", root / "kept/target"),
            ]
            for index, (given, expected) in enumerate(cases):
                out = root / f"out-{index}"
                env = {
                    "PATH": "/usr/bin:/bin",
                    "HOME": str(root),
                    "CARGO_HOME": str(root / "cargo-home"),
                    "LITCHI_REAL_CARGO": str(bin_dir / "cargo"),
                    "LITCHI_GATE_NO_SCOPE": "1",
                    "CARGO_TARGET_DIR": given,
                    "GATE_OUT": str(out),
                    "GATE_TMPDIR": str(root / f"tmp-{index}"),
                }
                subprocess.run(
                    ["/bin/bash", str(RUNNER), "custom-target", "ppt-alone"],
                    cwd="/", env=env, capture_output=True, text=True,
                )
                summary = (out / "summary.txt").read_text()
                self.assertIn("ppt-alone=0", summary, given)
                self.assertTrue(expected.is_dir(), given)
                self.assertFalse((expected / "target").exists(), given)

    def test_shim_is_first_on_the_gate_path(self) -> None:
        text = RUNNER.read_text()
        self.assertIn('export PATH="$GATE_DIR/tools/gate/bin:$CARGO_HOME/bin:', text)
        self.assertTrue(os.access(SHIM, os.X_OK))


if __name__ == "__main__":
    unittest.main()
