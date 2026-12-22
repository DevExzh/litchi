#!/usr/bin/env python3
"""Opt-in sccache setup for one checkout.

Nothing in the repository turns sccache on: a plain `cargo` command, CI and
the release gate never use it. This tool starts one background server per
sccache version and gives cargo the environment under which target directories
and checkouts reuse each other's compiled crates.

Usage:
    eval "$(python3 tools/sccache_env.py env)"        # this shell
    python3 tools/sccache_env.py run -- cargo build   # one command
    python3 tools/sccache_env.py stats | stop

Without a usable sccache, `env` prints no settings and `run` runs the command
as it is, so a build never fails because the cache is missing.

Settings, read from the environment:
    SCCACHE_PATH         the sccache binary (default: `sccache` on PATH).
    SCCACHE_DIR          the cache (default: litchi-sccache/<version> in the
                         user's cache directory).
    SCCACHE_CACHE_SIZE   its size limit (default: 20G).
    SCCACHE_SERVER_PORT  the server's port (default: derived from the user and
                         the sccache version).
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shlex
import shutil
import subprocess
import sys
import zlib
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

#: First version that reads SCCACHE_BASEDIRS from each compile, so that a
#: running server serves checkouts and target directories added later. The
#: versions before it fix the list when the server starts.
PER_COMPILE_BASEDIRS = (0, 21)
#: First version that caches procedural macros, and whose clients run the
#: compiler themselves.
PROC_MACROS = (0, 22)

#: Variables whose values may stay in a compiled crate and are used at run
#: time. They are hashed as they are, so such a crate is never shared between
#: checkouts.
VERBATIM_VARIABLES = "CARGO_MANIFEST_DIR,CARGO_MANIFEST_PATH"


def note(message: str) -> None:
    print(f"sccache_env: {message}", file=sys.stderr)


def find_sccache(environ: dict[str, str]) -> tuple[str, tuple[int, ...]] | None:
    """The binary's absolute path and version, or None with a note."""
    requested = environ.get("SCCACHE_PATH") or "sccache"
    path = shutil.which(requested, path=environ.get("PATH"))
    if path is None:
        note(f"{requested} not found; building without a cache")
        return None
    path = os.path.abspath(path)
    try:
        output = subprocess.run(
            [path, "--version"], capture_output=True, text=True, timeout=30, check=True
        ).stdout
    except (OSError, subprocess.SubprocessError) as error:
        note(f"{path} does not run ({error}); building without a cache")
        return None
    match = re.search(r"\bsccache (\d+(?:\.\d+)+)", output)
    if match is None:
        note(f"{path} reports no sccache version; building without a cache")
        return None
    return path, tuple(int(part) for part in match[1].split("."))


def lost_features(version: tuple[int, ...]) -> list[str]:
    """What this version cannot do, in words for the user."""
    lost = []
    if version < PER_COMPILE_BASEDIRS:
        lost.append(
            "crates are reused only for the same checkout and target directory paths; "
            "in another one, generated code and every crate that depends on it recompile"
        )
    if version < PROC_MACROS:
        lost.append("procedural macros recompile in every new target directory")
    return lost


def target_directory(root: Path, environ: dict[str, str], command: list[str]) -> str:
    """Where cargo puts this command's output."""
    chosen = None
    for index, argument in enumerate(command):
        if argument == "--":
            break
        if argument == "--target-dir" and index + 1 < len(command):
            chosen = command[index + 1]
        elif argument.startswith("--target-dir="):
            chosen = argument.partition("=")[2]
    if chosen is not None:
        return os.path.abspath(chosen)
    try:
        output = subprocess.run(
            ["cargo", "metadata", "--no-deps", "--offline", "--format-version", "1"],
            cwd=root,
            env=environ,
            capture_output=True,
            text=True,
            check=True,
        ).stdout
        return json.loads(output)["target_directory"]
    except (OSError, subprocess.SubprocessError, ValueError, KeyError):
        return os.path.abspath(root / (environ.get("CARGO_TARGET_DIR") or "target"))


def base_directories(root: Path, target: str) -> list[str]:
    """The path prefixes that must not tie a cached crate to this checkout."""
    directories = []
    for path in (str(root), target):
        for spelling in (path, os.path.realpath(path)):
            if os.pathsep in spelling:
                note(f"{spelling} contains '{os.pathsep}'; its crates are not shared")
            elif spelling not in directories:
                directories.append(spelling)
    return directories


def cache_home(environ: dict[str, str]) -> Path:
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Caches"
    if os.name == "nt" and environ.get("LOCALAPPDATA"):
        return Path(environ["LOCALAPPDATA"])
    return Path(environ.get("XDG_CACHE_HOME") or Path.home() / ".cache")


def settings(
    sccache: str,
    version: tuple[int, ...],
    root: Path,
    target: str,
    environ: dict[str, str],
) -> dict[str, str]:
    """The variables cargo and the server need."""
    name = ".".join(map(str, version))
    # A client and a server of different versions do not work together, and a
    # cache directory supports one server, so each version has its own.
    identity = f"{getattr(os, 'getuid', lambda: 0)()} {name}".encode()
    values = {
        "RUSTC_WRAPPER": sccache,
        # sccache does not cache incremental crates.
        "CARGO_INCREMENTAL": "0",
        "SCCACHE_DIR": environ.get("SCCACHE_DIR")
        or str(cache_home(environ) / "litchi-sccache" / name),
        "SCCACHE_CACHE_SIZE": environ.get("SCCACHE_CACHE_SIZE") or "20G",
        "SCCACHE_SERVER_PORT": environ.get("SCCACHE_SERVER_PORT")
        or str(42000 + zlib.crc32(identity) % 2000),
        "SCCACHE_IDLE_TIMEOUT": environ.get("SCCACHE_IDLE_TIMEOUT") or "0",
        # Compile directly when the server stops in the middle of a build.
        "SCCACHE_IGNORE_SERVER_IO_ERROR": "1",
    }
    if version >= PER_COMPILE_BASEDIRS:
        values["SCCACHE_BASEDIRS"] = os.pathsep.join(base_directories(root, target))
        values["SCCACHE_BASEDIRS_VERBATIM_ENV_DEPS"] = VERBATIM_VARIABLES
    if version >= PROC_MACROS:
        values["SCCACHE_CACHE_PROC_MACROS"] = "1"
        # Compile in the calling process, so that cargo's job limit and the
        # shell's CPU and memory limits hold; the server only stores.
        values["SCCACHE_CLIENT_SIDE"] = environ.get("SCCACHE_CLIENT_SIDE") or "1"
    return values


def ask_server(sccache: str, environ: dict[str, str], *arguments: str) -> tuple[bool, str]:
    """Whether the command succeeded, and its output."""
    try:
        answer = subprocess.run(
            [sccache, *arguments], env=environ, capture_output=True, text=True, timeout=30
        )
    except (OSError, subprocess.SubprocessError) as error:
        return False, str(error)
    return answer.returncode == 0, answer.stdout + answer.stderr


def start_server(sccache: str, version: tuple[int, ...], environ: dict[str, str]) -> bool:
    """Start the server, or make sure that the running one can be used."""
    # The server keeps its environment for its whole life, so the settings of
    # one checkout must not be its defaults for the others.
    server = {
        name: value
        for name, value in environ.items()
        if name not in ("SCCACHE_BASEDIRS", "RUSTC_WRAPPER")
    }
    port = environ["SCCACHE_SERVER_PORT"]
    started, output = ask_server(sccache, server, "--start-server")
    if not started and "in use" not in output.lower():
        note(f"no server on port {port}; building without a cache: {output.strip()}")
        return False
    # The port may belong to a server started with other settings, or to
    # another program. A build that talks to the wrong one can fail.
    answered, report = ask_server(sccache, server, "--show-stats", "--stats-format=json")
    try:
        found = json.loads(report) if answered else {}
    except ValueError:
        found = {}
    name = ".".join(map(str, version))
    problem = None
    if found.get("version") != name:
        problem = f"port {port} is held by another sccache version or another program"
    elif version < PER_COMPILE_BASEDIRS and found.get("basedirs"):
        # Such a server strips these from every compile, and may hand out a
        # crate that names the wrong checkout.
        problem = f"the server on port {port} has fixed base directories {found['basedirs']}"
    if problem:
        note(f"{problem}; building without a cache. Stop it or set another SCCACHE_SERVER_PORT")
        return False
    location = str(found.get("cache_location", ""))
    if json.dumps(environ["SCCACHE_DIR"]) not in location:
        note(f"the server on port {port} was started with another cache: {location}")
    return True


def prepare(environ: dict[str, str], command: list[str]) -> dict[str, str]:
    """The settings to apply, or none when the cache cannot be used."""
    wrapper = environ.get("RUSTC_WRAPPER")
    if wrapper and "sccache" not in os.path.basename(wrapper):
        note(f"RUSTC_WRAPPER is already {wrapper}; leaving it alone")
        return {}
    found = find_sccache(environ)
    if found is None:
        return {}
    sccache, version = found
    values = settings(sccache, version, ROOT, target_directory(ROOT, environ, command), environ)
    if not start_server(sccache, version, {**environ, **values}):
        return {}
    for loss in lost_features(version):
        note(f"sccache {'.'.join(map(str, version))} is old: {loss}")
    return values


def main(arguments: list[str]) -> int:
    parser = argparse.ArgumentParser(
        description="Opt-in sccache setup for this checkout.",
        epilog="See docs/development.md.",
    )
    actions = parser.add_subparsers(dest="action", required=True)
    actions.add_parser("env", help="start the server and print shell exports for `eval`")
    run = actions.add_parser("run", help="start the server and run one command with the cache")
    run.add_argument("command", nargs=argparse.REMAINDER, help="-- cargo ...")
    actions.add_parser("stats", help="show the server's statistics")
    actions.add_parser("stop", help="stop the server; builds in flight go on without it")
    options = parser.parse_args(arguments)
    environ = dict(os.environ)

    if options.action == "env":
        for name, value in prepare(environ, []).items():
            print(f"export {name}={shlex.quote(value)}")
        return 0
    if options.action == "run":
        command = options.command[1:] if options.command[:1] == ["--"] else options.command
        if not command:
            parser.error("run needs a command, such as `run -- cargo build`")
        environ.update(prepare(environ, command))
        return subprocess.run(command, env=environ).returncode

    found = find_sccache(environ)
    if found is None:
        return 1
    sccache, version = found
    environ.update(settings(sccache, version, ROOT, str(ROOT / "target"), environ))
    flag = "--show-stats" if options.action == "stats" else "--stop-server"
    return subprocess.run([sccache, flag], env=environ).returncode


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
