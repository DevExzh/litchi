#!/usr/bin/env python3
"""Check, order and publish the workspace crates to crates.io.

The publication order is derived from `cargo metadata`: a crate is published
only after every workspace crate it depends on. Normal and build dependencies
always count; a dev-dependency counts when it carries a version requirement,
because Cargo keeps such dev-dependencies in the packaged manifest.

Subcommands:

  order     print the publishable crates in publication order
  check     validate the manifests for publication; exit 1 on a blocker
  publish   publish in order (`--dry-run` packages and verifies instead)

`publish --dry-run` runs one `cargo publish --workspace --dry-run`, which
resolves not-yet-published workspace crates through a local overlay registry,
so it needs no network write access and no token. A real publish runs
`cargo publish -p <crate>` per crate, in order, and refuses a crate whose
version is already on crates.io unless `--skip-published` is given (to resume
an interrupted release).

Publish `litchi-iwa-protos` only with this script. It adds the generated Rust
sources to the package; a plain `cargo publish -p litchi-iwa-protos` leaves
them out, and the users of that package would need `protoc`.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
import time
import tomllib
import urllib.error
import urllib.request
from collections.abc import Callable, Iterable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
SPARSE_INDEX = "https://index.crates.io"
# The build script of litchi-iwa-protos writes it next to the generated sources.
SCHEMA_DIGEST_FILE = "schemas.sha256"
# crates.io answers HTTP 429 when the new-crate publication rate is exceeded.
# Match the response wording rather than every occurrence of the number 429 in
# compiler output, which can be an unrelated source line or diagnostic.
RATE_LIMIT_MARKERS = (
    "429 too many requests",
    "http 429",
    "status code 429",
    "rate limit exceeded",
    "rate limited",
)

# These manifest findings are currently expected in ordinary CI because the
# corresponding external releases are handled separately from this workspace.
# Keep the complete diagnostic text so a changed dependency, path, or reason
# fails CI instead of being silently accepted as an old exception.
KNOWN_CI_MANIFEST_BLOCKERS = frozenset(
    {
        "litchi-cli: `flate2` is replaced by `[patch.crates-io]` "
        "(vendor/flate2); the published crate builds against the "
        "unpatched crates.io release instead",
        "litchi-equation: `mathema` comes from git; crates.io resolves it by "
        "version (^0.1.0), so that version must exist on crates.io",
        "litchi-fonts: `allsorts` is replaced by `[patch.crates-io]` "
        "(vendor/allsorts); the published crate builds against the "
        "unpatched crates.io release instead",
        "litchi-imgconv: `flate2` is replaced by `[patch.crates-io]` "
        "(vendor/flate2); the published crate builds against the "
        "unpatched crates.io release instead",
        "litchi-iwa-archive: `flate2` is replaced by `[patch.crates-io]` "
        "(vendor/flate2); the published crate builds against the "
        "unpatched crates.io release instead",
        "litchi-odf-common: `flate2` is replaced by `[patch.crates-io]` "
        "(vendor/flate2); the published crate builds against the "
        "unpatched crates.io release instead",
        "litchi-odraw: `flate2` is replaced by `[patch.crates-io]` "
        "(vendor/flate2); the published crate builds against the "
        "unpatched crates.io release instead",
        "litchi-ops: `flate2` is replaced by `[patch.crates-io]` "
        "(vendor/flate2); the published crate builds against the "
        "unpatched crates.io release instead",
        "litchi-ppt: `flate2` is replaced by `[patch.crates-io]` "
        "(vendor/flate2); the published crate builds against the "
        "unpatched crates.io release instead",
        "soapberry-zip: `flate2` is replaced by `[patch.crates-io]` "
        "(vendor/flate2); the published crate builds against the "
        "unpatched crates.io release instead",
    }
)


@dataclass(frozen=True)
class Dependency:
    name: str
    kind: str  # "normal", "build" or "dev"
    req: str
    path: str | None
    source: str | None


@dataclass(frozen=True)
class Package:
    name: str
    version: str
    manifest_path: str
    publishable: bool
    description: str | None
    license: str | None
    dependencies: tuple[Dependency, ...] = field(default_factory=tuple)


@dataclass
class Report:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def load_metadata(root: Path = ROOT) -> Mapping[str, Any]:
    output = subprocess.run(
        ["cargo", "metadata", "--format-version", "1", "--no-deps"],
        cwd=root,
        check=True,
        stdout=subprocess.PIPE,
    ).stdout
    result: Mapping[str, Any] = json.loads(output)
    return result


def parse_packages(metadata: Mapping[str, Any]) -> dict[str, Package]:
    members = set(metadata["workspace_members"])
    packages: dict[str, Package] = {}
    for raw in metadata["packages"]:
        if raw["id"] not in members:
            continue
        # `publish = false` is reported as an empty list; `None` means any
        # registry.
        publish = raw.get("publish")
        publishable = publish is None or "crates-io" in publish
        dependencies = tuple(
            Dependency(
                name=dep["name"],
                kind=dep.get("kind") or "normal",
                req=dep["req"],
                path=dep.get("path"),
                source=dep.get("source"),
            )
            for dep in raw["dependencies"]
        )
        packages[raw["name"]] = Package(
            name=raw["name"],
            version=raw["version"],
            manifest_path=raw["manifest_path"],
            publishable=publishable,
            description=raw.get("description"),
            license=raw.get("license") or raw.get("license_file"),
            dependencies=dependencies,
        )
    return packages


def _counts_for_order(dep: Dependency) -> bool:
    return dep.kind != "dev" or dep.req != "*"


def publication_order(
    packages: Mapping[str, Package], exclude: Iterable[str] = ()
) -> list[str]:
    """Topologically sort the publishable crates; ties break by name."""
    excluded = set(exclude)
    selected = {
        name for name, pkg in packages.items() if pkg.publishable and name not in excluded
    }
    edges: dict[str, set[str]] = {name: set() for name in selected}
    for name in selected:
        for dep in packages[name].dependencies:
            if dep.name in selected and dep.name != name and _counts_for_order(dep):
                edges[name].add(dep.name)
    order: list[str] = []
    done: set[str] = set()
    while len(order) < len(selected):
        ready = sorted(n for n in selected - done if edges[n] <= done)
        if not ready:
            cycle = sorted(selected - done)
            raise ValueError("dependency cycle among: " + ", ".join(cycle))
        order.extend(ready)
        done.update(ready)
    return order


def patched_crates(root: Path = ROOT) -> dict[str, str]:
    """Return `[patch.crates-io]` entries of the workspace manifest."""
    with (root / "Cargo.toml").open("rb") as handle:
        manifest = tomllib.load(handle)
    patches = manifest.get("patch", {}).get("crates-io", {})
    return {
        name: str(spec.get("path") or spec.get("git") or spec)
        for name, spec in patches.items()
    }


def check(
    packages: Mapping[str, Package],
    patches: Mapping[str, str],
    exclude: Iterable[str] = (),
) -> Report:
    report = Report()
    excluded = set(exclude)
    for name in sorted(packages):
        pkg = packages[name]
        if not pkg.publishable or name in excluded:
            continue
        if not pkg.description:
            report.errors.append(f"{name}: `description` is required by crates.io")
        if not pkg.license:
            report.errors.append(f"{name}: `license` or `license-file` is required")
        for dep in pkg.dependencies:
            if dep.kind == "dev" and dep.req == "*":
                # Cargo drops unversioned path dev-dependencies when packaging.
                continue
            if dep.path is not None and dep.req == "*":
                report.errors.append(
                    f"{name}: path dependency `{dep.name}` has no version requirement"
                )
            target = packages.get(dep.name)
            if target is not None and dep.path is not None and not target.publishable:
                report.errors.append(
                    f"{name}: depends on `{dep.name}`, which has `publish = false`"
                )
            if dep.source is not None and dep.source.startswith("git+"):
                report.errors.append(
                    f"{name}: `{dep.name}` comes from git; crates.io resolves it by "
                    f"version ({dep.req}), so that version must exist on crates.io"
                )
            if dep.name in patches and dep.kind != "dev":
                report.errors.append(
                    f"{name}: `{dep.name}` is replaced by `[patch.crates-io]` "
                    f"({patches[dep.name]}); the published crate builds against the "
                    "unpatched crates.io release instead"
                )
    try:
        publication_order(packages, excluded)
    except ValueError as error:
        report.errors.append(str(error))
    return report


def classify_ci_errors(errors: Iterable[str]) -> tuple[list[str], list[str]]:
    """Split exact, currently known findings from new manifest errors."""
    known: list[str] = []
    unexpected: list[str] = []
    for error in errors:
        if error in KNOWN_CI_MANIFEST_BLOCKERS:
            known.append(error)
        else:
            unexpected.append(error)
    return known, unexpected


def report_check(report: Report, *, ci: bool = False) -> int:
    """Print a manifest report and return its strict or CI exit status."""
    if ci:
        known, unexpected = classify_ci_errors(report.errors)
        for error in known:
            print(f"known manifest blocker: {error}")
        for error in unexpected:
            print(f"error: {error}")
        if unexpected:
            return 1
        if known:
            print("manifest checks pass with the known blockers above")
        else:
            print("all publishable crates pass the manifest checks")
        return 0

    for warning in report.warnings:
        print(f"warning: {warning}")
    for error in report.errors:
        print(f"error: {error}")
    if not report.errors:
        print("all publishable crates pass the manifest checks")
    return 1 if report.errors else 0


def index_path(name: str) -> str:
    lower = name.lower()
    if len(lower) <= 2:
        return f"{len(lower)}/{lower}"
    if len(lower) == 3:
        return f"3/{lower[0]}/{lower}"
    return f"{lower[:2]}/{lower[2:4]}/{lower}"


def published_versions(name: str) -> set[str]:
    url = f"{SPARSE_INDEX}/{index_path(name)}"
    request = urllib.request.Request(url, headers={"User-Agent": "workspace-publish-check"})
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            body = response.read().decode("utf-8")
    except urllib.error.HTTPError as error:
        if error.code == 404:
            return set()
        raise
    return {json.loads(line)["vers"] for line in body.splitlines() if line.strip()}


def is_rate_limited(output: str) -> bool:
    """Return whether cargo reported a crates.io rate-limit response."""
    normalized = re.sub(r"\s+", " ", output.casefold())
    return any(marker in normalized for marker in RATE_LIMIT_MARKERS) or (
        "too many requests" in normalized
        and ("publish" in normalized or "crates.io" in normalized)
    )


class StagingError(RuntimeError):
    """The generated sources cannot be added to the package."""


def schema_digest(crate: Path) -> str:
    """Digest the iWork schemas like `schema_digest` in `build/prebuilt.rs`."""
    source = crate / "src"
    files = sorted(
        (path.relative_to(source).as_posix().encode(), path)
        for directory in ("protos", "buffa-projections")
        for path in (source / directory).rglob("*.proto")
    )
    digest = hashlib.sha256()
    for name, path in files:
        content = path.read_bytes().replace(b"\r\n", b"\n")
        digest.update(name + b"\0" + hashlib.sha256(content).digest())
    return digest.hexdigest()


@contextmanager
def staged_iwa_sources(
    selection: Sequence[str], *, allow_dirty: bool, root: Path = ROOT
) -> Iterator[None]:
    """Package the checked generator output so consumers can build without protoc."""
    crate = "litchi-iwa-protos"
    directory = root / "crates" / crate
    staging = directory / "prebuilt"
    if staging.exists():
        raise StagingError(
            f"{staging} already exists, probably because an earlier run was stopped; "
            "make sure no other publication is running, delete this directory and "
            "run the command again"
        )
    output = subprocess.check_output(
        ["cargo", "check", "-p", crate, "--message-format=json-render-diagnostics"],
        cwd=root, text=True,
    )
    # Use Cargo's current build result, even when several profiles are cached.
    (source,) = (
        Path(event["out_dir"]) for event in map(json.loads, output.splitlines())
        if event["reason"] == "build-script-executed"
        and (Path(event["out_dir"]) / "iwa_protos.rs").is_file()
    )
    # Cargo decides by file times whether to generate again, so its result can
    # be older than the schemas.
    recorded = source / SCHEMA_DIGEST_FILE
    if not recorded.is_file() or recorded.read_text().strip() != schema_digest(directory):
        raise StagingError(
            f"the generated sources of {crate} do not match its .proto files; run "
            f"`cargo clean -p {crate}` and then this command again"
        )
    # Cargo counts even ignored files in an explicit package include list
    # as dirty. Run its clean-tree check on the same selection before adding
    # the generated files, which exist only for this invocation.
    if not allow_dirty:
        subprocess.run(
            ["cargo", "package", "--list", *selection],
            cwd=root, stdout=subprocess.DEVNULL, check=True,
        )
    staging.mkdir()
    try:
        for path in [recorded, *source.rglob("*.rs")]:
            target = staging / path.relative_to(source)
            target.parent.mkdir(exist_ok=True, parents=True)
            shutil.copyfile(path, target)
        yield
    finally:
        shutil.rmtree(staging)


def run_publish(
    order: Sequence[str],
    packages: Mapping[str, Package],
    *,
    skip_published: bool,
    allow_dirty: bool,
    retry_wait: int,
    max_retries: int,
    versions: Callable[[str], set[str]] = published_versions,
    runner: Callable[[list[str]], subprocess.CompletedProcess[str]] | None = None,
    sleep: Callable[[float], None] = time.sleep,
) -> int:
    def default_runner(command: list[str]) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            command, cwd=ROOT, text=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT
        )

    run = runner or default_runner

    # Query every intended version before the first upload. A later duplicate
    # must not leave an earlier subset of the release published accidentally.
    published: dict[str, bool] = {
        name: packages[name].version in versions(name) for name in order
    }
    duplicates = [name for name in order if published[name]]
    if duplicates and not skip_published:
        for name in duplicates:
            version = packages[name].version
            print(
                f"error: {name} {version} is already on crates.io; bump the version "
                "or pass --skip-published to resume an interrupted release",
                file=sys.stderr,
            )
        return 1

    for name in order:
        version = packages[name].version
        if published[name]:
            if skip_published:
                print(f"skip {name} {version}: already on crates.io", flush=True)
                continue
        command = ["cargo", "publish", "-p", name]
        if allow_dirty:
            command.append("--allow-dirty")
        for attempt in range(max_retries + 1):
            print(f"publish {name} {version} (attempt {attempt + 1})", flush=True)
            if name == "litchi-iwa-protos":
                with staged_iwa_sources(["-p", name], allow_dirty=allow_dirty):
                    result = run(["cargo", "publish", "-p", name, "--allow-dirty"])
            else:
                result = run(command)
            print(result.stdout, end="", flush=True)
            if result.returncode == 0:
                break
            if attempt < max_retries and is_rate_limited(result.stdout):
                print(f"rate limited; waiting {retry_wait} s", flush=True)
                sleep(retry_wait)
                continue
            print(f"error: publishing {name} failed", file=sys.stderr)
            return 1
    return 0


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "--exclude", action="append", default=[], metavar="CRATE",
        help="leave a crate out (repeatable)",
    )
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("order")
    check_parser = sub.add_parser("check")
    check_parser.add_argument(
        "--ci",
        action="store_true",
        help="allow only the exact known manifest blockers in ordinary CI",
    )
    publish = sub.add_parser("publish")
    publish.add_argument("--dry-run", action="store_true")
    publish.add_argument(
        "--no-verify", action="store_true",
        help="with --dry-run: package without building each crate",
    )
    publish.add_argument("--allow-dirty", action="store_true")
    publish.add_argument("--skip-published", action="store_true")
    publish.add_argument("--retry-wait", type=int, default=600, metavar="SECONDS")
    publish.add_argument("--max-retries", type=int, default=12)
    args = parser.parse_args(argv)

    packages = parse_packages(load_metadata())
    if args.command == "order":
        for name in publication_order(packages, args.exclude):
            print(name)
        return 0
    if args.command == "check":
        report = check(packages, patched_crates(), args.exclude)
        return report_check(report, ci=args.ci)

    order = publication_order(packages, args.exclude)
    if args.dry_run:
        selection = ["--workspace"]
        unpublishable = sorted(n for n, p in packages.items() if not p.publishable)
        for name in sorted(set(args.exclude) | set(unpublishable)):
            selection += ["--exclude", name]
        command = ["cargo", "publish", "--dry-run", *selection]
        if args.no_verify:
            command.append("--no-verify")
        if args.allow_dirty or "litchi-iwa-protos" in order:
            command.append("--allow-dirty")
        print("publication order: " + " ".join(order), flush=True)
        print("+ " + " ".join(command), flush=True)
        if "litchi-iwa-protos" in order:
            with staged_iwa_sources(selection, allow_dirty=args.allow_dirty):
                return subprocess.run(command, cwd=ROOT).returncode
        return subprocess.run(command, cwd=ROOT).returncode
    return run_publish(
        order,
        packages,
        skip_published=args.skip_published,
        allow_dirty=args.allow_dirty,
        retry_wait=args.retry_wait,
        max_retries=args.max_retries,
    )


if __name__ == "__main__":
    try:
        sys.exit(main())
    except StagingError as error:
        sys.exit(f"error: {error}")
