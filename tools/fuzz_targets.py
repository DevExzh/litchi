"""List the crate matrix or the libFuzzer targets of a standalone fuzz package."""

import json
import sys
import tomllib
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def patches(manifest):
    with manifest.open("rb") as stream:
        table = tomllib.load(stream).get("patch", {}).get("crates-io", {})
    return {
        name: {**spec, "path": (manifest.parent / spec["path"]).resolve()}
        if "path" in spec else spec
        for name, spec in table.items()
    }


def workspaces():
    # Standalone cargo-fuzz workspaces do not inherit the root's patches.
    expected = patches(ROOT / "Cargo.toml")
    crates = []
    for manifest in sorted((ROOT / "crates").glob("*/fuzz/Cargo.toml")):
        if patches(manifest) != expected:
            sys.exit(f"{manifest}: [patch.crates-io] must match the repository root")
        crates.append(manifest.parent.parent.name)
    return sorted(crates)


def targets(crate):
    package = ROOT / "crates" / crate / "fuzz"
    with (package / "Cargo.toml").open("rb") as stream:
        manifest = tomllib.load(stream)
    return [
        target["name"]
        for target in manifest["bin"]
        if not target["name"].startswith("smoke_") and target["name"] != "replay"
    ]


if __name__ == "__main__":
    if len(sys.argv) == 1:
        print(json.dumps(workspaces()))
    else:
        print(" ".join(targets(sys.argv[1])))
