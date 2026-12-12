"""List the crate matrix or the libFuzzer targets of a standalone fuzz package."""

import json
import sys
import tomllib
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def workspaces():
    return sorted(p.parent.parent.name for p in (ROOT / "crates").glob("*/fuzz/Cargo.toml"))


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
