"""Read shared codec roles and out-of-line Rust modules for boundary checks."""

import re
from pathlib import Path


def iwa_codec_views(roles: str) -> frozenset[str]:
    """Collect every projection following the path and role on each row."""
    return frozenset(view for row in roles.splitlines() for view in row.split()[2:])


def iwa_codec_source(path: Path) -> str:
    """Follow out-of-line modules, keeping test attributes around their bodies."""
    def expand(match: re.Match[str]) -> str:
        child = path.with_suffix("") / f"{match[2]}.rs"
        if not child.is_file():
            return match[0]
        return f"{match[1]} {{\n{iwa_codec_source(child)}\n}}"

    return re.sub(r"(?m)^((?:pub )?mod (\w+));$", expand, path.read_text(encoding="utf-8"))
