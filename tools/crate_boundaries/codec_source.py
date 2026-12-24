"""Read shared codec roles and out-of-line Rust modules for boundary checks."""

import re
from pathlib import Path


def iwa_codec_views(roles: str) -> frozenset[str]:
    """Collect every projection following the path and role on each row."""
    return frozenset(view for row in roles.splitlines() for view in row.split()[2:])


def iwa_codec_source(path: Path) -> str:
    """Follow out-of-line modules, keeping test attributes around their bodies."""
    source = _module_source(path)
    # A child module can use a crate-wide wire reader directly.
    root = next((parent for parent in path.parents if parent.name == "src"), None)
    if root is not None:
        for name in ("input", "scalar"):
            shared = root / f"{name}.rs"
            if f"crate::{name}::" in source and shared.is_file():
                source += "\n" + shared.read_text(encoding="utf-8")
    return source


def _module_source(path: Path) -> str:
    def expand(match: re.Match[str]) -> str:
        if match[1]:
            # Shared leaf modules use the parent codec's local types.
            leaf = path.parent / match[1]
            if not leaf.is_file():
                return match[0]
            return f"{match[2]} {{\n{leaf.read_text(encoding='utf-8')}\n}}"
        child = path.with_suffix("") / f"{match[3]}.rs"
        if not child.is_file():
            return match[0]
        return f"{match[2]} {{\n{_module_source(child)}\n}}"

    return re.sub(
        r'(?m)^(?:#\[path = "(\w+\.rs|\.\./(?:input|scalar|reference)\.rs)"\]\n)?((?:pub )?mod (\w+));$',
        expand,
        path.read_text(encoding="utf-8"),
    )
