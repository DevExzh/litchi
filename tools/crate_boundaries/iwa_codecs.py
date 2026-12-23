"""Keep generated Buffa views between the schema and codec crates."""

import re
from pathlib import Path

from tools.crate_boundaries.common import ROOT, _mask_rust_non_code


WIRE_CRATE = re.compile(r"\b(?:litchi_iwa_protos|litchi_iwa_codecs)\b")


def audit_iwa_generated_view_imports(root: Path = ROOT) -> list[str]:
    """Format adapters must use the focused codec for each exposed view."""
    violations = []
    view = re.compile(r"\bbuffa_\w+_generated\b")
    for src in sorted((root / "crates").glob("litchi*/src")):
        if src.parent.name in {"litchi-iwa-protos", "litchi-iwa-codecs"}:
            continue
        for path in sorted(src.rglob("*.rs")):
            source = path.read_text(encoding="utf-8")
            if "buffa_" not in source:
                continue
            match = view.search(_mask_rust_non_code(source))
            if match:
                violations.append(
                    f"{path.relative_to(root)} uses {match.group()} directly, "
                    "use litchi-iwa-codecs instead"
                )
    return violations
