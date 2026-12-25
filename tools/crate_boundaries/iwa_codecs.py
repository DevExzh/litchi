"""Keep generated Buffa views between the schema and codec crates."""

import re
from pathlib import Path

from tools.crate_boundaries.common import (
    IWA_PROTOS_FACADE_SOURCE,
    ROOT,
    _mask_rust_cfg_test_items,
    _mask_rust_comments,
    _mask_rust_non_code,
    _rust_generated_module_include_is_valid,
    _rust_root_generated_public_leaks,
    _rust_root_level_matches,
    _rust_root_level_module_declarations,
)


WIRE_CRATE = re.compile(r"\b(?:litchi_iwa_protos|litchi_iwa_codecs)\b")


def audit_iwa_generated_view_imports(root: Path = ROOT) -> list[str]:
    """Format adapters must use the focused codec for each exposed view."""
    violations = []
    view = re.compile(r"\bbuffa_\w+_generated\b")
    for crate in sorted((root / "crates").glob("*")):
        if crate.name in {"litchi-iwa-protos", "litchi-iwa-codecs"}:
            continue
        for path in sorted(crate.rglob("*.rs")):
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


def check_cell_projection(
    root: Path, codec_modules: str, candidates: frozenset[str]
) -> list[str]:
    """Cell wrappers may share a generated view, hidden in the schema crate."""
    path = root / IWA_PROTOS_FACADE_SOURCE
    schema = _mask_rust_cfg_test_items(path.read_text(encoding="utf-8")) if path.is_file() else ""
    declarations = _rust_root_level_module_declarations(schema, candidates)
    if not declarations:
        return [f"missing cell projection in {IWA_PROTOS_FACADE_SOURCE}: {sorted(candidates)}"]

    violations = []
    for name, _, shape, body, line in declarations:
        hidden = re.compile(rf"(?m)#\s*\[\s*doc\s*\(\s*hidden\s*\)\s*\]\s*pub\s+mod\s+{name}\b")
        location = f"{IWA_PROTOS_FACADE_SOURCE}:{line}"
        if len(_rust_root_level_matches(schema, hidden)) != 1:
            violations.append(f"{name} generated projection module must remain hidden: {location}")
        if shape != "inline" or not _rust_generated_module_include_is_valid(body) or (
            name == "buffa_numbers_table_cell_duration_format_generated"
            and not re.search(
                r'buffa[^"\n]*duration|duration[^"\n]*buffa', _mask_rust_comments(body), re.I
            )
        ):
            violations.append(f"{name} generated projection module has invalid include shape: {location}")
    for source in (schema, codec_modules):
        if _rust_root_generated_public_leaks(source, candidates):
            violations.append(f"cell codec must not re-export a generated projection: {sorted(candidates)}")
    return violations
