"""Keep generated Buffa views between the schema and codec crates."""

import re
from pathlib import Path

from tools.crate_boundaries.common import (
    IWA_CODEC_EXPOSED_VIEWS,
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


def audit_iwa_schema_projections(root: Path = ROOT) -> list[str]:
    """Each view in the codec inventory has one hidden schema module."""
    path = root / IWA_PROTOS_FACADE_SOURCE
    if not path.is_file():
        return [f"missing IWA schema facade: {IWA_PROTOS_FACADE_SOURCE}"]
    schema = _mask_rust_cfg_test_items(path.read_text(encoding="utf-8"))
    views = IWA_CODEC_EXPOSED_VIEWS
    declarations = _rust_root_level_module_declarations(schema, views)
    remaining = set(views)
    code = _mask_rust_non_code(schema)
    violations = []
    for name, visibility, shape, body, line in declarations:
        location = f"{IWA_PROTOS_FACADE_SOURCE}:{line}"
        if name not in remaining:
            violations.append(f"duplicate projection {name}: {location}")
        remaining.discard(name)
        hidden = f"#[doc(hidden)]\npub mod {name} {{"
        if visibility != "pub " or hidden not in code:
            violations.append(f"projection {name} must be public and hidden: {location}")
        else:
            code = code.replace(hidden, "", 1)
        if shape != "inline" or not _rust_generated_module_include_is_valid(body):
            violations.append(f"invalid projection include for {name}: {location}")
    for name in sorted(remaining):
        violations.append(f"missing codec projection {name}: {IWA_PROTOS_FACADE_SOURCE}")
    for name in re.findall(r"\bpub\s+mod\s+(?:r#)?(\w*generated)\b", code):
        violations.append(f"unexpected generated module {name}: {IWA_PROTOS_FACADE_SOURCE}")
    for line in _rust_root_generated_public_leaks(schema, views):
        violations.append(f"schema re-exports a generated view: {IWA_PROTOS_FACADE_SOURCE}:{line}")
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
