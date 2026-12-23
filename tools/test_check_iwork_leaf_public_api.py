from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from tools import check_iwork_leaf_public_api as public_api


def document(
    crate: str = "litchi_numbers",
    *,
    leak: str | None = None,
    leak_name: str | None = None,
    argument: str = "selector",
    semantic: bool = False,
) -> dict:
    """Build a small rustdoc document with one public semantic reader."""
    module = public_api.semantic_module(crate)
    paths: dict[str, dict[str, object]] = {
        "0": {"path": [crate], "kind": "module"},
        "1": {"path": [crate, module], "kind": "module"},
        "2": {"path": [crate, module, "Document"], "kind": "struct"},
        "3": {
            "path": [crate, module, "Document", "open"],
            "kind": "function",
        },
        "4": {"path": [crate, "Document"], "kind": "struct"},
    }
    index: dict[str, dict[str, object]] = {
        "0": {
            "name": crate,
            "crate_id": 0,
            "inner": {"module": {"items": ["1", "4"]}},
        },
        "1": {
            "name": module,
            "crate_id": 0,
            "inner": {"module": {"items": ["2", "3"]}},
        },
        "2": {
            "name": "Document",
            "crate_id": 0,
            "inner": {"struct": {"fields": [], "impls": ["3"]}},
        },
        "3": {
            "name": "open",
            "crate_id": 0,
            "inner": {
                "function": {
                    "sig": {
                        "inputs": [
                            [
                                argument,
                                {
                                    "resolved_path": {
                                        "id": "2",
                                    }
                                },
                            ]
                        ],
                        "output": {"resolved_path": {"id": "2"}},
                    }
                }
            },
        },
        "4": {
            "name": "Document",
            "crate_id": 0,
            "inner": {
                "use": {
                    "source": f"crate::{module}::Document",
                    "name": "Document",
                    "id": "2",
                    "is_glob": False,
                }
            },
        },
    }
    if leak_name is not None:
        paths["5"] = {"path": [crate, module, leak_name], "kind": "struct"}
        index["5"] = {
            "name": leak_name,
            "crate_id": 0,
            "inner": {"struct": {"fields": [], "impls": []}},
        }
        index["3"]["inner"]["function"]["sig"]["output"] = {
            "resolved_path": {"id": "5"}
        }
    if leak is not None:
        leak_parts = leak.split("::")
        paths["9"] = {"path": leak_parts, "kind": "struct"}
        index["9"] = {"name": leak_parts[-1], "crate_id": 9, "inner": {}}
        index["3"]["inner"]["function"]["sig"]["output"] = {
            "resolved_path": {"id": "9"}
        }
    if semantic:
        for item_id, name in (("5", "DocumentIdentifier"), ("6", "NodeId")):
            paths[item_id] = {
                "path": [crate, module, name],
                "kind": "struct",
            }
            index[item_id] = {
                "name": name,
                "crate_id": 0,
                "inner": {"struct": {"fields": [], "impls": []}},
            }
        index["3"]["inner"]["function"]["sig"]["output"] = {
            "tuple": [
                {"resolved_path": {"id": "5"}},
                {"resolved_path": {"id": "6"}},
            ]
        }
    return {"root": 0, "index": index, "paths": paths}


def private_document(crate: str = "litchi_pages") -> dict:
    """Build rustdoc for a private document module re-exported at the root."""
    value = document(crate)
    value["index"]["0"]["inner"]["module"]["items"] = ["4"]
    value["paths"].pop("1")
    value["paths"].pop("4")
    value["index"].pop("1")
    return value


def keynote_selector_error_bridge() -> dict:
    """Build the generated selector-error bridge reached from a Keynote reader."""
    value = document(crate="litchi_keynote")
    value["paths"]["5"] = {
        "path": ["litchi_keynote", "selector", "SlideSelectorError"],
        "kind": "enum",
    }
    value["index"]["5"] = {
        "name": "SlideSelectorError",
        "crate_id": 0,
        "inner": {"enum": {"variants": [], "impls": ["7"]}},
    }
    value["paths"]["6"] = {
        "path": ["litchi_keynote", "package", "edit", "Error"],
        "kind": "enum",
    }
    value["index"]["6"] = {
        "name": "Error",
        "crate_id": 0,
        "inner": {"enum": {"variants": [], "impls": []}},
    }
    value["index"]["7"] = {
        "name": None,
        "crate_id": 0,
        "attrs": ["automatically_derived"],
        "inner": {
            "impl": {
                "trait": {
                    "path": "From",
                    "args": {
                        "angle_bracketed": {
                            "args": [
                                {
                                    "type": {
                                        "resolved_path": {"id": "5"},
                                    }
                                }
                            ]
                        }
                    },
                },
                "for": {"resolved_path": {"id": "6"}},
            }
        },
    }
    value["index"]["3"]["inner"]["function"]["sig"]["output"] = {
        "resolved_path": {"id": "5"}
    }
    return value


def import_violations(
    source_root: Path, module: tuple[str, ...], allowed: set[tuple[str, ...]]
) -> list[str]:
    """Imports of a value module, and of its private child modules, that are
    neither from the standard library nor from another allowed value module."""
    source = source_root.joinpath(*module[:-1], f"{module[-1]}.rs")
    if not source.is_file():
        return [f"{source}: module file not found"]
    production = source.read_text(encoding="utf-8").split("#[cfg(test)]", 1)[0]
    statements = [
        line.strip()
        for line in production.splitlines()
        if line.strip().startswith(("use ", "pub use ", "mod ", "pub mod "))
    ]
    children = [
        statement[len("mod ") : -1]
        for statement in statements
        if statement.startswith("mod ") and statement.endswith(";")
    ]
    failures = []
    for child in children:
        failures += import_violations(source_root, (*module, child), allowed)
    for statement in statements:
        if statement in {f"mod {child};" for child in children}:
            continue
        if statement.startswith(("use std::", "pub use std::")):
            continue
        if statement.startswith(tuple(f"use {child}::" for child in children)):
            continue
        if statement.startswith("use crate::"):
            # The crate root also holds the wire modules, so the path must name
            # an allowed module in full; only its last segment may be a group.
            path, _, names = statement.removeprefix("use crate::").rpartition("::")
            if tuple(path.split("::")) in allowed and names:
                continue
        elif statement.startswith(("use super::", "pub use super::")):
            path = statement.split("super::", 1)[1].split("::")[:-1]
            target = (*module[:-1], *(part.strip("{};, ") for part in path))
            if any(target == other[: len(target)] for other in allowed):
                continue
        failures.append(f"{source}: unexpected import or module `{statement}`")
    return failures


class IworkLeafPublicApiGateTests(unittest.TestCase):
    def test_rustdoc_json_follows_cargo_target_directory(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            for env, expected in (
                ({}, public_api.ROOT / "target"),
                ({"CARGO_TARGET_DIR": "artifacts"}, public_api.ROOT / "artifacts"),
                ({"CARGO_TARGET_DIR": directory}, Path(directory)),
            ):
                with self.subTest(env=env):
                    self.assertEqual(
                        public_api.rustdoc_json_path("litchi_keynote", env),
                        expected / "doc" / "litchi_keynote.json",
                    )

    def test_commands_build_each_leaf_without_aggregate_features(self) -> None:
        commands = public_api.rustdoc_commands()
        self.assertEqual(len(commands), 3)
        self.assertEqual(
            commands[0],
            (
                "cargo",
                "rustdoc",
                "--package",
                "litchi-numbers",
                "--no-default-features",
                "--lib",
                "--",
                "-Zunstable-options",
                "--output-format",
                "json",
            ),
        )
        self.assertEqual(public_api.rustdoc_command("litchi-pages")[3], "litchi-pages")
        self.assertNotIn("iwork", " ".join(commands[0]))

    def test_accepts_semantic_identifier_names(self) -> None:
        self.assertEqual(
            public_api.violations(document(semantic=True), "litchi_numbers"), []
        )
        value = document(argument="semantic_identifier")
        value["index"]["3"]["name"] = "identifier"
        self.assertEqual(public_api.violations(value, "litchi_numbers"), [])

    def test_follows_scalar_ids_nested_in_public_tuple_fields(self) -> None:
        value = document()
        value["paths"]["5"] = {
            "path": ["litchi_numbers", "document", "WireView"],
            "kind": "struct",
        }
        value["index"]["5"] = {
            "name": "WireView",
            "crate_id": 0,
            "inner": {"struct": {"fields": [], "impls": []}},
        }
        value["paths"]["8"] = {
            "path": ["litchi_numbers", "document", "Document", "0"],
            "kind": "struct_field",
        }
        value["index"]["8"] = {
            "name": "0",
            "crate_id": 0,
            "inner": {"struct_field": {"tuple": ["5"]}},
        }
        value["index"]["2"]["inner"]["struct"]["fields"] = ["8"]

        failures = public_api.violations(value, "litchi_numbers")

        self.assertTrue(
            any("litchi_numbers::document::WireView" in failure for failure in failures),
            failures,
        )

    def test_all_forbidden_dependency_families_are_rejected(self) -> None:
        for crate_name in sorted(public_api.FORBIDDEN_CRATES):
            with self.subTest(crate_name=crate_name):
                failures = public_api.violations(
                    document(leak=f"{crate_name}::private::WireValue"),
                    "litchi_numbers",
                )
                self.assertEqual(len(failures), 1)
                self.assertIn(f"`{crate_name}::private::WireValue`", failures[0])

    def test_semantic_text_and_core_types_are_allowlisted(self) -> None:
        for path in (
            "litchi_iwa_text::storage::Storage",
            "litchi_core::Metadata",
            "serde::Serialize",
            "std::path::Path",
        ):
            with self.subTest(path=path):
                self.assertEqual(
                    public_api.violations(document(leak=path), "litchi_numbers"), []
                )

        failures = public_api.violations(
            document(leak="serde_json::Value"), "litchi_numbers"
        )
        self.assertEqual(len(failures), 1)
        self.assertIn("non-allowlisted crate", failures[0])

    def test_shared_table_value_modules_are_allowlisted_narrowly(self) -> None:
        for path in (
            "litchi_iwa_common::table::model::Table",
            "litchi_iwa_common::table::model::Builder",
            "litchi_iwa_common::table::coordinate::At",
            "litchi_iwa_common::table::cell::value::Value",
        ):
            with self.subTest(path=path):
                self.assertEqual(
                    public_api.violations(document(leak=path), "litchi_numbers"), []
                )
        for path in (
            # Sibling modules and the crate root stay forbidden.
            "litchi_iwa_common::table::merge::Region",
            "litchi_iwa_common::wire::RawWireField",
            "litchi_iwa_common::table::model",
            # An allowlisted module cannot launder a physical name.
            "litchi_iwa_common::table::model::WireView",
        ):
            with self.subTest(path=path):
                self.assertEqual(
                    len(public_api.violations(document(leak=path), "litchi_numbers")),
                    1,
                )

    def test_allowlisted_value_modules_import_no_physical_crate(self) -> None:
        source_root = public_api.ROOT / "crates" / "litchi-iwa-common" / "src"
        sibling_modules = {prefix[1:] for prefix in public_api.ALLOWED_SEMANTIC_MODULES}
        for prefix, reason in public_api.ALLOWED_SEMANTIC_MODULES.items():
            with self.subTest(module="::".join(prefix)):
                self.assertTrue(reason)
                self.assertEqual(prefix[0], "litchi_iwa_common")
                failures = import_violations(source_root, prefix[1:], sibling_modules)
                self.assertEqual(failures, [])

    def test_private_child_modules_follow_the_same_import_rule(self) -> None:
        allowed = {("table", "model"), ("table", "cell", "value")}
        private = "mod part;\nuse part::Part;\n"
        for parent, child, expected in (
            (private, "use std::fmt;\nuse crate::table::cell::value::Value;\n", 0),
            (private, "use crate::table::cell::value::{FiniteF64, Value};\n", 0),
            (private, "use super::Table;\n", 0),
            (private, "use crate::wire::RawWireField;\n", 1),
            (private, "use crate::RawWireField;\n", 1),
            (private, "use crate::*;\n", 1),
            (private, "use crate::table::Other;\n", 1),
            (private, "use crate::{table::cell::value::Value, wire};\n", 1),
            (private, "use crate::table::{cell::value::Value, Other};\n", 1),
            (private, "use super::super::cell::value::Value;\n", 1),
            (private, "use litchi_iwa_protos::Archive;\n", 1),
            (private, "pub use litchi_iwa_protos::Archive;\n", 1),
            (private, "mod missing;\n", 1),
            # A child is an implementation detail: publishing it is refused.
            ("pub mod part;\n", "", 1),
            ("mod part;\npub use part::Part;\n", "", 1),
        ):
            with (
                self.subTest(parent=parent, child=child),
                tempfile.TemporaryDirectory() as root,
            ):
                table = Path(root) / "table"
                (table / "model").mkdir(parents=True)
                (table / "model.rs").write_text(parent, encoding="utf-8")
                (table / "model" / "part.rs").write_text(child, encoding="utf-8")
                failures = import_violations(Path(root), ("table", "model"), allowed)
                self.assertEqual(len(failures), expected, failures)

    def test_local_generated_wire_archive_and_raw_names_are_rejected(self) -> None:
        for name, expected in (
            ("GeneratedSettings", "generated type"),
            ("WireView", "implementation type"),
            ("ArchiveObject", "implementation type"),
            ("MessageId", "implementation type"),
        ):
            with self.subTest(name=name):
                failures = public_api.violations(
                    document(leak_name=name), "litchi_numbers"
                )
                self.assertTrue(any(expected in failure for failure in failures))

        failures = public_api.violations(
            document(argument="object_id"), "litchi_numbers"
        )
        self.assertEqual(len(failures), 1)
        self.assertIn("raw identifier", failures[0])

    def test_physical_package_paths_are_outside_the_document_graph(self) -> None:
        failures = public_api.violations(
            document(leak="litchi_numbers::package::Package"), "litchi_numbers"
        )
        self.assertEqual(len(failures), 1)
        self.assertIn("physical package type", failures[0])

    def test_missing_document_module_is_reported(self) -> None:
        value = document()
        value["paths"].pop("1")
        value["index"]["0"]["inner"]["module"]["items"].remove("4")
        self.assertEqual(
            public_api.violations(value, "litchi_numbers"),
            ["missing public module `litchi_numbers::workbook`"],
        )

    def test_private_pages_document_module_is_reached_through_root_reexport(
        self,
    ) -> None:
        self.assertEqual(
            public_api.violations(private_document(), "litchi_pages"), []
        )

    def test_private_pages_document_reexport_does_not_hide_package_leaks(self) -> None:
        value = private_document()
        value["paths"]["9"] = {
            "path": ["litchi_pages", "package", "Package"],
            "kind": "struct",
        }
        value["index"]["9"] = {
            "name": "Package",
            "crate_id": 0,
            "inner": {},
        }
        value["index"]["3"]["inner"]["function"]["sig"]["output"] = {
            "resolved_path": {"id": "9"}
        }
        failures = public_api.violations(value, "litchi_pages")
        self.assertEqual(len(failures), 1)
        self.assertIn("physical package type", failures[0])

    def test_public_keynote_presentation_module_is_the_semantic_root(self) -> None:
        self.assertEqual(
            public_api.violations(document(crate="litchi_keynote"), "litchi_keynote"),
            [],
        )
        self.assertEqual(public_api.semantic_module("litchi_keynote"), "presentation")

    def test_retired_keynote_document_module_is_not_the_semantic_root(self) -> None:
        value = document(crate="litchi_numbers")
        failures = public_api.violations(value, "litchi_keynote")
        self.assertEqual(
            failures, ["missing public module `litchi_keynote::presentation`"]
        )

    def test_blanket_dependency_impls_are_ignored(self) -> None:
        value = document()
        value["index"]["2"]["inner"]["struct"]["impls"] = ["7"]
        value["index"]["7"] = {
            "crate_id": 9,
            "name": None,
            "inner": {"impl": {"blanket_impl": {"generic": "T"}}},
        }
        value["paths"]["70"] = {
            "path": ["prost", "Message"],
            "kind": "trait",
        }
        self.assertEqual(public_api.violations(value, "litchi_numbers"), [])

    def test_only_generated_keynote_selector_error_bridge_is_ignored(self) -> None:
        value = keynote_selector_error_bridge()
        self.assertEqual(public_api.violations(value, "litchi_keynote"), [])

        non_derived = keynote_selector_error_bridge()
        non_derived["index"]["7"]["attrs"] = []
        failures = public_api.violations(non_derived, "litchi_keynote")
        self.assertEqual(len(failures), 1)
        self.assertIn("physical package type", failures[0])

        direct_signature = keynote_selector_error_bridge()
        direct_signature["index"]["3"]["inner"]["function"]["sig"][
            "output"
        ] = {"resolved_path": {"id": "6"}}
        failures = public_api.violations(direct_signature, "litchi_keynote")
        self.assertEqual(len(failures), 1)
        self.assertIn("physical package type", failures[0])


if __name__ == "__main__":
    unittest.main()
