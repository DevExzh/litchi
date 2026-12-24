//! Enforce the handwritten ingress rules independently of schema generation.

use std::{collections::BTreeMap, fs, path::Path};

// The schema crate still applies the same scanner to its remaining codecs.
#[path = "source_rules/cells.rs"]
mod cells;
#[path = "source_rules/chart.rs"]
mod chart;
#[path = "../../litchi-iwa-protos/src/production_codec_guard/source.rs"]
mod guard;
#[path = "source_rules/hidden_state.rs"]
mod hidden_state;
#[path = "source_rules/keynote.rs"]
mod keynote;
#[path = "../../litchi-iwa-protos/build/lexed_source.rs"]
mod lexed_source;
#[path = "source_rules/numbers.rs"]
mod numbers;
#[path = "source_rules/package.rs"]
mod package;
#[path = "source_rules/pages.rs"]
mod pages;
#[path = "source_rules/projections.rs"]
mod projections;
#[path = "source_rules/table.rs"]
mod table;

use guard::{
    FORBIDDEN_BUFFA_OWNERSHIP_MARKERS, FORBIDDEN_MESSAGE_MARKERS, has_forbidden_codec_marker,
    production_codec_source, uses_retired_runtime,
};

// Each row names a source, its role and all the generated views it uses.
// The workspace boundary checker gets the exposed modules from the same rows.
const ROLES: &str = include_str!("source_rules/roles.txt");

fn collect_sources(directory: &Path, files: &mut Vec<String>) {
    for entry in fs::read_dir(directory).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() {
            if path != Path::new("./target") && path != Path::new("./fuzz/target") {
                collect_sources(&path, files);
            }
        } else if path.extension().is_some_and(|ext| ext == "rs") {
            files.push(
                path.strip_prefix(".")
                    .unwrap()
                    .to_str()
                    .unwrap()
                    .replace('\\', "/"),
            );
        }
    }
}

fn generated_view(word: &str) -> bool {
    word.starts_with("buffa_") && word.ends_with("_generated")
}

fn test_module(parent: &str, name: &str) -> bool {
    let declaration = format!("mod {name};");
    parent.contains(&format!("#[cfg(test)]\n{declaration}"))
        && !production_codec_source(parent).contains(&declaration)
}

fn check_source(path: &str, role: &[&str], source: &str) -> Result<(), &'static str> {
    // Standalone oracles can use owned schema messages just like inline tests.
    if role == ["test"] || role == ["fuzz"] {
        if role == ["fuzz"] {
            if !path.starts_with("fuzz/fuzz_targets/") {
                return Err("expected a fuzz target");
            }
        } else if !path.starts_with("tests/")
            && !path.ends_with("/tests.rs")
            && !path.ends_with("_tests.rs")
        {
            return Err("expected a test source");
        }
        return if uses_retired_runtime(source) {
            Err("retired runtime")
        } else {
            Ok(())
        };
    }
    if has_forbidden_codec_marker(source) {
        return Err("forbidden message operation");
    }
    let production = production_codec_source(source);
    for marker in FORBIDDEN_MESSAGE_MARKERS
        .iter()
        .chain(FORBIDDEN_BUFFA_OWNERSHIP_MARKERS)
    {
        if production.contains(marker) {
            return Err(marker);
        }
    }

    let structural = path == "src/lib.rs" || path.ends_with("/mod.rs");
    if structural != (role == ["structural"]) {
        return Err("crate and module roots must be structural");
    }
    let code = if structural { source } else { &production };
    let mut words = code.split(|c: char| !c.is_alphanumeric() && c != '_');
    let lazy = production.contains("decode_lazy_view");
    let eager = production.contains("decode_view(");
    match role {
        // Wire helpers can use Buffa errors and limits without a generated projection.
        ["wire"] => {
            if lazy || eager || words.any(generated_view) || production.contains("try_encode") {
                return Err("unexpected view operation");
            }
        },
        ["structural" | "raw"] => {
            if lazy || eager || words.any(|word| word == "buffa" || generated_view(word)) {
                return Err("unexpected Buffa use");
            }
        },
        [
            mode @ ("lazy" | "eager" | "bounded" | "lazy+bounded" | "leaf"),
            modules @ ..,
        ] => {
            if modules.is_empty()
                || modules.iter().enumerate().any(|(index, module)| {
                    !generated_view(module)
                        || modules[..index].contains(module)
                        || !production.contains(&format!("litchi_iwa_protos::{module}::"))
                })
                || words.any(|word| generated_view(word) && !modules.contains(&word))
            {
                return Err("unexpected or missing projection");
            }
            if lazy != matches!(*mode, "lazy" | "lazy+bounded") || eager != (*mode == "eager") {
                return Err("unexpected or missing view decode");
            }
            // The comment leaf writer computes its length on the wire before encoding.
            if (*mode == "leaf"
                && (path != "src/text/comment_storage/leaf.rs"
                    || !production.contains("try_encode_bounded")))
                || (matches!(*mode, "bounded" | "lazy+bounded")
                    && !(production.contains("try_encoded_len")
                        && production.contains("try_encode_bounded")))
            {
                return Err("missing bounded encoding");
            }
        },
        _ => return Err("unknown source role"),
    }
    Ok(())
}

#[test]
fn every_source_has_a_reviewed_role() {
    let schema = include_str!("../../litchi-iwa-protos/src/lib.rs");
    let mut roles = BTreeMap::new();
    for row in ROLES.lines() {
        let mut fields = row.split_ascii_whitespace();
        let path = fields.next().unwrap();
        let role = fields.collect::<Vec<_>>();
        for module in role.iter().skip(1) {
            let declaration = format!("mod {module} {{");
            assert_eq!(schema.matches(&declaration).count(), 1, "{module}");
            assert!(
                schema.contains(&format!("#[doc(hidden)]\npub {declaration}")),
                "{module}"
            );
        }
        assert!(
            roles.insert(path, role).is_none(),
            "duplicate entry for {path}"
        );
    }

    let mut actual = Vec::new();
    collect_sources(Path::new("."), &mut actual);
    actual.sort_unstable();
    assert_eq!(
        actual,
        roles.keys().copied().collect::<Vec<_>>(),
        "production codec inventory drifted"
    );
    for path in actual {
        let source = fs::read_to_string(&path).unwrap();
        let role = &roles[path.as_str()];
        if role.as_slice() == ["test"] && path.starts_with("src/") {
            let file = Path::new(&path);
            let parent = file.parent().unwrap().with_extension("rs");
            let name = file.file_stem().unwrap().to_str().unwrap();
            assert!(
                test_module(&fs::read_to_string(parent).unwrap(), name),
                "{path} must be declared with #[cfg(test)]"
            );
        }
        if let Err(reason) = check_source(&path, role, &source) {
            panic!("{path}: {reason}");
        }
    }
}

#[test]
fn structural_files_cannot_hide_message_operations() {
    for path in ["src/lib.rs", "src/text/mod.rs"] {
        for violation in [
            "fn x() { Message::decode(input); }",
            "use prost::Message;",
            "use buffa as runtime;",
            "fn x() { buffa::OwnedView::y(); decode_from_slice() }",
            "use litchi_iwa_protos::buffa_example_generated as v;",
        ] {
            assert!(
                check_source(path, &["structural"], violation).is_err(),
                "{path}: {violation}"
            );
        }
    }
}

#[test]
fn raw_codecs_do_not_use_generated_views() {
    for violation in [
        "buffa::DecodeOptions",
        "decode_lazy_view",
        "buffa_generated",
        "use litchi_iwa_protos::buffa_number_attachment_generated as v;",
    ] {
        assert!(
            check_source("raw.rs", &["raw"], violation).is_err(),
            "{violation}"
        );
    }
}

#[test]
fn view_roles_require_their_projection_and_operations() {
    let view = "buffa_example_generated";
    let check = |role: &str, source: &str| check_source("codec.rs", &[role, view], source);
    let import = "use litchi_iwa_protos::buffa_example_generated::View;";
    let eager = format!("{import} decode_view(input)");
    let lazy = format!("{import} decode_lazy_view(input)");
    let bounded = format!("{import} try_encoded_len() try_encode_bounded(limit, output)");
    assert!(check("eager", &eager).is_ok());
    assert!(check("leaf", &bounded).is_err());
    let leaf =
        |source: &str| check_source("src/text/comment_storage/leaf.rs", &["leaf", view], source);
    assert!(leaf(&format!("{import} try_encode_bounded(limit, output)")).is_ok());
    assert!(leaf(import).is_err());
    let wire = |source| check_source("wire.rs", &["wire"], source);
    assert!(wire("use buffa::DecodeError;").is_ok());
    for violation in [import, &eager, &lazy, "try_encode_bounded(output)"] {
        assert!(wire(violation).is_err());
    }
    assert!(check("lazy", &lazy).is_ok());
    assert!(check("bounded", &bounded).is_ok());
    assert!(check("lazy+bounded", &format!("{lazy} {bounded}")).is_ok());
    assert!(check("lazy", &eager).is_err());
    assert!(check("eager", &lazy).is_err());
    assert!(check("lazy", "decode_lazy_view(input)").is_err());
    assert!(check("lazy", import).is_err());
    assert!(check("eager", &format!("{eager} {lazy}")).is_err());
    for marker in ["try_encoded_len", "try_encode_bounded"] {
        assert!(check("bounded", &bounded.replace(marker, "")).is_err());
    }
}

#[test]
fn multiple_views_must_match_the_reviewed_set() {
    let first = "buffa_first_generated";
    let second = "buffa_second_generated";
    let source = format!(
        "use litchi_iwa_protos::{first}::A; use litchi_iwa_protos::{second}::B; decode_lazy_view(x)"
    );
    let check = |role: &[&str]| check_source("codec.rs", role, &source);
    assert!(check(&["lazy", second, first]).is_ok());
    assert!(check(&["lazy"]).is_err());
    assert!(check(&["lazy", first]).is_err());
    assert!(check(&["lazy", first, second, second]).is_err());
    assert!(check(&["lazy", first, second, "buffa_unused_generated"]).is_err());
    assert!(check(&["eager", first, second]).is_err());
}

#[test]
fn test_files_can_use_owned_oracles_but_not_the_retired_runtime() {
    let test = |source| check_source("src/text/tests.rs", &["test"], source);
    assert!(test("Message::decode(input)").is_ok());
    assert!(test("use prost::Message;").is_err());
    assert!(check_source("src/lib.rs", &["test"], "").is_err());
    assert!(check_source("src/lib.rs", &["fuzz"], "").is_err());
    assert!(
        check_source(
            "fuzz/fuzz_targets/target.rs",
            &["fuzz"],
            "use prost::Message;"
        )
        .is_err()
    );
    assert!(test_module("#[cfg(test)]\nmod tests;", "tests"));
    assert!(!test_module("pub mod tests;", "tests"));
    assert!(!test_module(
        "#[cfg(test)]\nmod other;\nmod tests;",
        "tests"
    ));
}
