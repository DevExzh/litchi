//! Enforce the handwritten ingress rules independently of schema generation.

use std::{fs, path::Path};

// The schema crate still applies the same scanner to its remaining codecs.
#[path = "../../litchi-iwa-protos/src/production_codec_guard/source.rs"]
mod guard;

use guard::{
    FORBIDDEN_BUFFA_OWNERSHIP_MARKERS, FORBIDDEN_MESSAGE_MARKERS, has_forbidden_codec_marker,
    production_codec_source,
};

const RAW: &[&str] = &["src/text/hyperlink.rs"];
const LAZY: &[(&str, &str)] = &[(
    "src/text/number_attachment.rs",
    "buffa_number_attachment_generated",
)];

fn collect_sources(directory: &Path, files: &mut Vec<String>) {
    for entry in fs::read_dir(directory).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() {
            collect_sources(&path, files);
        } else if path.extension().is_some_and(|ext| ext == "rs") {
            files.push(path.to_str().unwrap().replace('\\', "/"));
        }
    }
}

#[test]
fn every_source_has_a_reviewed_role() {
    let mut actual = Vec::new();
    collect_sources(Path::new("src"), &mut actual);
    let mut expected = vec!["src/lib.rs", "src/text/mod.rs"];
    expected.extend_from_slice(RAW);
    expected.extend(LAZY.iter().map(|(path, _)| *path));
    expected.sort_unstable();
    actual.sort_unstable();
    assert_eq!(actual, expected, "production codec inventory drifted");
}

fn read_codec(path: &str) -> String {
    let source = fs::read_to_string(path).unwrap();
    assert!(
        !has_forbidden_codec_marker(&source),
        "focused codec {path} has a forbidden message operation"
    );
    let production = production_codec_source(&source);
    for marker in FORBIDDEN_MESSAGE_MARKERS
        .iter()
        .chain(FORBIDDEN_BUFFA_OWNERSHIP_MARKERS)
    {
        assert!(!production.contains(marker), "{path} contains {marker}");
    }
    production.into_owned()
}

#[test]
fn raw_codecs_do_not_use_generated_views() {
    for path in RAW {
        let production = read_codec(path);
        for marker in ["decode_lazy_view", "buffa::", "buffa_generated"] {
            assert!(!production.contains(marker), "{path} contains {marker}");
        }
    }
}

#[test]
fn lazy_codecs_use_their_hidden_projection() {
    let schema = include_str!("../../litchi-iwa-protos/src/lib.rs");
    for (path, module) in LAZY {
        let production = read_codec(path);
        assert!(production.contains("decode_lazy_view"), "{path}");
        assert!(
            production.contains(&format!("litchi_iwa_protos::{module}::")),
            "{path}"
        );
        let declaration = format!("mod {module} {{");
        assert_eq!(schema.matches(&declaration).count(), 1, "{module}");
        assert!(
            schema.contains(&format!("#[doc(hidden)]\npub {declaration}")),
            "{module}"
        );
    }
}
