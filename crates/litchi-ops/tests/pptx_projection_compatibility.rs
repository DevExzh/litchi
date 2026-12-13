//! Public getter and selector projections frozen from an independent reader.
//! Include absent properties and error codes, so a default transform becoming
//! visible or a previously readable frame disappearing changes the digest.
#![cfg(all(
    feature = "pptx",
    feature = "markdown",
    feature = "encryption",
    feature = "equation"
))]

use litchi_ops::{OpenOptions, SourceMode, open_bytes_with};
use sha2::{Digest, Sha256};
use std::collections::BTreeMap;
use std::path::Path;

fn projection(bytes: &[u8]) -> String {
    let mut hash = Sha256::new();
    let mut record = |item: &dyn std::fmt::Debug| {
        hash.update(format!("{item:?}\n").as_bytes());
    };
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = match open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode)) {
            Ok(file) => file,
            Err(e) => {
                record(&e.code());
                continue;
            },
        };
        for selector in [
            "shape",
            "picture",
            "group",
            "connector",
            "table",
            "tc",
            "shape[rotation=0]",
            "shape[flipH=false]",
            "shape[flipV=false]",
            "table[rows=3]",
            "table[cols=4]",
        ] {
            record(&selector);
            let selected = match file.query(selector) {
                Ok(nodes) => nodes,
                Err(e) => {
                    record(&e.code());
                    continue;
                },
            };
            for (index, node) in selected.enumerate() {
                let node = match node {
                    Ok(node) => node,
                    Err(e) => {
                        record(&e.code());
                        continue;
                    },
                };
                let path = node.positional_path().to_string();
                record(&path);
                if selector.contains('[') {
                    continue;
                }
                // The broad read oracle checks every existing property. Here
                // also freeze absent keys and the getter's success or error.
                let fields = match selector {
                    "table" => &[
                        "name",
                        "rows",
                        "cols",
                        "firstRow",
                        "bandedRows",
                        "width",
                        "height",
                    ][..],
                    "tc" => &[
                        "fill",
                        "valign",
                        "padding.left",
                        "padding.right",
                        "padding.top",
                        "padding.bottom",
                        "rowspan",
                        "colspan",
                    ][..],
                    _ => &[
                        "name", "x", "y", "width", "height", "rotation", "flipH", "flipV", "alt",
                    ][..],
                };
                let read = |node: &litchi_ops::node::Node<'_>| {
                    node.view()
                        .format()
                        .map(|format| {
                            format
                                .filter(|p| fields.contains(&p.key()))
                                .map(|p| (p.key().to_owned(), p.to_string()))
                                .collect::<BTreeMap<_, _>>()
                        })
                        .map_err(|e| e.code())
                };
                record(&read(&node));
                if index == 0 {
                    record(
                        &file
                            .get(path.as_str())
                            .map_err(|e| e.code())
                            .and_then(|n| read(&n)),
                    );
                }
            }
        }
    }
    hash.finalize().iter().map(|b| format!("{b:02x}")).collect()
}

fn check(root: &Path, external: bool) {
    let expected: BTreeMap<String, String> =
        serde_json::from_str(include_str!("golden/pptx_queries.json")).unwrap();
    let mut checked = 0;
    let mut differences = Vec::new();
    for (name, digest) in expected {
        let tracked = name.starts_with("test-data/") || name.starts_with("crates/");
        if tracked == external {
            continue;
        }
        let bytes = std::fs::read(root.join(&name)).unwrap_or_else(|e| panic!("{name}: {e}"));
        if projection(&bytes) != digest {
            differences.push(name);
        }
        checked += 1;
    }
    assert!(differences.is_empty(), "{differences:?}");
    assert_eq!(checked, if external { 2327 } else { 100 });
}

#[test]
fn tracked_getters_and_queries_keep_their_results() {
    check(&Path::new(env!("CARGO_MANIFEST_DIR")).join("../.."), false);
}

#[test]
#[ignore = "requires the external PowerPoint producer and spelling corpus"]
fn producer_and_spelling_queries_keep_their_results() {
    let root = std::env::var_os("LITCHI_PPTX_READ_CORPUS")
        .expect("set LITCHI_PPTX_READ_CORPUS to the external corpus root");
    check(Path::new(&root), true);
}
