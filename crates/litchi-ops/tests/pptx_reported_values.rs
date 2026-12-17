//! Exercise the intersection of the public format projection and the write
//! registry on every PowerPoint presentation in the fixture tree.
#![cfg(feature = "pptx")]

use litchi_ops::{Key, OpenOptions, SourceMode, open_bytes_with, props};
use std::collections::BTreeSet;
use std::path::{Path, PathBuf};

fn decks(dir: &Path, files: &mut Vec<PathBuf>) {
    for entry in std::fs::read_dir(dir).unwrap() {
        let entry = entry.unwrap();
        let path = entry.path();
        let kind = entry.file_type().unwrap();
        if kind.is_dir() {
            decks(&path, files);
        } else if kind.is_file()
            && path
                .extension()
                .is_some_and(|ext| ext.eq_ignore_ascii_case("pptx"))
        {
            files.push(path);
        }
    }
}

// The scatter chart has a non-numeric point ("1st Qtr"). Some themes
// have empty palette names or incomplete face or color records. Verify those strict read errors and
// continue testing all readable nodes in each package.
fn check_unreadable(path: &Path, node: &str, error: &litchi_ops::Error) {
    match (
        path.file_name().and_then(|s| s.to_str()),
        node,
        error.code(),
    ) {
        (Some("scatter-chart.pptx"), "/slide[1]/chart[1]", litchi_ops::Code::CorruptFile)
        | (
            Some("modern-comments.pptx" | "sample.pptx" | "45545_Comment.pptx"),
            "/theme",
            litchi_ops::Code::InvalidValue,
        ) => {},
        _ => panic!("{} {node}: {error}", path.display()),
    }
}

// Some settable descendants are addressable only by path. Ordinary
// children omit notes, comments, aliases and table cell text runs.
fn supplemental_paths(file: &litchi_ops::File, path: &str, kind: &str, pending: &mut Vec<String>) {
    let children: &[&str] = match kind {
        "presentation" => {
            pending.push("/theme".to_owned());
            return;
        },
        "slide" => &[
            "notes",
            "comment",
            "modernComment",
            "placeholder",
            "equation",
        ],
        "modernComment" => &["reply"],
        "table" => &["col"],
        "notes" | "tc" => &["paragraph"],
        "shape" | "run" => &["hyperlink"],
        _ => &[],
    };
    for child in children {
        for i in 1.. {
            let p = format!("{path}/{child}[{i}]");
            match file.get(p.as_str()) {
                Ok(_) => pending.push(p),
                Err(e) if e.code() == litchi_ops::Code::PathNotFound => break,
                Err(e) => panic!("{p}: {e}"),
            }
            if matches!(*child, "hyperlink" | "notes") {
                break;
            }
        }
    }
}

#[test]
fn every_reported_writable_property_preserves_the_fixture_package() {
    let mut files = Vec::new();
    decks(
        &Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data"),
        &mut files,
    );
    files.sort();
    let spec: serde_json::Value =
        serde_json::from_str(include_str!("golden/capabilities/pptx.json")).unwrap();
    let mut failures = Vec::new();
    let mut attempted = 0;
    let mut checked = 0;
    for path in files {
        let source = std::fs::read(&path).unwrap();
        // The editor operates on the clear package. Publishing ciphertext
        // requires a new salt, so compare the original plaintext ZIP bytes.
        let bytes = if path.ends_with("powerpoint-encrypted.pptx") {
            #[cfg(feature = "encryption")]
            {
                litchi_crypto::ooxml::open(
                    source,
                    "OfficeFixture42!",
                    &litchi_crypto::ooxml::Limits::default(),
                )
                .unwrap()
                .bytes()
                .to_vec()
            }
            #[cfg(not(feature = "encryption"))]
            {
                continue;
            }
        } else {
            source
        };
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let mut seen = BTreeSet::new();
            let mut pending = vec!["/".to_owned()];
            let file = open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap_or_else(|e| panic!("{} {mode:?}: {e}", path.display()));
            let before = attempted;
            while let Some(p) = pending.pop() {
                if !seen.insert(p.clone()) {
                    continue;
                }
                let node = match file.get(p.as_str()) {
                    Ok(node) => node,
                    Err(e) if p == "/theme" && e.code() == litchi_ops::Code::PathNotFound => {
                        continue;
                    },
                    Err(e) => {
                        check_unreadable(&path, &p, &e);
                        continue;
                    },
                };
                let kind = node.kind().as_str();
                let element = spec["elements"]
                    .as_array()
                    .unwrap()
                    .iter()
                    .find(|v| v["element"] == kind);
                supplemental_paths(&file, &p, kind, &mut pending);
                if let Some(element) = element {
                    let format = match node.view().format() {
                        Ok(format) => Some(format),
                        Err(e) => {
                            check_unreadable(&path, &p, &e);
                            None
                        },
                    };
                    for prop in format.into_iter().flatten() {
                        let key = prop.key();
                        if element["properties"][key]["set"] != true {
                            continue;
                        }
                        attempted += 1;
                        let wire = prop.to_string();
                        let result = file
                            .set(p.as_str(), props! {Key::wire(key)=>wire.as_str()})
                            .and_then(|updated| updated.to_bytes());
                        let reason = match result {
                            Ok(out) if out == bytes => continue,
                            Ok(_) => "package changed".to_owned(),
                            Err(err) => err.to_string(),
                        };
                        failures.push(format!(
                            "{} {mode:?} {p}.{key}={wire:?}: {reason}",
                            path.display()
                        ));
                    }
                }
                for child in node.children() {
                    match child {
                        Ok(child) => pending.push(child.positional_path().to_string()),
                        Err(e) => check_unreadable(&path, &p, &e),
                    }
                }
            }
            assert!(
                attempted > before,
                "no reported properties for {}",
                path.display()
            );
            checked += 1;
        }
    }
    assert!(checked > 0);
    eprintln!("{attempted} reapplications on {checked} fixture/owner combinations");
    assert!(
        failures.is_empty(),
        "{} failures:\n{}",
        failures.len(),
        failures.join("\n")
    );
}
