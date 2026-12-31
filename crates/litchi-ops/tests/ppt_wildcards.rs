//! The binary presentation's implicit selectors keep their original domain.
#![cfg(feature = "ppt")]

use litchi_ops::File;
use sha2::{Digest, Sha256};
use std::path::{Path, PathBuf};

fn names(file: &File, selector: &str) -> Vec<String> {
    file.query(selector)
        .unwrap_or_else(|e| panic!("{selector} {e}"))
        .map(|item| item.unwrap().path().to_string())
        .collect()
}

#[test]
fn only_named_selectors_read_animation_extensions() {
    let malformed = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/poi/test-data/slideshow/WithLinks.ppt").to_vec(),
    )
    .unwrap();
    assert_eq!(names(&malformed, "*").len(), 6);
    use litchi_core::selector::{Path as Address, Query, Scope};
    for path in ["/", "/slide[1]"] {
        let query = Query::parse("*")
            .unwrap()
            .with_scope(Scope::Path(Box::new(Address::parse(path).unwrap())));
        assert!(
            malformed.query(query).unwrap().all(|item| !item
                .unwrap()
                .path()
                .to_string()
                .contains("/animation["))
        );
    }
    for query in [":contains(a)", "*:contains(a)", "slide:has(*)"] {
        assert!(
            names(&malformed, query)
                .iter()
                .all(|p| !p.contains("/animation["))
        );
    }
    let good = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/poi/test-data/slideshow/45543.ppt").to_vec(),
    )
    .unwrap();
    let baseline = names(&good, "*");
    assert_eq!(baseline.len(), 51);
    let explicit = names(&good, "animation");
    assert_eq!(explicit.len(), 6);
    assert_eq!(
        names(&good, "*, animation").len(),
        baseline.len() + explicit.len()
    );
    assert_eq!(names(&good, "*"), baseline);
}

// Hash ordered node kinds, addresses, text and public error codes. Separate
// selectors, documents and text values by length, independent of their paths.
fn snapshot(paths: &[PathBuf]) -> String {
    let mut digest = Sha256::new();
    let mut add = |value: &str| {
        digest.update((value.len() as u64).to_le_bytes());
        digest.update(value.as_bytes());
    };
    for path in paths {
        add("file");
        let file = match litchi_ops::open_bytes(std::fs::read(path).unwrap()) {
            Ok(file) => file,
            Err(error) => {
                add(error.code().as_str());
                continue;
            },
        };
        for selector in ["*", "*[type=shape]"] {
            add(selector);
            let nodes = match file.query(selector) {
                Ok(nodes) => nodes,
                Err(error) => {
                    add(error.code().as_str());
                    continue;
                },
            };
            for item in nodes {
                match item {
                    Err(error) => add(error.code().as_str()),
                    Ok(node) => {
                        add(node.kind().as_str());
                        add(&node.path().to_string());
                        // Equation display text depends on the optional renderer.
                        if node.kind().as_str() == "equation" {
                            continue;
                        }
                        match node.view().text() {
                            Ok(Some(text)) => {
                                add("text");
                                add(&text);
                            },
                            Ok(None) => add("none"),
                            Err(error) => add(error.code().as_str()),
                        }
                    },
                }
            }
        }
    }
    use std::fmt::Write as _;
    let mut hex = String::new();
    for byte in digest.finalize() {
        write!(hex, "{byte:02x}").unwrap();
    }
    hex
}

fn collect(folder: &Path, paths: &mut Vec<PathBuf>) {
    for child in std::fs::read_dir(folder).unwrap() {
        let child = child.unwrap();
        if child.file_type().unwrap().is_dir() {
            collect(&child.path(), paths);
        } else if child.path().extension().is_some_and(|ext| ext == "ppt") {
            paths.push(child.path());
        }
    }
}

// The recorded values are from the reader before the additional PPT axes.
#[test]
fn wildcard_results_on_tracked_presentations() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let mut paths = Vec::new();
    collect(&root.join("test-data"), &mut paths);
    for dir in [
        "crates/litchi-cfb/fuzz/corpus/parse_cfb",
        "crates/litchi-ppt/fuzz/corpus/parse_ppt",
        "crates/litchi/fuzz/corpus/convert_office",
        "crates/litchi/fuzz/corpus/roundtrip_ole",
    ] {
        collect(&root.join(dir), &mut paths);
    }
    // Keep the original corpus digest stable. The additional legacy
    // fixtures have explicit expectations for both wildcard selectors.
    for (name, all, shapes) in [
        ("govdocs1/ppt/405073.ppt", 16, 16),
        ("govdocs1/ppt/435894.ppt", 18, 18),
        ("govdocs1/ppt/758901.ppt", 21, 0),
        ("ole/ppt/media/movie-timing.ppt", 18, 6),
        ("ole/ppt/powerpoint-grids.ppt", 18, 6),
        ("ole/ppt/scaled-tables.ppt", 18, 6),
        ("poi/test-data/slideshow/44770.ppt", 83, 48),
        ("unified-ops/ppt-groups/preset-groups.ppt", 6, 2),
    ] {
        let path = root.join("test-data").join(name);
        let i = paths.iter().position(|p| p == &path).unwrap();
        let file = litchi_ops::open_bytes(std::fs::read(paths.swap_remove(i)).unwrap()).unwrap();
        assert_eq!(names(&file, "*").len(), all, "{name}");
        assert_eq!(names(&file, "*[type=shape]").len(), shapes, "{name}");
    }
    for name in ["table-options.ppt", "table-gradient.ppt"] {
        let path = root.join("test-data/ole/ppt").join(name);
        let i = paths.iter().position(|p| p == &path).unwrap();
        let file = litchi_ops::open_bytes(std::fs::read(paths.swap_remove(i)).unwrap()).unwrap();
        assert_eq!(names(&file, "*"), ["/slide[1]/table[1]"], "{name}");
        assert!(names(&file, "*[type=shape]").is_empty(), "{name}");
    }
    let album = root.join("test-data/ole/ppt/photo-album.ppt");
    let i = paths.iter().position(|p| p == &album).unwrap();
    let file = litchi_ops::open_bytes(std::fs::read(paths.swap_remove(i)).unwrap()).unwrap();
    for selector in ["*", "*[type=shape]"] {
        assert_eq!(names(&file, selector), ["/slide[1]/shape[1]"]);
    }
    paths.sort();
    assert_eq!(paths.len(), 64);
    assert_eq!(
        snapshot(&paths),
        "1fed0569998766a43f1d0388d642ee9dc2292dbced23dcb3661ed6ca67bae0ac"
    );
}

#[test]
#[ignore = "requires LITCHI_PPT_CORPUS with 1,030 GovDocs1 presentations sampled with seed 971213"]
fn wildcard_results_on_sampled_presentations() {
    let mut paths = Vec::new();
    collect(
        &PathBuf::from(std::env::var_os("LITCHI_PPT_CORPUS").unwrap()),
        &mut paths,
    );
    paths.sort();
    assert_eq!(paths.len(), 1030);
    assert_eq!(
        snapshot(&paths),
        "1f10309b5e67cd2e37c30fdf6bbb8574cf18d861f2d819a78411e257238a10f0"
    );
}
