//! The sources packaged with this crate are used only with the schemas they
//! were generated from.

use std::{
    fs,
    path::{Path, PathBuf},
};

#[allow(dead_code)]
#[path = "../build/prebuilt.rs"]
mod prebuilt;

/// `tools/test_publish_crates.py` expects the same value for these files.
const SCHEMA_DIGEST: &str = "bfe1a89dc9c2ac25baadf3fb2f792476ffd7db0e580aab31389a30cb29f2c0ea";

/// Lay out the schemas of an unpacked package with matching sources.
fn package(name: &str) -> PathBuf {
    let root = Path::new(env!("CARGO_TARGET_TMPDIR")).join(name);
    let _ = fs::remove_dir_all(&root);
    for directory in ["protos", "buffa-projections", "prebuilt"] {
        fs::create_dir_all(root.join(directory)).unwrap();
    }
    fs::write(root.join("protos/A.proto"), "message A {}\n").unwrap();
    fs::write(root.join("protos/A.sos.proto"), "message B {}\n").unwrap();
    fs::write(root.join("buffa-projections/C.proto"), "message C {}\n").unwrap();
    prebuilt::record(&root.join("prebuilt"), &digest(&root)).unwrap();
    root
}

fn digest(root: &Path) -> String {
    prebuilt::schema_digest(&[&root.join("protos"), &root.join("buffa-projections")]).unwrap()
}

fn check(root: &Path) -> Result<(), String> {
    prebuilt::check(&root.join("prebuilt"), &digest(root)).map_err(|error| error.to_string())
}

#[test]
fn digest_matches_the_publishing_tool_and_ignores_line_endings() {
    let root = package("prebuilt-digest");
    assert_eq!(digest(&root), SCHEMA_DIGEST);
    fs::write(root.join("protos/A.proto"), "message A {}\r\n").unwrap();
    fs::write(root.join("protos/notes.txt"), "not a schema").unwrap();
    assert_eq!(digest(&root), SCHEMA_DIGEST);
}

#[test]
fn edited_added_renamed_and_removed_schemas_are_refused() {
    let edits: [fn(&Path); 5] = [
        |root| {
            fs::write(
                root.join("protos/A.sos.proto"),
                "message B {}\nmessage D {}\n",
            )
            .unwrap()
        },
        |root| fs::write(root.join("buffa-projections/C.proto"), "message D {}\n").unwrap(),
        |root| fs::write(root.join("protos/D.proto"), "").unwrap(),
        |root| fs::rename(root.join("protos/A.proto"), root.join("protos/D.proto")).unwrap(),
        |root| fs::remove_file(root.join("protos/A.proto")).unwrap(),
    ];
    for edit in edits {
        let root = package("prebuilt-edits");
        check(&root).unwrap();
        edit(&root);
        let error = check(&root).unwrap_err();
        assert!(error.contains("delete the `prebuilt` directory"), "{error}");
    }
}

#[test]
fn sources_without_a_schema_digest_are_refused() {
    let root = package("prebuilt-unknown");
    fs::remove_file(root.join("prebuilt/schemas.sha256")).unwrap();
    assert!(check(&root).unwrap_err().contains("schemas.sha256"));
}
