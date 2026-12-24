//! Cell-bound drawings and warnings for objects that span records.
use super::*;

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==";

fn with_shapes() -> File {
    let mut f = sheet(
        r#"<row r="1"><c r="A1"><v>3</v></c></row><row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row>"#,
        "",
    );
    for (mode, x, height) in [
        ("twoCell", 1, 1),
        ("oneCell", 2, 1),
        ("twoCell", 3, 2),
        ("twoCell", 4, 2),
        ("twoCell", 5, 1),
    ] {
        f = f
            .add(
                "/Sheet1",
                if mode == "oneCell" {
                    NewNode::wire("picture")
                        .prop(Key::wire("src"), PNG)
                        .prop(Key::wire("anchorMode"), mode)
                } else {
                    NewNode::wire("shape").prop(Key::wire("geometry"), "rect")
                }
                .prop(Key::wire("x"), x)
                .prop(Key::wire("y"), 0)
                .prop(Key::wire("height"), height)
                .prop(Key::wire("width"), 1),
            )
            .unwrap()
            .file;
    }
    f
}

#[test]
fn anchored_objects_follow_cells_and_only_one_warning_is_emitted() {
    let f = with_shapes();
    let item = set("/Sheet1/A1:E3", "A");
    let commit = f.apply(&item).unwrap();
    assert_eq!(commit.value().warnings.len(), 1);
    assert_eq!(commit.value().warnings[0].property_wire(), Some("SoRt"));
    let after = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(
        read(&after, "/Sheet1/picture[1]", "y").as_deref(),
        Some("2")
    );
    for (index, expected) in ["2", "0", "0", "0"].into_iter().enumerate() {
        assert_eq!(
            read(&after, &format!("/Sheet1/shape[{}]", index + 1), "y").as_deref(),
            Some(expected)
        );
    }
    assert_eq!(read(&after, "/Sheet1/A1", "value").as_deref(), Some("1"));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        f.to_bytes().unwrap()
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().unsupported(Unsupported::Warn).mode(mode);
        let commands = [set("/Sheet1/A1:C3", "A desc"), item.clone(), item.clone()];
        let batch = f.batch_with(&commands, &options).unwrap();
        for (n, result) in batch.value().iter().enumerate() {
            let ItemResult::Applied(a) = result else {
                panic!("sort failed")
            };
            assert_eq!(a.warnings.len(), usize::from(n == 1));
            if n == 1 {
                assert_eq!(a.warnings[0].property_wire(), Some("SoRt"));
                assert_eq!(a.warnings[0].item(), Some(n));
            }
        }
    }
}

#[test]
fn sheet_sort_includes_objects_beyond_stored_cells() {
    let file = with_shapes();
    let commit = file.apply(set("/Sheet1", "A")).unwrap();
    assert_eq!(commit.value().warnings.len(), 1);
    assert_eq!(
        read(commit.file(), "/Sheet1/shape[4]", "y").as_deref(),
        Some("2")
    );
    assert_eq!(
        read(commit.file(), "/Sheet1/picture[1]", "y").as_deref(),
        Some("2")
    );
}
