//! Unified XLS cell formatting reads and writes through the public [`File`]
//! API on both owner routes.
#![cfg(feature = "xls")]

use std::ops::Deref;

use litchi_ops::{Code, File, OpenOptions, Props, SourceMode, props};

fn fixture() -> Vec<u8> {
    let mut builder = litchi_xls::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.write_number(data, 0, 0, 1.5).unwrap();
    builder.write_string(data, 1, 0, "text").unwrap();
    builder.write_formula(data, 2, 0, "A1*2").unwrap();
    builder.build().unwrap().to_bytes().unwrap()
}

struct Owner {
    file: File,
    _guard: Option<tempfile::TempDir>,
}

impl Deref for Owner {
    type Target = File;

    fn deref(&self) -> &File {
        &self.file
    }
}

fn open_owner(bytes: &[u8], eager: bool) -> Owner {
    if eager {
        return Owner {
            file: litchi_ops::open_bytes_with(
                bytes.to_vec(),
                &OpenOptions::new().source_mode(SourceMode::Eager),
            )
            .unwrap(),
            _guard: None,
        };
    }
    let guard = tempfile::tempdir().unwrap();
    let path = guard.path().join("source.xls");
    std::fs::write(&path, bytes).unwrap();
    Owner {
        file: litchi_ops::open_with(&path, &OpenOptions::new().source_mode(SourceMode::Auto))
            .unwrap(),
        _guard: Some(guard),
    }
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .map(std::borrow::Cow::into_owned)
        .unwrap_or_default()
}

fn styled(file: &File) -> File {
    file.set(
        "/Data/A1",
        props! {
            litchi_ops::Key::wire("alignment.horizontal") => "center",
            litchi_ops::Key::wire("alignment.vertical") => "top",
            litchi_ops::Key::wire("alignment.wrapText") => true,
            litchi_ops::Key::wire("alignment.indent") => 2,
            litchi_ops::Key::wire("border.bottom") => "thin",
            litchi_ops::Key::wire("border.left") => "double",
            litchi_ops::Key::wire("fill") => "#FF0000",
            litchi_ops::Key::wire("protection.locked") => false,
            litchi_ops::Key::wire("protection.hidden") => true,
        },
    )
    .unwrap()
}

#[test]
fn formatting_writes_read_back_on_both_routes() {
    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        assert_eq!(property(&owner, "/Data/A1", "alignment.horizontal"), None);
        let written = styled(&owner)
            .set(
                "/Data/E5",
                props! { litchi_ops::Key::wire("border.top") => "medium" },
            )
            .unwrap();
        let reopened_eager = litchi_ops::open_bytes(written.to_bytes().unwrap()).unwrap();
        let guard = tempfile::tempdir().unwrap();
        let path = guard.path().join("styled.xls");
        std::fs::write(&path, written.to_bytes().unwrap()).unwrap();
        let reopened_source = litchi_ops::open(&path).unwrap();
        for file in [&written, &reopened_eager, &reopened_source] {
            assert_eq!(
                property(file, "/Data/A1", "alignment.horizontal").as_deref(),
                Some("center")
            );
            assert_eq!(
                property(file, "/Data/A1", "alignment.vertical").as_deref(),
                Some("top")
            );
            assert_eq!(
                property(file, "/Data/A1", "alignment.wrapText").as_deref(),
                Some("true")
            );
            assert_eq!(
                property(file, "/Data/A1", "alignment.indent").as_deref(),
                Some("2")
            );
            assert_eq!(
                property(file, "/Data/A1", "border.bottom").as_deref(),
                Some("thin")
            );
            assert_eq!(
                property(file, "/Data/A1", "border.left").as_deref(),
                Some("double")
            );
            assert_eq!(
                property(file, "/Data/A1", "fill").as_deref(),
                Some("#FF0000")
            );
            assert_eq!(property(file, "/Data/A1", "fillPattern"), None);
            assert_eq!(
                property(file, "/Data/A1", "protection.locked").as_deref(),
                Some("false")
            );
            assert_eq!(
                property(file, "/Data/A1", "protection.hidden").as_deref(),
                Some("true")
            );
            assert_eq!(text(file, "/Data/A1"), "1.5");
            // An absent coordinate became a formatting-only blank cell.
            assert_eq!(
                property(file, "/Data/E5", "border.top").as_deref(),
                Some("medium")
            );
            assert_eq!(property(file, "/Data/E5", "empty").as_deref(), Some("true"));
        }
        assert_eq!(owner.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn formatting_ranges_formula_cells_and_inverse() {
    let bytes = fixture();
    let owner = open_owner(&bytes, true);
    let commit = owner
        .edit(|tx| {
            tx.set(
                "/Data/A1:A3",
                props! { litchi_ops::Key::wire("alignment.horizontal") => "right" },
            )?;
            tx.set(
                "/Data/A1",
                props! { litchi_ops::Key::wire("border.bottom") => litchi_ops::PropValue::Null },
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    for cell in ["A1", "A2", "A3"] {
        assert_eq!(
            property(
                commit.file(),
                &format!("/Data/{cell}"),
                "alignment.horizontal"
            )
            .as_deref(),
            Some("right"),
            "{cell}"
        );
    }
    // The formula cell keeps its formula.
    assert_eq!(
        property(commit.file(), "/Data/A3", "formula").as_deref(),
        Some("(A1*2)")
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    // Re-applying the current alignment is an exact no-op.
    let same = commit
        .file()
        .set(
            "/Data/A2",
            props! { litchi_ops::Key::wire("alignment.horizontal") => "right" },
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), commit.file().to_bytes().unwrap());
}

#[test]
fn unsupported_and_invalid_formatting_is_typed_and_atomic() {
    let bytes = fixture();
    let owner = open_owner(&bytes, true);
    let cases: Vec<(Props<'static>, Code)> = vec![
        (
            Props::from_props(props! { litchi_ops::Key::wire("fill") => "#123456" }).unwrap(),
            Code::InvalidValue,
        ),
        (
            Props::from_props(props! { litchi_ops::Key::wire("alignment.horizontal") => "sideways" }).unwrap(),
            Code::InvalidValue,
        ),
        (
            Props::from_props(props! { litchi_ops::Key::wire("value") => 2, litchi_ops::Key::wire("alignment.horizontal") => "left" }).unwrap(),
            Code::InvalidArgument,
        ),
    ];
    for (properties, code) in cases {
        let error = owner.set("/Data/A1", properties).unwrap_err();
        assert_eq!(error.code(), code, "{error}");
    }
    for key in ["font.bold", "numberformat"] {
        let error = owner
            .set(
                "/Data/A1",
                Props::from_props(props! { litchi_ops::Key::wire(key) => true }).unwrap(),
            )
            .unwrap_err();
        assert!(
            !matches!(error.code(), Code::InternalError),
            "{key}: {error}"
        );
    }
    assert_eq!(owner.to_bytes().unwrap(), bytes);
}

#[test]
fn hyperlink_cell_keeps_its_stored_protection_when_the_parent_differs() {
    let bytes = include_bytes!("../../../test-data/ole/xls/WithHyperlink.xls");
    for eager in [true, false] {
        let owner = open_owner(bytes, eager);
        let path = "/sheet[1]/A5";
        assert_eq!(property(&owner, path, "protection.locked"), None);
        let unchanged = owner
            .set(
                path,
                props! { litchi_ops::Key::wire("protection.locked") => true },
            )
            .unwrap();
        assert_eq!(unchanged.to_bytes().unwrap(), bytes);
        let hidden = owner
            .set(
                path,
                props! { litchi_ops::Key::wire("protection.hidden") => true },
            )
            .unwrap();
        let saved = open_owner(&hidden.to_bytes().unwrap(), eager);
        assert_eq!(
            property(&saved, path, "protection.hidden").as_deref(),
            Some("true")
        );
        assert_eq!(property(&saved, path, "protection.locked"), None);
        let unlocked = owner
            .set(
                path,
                props! { litchi_ops::Key::wire("protection.locked") => false },
            )
            .unwrap();
        assert_eq!(
            property(
                &open_owner(&unlocked.to_bytes().unwrap(), eager),
                path,
                "protection.locked"
            )
            .as_deref(),
            Some("false")
        );
    }
}

#[test]
fn workbook_date_system_is_reversible_and_replays_after_the_cells() {
    use litchi_ops::{BatchMode, FileFormat, Key, create};
    let key = Key::wire("workbook.date1904");
    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let change = Props::new().with(key.clone(), true);
        let commit = owner
            .edit(|tx| {
                tx.set("/", change.clone())?;
                Ok(())
            })
            .unwrap();
        let saved = commit.file().to_bytes().unwrap();
        let reopened = open_owner(&saved, eager);
        assert_eq!(
            property(&reopened, "/", key.as_str()).as_deref(),
            Some("true")
        );
        assert_eq!(text(&reopened, "/Data/A1"), "1.5");
        assert_eq!(
            reopened
                .set("/", change.clone())
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let dump = reopened.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            property(replay.file(), "/", key.as_str()).as_deref(),
            Some("true")
        );
        assert_eq!(
            reopened
                .set("/", Props::new().with(key.clone(), "invalid"))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
        assert!(
            owner
                .set("/", change.with(Key::wire("title"), "mixed"))
                .is_err()
        );
        assert_eq!(owner.to_bytes().unwrap(), bytes);
    }
}
