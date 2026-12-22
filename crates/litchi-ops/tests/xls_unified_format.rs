//! Unified XLS cell formatting reads and writes through the public [`File`]
//! API on both owner routes.
#![cfg(feature = "xls")]

use std::ops::Deref;

use litchi_core::FileFormat;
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
        Some("A1*2")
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
    for key in ["font.outline", "alignment.readingOrder"] {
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
fn extended_cell_protection_refusal_identifies_the_format_limitation() {
    let bytes = std::fs::read("../../test-data/ole/xls/ConditionalFormattingSamples.xls").unwrap();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let err = owner
            .set(
                "/sheet[1]/D8",
                props! {litchi_ops::Key::wire("locked") => false},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert_eq!(err.property_wire(), Some("protection.locked"));
        assert!(err.message().contains("protection"), "{err}");
        assert!(err.suggestion().unwrap().contains("Excel"));
        assert_eq!(owner.to_bytes().unwrap(), bytes);
    }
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
    use litchi_ops::{BatchMode, Key, create};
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

fn appearance(size: &str, name: &str, format: &str, underline: &str) -> Props<'static> {
    use litchi_ops::Key;
    Props::new()
        .with(Key::wire("font.bold"), true)
        .with(Key::wire("font.italic"), true)
        .with(Key::wire("strike"), true)
        .with(Key::wire("underline"), underline.to_owned())
        .with(Key::wire("font.color"), "#FF0000")
        .with(Key::wire("font.size"), size.to_owned())
        .with(Key::wire("font.name"), name.to_owned())
        .with(Key::wire("numberformat"), format.to_owned())
        .with(Key::wire("alignment.horizontal"), "center")
}

fn rendered(file: &File, path: &str, name: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == name)
        .map(|prop| prop.to_string())
}

#[test]
fn font_and_number_format_keep_neighbors_and_replay() {
    use litchi_ops::{BatchMode, Key, PropValue, create};
    let bytes = fixture();
    for eager in [true, false] {
        let owner = open_owner(&bytes, eager);
        let props = appearance("13.5pt", "Liberation Serif", "0.000", "double");
        let commit = owner
            .edit(|tx| {
                tx.set("/Data/A1:A2", props.clone())?;
                Ok(())
            })
            .unwrap();
        let after = commit.file();
        let saved = after.to_bytes().unwrap();
        let reopened = open_owner(&saved, eager);
        for file in [after, &*reopened] {
            for path in ["/Data/A1", "/Data/A2"] {
                for (k, v) in props.iter() {
                    assert_eq!(
                        rendered(file, path, k.as_str()),
                        Some(v.to_string()),
                        "{path} {k:?}"
                    );
                }
            }
            assert_eq!(property(file, "/Data/A3", "font.bold"), None);
            assert_eq!(property(file, "/Data/A3", "numberformat"), None);
            assert_eq!(text(file, "/Data/A1"), "1.5");
            assert_eq!(text(file, "/Data/A2"), "text");
            assert_eq!(
                property(file, "/Data/A1", "display").as_deref(),
                Some("1.500")
            );
        }
        assert_eq!(
            reopened
                .set("/Data/A1", props.clone())
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved
        );
        assert_eq!(
            commit.patch().apply(&owner).unwrap().to_bytes().unwrap(),
            saved
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let changed = after
            .set(
                "/Data/A1",
                Props::new()
                    .with(Key::wire("font.bold"), false)
                    .with(Key::wire("underline"), PropValue::Null)
                    .with(Key::wire("numberformat"), PropValue::Null),
            )
            .unwrap();
        for key in ["font.bold", "underline", "numberformat"] {
            assert_eq!(property(&changed, "/Data/A1", key), None);
            assert!(property(&changed, "/Data/A2", key).is_some());
        }
        assert_eq!(
            property(&changed, "/Data/A1", "font.italic").as_deref(),
            Some("true")
        );
        let dump = reopened.dump().unwrap();
        assert!(dump.warnings().is_empty());
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for (k, v) in props.iter() {
            assert_eq!(
                rendered(replay.file(), "/Data/A1", k.as_str()),
                Some(v.to_string()),
                "{k:?}"
            );
        }
    }
}

#[test]
fn mixed_or_inexact_styles_fail_atomically() {
    use litchi_ops::Key;
    let source = fixture();
    let file = open_owner(&source, true);
    for (key, bad) in [
        ("font.size", "0.5pt"),
        ("font.size", "410pt"),
        ("font.size", "12.01pt"),
        ("font.name", "  "),
        ("font.name", &"😀".repeat(16)),
        ("font.color", "#123456"),
        ("font.bold", "perhaps"),
        ("strike", "sometimes"),
        ("font.italic", "maybe"),
        ("underline", "thick"),
        ("numberformat", &"0".repeat(256)),
    ] {
        let e = file
            .set(
                "/Data/A1",
                Props::new()
                    .with(Key::wire("alignment.indent"), 1)
                    .with(Key::wire(key), bad.to_owned()),
            )
            .unwrap_err();
        assert_eq!(e.code(), Code::InvalidValue, "{key} {e}");
    }
    let properties = Props::new().with(Key::wire("font.bold"), true);
    let error = file.set("/Data/A1:B1", properties.clone()).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    assert!(
        file.set("/Data/A1", properties.with(Key::wire("value"), 2))
            .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), source);
}

#[test]
fn generated_cell_appearances_and_dates_round_trip() {
    use litchi_ops::{BatchMode, Key, create};
    for i in 0..24 {
        let mut builder = litchi_xls::Builder::new();
        let sheet = builder.add_worksheet(&format!("Input{i}")).unwrap();
        builder.write_number(sheet, i, 0, i as f64 + 1.25).unwrap();
        builder.write_number(sheet, i, 1, 3.5).unwrap();
        let bytes = builder.build().unwrap().to_bytes().unwrap();
        let file = open_owner(&bytes, i % 2 == 0);
        let path = format!("/sheet[1]/A{}", i + 1);
        let neighbor = format!("/sheet[1]/B{}", i + 1);
        let size = format!("{}pt", 8 + i);
        let name = format!("新字体{i}");
        let code = if i % 3 == 0 {
            "yyyy-mm-dd".to_owned()
        } else {
            format!("0.{}", "0".repeat((i % 8 + 1) as usize))
        };
        let line = ["single", "double", "singleAccounting", "doubleAccounting"][i as usize % 4];
        let props = appearance(&size, &name, &code, line);
        let output = file
            .set(path.as_str(), props.clone())
            .unwrap()
            .set("/", Props::new().with(Key::wire("workbook.date1904"), true))
            .unwrap();
        let saved = output.to_bytes().unwrap();
        let reopened = open_owner(&saved, i % 2 != 0);
        let dump = reopened.dump().unwrap();
        assert!(dump.warnings().is_empty());
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for f in [&*reopened, replay.file()] {
            assert_eq!(
                rendered(f, "/", "workbook.date1904").as_deref(),
                Some("true")
            );
            for (k, v) in props.iter() {
                assert_eq!(
                    rendered(f, &path, k.as_str()),
                    Some(v.to_string()),
                    "{i} {k:?}"
                );
            }
            assert_eq!(property(f, &neighbor, "font.name"), None);
            assert_eq!(property(f, &neighbor, "numberformat"), None);
            assert_eq!(text(f, &path), (i as f64 + 1.25).to_string());
        }
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn styled_blanks_replay_and_scalar_edits_keep_the_new_xf() {
    use litchi_ops::{BatchMode, Key, PropValue, create};
    let path = "/sheet[1]/A1";
    let styled = create(FileFormat::Xls)
        .unwrap()
        .set(path, Props::new().with(Key::wire("value"), PropValue::Null))
        .unwrap()
        .set(path, appearance("12pt", "Liberation Sans", "0.0", "single"))
        .unwrap();
    let dump = styled.dump().unwrap();
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    let changed = replay
        .file()
        .set(path, Props::new().with(Key::wire("value"), 4))
        .unwrap();
    assert_eq!(
        rendered(&changed, path, "font.name").as_deref(),
        Some("Liberation Sans")
    );
    assert_eq!(rendered(&changed, path, "display").as_deref(), Some("4.0"));
}

#[test]
fn other_indexed_sheets_allow_font_edits_and_replay() {
    use litchi_ops::{BatchMode, Key, create};
    let simple = include_bytes!("../../../test-data/ole/xls/Simple.xls");
    let legacy =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-legacy-sheets.xls");
    for eager in [false, true] {
        let original = open_owner(simple, eager);
        let updated = original
            .set(
                "/sheet[1]/A1",
                Props::new().with(Key::wire("font.bold"), true),
            )
            .unwrap();
        let saved = open_owner(&updated.to_bytes().unwrap(), !eager);
        assert_eq!(
            property(&saved, "/sheet[1]/A1", "font.bold").as_deref(),
            Some("true")
        );
        let original = open_owner(legacy, eager);
        let dump = original.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
        assert_eq!(
            rendered(replay.file(), "/sheet[2]/A1", "font.name").as_deref(),
            Some("Aptos Narrow")
        );
        assert_eq!(
            rendered(replay.file(), "/sheet[2]/A1", "font.size").as_deref(),
            Some("12pt")
        );
        for path in ["/sheet[2]/A1", "/sheet[2]/B2"] {
            assert_eq!(text(replay.file(), path), text(&original, path));
            assert_eq!(
                property(replay.file(), path, "font.color"),
                property(&original, path, "font.color")
            );
        }
    }
}

fn appearance_book() -> litchi_xls::writer::book::Book {
    use litchi_xls::writer::book::{Book, Cell, Sheet, Value};
    let mut sheet = Sheet::new("Data");
    for (column, value) in [(0, Value::Number(12.5)), (1, Value::Blank)] {
        sheet.cells.push(Cell {
            row: 0,
            column,
            xf: 0,
            value,
            formula: None,
        });
    }
    Book {
        sheets: vec![sheet],
        ..Book::default()
    }
}

#[test]
fn merged_formatting_requires_the_displayed_anchor() {
    use litchi_ops::Key;
    use litchi_xls::writer::book::{Range, write};
    let mut book = appearance_book();
    book.sheets[0].merges.push(Range::new(0, 0, 0, 1));
    let bytes = write(&book).unwrap().package.to_bytes().unwrap();
    let props = Props::new()
        .with(Key::wire("font.italic"), true)
        .with(Key::wire("font.color"), "#FF0000");
    for eager in [false, true] {
        let file = open_owner(&bytes, eager);
        assert_eq!(
            property(&file, "/Data/B1", "empty").as_deref(),
            Some("true")
        );
        let err = file.set("/Data/B1", props.clone()).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert_eq!(file.to_bytes().unwrap(), bytes);
        for path in ["/Data/A1", "/Data/A1:B1"] {
            let result = file.set(path, props.clone()).unwrap();
            let reopened = open_owner(&result.to_bytes().unwrap(), !eager);
            assert_eq!(
                property(&reopened, "/Data/A1", "font.italic").as_deref(),
                Some("true")
            );
            assert_eq!(
                property(&reopened, "/Data/A1", "font.color").as_deref(),
                Some("#FF0000")
            );
            assert_eq!(text(&reopened, "/Data/A1"), "12.5");
        }
    }
}

#[test]
fn custom_font_color_warns_and_keeps_other_assignments_replayable() {
    use litchi_ops::{BatchMode, Key, create};
    let mut book = appearance_book();
    let mut palette = [litchi_core::RGBColor::new(0, 0, 0); 56];
    palette[2] = litchi_core::RGBColor::new(0x12, 0x34, 0x56);
    book.palette = Some(palette);
    let bytes = litchi_xls::writer::book::write(&book)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let path = "/Data/A1";
    for eager in [true, false] {
        let file = open_owner(&bytes, eager)
            .set(
                path,
                Props::new()
                    .with(Key::wire("font.color"), "#123456")
                    .with(Key::wire("font.italic"), true),
            )
            .unwrap();
        assert_eq!(
            property(&file, path, "font.color").as_deref(),
            Some("#123456")
        );
        let dump = file.dump().unwrap();
        let warning = dump
            .warnings()
            .iter()
            .find(|w| w.property_wire() == Some("font.color"))
            .unwrap();
        assert_eq!(warning.code(), Code::UnsupportedProperty);
        assert!(warning.message().contains("A1"));
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            rendered(replay.file(), path, "font.italic").as_deref(),
            Some("true")
        );
        assert_ne!(
            rendered(replay.file(), path, "font.color").as_deref(),
            Some("#123456")
        );
        assert_eq!(text(replay.file(), path), "12.5");
    }
}

#[test]
fn replay_keeps_the_date_type_and_display_of_a_builtin_format() {
    use litchi_ops::{BatchMode, Key, create};
    let bytes =
        include_bytes!("../../../test-data/poi/test-data/spreadsheet/1900DateWindowing.xls");
    let path = "/sheet[1]/A1";
    for eager in [false, true] {
        let file = open_owner(bytes, eager)
            .set("/", Props::new().with(Key::wire("workbook.date1904"), true))
            .unwrap();
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let saved = open_owner(&replay.file().to_bytes().unwrap(), !eager);
        for book in [&file, &*saved] {
            assert_eq!(property(book, path, "type").as_deref(), Some("Date"));
            assert_eq!(property(book, path, "display").as_deref(), Some("1/2/2004"));
            assert_eq!(text(book, path), "36526");
            assert_eq!(
                property(book, "/", "workbook.date1904").as_deref(),
                Some("true")
            );
        }
        assert_eq!(saved.dump().unwrap().items(), dump.items());
    }
}

#[test]
fn an_explicit_format_takes_precedence_over_its_builtin_id_in_a_dump() {
    use litchi_ops::{BatchMode, create};
    let mut book = appearance_book();
    book.styles.number_formats.push((5, "0.000".into()));
    book.styles.cell_xfs[0].number_format = 5;
    let bytes = litchi_xls::writer::book::write(&book)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let source = open_owner(&bytes, true);
    let dump = source.dump().unwrap();
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for file in [&*source, replay.file()] {
        assert_eq!(
            property(file, "/Data/A1", "display").as_deref(),
            Some("12.500")
        );
        assert_eq!(
            property(file, "/Data/A1", "numberformat").as_deref(),
            Some("0.000")
        );
    }
}

#[test]
fn font_size_must_fit_exactly_before_emu_rounding() {
    use litchi_ops::{Key, PropValue};
    let bytes = fixture();
    let file = open_owner(&bytes, true);
    let path = "/Data/A1";
    for value in [
        PropValue::from("0.99999pt"),
        "1.00001pt".into(),
        "1.04999pt".into(),
        "409.55001pt".into(),
        "1.00000000000000000001pt".into(),
        "10.0001e-1pt".into(),
        0.99999.into(),
        1.00001.into(),
        409.55001.into(),
    ] {
        let err = file
            .set(
                path,
                Props::new()
                    .with(Key::wire("strike"), true)
                    .with(Key::wire("font.size"), value),
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some("font.size"));
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
    for (value, expected) in [
        ("1pt", "1pt"),
        ("409.55000PT", "409.55pt"),
        ("105e-2", "1.05pt"),
    ] {
        let changed = file
            .set(path, Props::new().with(Key::wire("font.size"), value))
            .unwrap();
        assert_eq!(
            rendered(&changed, path, "font.size").as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn malformed_codes_fail_atomically_and_dumps_report_unwritable_source_codes() {
    use litchi_ops::{BatchMode, Key, create};
    let bytes = fixture();
    let source = open_owner(&bytes, true);
    for code in [
        "[foo]",
        "0.0[Red",
        "0.00;[Red](0.0);0;;@",
        "\"",
        "0\"kg",
        "0_",
    ] {
        let err = source
            .set(
                "/Data/A1",
                Props::new()
                    .with(Key::wire("font.bold"), true)
                    .with(Key::wire("numberformat"), code),
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some("numberformat"));
        assert_eq!(source.to_bytes().unwrap(), bytes);
    }
    let mut book = appearance_book();
    book.styles.number_formats.push((164, "[foo]".into()));
    book.styles.cell_xfs[0].number_format = 164;
    let bytes = litchi_xls::writer::book::write(&book)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let dump = open_owner(&bytes, true).dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.property_wire() == Some("numberformat"))
    );
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(text(replay.file(), "/Data/A1"), "12.5");
}

#[test]
fn dropped_explicit_formats_do_not_reactivate_builtin_currency() {
    use litchi_ops::{BatchMode, Key, create};
    for id in [5, 8] {
        let mut book = appearance_book();
        book.styles.number_formats.push((id, "[foo]0".into()));
        book.styles.cell_xfs[0].number_format = id;
        book.sheets[0].cells[0].value = litchi_xls::writer::book::Value::Number(45250.0);
        let bytes = litchi_xls::writer::book::write(&book)
            .unwrap()
            .package
            .to_bytes()
            .unwrap();
        for eager in [true, false] {
            let source = open_owner(&bytes, eager);
            let dump = source.dump().unwrap();
            assert!(
                dump.warnings()
                    .iter()
                    .any(|warning| warning.property_wire() == Some("numberformat"))
            );
            assert!(dump.items().iter().all(|item| {
                item.props
                    .as_ref()
                    .is_none_or(|props| props.get(Key::wire("numberformat")).is_none())
            }));
            let replay = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap();
            for file in [&*source, replay.file()] {
                assert_eq!(
                    property(file, "/Data/A1", "display").as_deref(),
                    Some("45250")
                );
            }
            assert_eq!(replay.file().dump().unwrap().items(), dump.items());
        }
    }
}

#[test]
fn replay_preserves_nonstandard_font_zero_even_without_a_font_assignment() {
    use litchi_ops::{BatchMode, Key, create};
    use litchi_xls::writer::book::{Color, write};

    for custom_color in [false, true] {
        let mut book = appearance_book();
        book.styles.fonts[0].name = "Georgia".into();
        book.styles.fonts[0].height = 265;
        if custom_color {
            book.styles.fonts[0].color = Color::Indexed(10);
            book.palette = Some([litchi_core::RGBColor::new(0x12, 0x34, 0x56); 56]);
        }
        let bytes = write(&book).unwrap().package.to_bytes().unwrap();
        let path = "/Data/A1";
        for eager in [true, false] {
            let file = open_owner(&bytes, eager);
            let resize = file
                .set(path, Props::new().with(Key::wire("font.size"), "16pt"))
                .unwrap()
                .set(path, Props::new().with(Key::wire("font.size"), "13.25pt"))
                .unwrap();
            let clear = file
                .set(path, Props::new().with(Key::wire("font.bold"), true))
                .unwrap()
                .set(path, Props::new().with(Key::wire("font.bold"), false))
                .unwrap();
            let numeric = file
                .set(path, Props::new().with(Key::wire("numberformat"), "0.000"))
                .unwrap();
            for original in [&*file, &resize, &clear, &numeric] {
                let dump = original.dump().unwrap();
                assert_eq!(
                    dump.warnings()
                        .iter()
                        .any(|w| w.property_wire() == Some("font.color")),
                    custom_color
                );
                let replay = create(FileFormat::Xls)
                    .unwrap()
                    .batch(dump.items(), BatchMode::Atomic)
                    .unwrap();
                let saved = open_owner(&replay.file().to_bytes().unwrap(), !eager);
                assert_eq!(
                    rendered(&saved, path, "font.name").as_deref(),
                    Some("Georgia")
                );
                assert_eq!(
                    rendered(&saved, path, "font.size").as_deref(),
                    Some("13.25pt")
                );
                assert_eq!(
                    rendered(&saved, path, "display"),
                    rendered(original, path, "display")
                );
                assert_eq!(saved.dump().unwrap().items(), dump.items());
            }
        }
    }
}

#[test]
fn dump_omits_unwritable_names_and_keeps_the_rest_of_the_font() {
    use litchi_ops::{BatchMode, Key, create};
    use litchi_xls::writer::book::{Font, write};

    for name in ["A".repeat(32), "  ".into(), "a\0c".into(), "🗓".repeat(16)] {
        let mut book = appearance_book();
        book.styles.fonts.push(Font {
            name,
            height: 265,
            italic: true,
            ..Font::default()
        });
        book.styles.cell_xfs[0].font = 1;
        let bytes = write(&book).unwrap().package.to_bytes().unwrap();
        for eager in [true, false] {
            let source = open_owner(&bytes, eager);
            let dump = source.dump().unwrap();
            let warning = dump
                .warnings()
                .iter()
                .find(|w| w.property_wire() == Some("font.name"))
                .unwrap();
            assert_eq!(warning.code(), Code::UnsupportedProperty);
            assert!(warning.message().contains("A1"));
            assert!(dump.items().iter().all(|item| {
                item.props
                    .as_ref()
                    .is_none_or(|p| p.get(Key::wire("font.name")).is_none())
            }));
            let replay = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap();
            let saved = open_owner(&replay.file().to_bytes().unwrap(), !eager);
            assert_eq!(
                rendered(&saved, "/Data/A1", "font.italic").as_deref(),
                Some("true")
            );
            assert_eq!(
                rendered(&saved, "/Data/A1", "font.size").as_deref(),
                Some("13.25pt")
            );
            assert_eq!(text(&saved, "/Data/A1"), "12.5");
            assert_eq!(saved.dump().unwrap().items(), dump.items());
        }
    }
}

#[test]
fn add_styled_cells_round_trips_as_one_edit() {
    use litchi_ops::{Key, NewNode};

    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let commit = owner
            .edit(|tx| {
                let path = tx.add(
                    "/Data",
                    NewNode::wire("cell")
                        .prop(Key::wire("value"), 42)
                        .prop(Key::wire("font.bold"), true)
                        .prop(Key::wire("numberformat"), "0.0000")
                        .prop(Key::wire("fill"), "#FF0000")
                        .prop(Key::wire("border"), "thick")
                        .prop(Key::wire("border.all.color"), "#FF0000")
                        .prop(Key::wire("rotation"), 255)
                        .prop(Key::wire("dir"), "ltr")
                        .prop(Key::wire("border.bottom"), "thin")
                        .prop(Key::wire("alignment.horizontal"), "center")
                        .prop(Key::wire("locked"), false),
                )?;
                assert_eq!(path.to_string(), "/sheet[1]/B1");
                let path = tx.add(
                    "/Data/row[2]",
                    NewNode::wire("cell")
                        .prop(Key::wire("ref"), "c2")
                        .prop(Key::wire("formula"), "B1*2")
                        .prop(Key::wire("font.italic"), true),
                )?;
                assert_eq!(path.to_string(), "/sheet[1]/C2");
                tx.add(
                    "/Data/D3",
                    NewNode::wire("cell")
                        .prop(Key::wire("value"), "hello")
                        .prop(Key::wire("superscript"), true)
                        .prop(Key::wire("font.name"), "Arial")
                        .prop(Key::wire("font.size"), "14pt"),
                )?;
                Ok(())
            })
            .unwrap();
        let saved = commit.file().to_bytes().unwrap();
        let reopened = open_owner(&saved, !eager);
        assert_eq!(text(&reopened, "/Data/B1"), "42");
        assert_eq!(text(&reopened, "/Data/D3"), "hello");
        let at = "/Data/D3";
        assert_eq!(
            property(&reopened, at, "superscript").as_deref(),
            Some("true")
        );
        let sub = reopened
            .set(at, props! { Key::wire("subscript") => true })
            .unwrap();
        assert_eq!(property(&sub, at, "superscript"), None);
        assert_eq!(property(&sub, at, "subscript").as_deref(), Some("true"));
        let normal = sub
            .set(at, props! { Key::wire("subscript") => false })
            .unwrap();
        assert_eq!(property(&normal, at, "subscript"), None);
        for (key, expected) in [
            ("font.bold", "true"),
            ("numberformat", "0.0000"),
            ("fill", "#FF0000"),
            ("border.bottom", "thin"),
            ("border.left", "thick"),
            ("border.bottom.color", "#FF0000"),
            ("alignment.textRotation", "255"),
            ("alignment.readingOrder", "ltr"),
            ("alignment.horizontal", "center"),
            ("protection.locked", "false"),
        ] {
            assert_eq!(
                property(&reopened, "/Data/B1", key).as_deref(),
                Some(expected),
                "{key}"
            );
            assert_eq!(property(&reopened, "/Data/A1", key), None, "{key}");
        }
        assert_eq!(
            property(&reopened, "/Data/C2", "formula").as_deref(),
            Some("B1*2")
        );
        assert_eq!(
            property(&reopened, "/Data/C2", "font.italic").as_deref(),
            Some("true")
        );
        assert_eq!(
            rendered(&reopened, "/Data/D3", "font.size").as_deref(),
            Some("14pt")
        );
        assert_eq!(
            commit.patch().apply(&owner).unwrap().to_bytes().unwrap(),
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
    }
}

#[test]
fn cell_add_rejects_collisions_and_invalid_formatting_atomically() {
    use litchi_ops::{Key, NewNode, Placement};

    let bytes = fixture();
    let owner = open_owner(&bytes, false);
    let cell = || NewNode::wire("cell").prop(Key::wire("value"), "new");
    for (parent, node) in [
        ("/Data/A1", cell()),
        ("/Data", cell().prop(Key::wire("ref"), "A3")),
        ("/Data/row[2]", cell().prop(Key::wire("ref"), "B1")),
        ("/Data/B2", cell().prop(Key::wire("ref"), "C2")),
        ("/Data", cell().prop(Key::wire("ref"), "IW1")),
        ("/Data", cell().prop(Key::wire("ref"), "A65537")),
        (
            "/Data",
            cell()
                .prop(Key::wire("ref"), "B2")
                .prop(Key::wire("address"), "C3"),
        ),
        ("/Data", cell().at(Placement::Start)),
        ("/Data", cell().prop(Key::wire("formula"), "1+2")),
        ("/Data", cell().prop(Key::wire("clear"), false)),
        (
            "/Data",
            cell()
                .prop(Key::wire("subscript"), true)
                .prop(Key::wire("superscript"), true),
        ),
        ("/Data", cell().prop(Key::wire("fill"), "#123456")),
        (
            "/Data",
            cell()
                .prop(Key::wire("locked"), false)
                .prop(Key::wire("protection.locked"), true),
        ),
        ("/Data", NewNode::wire("cell")),
    ] {
        assert!(owner.add(parent, node).is_err(), "{parent}");
        assert_eq!(owner.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn explicit_blank_reserves_its_address_and_add_respects_limits() {
    use litchi_ops::{EditOptions, Key, NewNode, transaction::SemanticLimits};
    let owner = open_owner(&fixture(), false);
    let blank = owner
        .add(
            "/Data",
            NewNode::wire("cell")
                .prop(Key::wire("address"), "B1")
                .prop(Key::wire("clear"), true),
        )
        .unwrap();
    assert_eq!(
        property(&blank.file, "/Data/B1", "empty").as_deref(),
        Some("true")
    );
    let cell = || NewNode::wire("cell").prop(Key::wire("value"), "text");
    assert!(blank.file.add("/Data/B1", cell()).is_err());
    assert_eq!(
        blank.file.add("/Data", cell()).unwrap().path.to_string(),
        "/sheet[1]/C1"
    );
    let limits = SemanticLimits::builder()
        .max_staged_bytes(1)
        .unwrap()
        .build()
        .unwrap();
    let err = owner
        .edit_with_options(EditOptions::new().semantic_limits(limits), |tx| {
            tx.add("/Data", cell())
        })
        .unwrap_err();
    assert_eq!(err.code(), Code::LimitExceeded);
}

#[test]
fn edits_to_inserted_cells_inherit_normal_without_copying_its_extension() {
    use litchi_ops::{Key, NewNode};
    let excel =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-formula-owners.xls");
    // None of this workbook's cell XFs has Normal's number format.
    let custom = include_bytes!("../../../test-data/workbook-display/formatted-sheets.xls");
    for bytes in [fixture().as_slice(), excel.as_slice(), custom.as_slice()] {
        let owner = open_owner(bytes, false);
        let commit = owner
            .edit(|tx| {
                tx.set("/sheet[1]/Z500", props! { Key::wire("value") => "kept" })?;
                tx.set(
                    "/sheet[1]/Z500",
                    props! {
                        Key::wire("fill") => "#FF0000",
                        Key::wire("border.top") => "thin",
                        Key::wire("alignment.horizontal") => "center",
                        Key::wire("locked") => false,
                    },
                )?;
                tx.add(
                    "/sheet[1]/Z501",
                    NewNode::wire("cell")
                        .prop(Key::wire("value"), 42)
                        .prop(Key::wire("font.bold"), true)
                        .prop(Key::wire("numberformat"), "0.00")
                        .prop(Key::wire("border.top"), "thin"),
                )?;
                tx.set(
                    "/sheet[1]/Z501",
                    props! { Key::wire("font.italic") => true },
                )?;
                Ok(())
            })
            .unwrap();
        let saved = open_owner(&commit.file().to_bytes().unwrap(), true);
        assert_eq!(text(&saved, "/sheet[1]/Z500"), "kept");
        for (key, value) in [
            ("fill", "#FF0000"),
            ("border.top", "thin"),
            ("alignment.horizontal", "center"),
            ("protection.locked", "false"),
        ] {
            assert_eq!(
                property(&saved, "/sheet[1]/Z500", key).as_deref(),
                Some(value),
                "{key}"
            );
        }
        for (key, value) in [
            ("border.top", "thin"),
            ("font.bold", "true"),
            ("font.italic", "true"),
            ("numberformat", "0.00"),
        ] {
            assert_eq!(
                property(&saved, "/sheet[1]/Z501", key).as_deref(),
                Some(value),
                "{key}"
            );
        }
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
    }
}

#[test]
fn add_and_set_apply_the_same_cell_limits_and_conflicts() {
    use litchi_ops::{Key, NewNode};

    let bytes = fixture();
    let owner = open_owner(&bytes, false);
    let at = "/Data/B1";
    let exact = "😀".repeat(16_383) + "x";

    let valid = owner
        .add(
            at,
            NewNode::wire("cell").prop(Key::wire("value"), exact.as_str()),
        )
        .unwrap();
    assert_eq!(text(&valid.file, at), exact);
    let too_long = exact + "y";
    for (key, bad) in [
        ("value", too_long.as_str()),
        ("fill", "#123456"),
        ("font.color", "#123456"),
    ] {
        let fill = key == "fill";
        let key = Key::wire(key);
        let add = owner
            .add(at, NewNode::wire("cell").prop(key.clone(), bad))
            .unwrap_err();
        let set = owner
            .set("/Data/A1", Props::new().with(key, bad))
            .unwrap_err();
        assert_eq!(add.code(), Code::InvalidValue);
        assert_eq!(set.code(), add.code());
        if fill {
            assert_eq!(set.message(), add.message());
            assert_eq!(set.suggestion(), add.suggestion());
            assert_eq!(add.property_wire(), Some("fill"));
        }
    }
    for key in ["value", "formula"] {
        let cell = NewNode::wire("cell")
            .prop(Key::wire(key), "1")
            .prop(Key::wire("clear"), true);
        assert_eq!(
            owner.add(at, cell).unwrap_err().code(),
            Code::InvalidArgument
        );
    }
    assert_eq!(owner.to_bytes().unwrap(), bytes);
}

#[test]
fn sheet_view_changes_preserve_hidden_gridlines_and_headings() {
    use litchi_ops::Key;
    let mut book = appearance_book();
    book.sheets[0].view.gridlines = false;
    book.sheets[0].view.headers = false;
    let bytes = litchi_xls::writer::book::write(&book)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let path = "/sheet[1]";
    for eager in [false, true] {
        let source = open_owner(&bytes, eager);
        assert!(
            source
                .set(path, props! { Key::wire("zoom") => 401 })
                .is_err()
        );
        for props in [
            Props::new()
                .with(Key::wire("zoom"), 120)
                .with(Key::wire("name"), "Q"),
            Props::new()
                .with(Key::wire("hidden"), true)
                .with(Key::wire("direction"), "rtl"),
        ] {
            let error = source.set(path, props).unwrap_err();
            assert_eq!(error.code(), Code::InvalidArgument);
            assert!(error.message().contains("separately"));
        }
        let modified = source
            .set(
                path,
                props! {
                    Key::wire("zoom") => 150,
                    Key::wire("direction") => "rtl",
                },
            )
            .unwrap();
        let saved = open_owner(&modified.to_bytes().unwrap(), !eager);
        for (key, value) in [
            ("gridlines", "false"),
            ("headings", "false"),
            ("zoom", "150"),
            ("direction", "rtl"),
        ] {
            assert_eq!(property(&saved, path, key).as_deref(), Some(value), "{key}");
        }
        let reset = saved
            .set(
                path,
                props! { Key::wire("zoom") => 100, Key::wire("direction") => "ltr" },
            )
            .unwrap();
        assert_eq!(property(&reset, path, "zoom"), None);
        assert_eq!(property(&reset, path, "direction"), None);
        assert_eq!(text(&reset, "/Data/A1"), "12.5");
    }
}

#[test]
fn locale_dependent_number_formats_require_an_explicit_code() {
    let mut book = appearance_book();
    book.styles.cell_xfs[0].number_format = 31;
    for expected in [None, Some("0.000")] {
        if let Some(code) = expected {
            book.styles.number_formats.push((31, code.into()));
        }
        let bytes = litchi_xls::writer::book::write(&book)
            .unwrap()
            .package
            .to_bytes()
            .unwrap();
        for eager in [false, true] {
            let file = open_owner(&bytes, eager);
            assert_eq!(
                property(&file, "/Data/A1", "numberformat").as_deref(),
                expected
            );
        }
    }
}

#[test]
fn workbook_metadata_uses_the_ole_editor_and_replays_apart_from_the_date_system() {
    use litchi_ops::{BatchMode, Key, PropValue, create};
    let bytes = fixture();
    let fields = [
        ("title", "Budget"),
        ("author", "Ada"),
        ("subject", "Results"),
        ("description", "Annual report"),
        ("category", "Finance"),
        ("lastModifiedBy", "Grace"),
        ("revisionNumber", "7"),
    ];
    let mut props = Props::new().with(Key::wire("keywords"), "north; south");
    for (key, value) in fields {
        props.push(Key::wire(key), value);
    }
    for eager in [false, true] {
        let file = open_owner(&bytes, eager);
        let edited = file.set("/", props.clone()).unwrap();
        let saved = edited.to_bytes().unwrap();
        assert_eq!(
            saved,
            file.set("/metadata", props.clone())
                .unwrap()
                .to_bytes()
                .unwrap()
        );
        let book = open_owner(&saved, !eager);
        assert_eq!(
            saved,
            book.set("/", props.clone()).unwrap().to_bytes().unwrap()
        );
        let dated = book
            .set("/", props! { Key::wire("workbook.date1904") => true })
            .unwrap();
        let rebuilt = create(FileFormat::Xls)
            .unwrap()
            .batch(dated.dump().unwrap().items(), BatchMode::Atomic)
            .unwrap();
        for owner in [&*book, rebuilt.file()] {
            for (key, value) in fields {
                assert_eq!(property(owner, "/", key).as_deref(), Some(value), "{key}");
            }
            assert_eq!(
                owner.metadata().unwrap().unwrap().keywords,
                ["north", "south"]
            );
        }
        assert_eq!(
            property(rebuilt.file(), "/", "workbook.date1904").as_deref(),
            Some("true")
        );
        let cleared = book
            .set("/", props! { Key::wire("title") => PropValue::Null })
            .unwrap();
        assert_eq!(property(&cleared, "/", "title"), None);
        for bad in ["TITLE", "custom.Hidden", "workbook.date1904"] {
            assert!(
                book.set("/", props.clone().with(Key::wire(bad), true))
                    .is_err()
            );
        }
        assert_eq!(book.to_bytes().unwrap(), saved);
    }
}

#[test]
fn sheet_freeze_replaces_both_axes_and_preserves_other_views() {
    use litchi_ops::{BatchMode, Key, create};
    let mut builder = litchi_xls::Builder::new();
    builder.add_worksheet("Data").unwrap();
    let other = builder.add_worksheet("Other").unwrap();
    builder.write_number(other, 3, 3, 42.0).unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    for eager in [true, false] {
        let original = open_owner(&bytes, eager);
        let edit = original
            .edit(|tx| {
                tx.set(
                    "/Data",
                    props! {
                        Key::wire("zoom") => 150,
                        Key::wire("direction") => "rtl",
                        Key::wire("freeze") => "c3"
                    },
                )
            })
            .unwrap();
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let mut book = open_owner(&edit.file().to_bytes().unwrap(), eager);
        assert_eq!(property(&book, "/Data", "freeze").as_deref(), Some("C3"));
        for anchor in ["C3", "A2", "B1", "IV65536"] {
            let props = Props::new().with(Key::wire("freeze"), anchor);
            let next = book
                .set("/sheet[1]", props.clone())
                .unwrap()
                .to_bytes()
                .unwrap();
            let saved = open_owner(&next, !eager);
            assert_eq!(property(&saved, "/Data", "freeze").as_deref(), Some(anchor));
            assert_eq!(
                property(&saved, "/Data", "direction").as_deref(),
                Some("rtl")
            );
            assert_eq!(property(&saved, "/Data", "zoom").as_deref(), Some("150"));
            assert_eq!(property(&saved, "/Other", "freeze"), None);
            assert_eq!(text(&saved, "/Other/D4"), "42");
            assert_eq!(saved.set("/Data", props).unwrap().to_bytes().unwrap(), next);
            book = saved;
        }
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(book.dump().unwrap().items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            property(replay.file(), "/Data", "freeze").as_deref(),
            Some("IV65536")
        );
        for clear in ["none", "", "false", "A1"] {
            let thawed = book
                .set("/Data", props! { Key::wire("freeze") => clear })
                .unwrap();
            assert_eq!(property(&thawed, "/Data", "freeze"), None);
        }
        for invalid in ["A0", "A65537", "IW1", "A1:B2", "bad"] {
            let err = book
                .set("/Data", props! { Key::wire("freeze") => invalid })
                .unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
            assert_eq!(err.property_wire(), Some("freeze"));
        }
    }
}

mod metadata_dump {
    use super::{Code, File, FileFormat, fixture, property, text};
    use litchi_ole_common::property_set::{
        Binding, CodePage, Edit, Section, Value, document_summary as doc,
        summary_information as info,
    };
    use litchi_ops::{BatchMode, create, open_bytes};

    // Model producer values outside the typed writer's profile with generic OLE properties.
    fn replay(fields: &[(u32, &str)], category: &str, skipped: &[&str]) -> File {
        let mut edit = Edit::new(fixture(), litchi_cfb::OleFileLimits::default()).unwrap();
        for (binding, values) in [
            (Binding::SummaryInformation, fields),
            (
                Binding::DocumentSummaryInformation,
                &[(doc::CATEGORY, category)][..],
            ),
        ] {
            let mut section = Section::new(binding.format_identifier());
            section.set_page(CodePage::Utf16Le);
            for &(id, value) in values {
                section.add(id, Value::Lpwstr(value.to_owned())).unwrap();
            }
            edit.replace(binding, section).unwrap();
        }
        let file = open_bytes(edit.finish().unwrap()).unwrap();
        let dump = file.dump().unwrap();
        let rebuilt = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(dump.warnings().len(), skipped.len());
        for key in skipped {
            assert!(property(&file, "/", key).is_some(), "{key}");
            assert!(
                dump.warnings()
                    .iter()
                    .any(|warning| warning.code() == Code::UnsupportedProperty
                        && warning.format() == Some(FileFormat::Xls)
                        && warning.property_wire() == Some(*key)),
                "{key}"
            );
            assert!(property(rebuilt.file(), "/", key).is_none(), "{key}");
        }
        assert_eq!(text(rebuilt.file(), "/Data/A1"), "1.5");
        rebuilt.into_file()
    }

    #[test]
    fn skips_unwritable_revision_numbers_only() {
        for revision in ["1.0", "a", "-1", "", "18446744073709551616"] {
            let file = replay(
                &[(info::REVISION_NUMBER, revision), (info::TITLE, "Budget")],
                "Sales",
                &["revisionNumber"],
            );
            assert_eq!(property(&file, "/", "title").as_deref(), Some("Budget"));
        }
        let file = replay(&[(info::REVISION_NUMBER, "007")], "Sales", &[]);
        assert_eq!(
            property(&file, "/", "revisionNumber").as_deref(),
            Some("007")
        );
    }

    #[test]
    fn skips_oversized_text_in_both_summary_sections() {
        let long = "表".repeat(info::MAX_TEXT_BYTES / 3 + 1);
        let file = replay(
            &[
                (info::TITLE, &long),
                (info::AUTHOR, &long),
                (info::SUBJECT, &long),
                (info::COMMENTS, &long),
                (info::LAST_AUTHOR, &long),
                (info::REVISION_NUMBER, "2"),
            ],
            &long,
            &[
                "title",
                "author",
                "subject",
                "description",
                "lastModifiedBy",
                "category",
            ],
        );
        assert_eq!(property(&file, "/", "revisionNumber").as_deref(), Some("2"));
    }

    #[test]
    fn checks_keyword_length_after_joining() {
        let keywords = "a,".to_owned() + &"x".repeat(info::MAX_TEXT_BYTES - 3);
        let file = replay(&[(info::KEYWORDS, &keywords)], "Sales", &["keywords"]);
        assert_eq!(property(&file, "/", "category").as_deref(), Some("Sales"));
    }

    #[test]
    fn accounts_for_the_code_page_selected_by_earlier_properties() {
        let author = "x".repeat(info::MAX_TEXT_BYTES / 2);
        let file = replay(
            &[(info::TITLE, "表"), (info::AUTHOR, &author)],
            "Sales",
            &["author"],
        );
        assert_eq!(property(&file, "/", "title").as_deref(), Some("表"));
    }
}

#[test]
fn clearing_an_unfrozen_window_preserves_unusual_layouts() {
    use litchi_ops::Key;
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    for name in [
        "ole/xls/SimpleWithImages-mac.xls",
        "ole/xls/SimpleWithImages-mac copy.xls",
        "poi/test-data/spreadsheet/1900DateWindowing.xls",
        "poi/test-data/spreadsheet/1904DateWindowing.xls",
        "poi/test-data/spreadsheet/SharedFormulaTest.xls",
    ] {
        let bytes = std::fs::read(root.join(name)).unwrap();
        let file = open_owner(&bytes, true);
        let cleared = file
            .set("/sheet[1]", props! { Key::wire("freeze") => "none" })
            .unwrap_or_else(|e| panic!("{name}: {e}"));
        assert!(cleared.to_bytes().unwrap() == bytes, "{name}");
    }
}

#[test]
fn border_overrides_and_text_direction_survive_reopen_and_undo() {
    use litchi_ops::{BatchMode, Key, PropValue, create};
    let bytes = fixture();
    for eager in [true, false] {
        let owner = open_owner(&bytes, eager);
        let props = props! {
            Key::wire("border.left") => "double",
            Key::wire("border.top.color") => "#0000FF",
            Key::wire("border.color") => "#FF0000",
            Key::wire("border.all") => "thin",
            Key::wire("border.diagonal") => "dashed",
            Key::wire("border.diagonal.color") => "#00FF00",
            Key::wire("border.diagonalUp") => true,
            Key::wire("border.diagonalDown") => true,
            Key::wire("alignment.textRotation") => 135,
            Key::wire("alignment.readingOrder") => "rtl",
        };
        let commit = owner
            .edit(|tx| {
                tx.set("/Data/A1:A2", props.clone())?;
                Ok(())
            })
            .unwrap();
        let saved = commit.file().to_bytes().unwrap();
        let reopened = open_owner(&saved, !eager);
        assert_eq!(
            reopened
                .set("/Data/A1", props.clone())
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
        assert_eq!(dump.warnings().len(), 1);
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for (key, value) in [
            ("border.left", "double"),
            ("border.right", "thin"),
            ("border.top.color", "#0000FF"),
            ("border.bottom.color", "#FF0000"),
            ("border.diagonal", "dashed"),
            ("border.diagonal.color", "#00FF00"),
            ("border.diagonalUp", "true"),
            ("border.diagonalDown", "true"),
            ("alignment.textRotation", "135"),
            ("alignment.readingOrder", "rtl"),
        ] {
            assert_eq!(
                rendered(&reopened, "/Data/A1", key).as_deref(),
                Some(value),
                "{key}"
            );
            assert_eq!(rendered(&reopened, "/Data/A3", key), None);
            let retained = matches!(key, "border.left" | "border.right");
            assert_eq!(
                rendered(replay.file(), "/Data/A1", key).as_deref(),
                retained.then_some(value),
                "{key}"
            );
        }
        let cleared = reopened
            .set(
                "/Data/A1",
                props! {
                    Key::wire("border") => "none",
                    Key::wire("border.diagonalUp") => false,
                    Key::wire("border.diagonal.color") => PropValue::Null,
                    Key::wire("alignment.textRotation") => PropValue::Null,
                    Key::wire("alignment.readingOrder") => "context",
                },
            )
            .unwrap();
        for key in [
            "border.top",
            "border.left.color",
            "border.diagonalUp",
            "border.diagonal.color",
            "alignment.textRotation",
            "alignment.readingOrder",
        ] {
            assert_eq!(rendered(&cleared, "/Data/A1", key), None);
            assert!(rendered(&cleared, "/Data/A2", key).is_some());
        }
        assert_eq!(
            rendered(&cleared, "/Data/A1", "border.diagonalDown").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn invalid_borders_and_rotations_leave_the_source_intact() {
    use litchi_ops::Key;
    let bytes = fixture();
    let owner = open_owner(&bytes, true);
    for props in [
        props! {Key::wire("border.color") => "#FF0000"},
        props! {Key::wire("border.diagonal.color") => "#0000FF"},
        props! {Key::wire("alignment.textRotation") => 181},
        props! {Key::wire("alignment.textRotation") => 254},
        props! {Key::wire("alignment.readingOrder") => "unknown"},
    ] {
        assert_eq!(
            owner.set("/Data/A1", props).unwrap_err().code(),
            Code::InvalidValue
        );
    }
    let bad_color = props! {Key::wire("border") => "thin", Key::wire("border.color") => "#123456"};
    let error = owner.set("/Data/A1", bad_color).unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("border.color"));
    assert!(error.suggestion().unwrap().contains("palette"));
    assert_eq!(owner.to_bytes().unwrap(), bytes);
}

#[test]
fn rtl_sheet_replays_as_consecutive_values_with_one_warning() {
    use litchi_ops::{BatchMode, create};
    use litchi_xls::writer::book::{Cell, ReadingOrder, Value, write};
    let mut book = appearance_book();
    book.sheets[0].cells = (0..4000)
        .map(|i| Cell {
            row: i / 20,
            column: i % 20,
            xf: 0,
            value: Value::Number(f64::from(i)),
            formula: None,
        })
        .collect();
    book.styles.cell_xfs[0].alignment.reading_order = ReadingOrder::RightToLeft;
    let bytes = write(&book).unwrap().package.to_bytes().unwrap();
    let file = open_owner(&bytes, false);
    assert_eq!(
        rendered(&file, "/Data/T200", "alignment.readingOrder").as_deref(),
        Some("rtl")
    );
    let dump = file.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    assert!(dump.warnings()[0].to_string().contains("/sheet[1]"));
    assert_eq!(dump.items().len(), 4202);
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(text(replay.file(), "/Data/T200"), "3999");
}

#[test]
fn incomplete_diagonals_are_invisible_and_do_not_add_dump_items() {
    use litchi_xls::writer::book::{Color, Line, LineStyle, write};
    let mut book = appearance_book();
    let dump = |book: &_| {
        let bytes = write(book).unwrap().package.to_bytes().unwrap();
        let file = open_owner(&bytes, true);
        for key in [
            "border.diagonal",
            "border.diagonal.color",
            "border.diagonalUp",
            "border.diagonalDown",
        ] {
            assert_eq!(rendered(&file, "/Data/A1", key), None);
        }
        file.dump().unwrap()
    };
    let plain = dump(&book);
    book.styles.borders[0].diagonal = Line {
        style: LineStyle::Thin,
        color: Color::Indexed(10),
    };
    assert_eq!(dump(&book).items(), plain.items());
    book.styles.borders[0].diagonal.style = LineStyle::None;
    book.styles.borders[0].diagonal_down = true;
    assert_eq!(dump(&book).items(), plain.items());
}

#[test]
fn incomplete_diagonals_edit_like_plain_cells_in_either_key_order() {
    use litchi_xls::writer::book::{LineStyle, write};

    let path = "/Data/A1";
    let up = ("border.diagonalUp", "true");
    let line = ("border.diagonal", "medium");
    // Pair single-key edits with an unchanged setting to exercise both orders.
    let keep = ("alignment.wrapText", "false");
    for (style, down) in [
        (LineStyle::None, false),
        (LineStyle::None, true),
        (LineStyle::Thick, false),
    ] {
        let mut book = appearance_book();
        book.styles.borders[0].diagonal_down = down;
        book.styles.borders[0].diagonal.style = style;
        let bytes = write(&book).unwrap().package.to_bytes().unwrap();
        let file = open_owner(&bytes, true);
        for reverse in [false, true] {
            let set = |mut keys: [(&str, &str); 2]| {
                if reverse {
                    keys.reverse();
                }
                file.set(path, Props::from_wire(keys))
            };
            let unchanged = set([("border.diagonalUp", "false"), keep]).unwrap();
            assert_eq!(unchanged.to_bytes().unwrap(), bytes);
            for (keys, expected) in [([up, keep], "thin"), ([line, up], "medium")] {
                let edited = set(keys).unwrap();
                assert_eq!(
                    rendered(&edited, path, "border.diagonal").as_deref(),
                    Some(expected)
                );
                assert_eq!(
                    rendered(&edited, path, "border.diagonalUp").as_deref(),
                    Some("true")
                );
                assert_eq!(rendered(&edited, path, "border.diagonalDown"), None);
            }
            let error = set([("border.diagonal.color", "#FF0000"), keep]).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn setting_an_extended_color_keeps_its_exact_xf_and_palette_fallback() {
    use litchi_ops::Key;
    let bytes = include_bytes!(
        "../../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls"
    );
    for eager in [false, true] {
        let file = open_owner(bytes, eager);
        let path = "/sheet[1]/A6";
        let key = Key::wire("border.left.color");
        assert_eq!(
            rendered(&file, path, key.as_str()).as_deref(),
            Some("#999999")
        );
        assert_eq!(
            file.set(path, props! {key => "#999999"})
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let changed = file
            .set(path, props! {Key::wire("border.left.color") => "#969696"})
            .unwrap();
        assert_eq!(
            rendered(&changed, path, "border.left.color").as_deref(),
            Some("#969696")
        );
    }
}

#[test]
fn cell_format_capacity_applies_even_without_a_checksum() {
    use litchi_ops::Key;
    use litchi_xls::writer::book::{Xf, write};
    let mut book = appearance_book();
    book.styles.cell_xfs.resize(4050 - 15, Xf::default());
    book.styles.cell_xfs[1].alignment.rotation = 45;
    let bytes = write(&book).unwrap().package.to_bytes().unwrap();
    let file = open_owner(&bytes, true);
    let path = "/Data/A1";
    let key = Key::wire("alignment.textRotation");
    assert_eq!(
        file.set(path, props! {key.clone()=>90}).unwrap_err().code(),
        Code::LimitExceeded
    );
    let same = file.set(path, props! {key.clone()=>45}).unwrap();
    assert_eq!(rendered(&same, path, key.as_str()).as_deref(), Some("45"));
}

#[test]
fn inserting_a_colored_sheet_is_one_reversible_edit() {
    use litchi_ops::{BatchMode, Key, NewNode, Placement};
    let bytes = fixture();
    let source = open_owner(&bytes, false);
    let color = Key::wire("tabColor");
    let edited = source
        .edit(|tx| {
            tx.add(
                "/",
                NewNode::wire("sheet")
                    .prop(color, "#123456")
                    .at(Placement::Start),
            )
        })
        .unwrap();
    let file = edited.file();
    assert_eq!(
        property(file, "/sheet[1]", "tabColor").as_deref(),
        Some("#123456")
    );
    assert_eq!(property(file, "/Data", "tabColor"), None);
    assert_eq!(
        edited
            .patch()
            .inverse()
            .apply(file)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    let replay = litchi_ops::create(FileFormat::Xls)
        .unwrap()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        property(replay.file(), "/sheet[1]", "tabColor").as_deref(),
        Some("#123456")
    );
}

#[test]
fn native_sheet_print_and_protection_round_trip() {
    use litchi_ops::{Key, PropValue::Null};
    let mut builder = litchi_xls::Builder::new();
    let other = builder.add_worksheet("Other").unwrap();
    builder.write_number(other, 3, 3, 42.0).unwrap();
    let data = builder.add_worksheet("Print me").unwrap();
    builder.write_string(data, 70, 2, "tail").unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let path = "/sheet[2]";
    for eager in [true, false] {
        let source = open_owner(&bytes, eager);
        let edit = source
            .edit(|tx| {
                tx.set(
                    path,
                    props! {
                        Key::wire("printArea") => "$A$1:D80",
                        Key::wire("printTitleRows") => "$1:$2",
                        Key::wire("printTitleCols") => "A:B",
                        Key::wire("header") => "&C年報",
                        Key::wire("footer") => "&R&P",
                        Key::wire("protect") => true,
                        Key::wire("tabColor") => "#123456",
                        Key::wire("password") => "review",
                    },
                )
            })
            .unwrap();
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let saved = open_owner(&edit.file().to_bytes().unwrap(), !eager);
        for (key, expected) in [
            ("printArea", "A1:D80"),
            ("printTitleRows", "1:2"),
            ("printTitleCols", "A:B"),
            ("header", "&C年報"),
            ("footer", "&R&P"),
            ("protect", "true"),
            ("tabColor", "#123456"),
        ] {
            assert_eq!(
                property(&saved, path, key).as_deref(),
                Some(expected),
                "{key}"
            );
            assert_eq!(property(&saved, "/Other", key), None);
        }
        assert_eq!(property(&saved, path, "password"), None);
        assert_eq!(text(&saved, "/Other/D4"), "42");
        assert_eq!(text(&saved, "/sheet[2]/C71"), "tail");
        let changed = saved
            .set(
                path,
                props! { Key::wire("printTitleCols") => Null, Key::wire("password") => Null },
            )
            .unwrap();
        assert_eq!(property(&changed, path, "printTitleCols"), None);
        assert_eq!(
            property(&changed, path, "printTitleRows").as_deref(),
            Some("1:2")
        );
        assert_eq!(property(&changed, path, "protect").as_deref(), Some("true"));
        let cleared = changed
            .set(
                path,
                props! {
                    Key::wire("printArea") => Null,
                    Key::wire("printTitleRows") => Null,
                    Key::wire("header") => Null,
                    Key::wire("footer") => Null,
                    Key::wire("protect") => Null,
                    Key::wire("tabColor") => Null,
                },
            )
            .unwrap();
        for key in [
            "printArea",
            "printTitleRows",
            "header",
            "footer",
            "protect",
            "tabColor",
        ] {
            assert_eq!(property(&cleared, path, key), None, "{key}");
        }
        for (key, bad) in [
            ("printArea", "A1:IW2"),
            ("printTitleCols", "B:A"),
            ("printTitleCols", "A:IV"),
            ("printTitleRows", "1:65536"),
            ("printTitleRows", "1:65537"),
            ("header", &"a".repeat(256)),
        ] {
            assert_eq!(
                source
                    .set(path, Props::new().with(Key::wire(key), bad))
                    .unwrap_err()
                    .code(),
                Code::InvalidValue
            );
        }
    }
}

#[test]
fn sheet_settings_share_one_commit_and_survive_visibility_and_replay() {
    use litchi_ops::{BatchItem, BatchMode, Key, create};
    let mut builder = litchi_xls::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    let other = builder.add_worksheet("Other").unwrap();
    for row in 0..33 {
        builder.write_number(data, row, 0, f64::from(row)).unwrap();
    }
    builder.write_string(other, 2, 1, "untouched").unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let settings = Props::from_props(props! {
        Key::wire("tabColor") => "#123456",
        Key::wire("freeze") => "C3",
        Key::wire("printArea") => "A1:D33",
        Key::wire("zoom") => 140,
        Key::wire("printTitleRows") => "1:2",
        Key::wire("direction") => "rtl",
        Key::wire("printTitleCols") => "A:B",
        Key::wire("header") => "&C年報",
        Key::wire("footer") => "&RPage &P",
        Key::wire("protect") => true,
    })
    .unwrap();
    for eager in [true, false] {
        let source = open_owner(&bytes, eager);
        let commit = source.edit(|tx| tx.set("/Data", &settings)).unwrap();
        assert_eq!(commit.diagnostics().commits(), 1);
        assert_eq!(commit.diagnostics().operations(), 1);
        let file = commit.file();
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(file)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let mut item = BatchItem::new("set");
        item.path = Some("/Data".into());
        item.props = Some(settings.clone());
        let batch = source.batch(&[item], BatchMode::Atomic).unwrap();
        assert_eq!(file.to_bytes().unwrap(), batch.file().to_bytes().unwrap());

        assert_eq!(
            file.set("/Data", props! { Key::wire("hidden") => true })
                .unwrap_err()
                .code(),
            Code::DocumentProtected
        );
        let hidden = file
            .set("/Data", props! { Key::wire("protect") => false })
            .unwrap()
            .set("/Data", props! { Key::wire("visibility") => "veryHidden" })
            .unwrap();
        let book = hidden
            .set("/Data", props! { Key::wire("protect") => true })
            .unwrap()
            .set(
                "/",
                props! { Key::wire("title") => "Annual", Key::wire("author") => "Ada" },
            )
            .unwrap();
        let dump = book.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for owner in [&book, replay.file()] {
            for (key, value) in [
                ("freeze", "C3"),
                ("zoom", "140"),
                ("direction", "rtl"),
                ("tabColor", "#123456"),
                ("printArea", "A1:D33"),
                ("printTitleRows", "1:2"),
                ("printTitleCols", "A:B"),
                ("visibility", "veryHidden"),
                ("header", "&C年報"),
                ("footer", "&RPage &P"),
                ("protect", "true"),
            ] {
                assert_eq!(
                    property(owner, "/Data", key).as_deref(),
                    Some(value),
                    "{key}"
                );
            }
            assert_eq!(property(owner, "/", "title").as_deref(), Some("Annual"));
            assert_eq!(property(owner, "/", "author").as_deref(), Some("Ada"));
        }
        let recolored = hidden
            .set("/Data", props! { Key::wire("tabColor") => "#FF0000" })
            .unwrap();
        let moved = recolored
            .set("/Data", props! { Key::wire("freeze") => "A2" })
            .unwrap();
        let shown = moved
            .set("/Data", props! { Key::wire("visibility") => "visible" })
            .unwrap();
        for (saved, color, anchor, hidden) in [
            (&hidden, "#123456", "C3", true),
            (&recolored, "#FF0000", "C3", true),
            (&moved, "#FF0000", "A2", true),
            (&shown, "#FF0000", "A2", false),
        ] {
            assert_eq!(property(saved, "/Data", "tabColor").as_deref(), Some(color));
            assert_eq!(property(saved, "/Data", "freeze").as_deref(), Some(anchor));
            assert_eq!(property(saved, "/Data", "hidden").is_some(), hidden);
            assert_eq!(text(saved, "/Other/B3"), "untouched");
            let reader =
                litchi_xls::raw::Reader::new(std::io::Cursor::new(saved.to_bytes().unwrap()))
                    .unwrap();
            for (sheet, blocks) in [(0, 2), (1, 1)] {
                let index = reader
                    .xls_worksheet(sheet)
                    .unwrap()
                    .row_block_index()
                    .unwrap()
                    .unwrap();
                assert_eq!(index.blocks().len(), blocks);
            }
        }
    }
}

#[test]
fn dump_skips_a_header_the_sheet_writer_refuses() {
    use litchi_ops::{BatchMode, create};
    let mut builder = litchi_xls::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder
        .set_page_setup(
            data,
            litchi_xls::writer::PageSetupOptions {
                header: "bad\0header".into(),
                footer: "&RPage &P".into(),
                ..Default::default()
            },
        )
        .unwrap();
    let file = open_owner(&builder.build().unwrap().to_bytes().unwrap(), true);
    assert!(property(&file, "/Data", "header").is_some());
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.code() == Code::UnsupportedProperty && w.property_wire() == Some("header"))
    );
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(property(replay.file(), "/Data", "header"), None);
    assert_eq!(
        property(replay.file(), "/Data", "footer").as_deref(),
        Some("&RPage &P")
    );
}

#[test]
fn print_area_can_be_cleared_beside_autofilter_arrows() {
    use litchi_ops::{Key, PropValue::Null};
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/poi/test-data/spreadsheet/41139.xls");
    let bytes = std::fs::read(path).unwrap();
    let added = open_owner(&bytes, true)
        .set("/sheet[1]", props! {Key::wire("printArea")=>"B2:C9"})
        .unwrap();
    let area = property(&added, "/sheet[1]", "printArea");
    assert_eq!(area.as_deref(), Some("B2:C9"));
    let cleared = added
        .set("/sheet[1]", props! {Key::wire("printArea")=>Null})
        .unwrap();
    assert_eq!(property(&cleared, "/sheet[1]", "printArea"), None);
}

#[test]
fn setting_reported_sheet_values_is_byte_exact() {
    use litchi_ops::{Key, PropValue};
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let cases: &[(&str, &str, &[&str])] = &[
        (
            "poi/test-data/spreadsheet/59858.xls",
            "/sheet[1]",
            &["protect"],
        ),
        (
            "poi/test-data/spreadsheet/50939.xls",
            "/sheet[1]",
            &["printArea", "printTitleRows", "header", "footer"],
        ),
        (
            "poi/test-data/spreadsheet/15228.xls",
            "/sheet[9]",
            &["printArea", "printTitleCols"],
        ),
        (
            "microsoft-office/excel/excel-interaction-print.xls",
            "/sheet[1]",
            &["printArea", "printTitleRows", "printTitleCols", "protect"],
        ),
        (
            "ole/xls/SimpleWithPrintArea.xls",
            "/sheet[1]",
            &["header", "footer"],
        ),
    ];
    for &(name, path, keys) in cases {
        let bytes = std::fs::read(root.join(name)).unwrap();
        for eager in [true, false] {
            let source = open_owner(&bytes, eager);
            for &key in keys {
                let value = match property(&source, path, key) {
                    Some(value) => PropValue::from(value),
                    None if matches!(key, "header" | "footer") => PropValue::Null,
                    _ => panic!("missing {key} in {name}"),
                };
                let out = source
                    .set(path, Props::new().with(Key::wire(key), value))
                    .unwrap();
                assert!(out.to_bytes().unwrap() == bytes, "{key} in {name}");
            }
        }
    }
}

#[test]
fn print_area_clear_spellings_preserve_other_names() {
    use litchi_ops::Key;
    let file = open_owner(&fixture(), true)
        .set(
            "/Data",
            props! {Key::wire("printArea")=>"A1:B2",Key::wire("printTitleRows")=>"1:1"},
        )
        .unwrap();
    for clear in ["none", "FaLsE", ""] {
        let updated = file
            .set("/Data", props! {Key::wire("printArea")=>clear})
            .unwrap();
        assert_eq!(property(&updated, "/Data", "printArea"), None);
        assert_eq!(
            property(&updated, "/Data", "printTitleRows").as_deref(),
            Some("1:1")
        );
    }
}
