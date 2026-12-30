//! Borders, diagonals, text rotation and reading order on cells.

use super::*;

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
        "../../../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls"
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
fn active_fill_patterns_use_excel_palette_indices_in_either_order() {
    use litchi_ops::Key;
    let original = fixture();
    let source = open_owner(&original, false);
    let path = "/Data/A1";
    for (props, expected) in [
        (props! {Key::wire("fillPattern") => "lightGrid"}, (64, 65)),
        (
            props! {Key::wire("fillPattern") => "lightGrid", Key::wire("fillBg") => "#00FF00"},
            (64, 11),
        ),
        (
            props! {Key::wire("fillPattern") => "lightGrid", Key::wire("fill") => "#FF0000"},
            (10, 65),
        ),
        (
            props! {Key::wire("fill") => "#FF0000", Key::wire("fillPattern") => "lightGrid"},
            (10, 65),
        ),
    ] {
        let commit = source
            .edit(|tx| tx.set(path, props.clone()).map(|_| ()))
            .unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let reader = litchi_xls::raw::Reader::new(std::io::Cursor::new(&bytes)).unwrap();
        let sheet = reader.xls_worksheet(0).unwrap();
        let fill = sheet.format_for_cell(0, 0).unwrap().fill();
        assert_eq!(fill.pattern(), litchi_xls::FillPattern::LightGrid);
        assert_eq!(
            (fill.foreground_color_index(), fill.background_color_index()),
            expected
        );
        let reopened = open_owner(&bytes, true);
        assert_eq!(
            reopened.set(path, props).unwrap().to_bytes().unwrap(),
            bytes
        );
        if expected.0 == 10 {
            let same = reopened
                .set(path, props! {Key::wire("fill") => "#FF0000"})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes);
            let solid = reopened
                .set(
                    path,
                    props! {Key::wire("fill") => "#FF0000", Key::wire("fillPattern") => "solid"},
                )
                .unwrap();
            assert_eq!(property(&solid, path, "fillPattern"), None);
        }
        let reset = reopened
            .set(path, props! {Key::wire("fillPattern") => "none"})
            .unwrap();
        assert_eq!(property(&reset, path, "fillPattern"), None);
        assert_eq!(property(&reset, path, "fill"), None);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
    }
}

#[test]
fn automatic_solid_fill_survives_dump_and_replay() {
    use litchi_ops::{BatchMode, Key, create};
    let path = "/Sheet1/A1";
    let file = create(FileFormat::Xls)
        .unwrap()
        .set(path, props! {Key::wire("fillPattern") => "solid"})
        .unwrap();
    let items = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let restored = create(FileFormat::Xls)
            .unwrap()
            .batch(items.items(), mode)
            .unwrap();
        assert_eq!(
            property(restored.file(), path, "fillPattern").as_deref(),
            Some("solid")
        );
    }
}
