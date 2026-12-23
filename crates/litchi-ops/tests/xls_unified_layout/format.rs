//! Column defaults and independently styled cells.

use super::{fixture, open_owner, property};
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Key, NewNode, PropValue, create, props};

#[test]
fn prefix_survives_formatting_replay_and_undo() {
    let bytes = fixture();
    for eager in [false, true] {
        let base = open_owner(&bytes, eager);
        let commit = base
            .edit(|tx| {
                tx.add(
                    "/Data/C1",
                    NewNode::wire("cell")
                        .prop(Key::wire("value"), "0123")
                        .prop(Key::wire("quotePrefix"), true)
                        .prop(Key::wire("font.bold"), true),
                )?;
                tx.set(
                    "/Data/C1",
                    props! {Key::wire("protection.locked")=>false,Key::wire("quotePrefix")=>true},
                )?;
                Ok(())
            })
            .unwrap();
        let file = commit.file();
        assert_eq!(
            property(file, "/Data/C1", "quotePrefix").as_deref(),
            Some("true")
        );
        assert_eq!(
            property(file, "/Data/C1", "protection.locked").as_deref(),
            Some("false")
        );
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
        let same = file
            .set("/Data/C1", props! {Key::wire("quotePrefix")=>true})
            .unwrap();
        assert_eq!(file.to_bytes().unwrap(), same.to_bytes().unwrap());
        let cleared = file
            .set(
                "/Data/C1",
                props! {Key::wire("quotePrefix")=>PropValue::Null},
            )
            .unwrap_or_else(|e| panic!("clear: {e}"));
        assert_eq!(property(&cleared, "/Data/C1", "quotePrefix"), None);
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            property(replay.file(), "/Data/C1", "quotePrefix").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn column_number_format_preserves_width_and_cell_overrides() {
    let base = open_owner(&fixture(), true);
    for (path, code) in [("/Data/col[B]", "0.00000"), ("/Data/col[D]", "0.00")] {
        let commit = base
            .edit(|tx| {
                tx.set(path, props! {Key::wire("numfmt")=>code})?;
                Ok(())
            })
            .unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            base.to_bytes().unwrap()
        );
        let file = open_owner(&bytes, false);
        assert_eq!(property(&file, path, "numberformat").as_deref(), Some(code));
        assert_eq!(
            property(&file, "/Data/col[B]", "width").as_deref(),
            Some("20")
        );
        assert_eq!(property(&file, "/Data/B3", "numberformat"), None);
        assert_eq!(
            file.set(path, props! {Key::wire("format")=>code})
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        for props in [
            props! {Key::wire("numfmt")=>code,Key::wire("format")=>"General"},
            props! {Key::wire("format")=>"General",Key::wire("numfmt")=>code},
        ] {
            assert!(file.set(path, props).is_err());
        }
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            property(replay.file(), path, "numberformat").as_deref(),
            Some(code)
        );
        assert_eq!(
            file.dump().unwrap().items(),
            replay.file().dump().unwrap().items()
        );
    }
}

#[test]
fn protection_and_diagonal_removal() {
    let file = open_owner(&fixture(), true)
        .set(
            "/Data/A1",
            props! {
                Key::wire("border.diagonal")=>"thin",Key::wire("border.diagonal.color")=>"#FF0000"
            },
        )
        .unwrap();
    let restored = file
        .set("/Data/A1", props! {Key::wire("border.diagonal")=>"none"})
        .unwrap()
        .set("/Data/A1", props! {Key::wire("border.diagonalUp")=>true})
        .unwrap();
    assert_ne!(
        property(&restored, "/Data/A1", "border.diagonal.color").as_deref(),
        Some("#FF0000")
    );
    let protected = file
        .set("/Data", props! {Key::wire("protect")=>true})
        .unwrap();
    for (path, props) in [
        ("/Data/A1", props! {Key::wire("quotePrefix")=>true}),
        ("/Data/col[B]", props! {Key::wire("numberformat")=>"0.00"}),
    ] {
        assert_eq!(
            protected.set(path, props).unwrap_err().code(),
            litchi_ops::Code::DocumentProtected,
            "{path}"
        );
    }
}

#[test]
fn bulk_fill_on_stored_cells_uses_one_format_assignment() {
    let mut b = litchi_xls::Builder::new();
    let sheet = b.add_worksheet("Data").unwrap();
    for i in 0..4100 {
        b.write_number(sheet, i, 0, 1.0).unwrap();
    }
    let file = open_owner(&b.build().unwrap().to_bytes().unwrap(), true);
    let changed = file
        .set("/Data/A1:A4100", props! {Key::wire("fill")=>"#FF0000"})
        .unwrap();
    assert_eq!(
        property(&changed, "/Data/A4100", "fill").as_deref(),
        Some("#FF0000")
    );
}

#[test]
fn a_format_and_width_preserve_each_other_in_both_orders() {
    let base = create(FileFormat::Xls).unwrap();
    let path = "/sheet[1]/col[E]";
    for props in [
        props! {Key::wire("width")=>17,Key::wire("numberformat")=>"0.00000"},
        props! {Key::wire("format")=>"0.00000",Key::wire("width")=>17},
    ] {
        let file = base.set(path, props.clone()).unwrap();
        assert_eq!(property(&file, path, "width").as_deref(), Some("17"));
        assert_eq!(
            property(&file, path, "numberformat").as_deref(),
            Some("0.00000")
        );
        assert_eq!(
            file.set(path, props).unwrap().to_bytes().unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn prefix_can_create_a_formatted_blank_and_be_repeated() {
    let file = create(FileFormat::Xls).unwrap();
    let props = props! {Key::wire("quotePrefix")=>true};
    let path = "/sheet[1]/C1";
    let styled = file
        .set(path, props.clone())
        .unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(
        property(&styled, path, "quotePrefix").as_deref(),
        Some("true")
    );
    assert_eq!(
        styled.to_bytes().unwrap(),
        styled.set(path, props).unwrap().to_bytes().unwrap()
    );
    let replay = file
        .batch(styled.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        property(replay.file(), path, "quotePrefix").as_deref(),
        Some("true")
    );
}

#[test]
fn prefixed_column_replays_in_one_formatting_command() {
    let mut b = litchi_xls::Builder::new();
    let sheet = b.add_worksheet("Data").unwrap();
    for row in 0..128 {
        b.write_string(sheet, row, 0, "0007").unwrap();
    }
    let source = open_owner(&b.build().unwrap().to_bytes().unwrap(), true);
    let prefixed = source
        .set("/Data/A1:A128", props! {Key::wire("quotePrefix")=>true})
        .unwrap();
    let dump = prefixed.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i
                .props
                .as_ref()
                .is_some_and(|p| p.get(Key::wire("quotePrefix")).is_some()))
            .count(),
        1
    );
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        property(replay.file(), "/Data/A128", "quotePrefix").as_deref(),
        Some("true")
    );
}

#[test]
fn repeating_a_prefix_on_a_new_blank_preserves_legacy_index_layouts() {
    let book = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/1900DateWindowing.xls"
    ))
    .unwrap();
    let props = props! {Key::wire("quotePrefix")=>true};
    let path = "/sheet[1]/C1";
    let first = book.set(path, props.clone()).unwrap();
    let second = first.set(path, props).unwrap();
    assert_eq!(first.to_bytes().unwrap(), second.to_bytes().unwrap());
}
