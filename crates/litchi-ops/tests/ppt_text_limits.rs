//! The on-disk text atom, including upgrades from bytes to UTF-16,
//! determines the size a PowerPoint reader can consume.
#![cfg(feature = "ppt")]

use litchi_ops::{Code, Key, NewNode, props::wire_entries};
use litchi_ppt::{Package, slide_order::Position};

const TITLES: &[u8] = include_bytes!("../../../test-data/poi/test-data/slideshow/slide_master.ppt");
const NOTES: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");

fn text(prefix: &str, units: usize) -> String {
    let fill = units - prefix.encode_utf16().count() - 4;
    let value = format!("{prefix}{}last", "Q".repeat(fill));
    assert_eq!(value.encode_utf16().count(), units);
    value
}

#[test]
fn title_limits_follow_the_replacement_encoding() {
    let source = Package::from_bytes(TITLES).unwrap();
    let file = litchi_ops::open_bytes(TITLES.to_vec()).unwrap();
    // The first title is a TextBytesAtom. Latin-1 fits one byte per
    // character. The second title is already stored in a TextCharsAtom.
    for (index, prefix, max) in [
        (0, "", 65_534),
        (0, "é", 65_534),
        (0, "漢", 32_767),
        (0, "😀", 32_767),
        (1, "", 32_767),
        (1, "😀", 32_767),
    ] {
        let position = Position::new(index);
        let slide = format!("/slide[{}]", index + 1);
        let exact = text(prefix, max);
        let too_long = text(prefix, max + 1);
        let mut edit = source.edit().unwrap();
        assert!(edit.set_slide_title(position, &too_long).is_err());
        assert_eq!(edit.operation_count(), 0);
        edit.set_slide_title(position, &exact).unwrap();
        assert!(edit.set_slide_title(position, &too_long).is_err());
        assert_eq!(edit.operation_count(), 1);
        let native = edit.commit().unwrap().into_package().to_bytes().unwrap();
        let over = format!("title={too_long}");
        let err = file
            .set(slide.as_str(), wire_entries(&[over.as_str()][..]))
            .unwrap_err();
        assert_eq!(err.code(), Code::LimitExceeded);
        let set = format!("title={exact}");
        let bytes = file
            .set(slide.as_str(), wire_entries(&[set.as_str()][..]))
            .unwrap()
            .to_bytes()
            .unwrap();
        assert!(native == bytes);
        let after = Package::from_bytes(&bytes).unwrap();
        let reader = after.presentation().unwrap();
        let page = reader.slide_at(index).unwrap().unwrap();
        let body = &page.outline_text_bodies()[0];
        assert!(body.text().unwrap() == exact);
        // The text atom directly follows the twelve-byte TextHeaderAtom.
        let record = &body.records()[12..];
        assert_eq!(
            u16::from_le_bytes([record[2], record[3]]),
            if max == 65_534 { 4008 } else { 4000 }
        );
        assert_eq!(u32::from_le_bytes(record[4..8].try_into().unwrap()), 65_534);
        assert!(file.to_bytes().unwrap() == TITLES);
    }
}

#[test]
fn new_notes_count_utf16_units_even_for_ascii() {
    let source = Package::from_bytes(NOTES).unwrap();
    let file = litchi_ops::open_bytes(NOTES.to_vec()).unwrap();
    let position = Position::new(1);
    let path = "/slide[2]";
    for prefix in ["", "漢", "😀"] {
        let exact = text(prefix, 32_767);
        let too_long = text(prefix, 32_768);
        let mut edit = source.edit().unwrap();
        assert!(edit.add_notes_page(position, &too_long).is_err());
        assert_eq!(edit.operation_count(), 0);
        edit.add_notes_page(position, &exact).unwrap();
        let native = edit.commit().unwrap().into_package().to_bytes().unwrap();
        let notes = |s: &str| NewNode::wire("notes").prop(Key::wire("text"), s.to_owned());
        assert_eq!(
            file.add(path, notes(&too_long)).unwrap_err().code(),
            Code::LimitExceeded
        );
        let added = file.add(path, notes(&exact)).unwrap();
        let bytes = added.file.to_bytes().unwrap();
        assert!(bytes == native);
        let after = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert!(
            after
                .get("/slide[2]/notes")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap()
                == exact
        );
        let request = format!("text={too_long}");
        let error = after
            .set("/slide[2]/notes", wire_entries(&[request.as_str()][..]))
            .unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
        assert!(after.to_bytes().unwrap() == bytes);
        assert!(file.to_bytes().unwrap() == NOTES);
    }
}

#[test]
fn existing_notes_can_keep_a_byte_atom_or_upgrade_to_unicode() {
    const SOURCE: &[u8] =
        include_bytes!("../../../test-data/poi/test-data/slideshow/basic_test_ppt_file.ppt");
    let original = Package::from_bytes(SOURCE).unwrap();
    let first = Position::new(0);
    for (prefix, max) in [("", 65_534), ("😀", 32_767)] {
        let mut edit = original.edit().unwrap();
        let valid = text(prefix, max);
        assert!(edit.set_notes_text(first, text(prefix, max + 1)).is_err());
        assert_eq!(edit.operation_count(), 0);
        edit.set_notes_text(first, &valid).unwrap();
        let after = edit.commit().unwrap().into_package();
        let reader = after.presentation().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        assert!(slide.speaker_notes().unwrap().unwrap().text().unwrap() == valid);
        assert!(original.to_bytes().unwrap() == SOURCE);
    }
}

#[test]
fn title_splices_count_the_full_atom_and_its_encoding() {
    let bytes = include_bytes!("../../../test-data/ole/ppt/text_shapes.ppt");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let shape = "/slide[1]/shape[1]";
    let para = "/slide[1]/shape[1]/paragraph[1]";
    let title = file
        .get(shape)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .encode_utf16()
        .count();
    for (path, kind, separator) in [(shape, "paragraph", 1), (para, "run", 0)] {
        let add = |n| {
            file.add(
                path,
                NewNode::wire(kind).prop(Key::wire("text"), text("字", n)),
            )
        };
        assert_eq!(add(33_000).unwrap_err().code(), Code::LimitExceeded);
        let limit = 32_767 - title - separator;
        assert_eq!(add(limit + 1).unwrap_err().code(), Code::LimitExceeded);
        add(limit).unwrap();
        assert!(file.to_bytes().unwrap() == bytes);
    }
}
