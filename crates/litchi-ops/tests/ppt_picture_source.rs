//! Replacing a delayed BLIP keeps its other users and updates the live store.
#![cfg(feature = "ppt")]

use base64::Engine as _;
use litchi_ops::{File, props::wire_entries};

const PNG: &[u8] = include_bytes!("../../../test-data/equations/x-squared.png");
const FRAME: &str = "/slide[1]/picture[1]";

fn source() -> String {
    format!(
        "src=data:image/png;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(PNG)
    )
}

fn image(file: &File, path: &str) -> Vec<u8> {
    let node = file.get(path).unwrap();
    let id = node
        .as_ppt()
        .unwrap()
        .shape()
        .unwrap()
        .as_picture()
        .unwrap()
        .blip_id()
        .unwrap();
    let bytes = file.to_bytes().unwrap();
    let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
    package
        .presentation()
        .unwrap()
        .image(id)
        .unwrap()
        .unwrap()
        .data()
        .unwrap()
        .to_vec()
}

fn shared() -> File {
    litchi_ops::open_bytes(
        include_bytes!("../../../test-data/poi/test-data/slideshow/42520.ppt").to_vec(),
    )
    .unwrap()
}

#[test]
fn replacement_only_changes_the_selected_frame_and_undo_restores_the_stream() {
    let original = shared();
    let other = "/slide[2]/picture[1]";
    let prior = image(&original, other);
    assert_eq!(prior, image(&original, FRAME));
    let src = source();
    for props in [[&*src, "name=Logo"], ["name=Logo", &*src]] {
        let commit = original
            .edit(|edit| edit.set(FRAME, wire_entries(&props[..])))
            .unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let edited = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(image(&edited, FRAME), PNG);
        assert_eq!(image(&edited, other), prior);
        assert_eq!(
            edited.get(FRAME).unwrap().as_ppt().unwrap().shape_name(),
            Some("Logo")
        );
        assert!(
            edited
                .set(FRAME, wire_entries(&props[..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        assert!(
            commit
                .patch()
                .inverse()
                .apply(&edited)
                .unwrap()
                .to_bytes()
                .unwrap()
                == original.to_bytes().unwrap()
        );
    }
}

#[test]
fn an_unused_slot_is_empty_and_an_equal_name_is_preserved() {
    let original = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/ole/ppt/ppt_with_png.ppt").to_vec(),
    )
    .unwrap();
    let name = "name=Badge";
    let original = original.set(FRAME, wire_entries(&[name][..])).unwrap();
    let path = format!(
        "path={}/../../test-data/equations/x-squared.png",
        env!("CARGO_MANIFEST_DIR")
    );
    let file = original
        .set(FRAME, wire_entries(&[&*path, name][..]))
        .unwrap();
    assert_eq!(image(&file, FRAME), PNG);
    let bytes = file.to_bytes().unwrap();
    let pkg = litchi_ppt::Package::from_bytes(&bytes).unwrap();
    let reader = pkg.presentation().unwrap();
    assert_eq!(reader.images().unwrap().len(), 1);
    assert!(
        file.set(FRAME, wire_entries(&[name, &*path][..]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
}

#[test]
fn a_bad_picture_assignment_cannot_publish_a_rename() {
    let file = shared();
    let bytes = file.to_bytes().unwrap();
    let src = source();
    for bad in ["opacity=50", "src=data:,missing", "path=bad", "src="] {
        for props in [[&*src, "name=Logo", bad], [bad, "name=Logo", &*src]] {
            assert!(file.set(FRAME, wire_entries(&props[..])).is_err());
        }
    }
    assert!(
        file.set(
            FRAME,
            wire_entries(&["name=Logo", "src=data:image/png;base64,YWJj"][..])
        )
        .is_err()
    );
    assert!(file.to_bytes().unwrap() == bytes);
}

#[test]
fn a_batch_can_share_a_new_picture_and_leave_an_equal_target_alone() {
    let original = shared();
    let second = "/slide[2]/picture[1]";
    let third = "/slide[3]/picture[1]";
    let src = source();
    let old = image(&original, third);
    let equal = format!(
        "src=data:image/jpeg;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(&old)
    );
    let commit = original
        .edit(|edit| {
            edit.set(FRAME, wire_entries(&[src.as_str()][..]))?;
            edit.set(second, wire_entries(&[src.as_str()][..]))?;
            edit.set(third, wire_entries(&[equal.as_str()][..]))
        })
        .unwrap();
    let edited = commit.file();
    assert_eq!(image(edited, FRAME), PNG);
    assert_eq!(image(edited, second), PNG);
    assert_eq!(image(edited, third), old);
    let slots = |file: &File| {
        let pkg = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        pkg.presentation()
            .unwrap()
            .image_store()
            .unwrap()
            .unwrap()
            .len()
    };
    assert_eq!(slots(edited), slots(&original) + 1);
}

#[test]
fn bitmap_file_header_is_outside_the_stored_dib() {
    let mut bmp = vec![0u8; 58];
    bmp[..2].copy_from_slice(b"BM");
    bmp[2] = 58;
    bmp[10] = 54;
    bmp[14] = 40;
    bmp[18] = 1;
    bmp[22] = 1;
    bmp[26] = 1;
    bmp[28] = 24;
    bmp[54] = 255;
    let src = format!(
        "src=data:image/bmp;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(&bmp)
    );
    let fields = [src.as_str()];
    let edited = shared().set(FRAME, wire_entries(&fields[..])).unwrap();
    assert_eq!(image(&edited, FRAME), bmp[14..]);
    let same = edited
        .edit(|edit| edit.set(FRAME, wire_entries(&fields[..])))
        .unwrap();
    assert!(same.patch().is_noop());
}

#[path = "ppt_picture_source/validation.rs"]
mod validation;
