//! Native PowerPoint bitmap fills and explicit OfficeArt gradient stops.
#![cfg(feature = "ppt")]
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_ops::{File, Key, NewNode, props::wire_entries};

const RECT: &str = "/slide[1]/shape[3]";
const OTHER: &str = "/slide[1]/shape[4]";
const PATTERN: &str = "pattern=diagCross:#1144CC:#BBBBBB";
const STOPS: &str = "gradient=FF0000@0,00FF00@25,0000FF@100,angle=45deg";

fn source() -> File {
    litchi_ops::open_bytes(include_bytes!("../../../test-data/ole/ppt/text_shapes.ppt").to_vec())
        .unwrap()
}

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|v| v.key() == key)
        .map(|v| v.value().to_string())
}

fn image() -> String {
    format!(
        "data:image/png;base64,{}",
        STANDARD.encode(include_bytes!("../../../test-data/equations/x-squared.png"))
    )
}

#[test]
fn compound_fills_round_trip_in_either_order_and_undo_exactly() {
    let before = source();
    let pic = image();
    for fill in [
        PATTERN,
        STOPS,
        "gradient=linear;010203;ABCDEF;456789;ABC123;180",
        &format!("image={pic}"),
        &format!("image=tile:{pic}"),
    ] {
        let (k, v) = fill.split_once('=').unwrap();
        for props in [[fill, "opacity=100%"], ["opacity=100%", fill]] {
            let commit = before
                .edit(|e| e.set(RECT, wire_entries(&props[..])))
                .unwrap();
            let bytes = commit.file().to_bytes().unwrap();
            let after = litchi_ops::open_bytes(bytes.clone()).unwrap();
            if k == "image" {
                assert_eq!(value(&after, RECT, "fill").as_deref(), Some("image"));
                assert!(value(&after, RECT, "image").is_none());
                assert!(
                    after
                        .set(RECT, wire_entries(&["fill=image"][..]))
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == bytes
                );
            } else {
                assert_eq!(value(&after, RECT, k).as_deref(), Some(v));
            }
            assert_eq!(value(&after, OTHER, k), None);
            assert!(
                after
                    .set(RECT, wire_entries(&props[..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(&after)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == before.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn conflicting_paints_and_unordered_stops_are_atomic() {
    let before = source();
    let img = format!("image={}", image());
    for first in [PATTERN, STOPS, &img] {
        for second in [PATTERN, STOPS, &img, "fill=#BBE0E3"] {
            assert!(
                before
                    .set(RECT, wire_entries(&[first, second][..]))
                    .is_err()
            );
        }
    }
    for invalid in [
        "pattern=unknown",
        "gradient=FFFFFF@0,112233@75,123456@25,000000@100",
        "gradient=FFFFFF@0,112233,000000@100",
        "image=data:,oops",
    ] {
        assert!(
            before
                .set(RECT, wire_entries(&["name=lost", invalid][..]))
                .is_err()
        );
    }
}

#[test]
fn a_batch_compares_each_shape_and_can_replace_explicit_stops() {
    let f = source().set(RECT, wire_entries(&[STOPS][..])).unwrap();
    let batch = f
        .edit(|e| {
            for path in [RECT, OTHER] {
                e.set(path, wire_entries(&[STOPS][..]))?;
            }
            Ok(())
        })
        .unwrap();
    for path in [RECT, OTHER] {
        assert_eq!(
            value(batch.file(), path, "gradient").as_deref(),
            STOPS.strip_prefix("gradient=")
        );
    }
    let updated = batch
        .file()
        .edit(|e| {
            e.set(RECT, wire_entries(&["gradient=112233-445566"][..]))?;
            e.set(OTHER, wire_entries(&[PATTERN][..]))
        })
        .unwrap();
    assert_eq!(
        value(updated.file(), RECT, "gradient").as_deref(),
        Some("linear;112233;445566;0")
    );
    assert_eq!(
        value(updated.file(), OTHER, "pattern").as_deref(),
        PATTERN.strip_prefix("pattern=")
    );
    assert_eq!(value(updated.file(), OTHER, "gradient"), None);
}

#[test]
fn added_picture_fill_accepts_a_file_and_an_equal_data_uri() {
    let src = format!(
        "{}/../../test-data/equations/x-squared.png",
        env!("CARGO_MANIFEST_DIR")
    );
    let img = format!("image={}", image());
    let commit = source()
        .edit(|e| {
            e.add(
                "/slide[1]",
                NewNode::wire("shape")
                    .prop(Key::wire("width"), "1in")
                    .prop(Key::wire("height"), "1in")
                    .prop(Key::wire("image"), src.as_str()),
            )?;
            e.set("/slide[1]/shape[6]", wire_entries(&[img.as_str()][..]))
        })
        .unwrap();
    assert_eq!(
        value(commit.file(), "/slide[1]/shape[6]", "fill").as_deref(),
        Some("image")
    );
}

// Promote the textbox's two solid paint descriptors to a reference to
// the same BLIP as the slide's picture. The record length stays unchanged.
#[test]
fn replacing_a_store_fill_keeps_the_other_consumer() {
    let mut bytes = include_bytes!("../../../test-data/ole/ppt/ppt_with_png.ppt").to_vec();
    let fields = [
        0x81, 1, 4, 0, 0, 8, 0x83, 1, 0, 0, 0, 8, 0xbf, 1, 0, 0, 16, 0,
    ];
    let at = bytes
        .windows(fields.len())
        .rposition(|f| f == fields)
        .unwrap();
    bytes[at..at + 18].copy_from_slice(&[
        0x80, 1, 3, 0, 0, 0, 0x86, 0x41, 2, 0, 0, 0, 0xbf, 1, 16, 0, 16, 0,
    ]);
    let slot = [0xff, 0, 0x69, 5, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0];
    let entry = bytes.windows(slot.len()).rposition(|v| v == slot).unwrap();
    bytes[entry + 6] = 2;
    let path = "/slide[1]/shape[1]";
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert_eq!(value(&file, path, "fill").as_deref(), Some("image"));
    let pkg = litchi_ppt::Package::from_bytes(&bytes).unwrap();
    let reader = pkg.presentation().unwrap();
    let uri = format!(
        "data:image/png;base64,{}",
        STANDARD.encode(reader.image_at(2).unwrap().unwrap().data().unwrap())
    );
    assert!(uri.starts_with("data:image/png;base64,"));
    assert!(
        file.set(path, wire_entries(&[format!("image={uri}")][..]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
    let image = format!("image={uri}");
    for props in [
        [image.as_str(), "opacity=50%"],
        ["opacity=50%", image.as_str()],
    ] {
        let batch = file
            .edit(|e| e.set(path, wire_entries(&props[..])))
            .unwrap();
        assert_eq!(value(batch.file(), path, "opacity").as_deref(), Some("50%"));
        let bytes = batch.file().to_bytes().unwrap();
        let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
        let reader = package.presentation().unwrap();
        let store = reader.image_store().unwrap().unwrap();
        assert_eq!(&store.record().data()[76..80], &2_u32.to_le_bytes());
    }
    let updated = file
        .set(path, wire_entries(&[PATTERN][..]))
        .unwrap()
        .to_bytes()
        .unwrap();
    let batch = file
        .edit(|e| e.set(path, wire_entries(&[PATTERN][..])))
        .unwrap();
    assert!(batch.file().to_bytes().unwrap() == updated);
    let package = litchi_ppt::Package::from_bytes(&updated).unwrap();
    let reader = package.presentation().unwrap();
    let store = reader.image_store().unwrap().unwrap();
    // The second FBSE follows one unused slot. cRef is at payload offset 24.
    assert_eq!(
        &store.record().data()[44 + 8 + 24..44 + 8 + 28],
        &1_u32.to_le_bytes()
    );
    assert_eq!(
        uri,
        format!(
            "data:image/png;base64,{}",
            STANDARD.encode(reader.image_at(2).unwrap().unwrap().data().unwrap())
        )
    );
}

// Some importers only read the two scalar colors. Repair a disagreement
// with the explicit shade array even when the requested stops are equal.
#[test]
fn equal_stops_repair_a_stale_fallback_once() {
    let file = source().set(RECT, wire_entries(&[STOPS][..])).unwrap();
    let mut bytes = file.to_bytes().unwrap();
    let blue = [0x81, 1, 0, 0, 255, 0];
    let at = bytes.windows(blue.len()).rposition(|f| f == blue).unwrap();
    bytes[at + 4] = 0;
    let stale = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert_eq!(
        value(&stale, RECT, "gradient").as_deref(),
        STOPS.strip_prefix("gradient=")
    );
    let fixed = stale.set(RECT, wire_entries(&[STOPS][..])).unwrap();
    let rewritten = fixed.to_bytes().unwrap();
    assert!(rewritten != bytes);
    assert!(
        fixed
            .set(RECT, wire_entries(&[STOPS][..]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == rewritten
    );
    let batch = stale
        .edit(|e| e.set(RECT, wire_entries(&[STOPS][..])))
        .unwrap();
    assert!(batch.file().to_bytes().unwrap() == rewritten);
}

#[test]
fn three_colors_default_to_even_spacing_and_a_horizontal_shade() {
    let shade = source()
        .set(RECT, wire_entries(&["gradient=FF0000-00FF00-0000FF"][..]))
        .unwrap();
    assert_eq!(
        value(&shade, RECT, "gradient").as_deref(),
        Some("linear;FF0000;00FF00;0000FF;0")
    );
}

#[test]
fn bitmap_paint_can_be_cleared_or_replaced_without_touching_other_fills() {
    for paint in [PATTERN, &format!("image={}", image())] {
        let key = paint.split_once('=').unwrap().0;
        let clear = format!("{key}=none");
        for props in [[paint, "opacity=25%"], ["opacity=25%", paint]] {
            let original = source().set(RECT, wire_entries(&props[..])).unwrap();
            assert_eq!(value(&original, RECT, "opacity").as_deref(), Some("25%"));
            let solid = original
                .set(RECT, wire_entries(&["fill=112233"][..]))
                .unwrap();
            assert_eq!(value(&solid, RECT, "fill").as_deref(), Some("#112233"));
            assert!(
                solid
                    .set(RECT, wire_entries(&[clear.as_str()][..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == solid.to_bytes().unwrap()
            );
            let cleared = original
                .set(RECT, wire_entries(&[clear.as_str()][..]))
                .unwrap();
            assert_eq!(value(&cleared, RECT, "fill").as_deref(), Some("none"));
            assert_eq!(value(&cleared, RECT, key), None);
        }
    }
}

#[path = "ppt_fills/bitmap.rs"]
mod bitmap;
#[path = "ppt_fills/patterns.rs"]
mod patterns;
#[path = "ppt_fills/store.rs"]
mod store;
