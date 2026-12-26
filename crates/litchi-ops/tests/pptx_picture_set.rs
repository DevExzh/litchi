//! Unified PPTX picture `set`: frame geometry, alternative
//! text and image replacement, alone and with a click action, on both
//! owners and after a byte round trip.
#![cfg(feature = "pptx")]

use std::io::{Cursor, Read as _};

use litchi_ops::{Code, File, NewNode, OpenOptions, PropValue, SourceMode, props};

const PICTURE: &str = "/slide[1]/picture[1]";

fn fixture() -> Vec<u8> {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    builder.presentation().unwrap().add_slide().unwrap();
    builder.build().unwrap().to_bytes().unwrap()
}

fn open(bytes: &[u8], eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}

fn reopen(file: &File, eager: bool) -> File {
    open(&file.to_bytes().unwrap(), eager)
}

fn png(tag: &[u8]) -> String {
    let mut bytes = b"\x89PNG\r\n\x1a\n".to_vec();
    bytes.extend_from_slice(tag);
    use base64::Engine as _;
    format!(
        "data:image/png;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(bytes)
    )
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn media(file: &File) -> Vec<Vec<u8>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut out = Vec::new();
    for index in 0..archive.len() {
        let mut member = archive.by_index(index).unwrap();
        if member.name().unwrap().starts_with("ppt/media/") {
            let mut bytes = Vec::new();
            member.read_to_end(&mut bytes).unwrap();
            out.push(bytes);
        }
    }
    out
}

fn with_picture(eager: bool) -> File {
    open(&fixture(), eager)
        .add(
            "/slide[1]",
            NewNode::wire("picture")
                .prop(litchi_ops::Key::wire("src"), png(b"first"))
                .prop(litchi_ops::Key::wire("alt"), "first image"),
        )
        .unwrap()
        .file
}

#[test]
fn picture_frames_are_set() {
    for eager in [false, true] {
        let file = with_picture(eager);
        assert_eq!(prop(&file, PICTURE, "alt").as_deref(), Some("first image"));
        let moved = file
            .set(PICTURE, props! { litchi_ops::Key::wire("x") => "1in", litchi_ops::Key::wire("width") => "3in" })
            .unwrap();
        let moved = reopen(&moved, eager);
        assert_eq!(prop(&moved, PICTURE, "x").as_deref(), Some("2.54cm"));
        assert_eq!(prop(&moved, PICTURE, "width").as_deref(), Some("7.62cm"));
        assert_eq!(prop(&moved, PICTURE, "y"), prop(&file, PICTURE, "y"));
        assert_eq!(
            file.set(PICTURE, props! { litchi_ops::Key::wire("width") => "0in" })
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
        // A picture is named at creation only.
        assert_eq!(
            file.set(PICTURE, props! { litchi_ops::Key::wire("name") => "Logo" })
                .unwrap_err()
                .code(),
            Code::UnsupportedProperty
        );
    }
}

#[test]
fn alternative_text_is_set_and_cleared() {
    for eager in [false, true] {
        let file = with_picture(eager);
        let set = file
            .set(
                PICTURE,
                props! { litchi_ops::Key::wire("altText") => "a <logo> & mark" },
            )
            .unwrap();
        let set = reopen(&set, eager);
        assert_eq!(
            prop(&set, PICTURE, "alt").as_deref(),
            Some("a <logo> & mark")
        );
        let cleared = set
            .set(
                PICTURE,
                props! { litchi_ops::Key::wire("alt") => PropValue::Null },
            )
            .unwrap();
        assert_eq!(prop(&cleared, PICTURE, "alt"), None);
        // An equal value is an exact no-op.
        let same = set
            .set(
                PICTURE,
                props! { litchi_ops::Key::wire("alt") => "a <logo> & mark" },
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), set.to_bytes().unwrap());
    }
}

#[test]
fn the_image_is_replaced_and_the_old_one_dropped() {
    for eager in [false, true] {
        let file = with_picture(eager);
        let replaced = file
            .set(
                PICTURE,
                props! { litchi_ops::Key::wire("src") => png(b"second"), litchi_ops::Key::wire("link") => "https://example.com" },
            )
            .unwrap();
        let replaced = reopen(&replaced, eager);
        let media = media(&replaced);
        assert_eq!(media.len(), 1);
        assert!(media[0].ends_with(b"second"));
        assert_eq!(
            prop(&replaced, PICTURE, "link").as_deref(),
            Some("https://example.com")
        );
        assert_eq!(
            file.set(
                PICTURE,
                props! { litchi_ops::Key::wire("src") => "data:text/plain;base64,aGk=" }
            )
            .unwrap_err()
            .code(),
            Code::UnsupportedCapability
        );
        let cropped = file
            .set(PICTURE, props! { litchi_ops::Key::wire("crop") => "10" })
            .unwrap();
        assert_eq!(
            prop(&cropped, PICTURE, "crop").as_deref(),
            Some("10,10,10,10")
        );
    }
}

#[test]
fn picture_transform_crop_and_image_adjustments_share_one_edit() {
    use litchi_ops::props::wire_entries;
    for eager in [false, true] {
        let before = with_picture(eager);
        let changed = before
            .set(
                PICTURE,
                wire_entries(
                    &[
                        "crop=5,10,15,20",
                        "rotation=-45",
                        "flipH=true",
                        "flipV=false",
                        "brightness=15.5",
                        "contrast=-10",
                        "opacity=0.75",
                        "compressionState=print",
                    ][..],
                ),
            )
            .unwrap();
        for (key, wanted) in [
            ("crop", "5,10,15,20"),
            ("cropLeft", "5"),
            ("cropTop", "10"),
            ("cropRight", "15"),
            ("cropBottom", "20"),
            ("rotation", "-45"),
            ("flipH", "true"),
            ("brightness", "15.5"),
            ("contrast", "-10"),
            ("opacity", "0.75"),
            ("compressionState", "print"),
        ] {
            assert_eq!(
                prop(&reopen(&changed, eager), PICTURE, key).as_deref(),
                Some(wanted),
                "{key}"
            );
        }
        assert_eq!(prop(&reopen(&changed, eager), PICTURE, "flipV"), None);
        assert_eq!(media(&before), media(&changed));
        for bad in [
            &["crop=2", "cropLeft=3"][..],
            &["cropLeft=95"],
            &["brightness=110"],
            &["opacity=-0.1"],
            &["opacity=75"],
            &["rotation=1e20"],
        ] {
            assert_eq!(
                changed
                    .set(PICTURE, wire_entries(bad))
                    .err()
                    .unwrap()
                    .code(),
                Code::InvalidValue
            );
        }
    }
}

#[test]
fn dump_shares_picture_data_across_slides_and_restores_each_frame() {
    use litchi_ops::{BatchMode, Key};
    let second = "/slide[2]/picture[1]";
    for eager in [false, true] {
        let source = with_picture(eager)
            .add(
                "/",
                NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
            )
            .unwrap()
            .file
            .add(
                "/slide[2]",
                NewNode::wire("picture")
                    .prop(Key::wire("src"), png(b"first"))
                    .prop(Key::wire("alt"), "second image")
                    .prop(Key::wire("x"), "2in")
                    .prop(Key::wire("crop"), "5,10,15,20")
                    .prop(Key::wire("opacity"), "0.8")
                    .prop(Key::wire("brightness"), "25")
                    .prop(Key::wire("link"), "https://example.org")
                    .prop(Key::wire("tooltip"), "click"),
            )
            .unwrap()
            .file;
        let source = source
            .set(
                PICTURE,
                props! {Key::wire("link")=>"slide[2]",Key::wire("tooltip")=>"go"},
            )
            .unwrap();
        let source = reopen(&source, eager);
        let dump = source.dump().unwrap();
        let json = serde_json::to_string(&dump).unwrap();
        assert_eq!(json.matches("base64,").count(), 1);
        let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
        let output = blank.batch(dump.into_items(), BatchMode::Atomic).unwrap();
        let original = output.patch().inverse().apply(output.file()).unwrap();
        assert_eq!(original.to_bytes().unwrap(), blank.to_bytes().unwrap());
        let restored = reopen(output.file(), eager);
        assert_eq!(media(&restored), vec![media(&source)[0].clone()]);
        for (path, keys) in [
            (PICTURE, "alt name link tooltip"),
            (
                second,
                "alt x y width height crop opacity brightness link tooltip",
            ),
        ] {
            for key in keys.split_whitespace() {
                assert_eq!(
                    prop(&restored, path, key),
                    Some(prop(&source, path, key).unwrap()),
                    "{path} {key}"
                );
            }
        }
    }
}

#[test]
fn missing_shared_picture_names_the_supplied_key() {
    for props in [
        [("SrC", "cid:/slide[1]/picture[99]"), ("alt", "fresh")],
        [("alt", "fresh"), ("SrC", "cid:/slide[1]/picture[99]")],
    ] {
        let node = NewNode::wire("picture")
            .with_props(litchi_ops::Props::from_wire(props))
            .unwrap();
        let error = open(&fixture(), false).add("/slide[1]", node).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("SrC"));
    }
}
