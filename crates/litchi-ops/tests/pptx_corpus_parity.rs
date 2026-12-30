//! PPTX writes the OfficeCLI example corpus needed: text-box
//! formatting, fill and preset geometry on `add`, shape fill and geometry on
//! `set`, OfficeCLI's shape aliases (`w`, `h`, `fontSize`, `preset`), and
//! slide transitions on `set`. Each runs through both native owner
//! routes, reads back before and after a byte round trip, keeps an exact
//! repeat as a no-op, and is refused on signed and encrypted sources.
#![cfg(feature = "pptx")]

use litchi_ops::{Code, File, NewNode, OpenOptions, PropValue, SourceMode, props};

const SHAPE: &str = "/slide[1]/shape[1]";

fn fixture() -> Vec<u8> {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    builder
        .presentation()
        .unwrap()
        .add_slide()
        .unwrap()
        .add_text_box("alpha", 0, 0, 1_828_800, 914_400);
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

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

/// The first slide's XML, read from the saved package.
fn slide_xml(file: &File) -> String {
    let bytes = file.to_bytes().unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut entry = archive.by_name("ppt/slides/slide1.xml").unwrap();
    let mut xml = String::new();
    std::io::Read::read_to_string(&mut entry, &mut xml).unwrap();
    xml
}

#[test]
fn text_box_add_takes_formatting_fill_geometry_and_officecli_aliases() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let node = NewNode::wire("shape")
            .with_props(props! {
                litchi_ops::Key::wire("text") => "Hello",
                litchi_ops::Key::wire("x") => "1cm", litchi_ops::Key::wire("y") => "1cm", litchi_ops::Key::wire("w") => "10cm", litchi_ops::Key::wire("h") => "2cm",
                litchi_ops::Key::wire("fontSize") => 24, litchi_ops::Key::wire("bold") => true, litchi_ops::Key::wire("color") => "FF0000",
                litchi_ops::Key::wire("font") => "Georgia", litchi_ops::Key::wire("align") => "center",
                litchi_ops::Key::wire("fill") => "1E3A5F", litchi_ops::Key::wire("preset") => "ellipse",
            })
            .unwrap();
        let added = file.add("/slide[1]", node).unwrap();
        let path = added.path.to_string();
        assert_eq!(path, "/slide[1]/shape[2]");
        for reread in [
            added.file.clone(),
            open(&added.file.to_bytes().unwrap(), eager),
        ] {
            assert_eq!(prop(&reread, &path, "size").as_deref(), Some("24pt"));
            assert_eq!(prop(&reread, &path, "bold").as_deref(), Some("true"));
            assert_eq!(prop(&reread, &path, "color").as_deref(), Some("#FF0000"));
            assert_eq!(prop(&reread, &path, "width").as_deref(), Some("10cm"));
            let xml = slide_xml(&reread);
            assert!(xml.contains("<a:prstGeom prst=\"ellipse\"><a:avLst/></a:prstGeom>"));
            assert!(
                xml.contains("<a:solidFill><a:srgbClr val=\"1E3A5F\"/></a:solidFill></p:spPr>")
            );
        }
        // The input is unchanged; a refused value adds nothing.
        assert_eq!(file.to_bytes().unwrap(), bytes);
        let bad = NewNode::wire("shape")
            .with_props(props! { litchi_ops::Key::wire("w") => "1cm", litchi_ops::Key::wire("h") => "1cm", litchi_ops::Key::wire("geometry") => "blob" })
            .unwrap();
        let error = file.add("/slide[1]", bad).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("geometry"));
    }
}

#[test]
fn shape_fill_and_geometry_set_read_back_and_repeat_as_no_ops() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let filled = file
            .set(
                SHAPE,
                props! { litchi_ops::Key::wire("fill") => "none", litchi_ops::Key::wire("geometry") => "roundRect" },
            )
            .unwrap();
        let xml = slide_xml(&filled);
        assert!(xml.contains("<a:prstGeom prst=\"roundRect\"><a:avLst/></a:prstGeom>"));
        assert!(xml.contains("<a:noFill/></p:spPr>"));
        let reopened = open(&filled.to_bytes().unwrap(), eager);
        assert_eq!(slide_xml(&reopened), xml);
        // The same assignments again change nothing.
        let commit = filled
            .edit(|edit| edit.set(SHAPE, props! { litchi_ops::Key::wire("fill") => "none", litchi_ops::Key::wire("shape") => "roundRect" }))
            .unwrap();
        assert!(!commit.diagnostics().changed());
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            filled.to_bytes().unwrap()
        );
        // Null removes the local fill choice; geometry cannot be cleared.
        let cleared = filled
            .set(
                SHAPE,
                props! { litchi_ops::Key::wire("fill") => PropValue::Null },
            )
            .unwrap();
        assert!(!slide_xml(&cleared).contains("<a:noFill/></p:spPr>"));
        assert_eq!(
            filled
                .set(
                    SHAPE,
                    props! { litchi_ops::Key::wire("geometry") => PropValue::Null }
                )
                .unwrap_err()
                .code(),
            Code::UnsupportedProperty
        );
        // A scheme colour is not writable natively; the input is unchanged.
        assert_eq!(
            file.set(SHAPE, props! { litchi_ops::Key::wire("fill") => "accent1" })
                .unwrap_err()
                .code(),
            Code::UnsupportedProperty
        );
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn slide_transitions_set_and_clear() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let pushed = file
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("transition") => "push-right-slow" },
            )
            .unwrap();
        let xml = slide_xml(&pushed);
        assert!(xml.contains("<p:transition spd=\"slow\"><p:push dir=\"r\"/></p:transition>"));
        let reopened = open(&pushed.to_bytes().unwrap(), eager);
        assert_eq!(slide_xml(&reopened), xml);
        let again = pushed
            .edit(|edit| {
                edit.set(
                    "/slide[1]",
                    props! { litchi_ops::Key::wire("transition") => "push-right-slow" },
                )
            })
            .unwrap();
        assert!(!again.diagnostics().changed());

        let morphed = pushed
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("transition") => "morph-byword" },
            )
            .unwrap();
        let xml = slide_xml(&morphed);
        assert!(xml.contains("option=\"byWord\""));
        assert!(!xml.contains("<p:push"));

        for clear in [PropValue::from("none"), PropValue::Null] {
            let clear: PropValue<'static> = clear;
            let cleared = morphed
                .set(
                    "/slide[1]",
                    props! { litchi_ops::Key::wire("transition") => clear.clone() },
                )
                .unwrap();
            // The leaf clears the active branch of a markup-compatibility
            // owner and keeps its fallback for older readers.
            let xml = slide_xml(&cleared);
            assert!(!xml.contains("morph"), "{xml}");
            assert!(
                xml.contains("<mc:Choice Requires=\"p159\"></mc:Choice>"),
                "{xml}"
            );
            // A plain transition clears completely.
            let plain = pushed
                .set(
                    "/slide[1]",
                    props! { litchi_ops::Key::wire("transition") => clear.clone() },
                )
                .unwrap();
            assert!(!slide_xml(&plain).contains("<p:transition"));
        }
        let error = file
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("transition") => "sparkle" },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("transition"));
        assert_eq!(file.to_bytes().unwrap(), bytes);

        // A new slide has nothing to clear, so its timing still applies.
        let node = NewNode::wire("slide")
            .prop(litchi_ops::Key::wire("transition"), "none")
            .prop(litchi_ops::Key::wire("advanceTime"), 1250);
        let result = file.add("/", node).unwrap().file;
        assert_eq!(
            prop(&result, "/slide[2]", "advanceTime").as_deref(),
            Some("1250")
        );
        for effect in ["fade", "morph"] {
            let node = NewNode::wire("slide")
                .prop(litchi_ops::Key::wire("advanceTime"), 1250)
                .prop(litchi_ops::Key::wire("transition"), effect)
                .prop(litchi_ops::Key::wire("advanceClick"), false);
            let result = file.add("/", node).unwrap().file;
            let reopened = open(&result.to_bytes().unwrap(), eager);
            assert_eq!(
                prop(&reopened, "/slide[2]", "advanceTime").as_deref(),
                Some("1250")
            );
            assert_eq!(
                prop(&reopened, "/slide[2]", "advanceClick").as_deref(),
                Some("false")
            );
            assert!(
                prop(&reopened, "/slide[2]", "transition")
                    .unwrap()
                    .starts_with(effect)
            );
        }
    }
}

#[test]
fn signed_sources_refuse_the_new_writes() {
    let bytes =
        std::fs::read("../../test-data/poi/test-data/xmldsign/hello-world-signed.pptx").unwrap();
    let signed = open(&bytes, false);
    assert!(signed.is_signed());
    for (path, props) in [
        (SHAPE, props! { litchi_ops::Key::wire("fill") => "FF0000" }),
        (
            SHAPE,
            props! { litchi_ops::Key::wire("geometry") => "ellipse" },
        ),
        (
            "/slide[1]",
            props! { litchi_ops::Key::wire("transition") => "fade" },
        ),
    ] {
        assert_eq!(
            signed.set(path, props).unwrap_err().code(),
            Code::DocumentProtected
        );
    }
    let node = NewNode::wire("shape")
        .with_props(props! { litchi_ops::Key::wire("w") => "1cm", litchi_ops::Key::wire("h") => "1cm", litchi_ops::Key::wire("size") => 12 })
        .unwrap();
    assert_eq!(
        signed.add("/slide[1]", node).unwrap_err().code(),
        Code::DocumentProtected
    );
    assert_eq!(signed.to_bytes().unwrap(), bytes);
}

#[cfg(feature = "encryption")]
#[test]
fn encrypted_sources_preserve_protection_on_shape_and_slide_writes() {
    use litchi_ops::Password;
    use litchi_pptx::encryption::{self, Mode};
    let encrypted = encryption::encrypt(
        fixture(),
        "secret",
        Mode::Standard,
        &encryption::Limits::default(),
    )
    .unwrap();
    let File::Locked(locked) = litchi_ops::open_bytes(encrypted).unwrap() else {
        panic!("encrypted fixture")
    };
    let source = locked.unlock(Password::new("secret".to_owned())).unwrap();
    for (path, props) in [
        (SHAPE, props! { litchi_ops::Key::wire("fill") => "FF0000" }),
        (
            "/slide[1]",
            props! { litchi_ops::Key::wire("transition") => "fade" },
        ),
    ] {
        let edited = source.set(path, props).unwrap();
        assert!(matches!(
            litchi_ops::open_bytes(edited.to_bytes().unwrap()).unwrap(),
            File::Locked(_)
        ));
    }
}

#[test]
fn slide_advance_preserves_the_effect_and_obeys_explicit_times_in_either_order() {
    use litchi_ops::{Key, props::wire_entries};
    let slide = "/slide[1]";
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let start=file.set(slide,props!{Key::wire("transition")=>"push-right-slow",Key::wire("advanceClick")=>false,Key::wire("advanceTime")=>1234}).unwrap();
        let after = start
            .set(slide, props! {Key::wire("advanceTime")=>2500})
            .unwrap();
        assert!(slide_xml(&after).contains(r#"<p:push dir="r"/>"#));
        assert!(slide_xml(&after).contains(r#"spd="slow""#));
        let bytes = after.to_bytes().unwrap();
        let after = open(&bytes, eager);
        assert_eq!(prop(&after, slide, "advanceTime").as_deref(), Some("2500"));
        assert_eq!(
            prop(&after, slide, "advanceClick").as_deref(),
            Some("false")
        );
        assert_eq!(
            after
                .set(
                    slide,
                    props! {Key::wire("advanceTime")=>2500,Key::wire("advanceClick")=>false}
                )
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        for order in [
            ["transition=fade", "advanceClick=false", "advanceTime=2500"],
            ["advanceTime=2500", "advanceClick=false", "transition=fade"],
        ] {
            let changed = after.set(slide, wire_entries(&order[..])).unwrap();
            assert_eq!(prop(&changed, slide, "transition").as_deref(), Some("fade"));
            assert_eq!(
                prop(&changed, slide, "advanceTime").as_deref(),
                Some("2500")
            );
            assert_eq!(
                prop(&changed, slide, "advanceClick").as_deref(),
                Some("false")
            );
        }
        assert!(
            after
                .set(
                    slide,
                    props! {Key::wire("transition")=>"none",Key::wire("advanceClick")=>false}
                )
                .is_err()
        );
        assert!(
            after
                .set(slide, props! {Key::wire("advanceTime")=>-1})
                .is_err()
        );
    }
}

const GREEN_PIXEL: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AAD/AAICAQBBFd1CAAAAAElFTkSuQmCC";

#[test]
fn backgrounds_inherit_and_share_embedded_images() {
    use litchi_ops::Key;
    let bg = Key::wire("background");
    for eager in [false, true] {
        let original = fixture();
        let file = open(&original, eager);
        let mut deck = file.clone();
        for path in ["/slide[1]", "/slidemaster[1]", "/slidelayout[1]"] {
            for (input, expected) in [
                ("AABBCC", "#AABBCC"),
                ("gradient:FF0000-0000FF-45", "linear;FF0000;0000FF;45"),
            ] {
                let commit = deck
                    .edit(|e| e.set(path, props! {bg.clone()=>input}))
                    .unwrap();
                let bytes = commit.file().to_bytes().unwrap();
                let changed = open(&bytes, eager);
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(&changed)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    deck.to_bytes().unwrap()
                );
                assert_eq!(
                    prop(&changed, path, "background").as_deref(),
                    Some(expected)
                );
                assert_eq!(
                    changed
                        .set(path, props! {bg.clone()=>expected})
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    bytes
                );
                deck = changed;
            }
            deck = deck.set(path, props! {bg.clone()=>"none"}).unwrap();
            assert_eq!(prop(&deck, path, "background"), None);

            deck = deck.set(path, props! {bg.clone()=>GREEN_PIXEL}).unwrap();
            assert_eq!(prop(&deck, path, "background").as_deref(), Some("image"));
        }
        let zip = zip::ZipArchive::new(std::io::Cursor::new(deck.to_bytes().unwrap())).unwrap();
        assert_eq!(
            zip.file_names()
                .map(Result::unwrap)
                .filter(|name| name.starts_with("ppt/media/"))
                .count(),
            1
        );
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn slide_background_and_timing_replay_on_add() {
    use litchi_ops::{BatchMode, Key};
    let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    let slide = NewNode::wire("slide")
        .prop(Key::wire("layout"), "Blank")
        .prop(Key::wire("background"), "linear;FF0000;0000FF;45")
        .prop(Key::wire("advanceClick"), false)
        .prop(Key::wire("advanceTime"), 1200);
    let file = blank.add("/", slide).unwrap().file;
    let dump = file.dump().unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    for (k, v) in [
        ("background", "linear;FF0000;0000FF;45"),
        ("advanceTime", "1200"),
        ("advanceClick", "false"),
    ] {
        assert_eq!(prop(replay.file(), "/slide[1]", k).as_deref(), Some(v));
    }
    let image = file
        .set(
            "/slide[1]",
            props! {Key::wire("background")=>GREEN_PIXEL,Key::wire("background.mode")=>"tile"},
        )
        .unwrap();
    let dump = image.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(prop(replay.file(), "/slide[1]", "background"), None);
}

#[test]
fn background_controls_use_the_requested_fill_in_both_key_orders() {
    use litchi_ops::{Key, props::wire_entries};
    let src = format!("background={GREEN_PIXEL}");
    let file = open(&fixture(), false);
    for path in ["/slide[1]", "/slidemaster[1]", "/slidelayout[1]"] {
        let tiled = file
            .set(
                path,
                wire_entries(
                    &[
                        src.as_str(),
                        "background.scale=45",
                        "background.alpha=50",
                        "background.mode=tile",
                    ][..],
                ),
            )
            .unwrap();
        let bytes = tiled.to_bytes().unwrap();
        let tiled = open(&bytes, false);
        for (key, value) in [
            ("background.mode", "tile"),
            ("background.scale", "45"),
            ("background.alpha", "50"),
        ] {
            assert_eq!(prop(&tiled, path, key).as_deref(), Some(value));
            assert_eq!(
                tiled
                    .set(path, props! {Key::wire(key)=>value})
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
        }
        for keys in [
            ["background=FF0000", "background.alpha=50"],
            ["background.alpha=50", "background=FF0000"],
        ] {
            let solid = tiled.set(path, wire_entries(&keys[..])).unwrap();
            assert_eq!(
                prop(&solid, path, "background").as_deref(),
                Some("#FF000080")
            );
            assert_eq!(
                prop(&solid, path, "background.alpha").as_deref(),
                Some("50")
            );
            assert_eq!(prop(&solid, path, "background.mode"), None);
            let again = solid
                .set(path, props! {Key::wire("background")=>"#FF000080"})
                .unwrap();
            assert_eq!(again.to_bytes().unwrap(), solid.to_bytes().unwrap());
        }
        for keys in [
            ["background.scale=45", "background.mode=stretch"],
            ["background.mode=stretch", "background.scale=45"],
            ["background=80FF0000", "background.alpha=50"],
            ["background.alpha=50", "background=#FF000080"],
        ] {
            assert!(tiled.set(path, wire_entries(&keys[..])).is_err());
        }
    }
}

#[test]
fn unsupported_slide_keys_on_shapes_keep_the_supported_edit() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, Props};
    let bytes = std::fs::read("../../test-data/ooxml/pptx/shapes.pptx").unwrap();
    let file = open(&bytes, false);
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (path, first) in [
        (SHAPE, SHAPE),
        ("/slide[1] shape", SHAPE),
        ("/slide[4] table", "/slide[4]/table[1]"),
        ("/slide[1] picture", "/slide[1]/picture[1]"),
        ("/slide[1] connector", "/slide[1]/connector[1]"),
    ] {
        for (key, value) in [("background", "FF0000"), ("advanceTime", "5")] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire([("alt", "hello"), (key, value)]));
            let refused = file.apply_with(&item, &Options::new()).unwrap_err();
            assert_eq!(refused.code(), Code::UnsupportedProperty, "{path} {key}");
            let changed = file.apply_with(&item, &warn).unwrap();
            assert!(
                changed
                    .value()
                    .warnings
                    .iter()
                    .any(|w| w.property_wire() == Some(key))
            );
            if path == "/slide[1] picture" {
                assert_eq!(changed.file().to_bytes().unwrap(), bytes);
                continue;
            }
            assert_eq!(
                prop(changed.file(), first, "alt").as_deref(),
                Some("hello"),
                "{path}"
            );
        }
    }
}

#[test]
fn background_image_lives_until_its_last_reference() {
    use litchi_ops::Key;

    let mut deck = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    for _ in 0..2 {
        deck = deck
            .add(
                "/",
                NewNode::wire("slide")
                    .prop(Key::wire("layout"), "Blank")
                    .prop(Key::wire("background"), GREEN_PIXEL),
            )
            .unwrap()
            .file;
    }
    let count = |file: &File, position: usize| {
        let bytes = file.to_bytes().unwrap();
        let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let part = package
            .get_part(
                &litchi_opc::PackURI::new(format!("/ppt/slides/slide{position}.xml")).unwrap(),
            )
            .unwrap();
        (
            part.rels()
                .iter()
                .filter(|rel| rel.reltype().ends_with("/image"))
                .count(),
            package
                .iter_parts()
                .filter(|p| p.partname().as_str().starts_with("/ppt/media/"))
                .count(),
        )
    };
    assert_eq!(count(&deck, 1), (1, 1));
    let deck = deck
        .set("/slide[1]", props! {Key::wire("background")=>"ABCDEF"})
        .unwrap();
    assert_eq!(count(&deck, 1), (0, 1));
    assert_eq!(count(&deck, 2), (1, 1));
    let removed = deck
        .edit(|e| e.set("/slide[2]", props! {Key::wire("background")=>"none"}))
        .unwrap();
    assert_eq!(count(removed.file(), 2), (0, 0));
    assert_eq!(
        removed
            .patch()
            .inverse()
            .apply(removed.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        deck.to_bytes().unwrap()
    );
}

#[test]
fn a_slide_with_hundreds_of_shapes_takes_every_kind_of_object() {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    let slide = builder.presentation().unwrap().add_slide().unwrap();
    for _ in 0..400 {
        slide.add_text_box("alpha", 0, 0, 1_828_800, 914_400);
    }
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let key = litchi_ops::Key::wire;
    const POSTER: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
    for eager in [false, true] {
        let file = open(&bytes, eager);
        for node in [
            NewNode::wire("table").prop(key("data"), "a,b;c,d"),
            NewNode::wire("connector"),
            NewNode::wire("picture").prop(key("src"), POSTER),
            NewNode::wire("video")
                .prop(key("src"), "data:video/mp4;base64,AAAA")
                .prop(key("poster"), POSTER),
            NewNode::wire("placeholder").prop(key("phType"), "title"),
            NewNode::wire("notes").prop(key("text"), "note"),
        ] {
            let kind = node.kind_name().to_owned();
            let added = file
                .add("/slide[1]", node)
                .unwrap_or_else(|error| panic!("{kind}: {error}"));
            let read = open(&added.file.to_bytes().unwrap(), eager);
            assert!(read.get(added.path.to_string().as_str()).is_ok(), "{kind}");
        }
    }
}
