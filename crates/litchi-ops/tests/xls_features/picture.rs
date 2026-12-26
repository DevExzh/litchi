use super::{NewNode, PNG, fixture, prop, props, reopen, stream, workbook};
use litchi_ops::{BatchMode, Key};

const FIRST: &str = "/Sheet1/picture[1]";
const SECOND: &str = "/Sheet1/picture[2]";
const LINK: &str = "https://example.org/diagram?a=1&b=2";

#[test]
fn crop_and_links_belong_to_one_frame() {
    let image = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    let file = workbook()
        .add(
            "/Sheet1",
            image()
                .prop(Key::wire("crop.l"), "12.5%")
                .prop(Key::wire("cropTop"), "2")
                .prop(Key::wire("cropRight"), "3")
                .prop(Key::wire("hyperlink"), LINK),
        )
        .unwrap()
        .file;
    let file = file.add("/Sheet1", image()).unwrap().file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let before = file.to_bytes().unwrap();
        for (key, value) in [
            ("crop", "12.5,2,3,0"),
            ("cropLeft", "12.5"),
            ("cropTop", "2"),
            ("cropRight", "3"),
            ("cropBottom", "0"),
            ("hyperlink", LINK),
        ] {
            assert_eq!(prop(&file, FIRST, key).as_deref(), Some(value), "{key}");
            assert_eq!(prop(&file, SECOND, key), None);
            let same = file.set(FIRST, props! { Key::wire(key) => value }).unwrap();
            assert_eq!(same.to_bytes().unwrap(), before, "{key}");
        }
        assert_eq!(file.query("picture[cropLeft=12.5]").unwrap().count(), 1);
        let tx = file
            .edit(|edit| {
                edit.set(
                    FIRST,
                    props! {
                        Key::wire("srcRect") => "r=4,b=-1.25%",
                        Key::wire("hyperlink") => "https://example.org/new",
                        Key::wire("alt") => "diagram"
                    },
                )
            })
            .unwrap();
        assert_eq!(
            tx.patch()
                .inverse()
                .apply(tx.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let after = reopen(tx.file(), eager);
        assert_eq!(
            prop(&after, FIRST, "crop").as_deref(),
            Some("12.5,2,4,-1.25")
        );
        assert_eq!(
            prop(&after, FIRST, "hyperlink").as_deref(),
            Some("https://example.org/new")
        );
        assert_eq!(prop(&after, FIRST, "alt").as_deref(), Some("diagram"));
        assert_eq!(
            drawing_records(&stream(&file), 0xeb, true),
            drawing_records(&stream(&after), 0xeb, true)
        );
        let dump = after.dump().unwrap();
        let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
        assert_eq!(
            prop(replay.file(), FIRST, "crop").as_deref(),
            Some("12.5,2,4,-1.25")
        );
        let cleared = after
            .set(
                FIRST,
                props! {
                    Key::wire("hyperlink") => "none", Key::wire("crop") => "0"
                },
            )
            .unwrap();
        for key in ["hyperlink", "crop"] {
            assert_eq!(prop(&cleared, FIRST, key), None);
        }
        let updated = cleared
            .set(FIRST, props! { Key::wire("srcRect") => "5,6" })
            .unwrap();
        assert_eq!(prop(&updated, FIRST, "crop").as_deref(), Some("6,5,6,5"));
    }
}

#[test]
fn invalid_picture_assignments_are_atomic() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("crop.r"), "5"),
        )
        .unwrap()
        .file;
    let before = file.to_bytes().unwrap();
    for props in [
        props! { Key::wire("crop.l") => "96", Key::wire("crop.r") => "0" },
        props! { Key::wire("crop.r") => "0", Key::wire("crop.l") => "96" },
    ] {
        let result = file.set(FIRST, props.clone()).unwrap();
        assert_eq!(prop(&result, FIRST, "crop").as_deref(), Some("96,0,0,0"));
        let repeated = result.set(FIRST, props).unwrap();
        assert_eq!(result.to_bytes().unwrap(), repeated.to_bytes().unwrap());
    }
    for bad in [
        props! { Key::wire("cropLeft") => "4", Key::wire("crop.l") => "4" },
        props! { Key::wire("srcRect") => "1", Key::wire("crop.t") => "2" },
        props! { Key::wire("crop.t") => "2", Key::wire("srcRect") => "1" },
        props! { Key::wire("crop.l") => "95", Key::wire("name") => "unchanged" },
        props! { Key::wire("crop.b") => "-9999999%", Key::wire("name") => "unchanged" },
        props! { Key::wire("crop") => "t=3,T=4", Key::wire("name") => "unchanged" },
        props! { Key::wire("crop") => "1,2,3", Key::wire("name") => "unchanged" },
        props! { Key::wire("alt") => "changed", Key::wire("crop.t") => "NaN" },
        props! { Key::wire("hyperlink") => LINK, Key::wire("hyperlink") => "" },
        props! { Key::wire("hyperlink") => "#Sheet1!A1", Key::wire("name") => "unchanged" },
        props! { Key::wire("hyperlink") => "file:///local", Key::wire("name") => "unchanged" },
    ] {
        assert!(file.set(FIRST, bad).is_err());
    }
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn native_picture_keeps_opaque_complex_flags_and_shared_store() {
    let file = fixture("SimpleWithImages.xls");
    let before = stream(&file);
    let file = file
        .set(
            "/sheet[1]/picture[1]",
            props! {
                Key::wire("crop.l") => "10%", Key::wire("hyperlink") => LINK
            },
        )
        .unwrap();
    let after = stream(&file);
    let store = |bytes: &[u8]| drawing_records(bytes, 0xeb, true);
    assert!(store(&before).len() > 8224);
    assert_eq!(store(&before), store(&after));
    for bytes in [&before, &after] {
        assert!(bytes.windows(6).any(|p| p == [5, 0xc1, 12, 0, 0, 0]));
        assert!(bytes.windows(12).any(|p| p == b"c\0l\0o\0c\0k\0\0\0"));
    }
    assert_eq!(prop(&file, "/sheet[1]/picture[2]", "crop"), None);
}

#[test]
fn continued_frame_keeps_its_tertiary_payload() {
    let source =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-chart-families.xls");
    let file = litchi_ops::open_bytes(source.to_vec()).unwrap();
    let path = "/sheet[8]/picture[1]";
    let before = stream(&file);
    let changed = file
        .set(
            path,
            props! { Key::wire("cropLeft") => "7%", Key::wire("hyperlink") => LINK },
        )
        .unwrap();
    let after = stream(&changed);
    // The drawing contains a packaged alternative image (metroBlob).
    let payload = |bytes: &[u8]| {
        let data = drawing_records(bytes, 0xec, false);
        let start = data.windows(4).position(|w| w == b"PK\x03\x04").unwrap();
        let end = data.windows(4).position(|w| w == b"PK\x05\x06").unwrap() + 22;
        data[start..end].to_vec()
    };
    assert_eq!(payload(&before), payload(&after));
    let reopened = reopen(&changed, true);
    assert_eq!(prop(&reopened, path, "cropLeft").as_deref(), Some("7"));
    assert_eq!(prop(&reopened, path, "hyperlink").as_deref(), Some(LINK));
}

fn drawing_records(bytes: &[u8], kind: u16, headers: bool) -> Vec<u8> {
    let mut data = Vec::new();
    let mut drawing = false;
    for record in litchi_biff::Records::new(bytes, Default::default()).unwrap() {
        let record = record.unwrap();
        if record.kind().get() != 0x3c {
            drawing = record.kind().get() == kind;
        }
        if drawing {
            data.extend_from_slice(if headers {
                record.encoded()
            } else {
                record.payload()
            });
        }
    }
    data
}

#[test]
fn clearing_a_link_removes_its_tooltip_and_undo_restores_it() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("alt"), "TipText")
                .prop(Key::wire("hyperlink"), LINK),
        )
        .unwrap()
        .file;
    // Give the alternative text descriptor the OfficeArt wzTooltip identifier.
    let mut data = stream(&file);
    let at = data
        .windows(6)
        .position(|w| w == [0x81, 0x83, 16, 0, 0, 0])
        .unwrap();
    data[at] = 0x8d;
    let source = from_stream(&data);
    let replace = source
        .set(
            FIRST,
            props! {Key::wire("hyperlink") => "https://example.org/new"},
        )
        .unwrap();
    let tip = b"T\0i\0p\0T\0e\0x\0t\0";
    assert!(stream(&replace).windows(tip.len()).any(|s| s == tip));
    let tx = replace
        .edit(|edit| edit.set(FIRST, props! {Key::wire("hyperlink") => "none"}))
        .unwrap();
    assert!(!stream(tx.file()).windows(tip.len()).any(|s| s == tip));
    let restored = tx.patch().inverse().apply(tx.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), replace.to_bytes().unwrap());
}

#[test]
fn long_links_and_mixed_changes_cannot_disable_later_edits() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture").prop(Key::wire("src"), PNG),
        )
        .unwrap()
        .file;
    let original = file.to_bytes().unwrap();
    for link in [
        "java\tscript:alert(1)",
        "a\nb",
        " https://example.org",
        &"x".repeat(4040),
        &"𐐀".repeat(1025),
    ] {
        let error = file
            .set(FIRST, props! {Key::wire("hyperlink") => link})
            .err()
            .unwrap();
        assert_eq!(error.code(), litchi_ops::Code::InvalidValue);
    }
    for text in ["x".repeat(4100), "x".repeat(4000)] {
        assert!(file.set(FIRST, props!{Key::wire("alt") => text, Key::wire("crop") => "10", Key::wire("hyperlink") => LINK}).is_err());
    }
    assert_eq!(file.to_bytes().unwrap(), original);
    let linked = file
        .set(FIRST, props! {Key::wire("hyperlink") => "x".repeat(2048)})
        .unwrap();
    linked
        .set(FIRST, props! {Key::wire("name") => "Logo"})
        .unwrap();
    linked.remove(FIRST).unwrap();
}

#[test]
fn dump_orders_pictures_before_print_settings_lock_and_protection() {
    let mut file = workbook()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "More"))
        .unwrap()
        .file;
    for sheet in ["/Sheet1", "/More"] {
        file = file
            .add(
                sheet,
                NewNode::wire("picture")
                    .prop(Key::wire("src"), PNG)
                    .prop(Key::wire("crop"), "10")
                    .prop(Key::wire("hyperlink"), LINK),
            )
            .unwrap()
            .file;
        file = file
            .set(sheet, props! { Key::wire("printTitleRows") => "1:2" })
            .unwrap();
    }
    file = file
        .set(
            "/",
            props! { Key::wire("author") => "Author", Key::wire("title") => "Book" },
        )
        .unwrap();
    file = file
        .set("/", props! { Key::wire("workbook.lockStructure") => true })
        .unwrap();
    for sheet in ["/Sheet1", "/More"] {
        file = file
            .set(sheet, props! { Key::wire("protect") => true })
            .unwrap();
    }
    let dump = file.dump().unwrap();
    let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    for sheet in ["/Sheet1", "/More"] {
        let path = format!("{sheet}/picture[1]");
        assert_eq!(
            prop(replay.file(), &path, "hyperlink").as_deref(),
            Some(LINK)
        );
        assert_eq!(
            prop(replay.file(), sheet, "protect").as_deref(),
            Some("true")
        );
        assert_eq!(
            prop(replay.file(), sheet, "printTitleRows").as_deref(),
            Some("1:2")
        );
    }
    assert_eq!(
        prop(replay.file(), "/", "workbook.lockStructure").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(replay.file(), "/", "author").as_deref(),
        Some("Author")
    );
}

fn from_stream(data: &[u8]) -> litchi_ops::File {
    let mut ole = litchi_cfb::OleWriter::new();
    ole.create_stream(&["Workbook"], data).unwrap();
    let mut bytes = std::io::Cursor::new(Vec::new());
    ole.write_to(&mut bytes).unwrap();
    litchi_ops::open_bytes(bytes.into_inner()).unwrap()
}

#[test]
fn dump_retains_the_image_and_warns_once_for_an_unsupported_link_or_offsets() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("hyperlink"), LINK),
        )
        .unwrap()
        .file;
    let mut data = stream(&file);
    let prefix = b"h\0t\0t\0p\0s\0:\0";
    let at = data
        .windows(prefix.len())
        .position(|w| w == prefix)
        .unwrap();
    data[at..at + prefix.len()].copy_from_slice(b"f\0i\0l\0e\0:\0/\0");
    let original = from_stream(&data);
    let old = prop(&original, FIRST, "hyperlink").unwrap();
    let same = original
        .set(FIRST, props! {Key::wire("hyperlink") => old})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), original.to_bytes().unwrap());
    for file in [original, fixture("SimpleWithImages.xls")] {
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("pictures"))
                .count(),
            1
        );
        let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
        assert!(prop(replay.file(), "/sheet[1]/picture[1]", "contentType").is_some());
        assert_eq!(
            prop(replay.file(), "/sheet[1]/picture[1]", "hyperlink"),
            None
        );
    }
}

#[test]
fn one_embedded_source_replays_independent_frames_across_sheets() {
    let mut file = workbook()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file;
    for (sheet, left) in [("/Sheet1", "5"), ("/Other", "10"), ("/Other", "20")] {
        file = file
            .add(
                sheet,
                NewNode::wire("picture")
                    .prop(Key::wire("src"), PNG)
                    .prop(Key::wire("cropLeft"), left),
            )
            .unwrap()
            .file;
    }
    let dump = file.dump().unwrap();
    let serialized = serde_json::to_string(&dump).unwrap();
    assert_eq!(serialized.matches(PNG).count(), 1);
    assert_eq!(serialized.matches("cid:").count(), 2);
    let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    let file = reopen(replay.file(), false);
    assert_eq!(file.dump().unwrap().items(), dump.items());
    assert_eq!(
        prop(&file, "/Other/picture[2]", "cropLeft").as_deref(),
        Some("20")
    );
    let file = file.remove(FIRST).unwrap();
    assert_eq!(
        prop(&file, "/Other/picture[1]", "contentType").as_deref(),
        Some("image/png")
    );
    assert_eq!(
        prop(&file, "/Other/picture[1]", "cropLeft").as_deref(),
        Some("10")
    );
}

/// Excel ends the web address of a drawing object with a serialization tail
/// whose flags have reserved bits set.
#[test]
fn links_with_the_tail_excel_writes_are_read_and_kept() {
    let utf16 = |text: &str| {
        text.encode_utf16()
            .chain([0])
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>()
    };
    let url = "https://example.org/report";
    let written = utf16(&format!("{url}{}", "x".repeat(12)));
    let mut native = utf16(url);
    native.extend([
        0x79, 0x58, 0x81, 0xF4, 0x3B, 0x1D, 0x7F, 0x48, 0xAF, 0x2C, 0x82, 0x5D, 0xC4, 0x85, 0x27,
        0x63,
    ]);
    native.extend(0u32.to_le_bytes());
    native.extend(0x0300_ABA5u32.to_le_bytes());
    assert_eq!(native.len(), written.len());
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("hyperlink"), format!("{url}{}", "x".repeat(12))),
        )
        .unwrap()
        .file;
    let mut data = stream(&file);
    let at = data
        .windows(written.len())
        .position(|window| window == written)
        .expect("the link as litchi writes it");
    data[at..at + native.len()].copy_from_slice(&native);

    let file = from_stream(&data);
    assert_eq!(prop(&file, FIRST, "hyperlink").as_deref(), Some(url));
    let same = file
        .set(FIRST, props! { Key::wire("hyperlink") => url })
        .unwrap();
    assert_eq!(stream(&same), data);
    let dump = file.dump().unwrap();
    let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(
        prop(replay.file(), FIRST, "hyperlink").as_deref(),
        Some(url)
    );
}

#[test]
fn removing_a_frame_preserves_an_undercounted_shared_blip() {
    let image = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    let first = workbook().add("/Sheet1", image()).unwrap().file;
    let two = first.add("/Sheet1", image()).unwrap().file;
    let mut bytes = two.to_bytes().unwrap();
    let at = bytes
        .windows(4)
        .position(|p| p == [0x62, 0, 7, 0xf0])
        .unwrap();
    assert_eq!(bytes[at + 32..at + 36], 2u32.to_le_bytes());
    bytes[at + 32] = 1;
    let file = litchi_ops::open_bytes(bytes).unwrap();
    let removed = file.remove(FIRST).unwrap();
    let saved = reopen(&removed, false);
    assert_eq!(
        prop(&saved, FIRST, "contentType").as_deref(),
        Some("image/png")
    );
    let entry = |file| {
        let group = drawing_records(&stream(file), 0xeb, false);
        let at = group
            .windows(4)
            .position(|p| p == [0x62, 0, 7, 0xf0])
            .unwrap();
        let len = u32::from_le_bytes(group[at + 4..at + 8].try_into().unwrap()) as usize;
        group[at..at + 8 + len].to_vec()
    };
    assert_eq!(entry(&saved), entry(&first));
}

#[test]
fn embedded_internal_links_prevent_a_dangling_sheet_reference() {
    let book = workbook()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file;
    let book = book
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Budget")
                .prop(Key::wire("ref"), "Other!$A$2"),
        )
        .unwrap()
        .file;
    for (picture, named) in [(true, false), (false, false), (false, true)] {
        let node = if picture {
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("hyperlink"), "https://x")
        } else {
            NewNode::wire("cell").prop(Key::wire("formula"), r##"SUM("#Sheet1!B2","Go")"##)
        };
        let mut data = stream(&book.add("/Other", node).unwrap().file);
        if picture {
            // Substitute an equally long location for the picture's URL moniker.
            let url: Vec<_> = "https://x"
                .encode_utf16()
                .flat_map(u16::to_le_bytes)
                .collect();
            let at = data.windows(url.len()).position(|p| p == url).unwrap() - 24;
            data[at..at + 4].copy_from_slice(&8u32.to_le_bytes());
            data[at + 4..at + 8].copy_from_slice(&18u32.to_le_bytes());
            let place: Vec<_> = "Sheet1!$A$1:$A$10\0"
                .encode_utf16()
                .flat_map(u16::to_le_bytes)
                .collect();
            data[at + 8..at + 44].copy_from_slice(&place);
        } else {
            // Select HYPERLINK. The label may reference a defined name.
            let at = data
                .windows(6)
                .position(|p| p == b"Go\x42\x02\x04\x00")
                .unwrap()
                + 4;
            data[at..at + 2].copy_from_slice(&359u16.to_le_bytes());
            if named {
                data[at - 7..at - 2].copy_from_slice(&[0x43, 1, 0, 0, 0]);
            }
        }
        let mut ole = litchi_cfb::OleWriter::new();
        ole.create_stream_owned(&["Workbook"], data).unwrap();
        let mut bytes = std::io::Cursor::new(Vec::new());
        ole.write_to(&mut bytes).unwrap();
        let file = litchi_ops::open_bytes(bytes.into_inner()).unwrap();
        if named {
            let capture = file
                .add(
                    "/",
                    NewNode::wire("namedrange")
                        .prop(Key::wire("NaMe"), "Budget")
                        .prop(Key::wire("scope"), "Other")
                        .prop(Key::wire("ref"), "Other!$Z$5"),
                )
                .unwrap_err();
            assert_eq!(capture.property_wire(), Some("NaMe"));
            assert!(capture.message().contains("Budget"));
        }
        let e = file
            .set("/Sheet1", props! {Key::wire("NaMe")=>"Renamed"})
            .unwrap_err();
        assert_eq!(e.code(), litchi_ops::Code::UnsupportedProperty);
        assert_eq!(e.property_wire(), Some("NaMe"));
        assert!(e.message().contains("hyperlink"));
        assert!(
            file.remove("/Sheet1")
                .unwrap_err()
                .message()
                .contains("hyperlink")
        );
        for props in [
            props! {Key::wire("NaMe")=>"Renamed",Key::wire("hidden")=>true},
            props! {Key::wire("hidden")=>true,Key::wire("NaMe")=>"Renamed"},
        ] {
            let error = file.set("/Sheet1", props).unwrap_err();
            assert_eq!(error.property_wire(), Some("NaMe"));
        }
        file.set("/Other", props! {Key::wire("name")=>"Elsewhere"})
            .unwrap();
    }
}
