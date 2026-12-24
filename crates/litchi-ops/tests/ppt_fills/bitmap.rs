use super::{File, OTHER, RECT, image, source, value, wire_entries};
use litchi_ops::{
    BatchMode, Code, ItemResult,
    batch::{self, Options, Unsupported},
};
use litchi_ppt::odraw::prop::{Id, Props};

pub(super) fn inspect(file: &File, path: &str, check: impl FnOnce(&Props<'_>, &[u8], &[u8])) {
    let id = file
        .get(path)
        .unwrap()
        .as_ppt()
        .unwrap()
        .shape()
        .unwrap()
        .id();
    let pkg = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let p = pkg.presentation().unwrap();
    let slide = p.slide_at(0).unwrap().unwrap();
    let drawing = slide.officeart_drawing().unwrap().unwrap();
    let props = drawing
        .shapes()
        .iter()
        .find(|s| s.id() == id)
        .unwrap()
        .props();
    let store = p.image_store().unwrap().unwrap();
    let data = props
        .get_int(Id::FillBlip)
        .map(|i| p.image_at(i as u32).unwrap().unwrap());
    check(
        props,
        store.record().data(),
        data.as_ref().map_or(&[], |picture| picture.data().unwrap()),
    );
}

#[test]
fn new_store_shares_tiles_and_pictures_and_reuses_a_vacated_slot() {
    let png = image();
    for (first, second) in [
        (
            "pattern=pct25:FF0000:FFFFFF".to_owned(),
            "pattern=pct25:000000:FFFF00".to_owned(),
        ),
        (format!("image={png}"), format!("image=tile:{png}")),
    ] {
        let file = source();
        let edit = file
            .edit(|e| {
                e.set(RECT, wire_entries([first.as_str()]))?;
                e.set(OTHER, wire_entries([second.as_str()]))
            })
            .unwrap();
        let saved = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
        for path in [RECT, OTHER] {
            inspect(&saved, path, |props, store, data| {
                assert_eq!(props.prop(Id::FillBlip).unwrap().raw_opid(), 0x4186);
                assert_eq!(props.get_int(Id::FillBlip), Some(1));
                assert_eq!(store.len(), 44);
                assert_eq!(store[32..36], 2u32.to_le_bytes());
                if first.starts_with("image") {
                    assert_eq!(
                        data,
                        include_bytes!("../../../../test-data/equations/x-squared.png")
                    );
                } else {
                    assert_eq!(&data[40..48], &[255, 255, 255, 0, 0, 0, 0, 0]);
                    assert_eq!(
                        data[48..].iter().step_by(4).copied().collect::<Vec<_>>(),
                        [0xdd, 0x77, 0xdd, 0x77, 0xdd, 0x77, 0xdd, 0x77]
                    );
                    assert_eq!(
                        props.get_binary(Id::FillBlipName),
                        Some(b"2\x005\x00%\x00\0\0".as_slice())
                    );
                }
            });
        }
        assert!(
            edit.patch()
                .inverse()
                .apply(&saved)
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
        let cleared = saved.set(RECT, wire_entries(["fill=112233"])).unwrap();
        inspect(&cleared, RECT, |props, store, _| {
            assert!(!props.has(Id::FillBlipName) && !props.has(Id::FillBlip));
            assert_eq!(store[32..36], 1u32.to_le_bytes());
        });
        let restored = cleared.set(RECT, wire_entries([first.as_str()])).unwrap();
        inspect(&restored, RECT, |_, store, _| {
            assert_eq!(store.len(), 44);
            assert_eq!(store[32..36], 2u32.to_le_bytes());
        });
    }
}

#[test]
fn color_order_is_taken_from_the_palette() {
    let key = "pattern=pct5:#FF0000:#FFFFFF";
    let mut bytes = source()
        .set(RECT, wire_entries([key]))
        .unwrap()
        .to_bytes()
        .unwrap();
    let prefix = [255, 255, 255, 0, 0, 0, 0, 0, 255, 0, 0, 0, 255, 0, 0, 0];
    let start = bytes
        .windows(prefix.len())
        .position(|b| b == prefix)
        .unwrap();
    bytes[start..start + 8].rotate_left(4);
    for row in bytes[start + 8..start + 40].chunks_exact_mut(4) {
        row[0] = !row[0];
    }
    let reversed = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert_eq!(
        value(&reversed, RECT, "pattern").as_deref(),
        key.strip_prefix("pattern=")
    );
    assert!(
        reversed
            .set(RECT, wire_entries([key]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
    bytes[start] = 23;
    assert_eq!(
        value(&litchi_ops::open_bytes(bytes).unwrap(), RECT, "pattern"),
        None
    );
}

#[test]
fn pattern_errors_distinguish_an_unknown_preset_from_a_theme_color() {
    let file = source();
    for (pattern, code) in [
        ("garbage", Code::InvalidValue),
        ("diagBrick:accent1:FFFFFF", Code::UnsupportedProperty),
    ] {
        let json = format!(
            r#"[{{"command":"set","path":"{RECT}","props":{{"PaTtern":"{pattern}","name":"retained"}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let err = file.apply(&items[0]).unwrap_err();
        assert_eq!(err.code(), code);
        assert_eq!(err.property_wire(), Some("PaTtern"));
        if code == Code::InvalidValue {
            continue;
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = file
                .batch_with(
                    &items,
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            let ItemResult::Applied(result) = &edit.value()[0] else {
                panic!("rename skipped")
            };
            assert_eq!(result.warnings[0].property_wire(), Some("PaTtern"));
            assert_eq!(
                value(edit.file(), RECT, "name").as_deref(),
                Some("retained")
            );
        }
    }
}

#[test]
fn malformed_sources_and_stop_lists_are_not_skippable() {
    let file = source();
    for (key, value) in [
        ("ImAgE", "data:image/png;base64,"),
        ("ImAgE", "tile:"),
        ("GrAdIeNt", "garbage"),
        ("GrAdIeNt", "112233@0,445566@101"),
        ("GrAdIeNt", "112233@0,445566@60,778899@40,000000@100"),
        ("GrAdIeNt", "112233@0,445566,778899@100"),
    ] {
        let json = format!(
            r#"[{{"command":"set","path":"{RECT}","props":{{"name":"ignored","{key}":"{value}"}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let error = file
            .batch_with(&items, &Options::new().unsupported(Unsupported::Warn))
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(key));
    }
}

#[test]
fn fills_use_physical_slots_even_when_the_store_header_disagrees() {
    let png = format!("image={}", image());
    let path = "/slide[1]/shape[1]";
    let resaved = include_bytes!(
        "../../../../test-data/office-interop/libreoffice-resaved/45543-transition-litchi.ppt"
    );
    let shared = include_bytes!("../../../../test-data/poi/test-data/slideshow/44770.ppt");
    let mut excessive = resaved.to_vec();
    let at = excessive
        .windows(8)
        .position(|w| w == [31, 0, 1, 240, 88, 0, 0, 0])
        .unwrap();
    excessive[at..at + 2].copy_from_slice(&u16::MAX.to_le_bytes());
    for (src, count, declared) in [
        (resaved.as_slice(), 2u16, 1),
        (shared.as_slice(), 14, 1),
        (excessive.as_slice(), 2, 4095),
    ] {
        let original = litchi_ops::open_bytes(src.to_vec()).unwrap();
        let package = litchi_ppt::Package::from_bytes(src).unwrap();
        let reader = package.presentation().unwrap();
        let old = reader.image_store().unwrap().unwrap();
        assert_eq!(old.record().instance(), declared);
        assert_eq!(old.len(), count);
        for prop in [png.as_str(), "pattern=pct25:#FF0000:#FFFFFF"] {
            let edit = original
                .edit(|e| e.set(path, wire_entries([prop])))
                .unwrap();
            let bytes = edit.file().to_bytes().unwrap();
            let saved = litchi_ops::open_bytes(bytes.clone()).unwrap();
            let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
            let reader = package.presentation().unwrap();
            let store = reader.image_store().unwrap().unwrap();
            assert_eq!(store.record().instance(), count + 1);
            assert_eq!(store.len(), count + 1);
            assert!(store.record().data().starts_with(old.record().data()));
            inspect(&saved, path, |props, data, picture| {
                assert_eq!(props.get_int(Id::FillBlip), Some(i32::from(count) + 1));
                let slot = &data[old.record().data().len()..];
                assert_eq!(slot[32..36], 1u32.to_le_bytes());
                if prop == png {
                    assert_eq!(
                        picture,
                        include_bytes!("../../../../test-data/equations/x-squared.png")
                    );
                } else {
                    assert_eq!(
                        value(&saved, path, "pattern").as_deref(),
                        prop.strip_prefix("pattern=")
                    );
                }
            });
            assert!(
                saved
                    .set(path, wire_entries([prop]))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            assert!(
                edit.patch()
                    .inverse()
                    .apply(&saved)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == src
            );

            // A resave may replace the count with one again. Releasing a
            // fill must still find the final slot, without renumbering it.
            let mut resaved = bytes;
            let header = (((count + 1) << 4) | 15).to_le_bytes();
            let marker = [header[0], header[1], 1, 0xf0];
            let at = resaved.windows(4).rposition(|w| w == marker).unwrap();
            resaved[at..at + 2].copy_from_slice(&0x1fu16.to_le_bytes());
            let resaved = litchi_ops::open_bytes(resaved).unwrap();
            let clear = resaved.set(path, wire_entries(["fill=445566"])).unwrap();
            inspect(&clear, path, |props, data, _| {
                assert!(!props.has(Id::FillBlip));
                assert!(data.starts_with(old.record().data()));
                assert_eq!(data[old.record().data().len()..][32..36], [0; 4]);
            });
        }
    }
}

#[test]
fn a_missing_picture_cannot_match_the_next_slot() {
    let mut bytes = source()
        .set(RECT, wire_entries([format!("image={}", image()).as_str()]))
        .unwrap()
        .to_bytes()
        .unwrap();
    let at = bytes
        .windows(6)
        .rposition(|p| p == [0x86, 0x41, 1, 0, 0, 0])
        .unwrap();
    bytes[at + 2] = 2;
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let prop = "PaTTeRn=pct50";
    let error = file.set(RECT, wire_entries([prop])).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("PaTTeRn"));
    assert_eq!(file.to_bytes().unwrap(), bytes);
}
