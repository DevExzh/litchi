//! Individual cell hyperlinks and binary style records.

#[path = "font_names.rs"]
mod font_names;
#[path = "format_runs.rs"]
mod format_runs;

use super::{FileFormat, OpenOptions, SourceMode, prop, props, reopen, workbook};

#[test]
fn cell_display_changes_only_the_link_label() {
    use litchi_ops::Key;
    let file = workbook();
    let path = "/Sheet1/B8";
    let label = || props! { Key::wire("display") => "Visit" };
    assert!(file.set(path, label()).is_err());
    let file = file
        .set(
            path,
            props! {
                Key::wire("link") => "https://example.org/",
                Key::wire("display") => "Open",
                Key::wire("value") => "Stored",
            },
        )
        .unwrap();
    for eager in [false, true] {
        let edited = reopen(&file, eager).set(path, label()).unwrap();
        let saved = reopen(&edited, eager);
        assert_eq!(prop(&saved, path, "display").as_deref(), Some("Stored"));
        assert_eq!(
            prop(&saved, "/Sheet1/hyperlink[1]", "display").as_deref(),
            Some("Visit")
        );
        assert_eq!(
            saved.set(path, label()).unwrap().to_bytes().unwrap(),
            edited.to_bytes().unwrap()
        );
        assert!(
            saved
                .set(
                    path,
                    props! { Key::wire("link") => "none", Key::wire("display") => "Ignored" }
                )
                .is_err()
        );
    }
}

#[test]
fn binary_styles_project_font_effects_pattern_diagonals_and_xf_flags() {
    use litchi_ops::{Key, Props};
    use litchi_xlsb::raw::{Limits, Records, kind};
    let file = litchi_ops::create(FileFormat::Xlsb)
        .unwrap()
        .set(
            "/sheet[1]/A1",
            Props::new()
                .with(Key::wire("value"), 1)
                .with(Key::wire("font.name"), "Test Font")
                .with(Key::wire("fill"), "#445566")
                .with(Key::wire("border.left"), "thin"),
        )
        .unwrap();
    let mut package = litchi_opc::OpcPackage::from_vec(
        file.to_bytes().unwrap(),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap();
    let uri = litchi_opc::PackURI::new("/xl/styles.bin").unwrap();
    let source = package.get_part(&uri).unwrap().blob();
    let mut result = Vec::new();
    let mut w = litchi_xlsb::raw::Encoder::new(&mut result, Limits::DEFAULT);
    let mut font = 0;
    let mut fill = 0;
    let mut border = 0;
    for r in Records::new(source, Limits::DEFAULT) {
        let r = r.unwrap();
        let mut v = r.payload().to_vec();
        match r.kind() {
            kind::FONT => {
                if font > 0 {
                    v[2] |= 0xf0;
                    v[6] = 1;
                    v[9] = 2;
                    v[10] = 128;
                    v[20] = 1;
                }
                font += 1;
            },
            kind::FILL => {
                if fill > 1 {
                    v[0..4].copy_from_slice(&3u32.to_le_bytes());
                    v[12..20].copy_from_slice(&[5, 255, 0, 0, 0x22, 0x33, 0x44, 255]);
                }
                fill += 1;
            },
            kind::BORDER => {
                if border > 0 {
                    v[0] = 3;
                    v[41] = 1;
                    v[43..51].copy_from_slice(&[5, 255, 0, 0, 0x22, 0x33, 0x44, 255]);
                }
                border += 1;
            },
            kind::XF => {
                v[12] |= 0x80;
                v[13] |= 0xb0;
            },
            _ => {},
        }
        w.write_record(r.kind(), &v).unwrap();
    }
    package.get_part_mut(&uri).unwrap().set_blob(result);
    let bytes = litchi_opc::PackageWriter::to_bytes(&package).unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let book =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let unchanged = book
            .set(
                "/sheet[1]/A1",
                props! {
                    Key::wire("fillBg") => "223344", Key::wire("border.diagonal.color") => "223344",
                    Key::wire("superscript") => true, Key::wire("locked") => true,
                },
            )
            .unwrap();
        assert_eq!(unchanged.to_bytes().unwrap(), bytes);
        for (k, v) in [
            ("superscript", "true"),
            ("font.outline", "true"),
            ("font.shadow", "true"),
            ("font.condense", "true"),
            ("font.extend", "true"),
            ("font.family", "2"),
            ("font.charset", "128"),
            ("font.scheme", "major"),
            ("fill", "#445566"),
            ("fillPattern", "darkGray"),
            ("fillBg", "#223344"),
            ("border.diagonal", "thin"),
            ("border.diagonal.color", "#223344"),
            ("border.diagonalUp", "true"),
            ("border.diagonalDown", "true"),
            ("protection.locked", "true"),
            ("protection.hidden", "true"),
            ("quotePrefix", "true"),
            ("alignment.justifyLastLine", "true"),
        ] {
            assert_eq!(prop(&book, "/sheet[1]/A1", k).as_deref(), Some(v), "{k}");
        }
    }
}

#[test]
fn edit_a_shared_run_font_then_edit_its_inline_copy() {
    use litchi_ops::Key;
    let original = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-metadata.xlsb"
    ))
    .unwrap();
    let run = "/sheet[1]/A2/run[2]";
    let font = || {
        props! {
            Key::wire("bold") => false, Key::wire("italic") => true,
            Key::wire("size") => "16pt", Key::wire("font") => "Arial",
            Key::wire("color") => "335577", Key::wire("subscript") => true,
        }
    };
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(original.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let commit = file
            .edit(|tx| {
                tx.set(run, font())?;
                Ok(())
            })
            .unwrap();
        let saved = reopen(commit.file(), mode == SourceMode::Eager);
        for (key, value) in [
            ("bold", "false"),
            ("italic", "true"),
            ("size", "16pt"),
            ("font", "Arial"),
            ("color", "#335577"),
            ("subscript", "true"),
            ("text", "bold"),
        ] {
            assert_eq!(prop(&saved, run, key).as_deref(), Some(value), "{key}");
        }
        assert_eq!(
            saved.set(run, font()).unwrap().to_bytes().unwrap(),
            saved.to_bytes().unwrap()
        );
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
        let updated = saved
            .set(
                run,
                props! { Key::wire("text") => "😀", Key::wire("superscript") => true },
            )
            .unwrap();
        let updated = reopen(&updated, mode == SourceMode::Eager);
        assert_eq!(prop(&updated, run, "superscript").as_deref(), Some("true"));
        assert_eq!(prop(&updated, run, "subscript"), None);
        assert_eq!(prop(&updated, run, "font").as_deref(), Some("Arial"));
        assert_eq!(
            prop(&updated, "/sheet[1]/A2/run[4]", "text").as_deref(),
            Some("italic")
        );
        assert_eq!(prop(&file, run, "bold").as_deref(), Some("true"));
        assert!(
            file.set(
                run,
                props! { Key::wire("bold") => true, Key::wire("fill") => "00FF00" }
            )
            .is_err()
        );
        assert!(
            file.set(
                run,
                props! { Key::wire("text") => "", Key::wire("bold") => false }
            )
            .is_err()
        );
    }
}

#[test]
fn diagonal_refusals_identify_the_missing_line() {
    use litchi_ops::{Key, Props};
    let file = workbook();
    for key in [
        "border.diagonalUp",
        "border.diagonalDown",
        "border.diagonal.color",
    ] {
        let props = if key.ends_with("color") {
            Props::new().with(Key::wire(key), "FF0000")
        } else {
            Props::new().with(Key::wire(key), true)
        };
        let error = file.set("/Sheet1/A1", props).unwrap_err();
        assert_eq!(error.property_wire(), Some(key));
        assert!(error.message().contains("diagonal line"));
    }
}

#[test]
fn locked_top_aligned_values_replay_as_one_run_and_a_range() {
    use litchi_ops::{BatchMode, Key};
    let path = "/sheet[1]/A1:A3000";
    let source = litchi_ops::create(FileFormat::Xlsb)
        .unwrap()
        .set(
            path,
            props! {
                Key::wire("value") => "text",
                Key::wire("locked") => true,
                Key::wire("alignment.vertical") => "top",
            },
        )
        .unwrap();
    let dump = source.dump().unwrap();
    assert!(dump.warnings().is_empty());
    let items = dump.items();
    assert_eq!(items.len(), 3003);
    for item in &items[2..3002] {
        let props = item.props.as_ref().unwrap();
        assert_eq!(props.len(), 1);
        assert!(props.get(Key::wire("value")).is_some());
    }
    assert_eq!(items[3002].path.as_deref(), Some(path));
    let replay = litchi_ops::create(FileFormat::Xlsb)
        .unwrap()
        .batch(items, BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().text().unwrap(), source.text().unwrap());
    for address in ["/sheet[1]/A1", "/sheet[1]/A1500", "/sheet[1]/A3000"] {
        assert_eq!(
            prop(replay.file(), address, "protection.locked").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn default_locks_warn_once_per_affected_sheet() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsb"
    ))
    .unwrap();
    let dump = file.dump().unwrap();
    let warnings: Vec<_> = dump
        .warnings()
        .iter()
        .filter(|w| w.property_wire() == Some("protection.locked"))
        .collect();
    assert_eq!(
        warnings
            .iter()
            .filter(|w| w.message().contains("/sheet[1]"))
            .count(),
        1
    );
    assert!(warnings.iter().all(|w| w.message().contains("unlocked")));
    assert!(
        litchi_ops::create(FileFormat::Xlsb)
            .unwrap()
            .set(
                "/sheet[1]/B2",
                props! { litchi_ops::Key::wire("value") => 4 }
            )
            .unwrap()
            .dump()
            .unwrap()
            .warnings()
            .is_empty()
    );
}

#[test]
fn repeated_cell_styles_form_rectangles_without_covering_gaps() {
    use litchi_ops::{BatchMode, Key};
    let file = workbook()
        .set("/Sheet1/A1:C3", props! { Key::wire("value") => 42 })
        .unwrap();
    let mut file = file;
    for path in ["/Sheet1/A1:B2", "/Sheet1/C3"] {
        file = file
            .set(
                path,
                props! {
                    Key::wire("fillPattern") => "lightGray",
                    Key::wire("fill") => "445566",
                    Key::wire("fillBg") => "778899",
                    Key::wire("border.diagonal") => "thin",
                    Key::wire("border.diagonalDown") => true,
                    Key::wire("superscript") => true,
                },
            )
            .unwrap();
    }
    let dump = file.dump().unwrap();
    let items = dump.items();
    assert_eq!(
        items[items.len() - 2].path.as_deref(),
        Some("/sheet[1]/A1:B2")
    );
    assert_eq!(items.last().unwrap().path.as_deref(), Some("/sheet[1]/C3"));
    let replay = workbook().batch(items, BatchMode::Atomic).unwrap();
    for path in [
        "/Sheet1/A1",
        "/Sheet1/B2",
        "/Sheet1/C3",
        "/Sheet1/C1",
        "/Sheet1/A3",
    ] {
        for key in [
            "fill",
            "fillPattern",
            "fillBg",
            "border.diagonal",
            "border.diagonalDown",
            "superscript",
        ] {
            assert_eq!(
                prop(&file, path, key),
                prop(replay.file(), path, key),
                "{path} {key}"
            );
        }
    }
}

#[test]
fn scattered_locks_do_not_split_value_replay_or_drop_other_formats() {
    use litchi_ops::{BatchMode, Key};
    let mut file = workbook()
        .set("/Sheet1/A1:A150", props! { Key::wire("value") => 1 })
        .unwrap();
    for row in (1..150).step_by(2) {
        file = file
            .set(
                &format!("/Sheet1/A{row}"),
                props! { Key::wire("locked") => true },
            )
            .unwrap();
    }
    file = file
        .set(
            "/Sheet1/B151",
            props! { Key::wire("value") => "last", Key::wire("bold") => true, Key::wire("locked") => true },
        )
        .unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("fragmented"))
            .count(),
        1
    );
    let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(
        prop(replay.file(), "/Sheet1/B151", "font.bold").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(replay.file(), "/Sheet1/A2", "protection.locked").as_deref(),
        Some("false")
    );
}
