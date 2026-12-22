//! Individual cell hyperlinks and binary style records.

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
