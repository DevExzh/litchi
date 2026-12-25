//! A new font name replaces the theme font of a cell or a run.

use super::super::FileFormat;
use litchi_ops::{File, Key, Props};
use litchi_xlsb::raw::{Limits, Records, kind};

/// The name, family, character set and theme scheme of every font.
fn fonts(file: &File) -> Vec<(String, [u8; 3])> {
    let package = litchi_opc::OpcPackage::from_vec(
        file.to_bytes().unwrap(),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap();
    let uri = litchi_opc::PackURI::new("/xl/styles.bin").unwrap();
    Records::new(package.get_part(&uri).unwrap().blob(), Limits::DEFAULT)
        .map(|record| record.unwrap())
        .filter(|record| record.kind() == kind::FONT)
        .map(|record| {
            let bytes = record.payload();
            let units: Vec<u16> = bytes[25..]
                .chunks_exact(2)
                .map(|unit| u16::from_le_bytes([unit[0], unit[1]]))
                .collect();
            (
                String::from_utf16(&units).unwrap(),
                [bytes[9], bytes[10], bytes[20]],
            )
        })
        .collect()
}

fn wire(pairs: &[(&'static str, &'static str)]) -> Props<'static> {
    Props::from_wire(pairs.iter().copied())
}

#[test]
fn a_new_font_name_leaves_the_theme_font() {
    let file = litchi_ops::create(FileFormat::Xlsb).unwrap();
    let theme = ("Calibri".to_owned(), [2, 0, 2]);
    assert_eq!(fonts(&file)[0], theme);
    for (path, props) in [
        (
            "/Sheet1/A6",
            wire(&[("font.name", "Georgia"), ("font.size", "20")]),
        ),
        ("/Sheet1/A1:B3", wire(&[("font.name", "Georgia")])),
        (
            "/Sheet1/A1",
            wire(&[(
                "runs",
                r#"[{"text":"a","font":"Georgia"},{"text":"b","bold":true}]"#,
            )]),
        ),
    ] {
        let edited = file.set(path, props).unwrap();
        let fonts = fonts(&edited);
        assert!(fonts.contains(&("Georgia".to_owned(), [0, 0, 0])), "{path}");
        // Fonts that keep their name also keep the theme.
        assert!(
            fonts
                .iter()
                .all(|font| font.0 != "Calibri" || *font == theme),
            "{path}: {fonts:?}"
        );
    }
}

#[test]
fn other_font_changes_and_an_equal_name_keep_the_theme_font() {
    let file = litchi_ops::create(FileFormat::Xlsb)
        .unwrap()
        .set("/Sheet1/A1", wire(&[("value", "x"), ("font.size", "20")]))
        .unwrap();
    assert!(
        fonts(&file)
            .iter()
            .all(|(_, details)| *details == [2, 0, 2])
    );
    let same = file
        .set(
            "/Sheet1/A1",
            Props::new().with(Key::wire("font.name"), "Calibri"),
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
}
