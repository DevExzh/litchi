//! A new font name replaces the theme font of a cell or a run.

use super::super::{FileFormat, prop};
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

/// Fonts that follow the theme get its new name, so that the old name is a
/// change again and `get` reports what Excel shows.
#[test]
fn a_changed_theme_font_renames_the_fonts_that_follow_it() {
    let file = litchi_ops::create(FileFormat::Xlsb)
        .unwrap()
        .edit(|tx| {
            tx.set("/Sheet1/A1", wire(&[("value", "x"), ("bold", "true")]))?;
            tx.set("/Sheet1/A2", wire(&[("font.name", "Arial")]))
        })
        .unwrap();
    let edit = file
        .file()
        .edit(|tx| tx.set("/", wire(&[("theme.font.minor.latin", "Georgia")])))
        .unwrap();
    let changed = edit.file();
    assert!(
        fonts(changed)
            .iter()
            .all(|font| *font == ("Georgia".to_owned(), [0, 0, 2])
                || *font == ("Arial".to_owned(), [0, 0, 0]))
    );
    assert_eq!(
        prop(changed, "/Sheet1/A1", "font.name").as_deref(),
        Some("Georgia")
    );
    let named = changed
        .set("/Sheet1/A1", wire(&[("font.name", "Calibri")]))
        .unwrap();
    assert!(fonts(&named).contains(&("Calibri".to_owned(), [0, 0, 0])));
    let undone = edit.patch().inverse().apply(changed).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), file.file().to_bytes().unwrap());
}

/// A file can hold a name that the theme font hides.
#[test]
fn a_name_that_the_theme_hides_is_written() {
    let file = litchi_ops::create(FileFormat::Xlsb).unwrap();
    let mut package = litchi_opc::OpcPackage::from_vec(
        file.to_bytes().unwrap(),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap();
    let uri = litchi_opc::PackURI::new("/xl/theme/theme1.xml").unwrap();
    let theme = String::from_utf8(package.get_part(&uri).unwrap().blob().to_vec()).unwrap();
    let changed = theme.replace("typeface=\"Calibri\"", "typeface=\"Georgia\"");
    assert_ne!(changed, theme);
    package
        .get_part_mut(&uri)
        .unwrap()
        .set_blob(changed.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    let file = litchi_ops::open_bytes(bytes).unwrap();
    let named = file
        .set("/Sheet1/A1", wire(&[("font.name", "Calibri")]))
        .unwrap();
    assert!(fonts(&named).contains(&("Calibri".to_owned(), [0, 0, 0])));
}
