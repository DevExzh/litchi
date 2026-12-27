//! Excel shows its own theme if the workbook names a default theme version.

use super::settings::modify;
use super::*;
use litchi_ops::{Key, Props};

fn version(file: &File) -> Option<String> {
    let xml = String::from_utf8(member(&file.to_bytes().unwrap(), "xl/workbook.xml")).unwrap();
    let (_, rest) = xml.split_once(" defaultThemeVersion=\"")?;
    Some(rest.split_once('"').unwrap().0.to_owned())
}

#[test]
fn a_changed_theme_replaces_the_default_theme() {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../test-data/");
    let set = |key, value: &str| Props::new().with(Key::wire(key), value.to_owned());
    for (name, stored) in [
        (
            "libreoffice-core/sc/qa/unit/data/xlsx/NamedSheetViews.xlsx",
            None,
        ),
        (
            "libreoffice-core/sc/qa/unit/data/xlsx/shared-formula/basic.xlsx",
            Some("124226"),
        ),
        (
            "libreoffice-core/sc/qa/unit/data/xlsx/dataValidity.xlsx",
            Some("153222"),
        ),
        ("ooxml/xlsx/StructuredReferences.xlsx", Some("164011")),
        (
            "libreoffice-core/chart2/qa/extras/data/xlsx/boxWhisker.xlsx",
            Some("166925"),
        ),
        (
            "microsoft-office/excel/excel-conditional-drawings.xlsx",
            Some("202300"),
        ),
    ] {
        let bytes = std::fs::read(format!("{root}{name}")).unwrap();
        for eager in [true, false] {
            let file = open_bytes_owner(bytes.clone(), eager);
            assert_eq!(version(&file).as_deref(), stored, "{name}");
            for (key, value) in [
                ("theme.color.accent1", "#1177AA"),
                ("theme.font.minor.latin", "Georgia"),
            ] {
                let old = file
                    .get("/")
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .find(|prop| prop.key() == key)
                    .unwrap()
                    .to_string();
                let same = file.set("/", set(key, &old)).unwrap();
                assert_eq!(same.to_bytes().unwrap(), bytes, "{name}");
                let edit = file.edit(|tx| tx.set("/", set(key, value))).unwrap();
                assert_eq!(version(edit.file()), None, "{name}");
                assert_eq!(
                    edit.patch().apply(&file).unwrap().to_bytes().unwrap(),
                    edit.file().to_bytes().unwrap()
                );
                let undone = edit.patch().inverse().apply(edit.file()).unwrap();
                assert_eq!(undone.to_bytes().unwrap(), bytes, "{name}");
            }
        }
    }
}

#[test]
fn first_color_or_font_installs_a_reversible_theme() {
    use litchi_ops::BatchMode;
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let input = modify(&blank, |parts| {
        assert!(!parts.contains_key("xl/theme/theme1.xml"));
        for part in ["xl/_rels/workbook.xml.rels", "[Content_Types].xml"] {
            let xml = parts.get_mut(part).unwrap();
            xml.insert_str(xml.rfind("</").unwrap(), "<!--keep-->");
        }
    });
    for eager in [true, false] {
        let file = open_bytes_owner(input.clone(), eager);
        for (key, value) in [
            ("theme.color.accent1", "#4472C4"),
            ("theme.font.major.latin", "Georgia"),
        ] {
            let props = || Props::new().with(Key::wire(key), value);
            let tx = file.edit(|edit| edit.set("/", props())).unwrap();
            let saved = tx.file().to_bytes().unwrap();
            let reopened = open_bytes_owner(saved.clone(), eager);
            assert_eq!(
                reopened.set("/", props()).unwrap().to_bytes().unwrap(),
                saved
            );
            assert_eq!(
                tx.patch()
                    .inverse()
                    .apply(tx.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                input
            );
            for part in ["xl/styles.xml", "xl/worksheets/sheet1.xml"] {
                assert_eq!(member(&saved, part), member(&input, part));
            }
            for part in ["xl/_rels/workbook.xml.rels", "[Content_Types].xml"] {
                let xml = String::from_utf8(member(&saved, part)).unwrap();
                assert!(xml.contains("<!--keep-->") && xml.contains("theme/theme1.xml"));
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let dump = reopened.dump().unwrap();
                let replay = create(FileFormat::Xlsx)
                    .unwrap()
                    .batch(dump.items(), mode)
                    .unwrap();
                assert!(
                    replay
                        .file()
                        .root()
                        .unwrap()
                        .view()
                        .format()
                        .unwrap()
                        .any(|p| p.key() == key && p.to_string() == value)
                );
            }
        }
    }
}

#[test]
fn theme_replay_uses_the_manifest_after_sheet_creation() {
    use litchi_ops::{BatchMode, ElementKind, NewNode};
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let file = open_bytes_owner(blank.clone(), false)
        .add(
            "/",
            NewNode::new(ElementKind::Sheet).prop(Key::wire("name"), "Second"),
        )
        .unwrap()
        .file
        .set(
            "/",
            Props::new().with(Key::wire("theme.color.accent1"), "#1177AA"),
        )
        .unwrap();
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = open_bytes_owner(blank.clone(), false)
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    }
}
