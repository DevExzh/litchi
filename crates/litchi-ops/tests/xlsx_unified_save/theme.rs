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

#[test]
fn missing_theme_uses_excel_defaults_except_for_the_selected_slot() {
    let blank = create(FileFormat::Xlsx).unwrap();
    for (key, requested) in [
        ("theme.color.accent1", "#1177AA"),
        ("theme.font.major.latin", "Georgia"),
    ] {
        let file = blank
            .set("/", Props::from_wire([(key, requested)]))
            .unwrap();
        let values: std::collections::BTreeMap<_, _> = file
            .root()
            .unwrap()
            .view()
            .format()
            .unwrap()
            .map(|p| (p.key(), p.to_string()))
            .collect();
        for (slot, rgb) in [
            ("dk1", "000000"),
            ("lt1", "FFFFFF"),
            ("dk2", "0E2841"),
            ("lt2", "E8E8E8"),
            ("accent1", "156082"),
            ("accent2", "E97132"),
            ("accent3", "196B24"),
            ("accent4", "0F9ED5"),
            ("accent5", "A02B93"),
            ("accent6", "4EA72E"),
            ("hlink", "467886"),
            ("folHlink", "96607D"),
        ] {
            let prop = format!("theme.color.{slot}");
            let expected = if prop == key {
                requested.to_owned()
            } else {
                format!("#{rgb}")
            };
            assert_eq!(values[prop.as_str()], expected, "{slot}");
        }
        assert_eq!(
            values["theme.font.major.latin"],
            if key.ends_with("latin") {
                requested
            } else {
                "Aptos Display"
            }
        );
        assert_eq!(values["theme.font.minor.latin"], "Aptos Narrow");
    }
}

#[test]
fn warning_skips_only_the_unknown_theme_key() {
    use litchi_ops::{
        BatchItem,
        batch::{Options, Unsupported},
    };
    let opts = Options::new().unsupported(Unsupported::Warn);
    for mut fields in [
        [
            ("theme.color.accent1", "#1177AA"),
            ("ThEmE.notASlot", "invalid"),
        ],
        [
            ("theme.font.minor.latin", "Arial"),
            ("theme.color.accent7", "invalid"),
        ],
    ] {
        let [(key, value), (unknown, _)] = fields;
        for _ in 0..2 {
            let file = create(FileFormat::Xlsx).unwrap();
            let mut item = BatchItem::new("set");
            item.path = Some("/".into());
            item.props = Some(Props::from_wire(fields));
            let outcome = file.apply_with(item, &opts).unwrap();
            assert_eq!(outcome.value().warnings.len(), 1);
            assert_eq!(outcome.value().warnings[0].property_wire(), Some(unknown));
            assert!(
                outcome
                    .file()
                    .root()
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .any(|p| p.key() == key && p.to_string() == value)
            );
            fields.reverse();
        }
    }
}
