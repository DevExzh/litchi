//! Replay should preserve customizations already present on the destination.
use super::{BatchMode, File, blank, modify, parts, sample};
use litchi_ops::{BatchItem, ItemResult, Key, NewNode, Props};

const BOTH: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];
const STYLES: &str = "word/styles.xml";
const MAIN: &str = "word/document.xml";

fn xml(file: &File, part: &str) -> String {
    String::from_utf8(parts(file, part).pop().unwrap()).unwrap()
}

fn checked(file: &File, items: &[BatchItem<'_>], mode: BatchMode) -> (File, Vec<String>) {
    let change = file.batch(items, mode).unwrap();
    let mut warnings = vec![];
    for result in change.value() {
        let ItemResult::Applied(applied) = result else {
            panic!("{result:?}")
        };
        warnings.extend(applied.warnings.iter().map(|w| w.message().to_owned()));
    }
    let original = change.patch().inverse().apply(change.file()).unwrap();
    assert_eq!(file.to_bytes().unwrap(), original.to_bytes().unwrap());
    (
        litchi_ops::open_bytes(change.file().to_bytes().unwrap()).unwrap(),
        warnings,
    )
}

#[test]
fn word_tables_keep_an_existing_font_language_normal_and_custom_styles() {
    let dump = sample("microsoft-office/word/word-tables-layout.docx")
        .dump()
        .unwrap();
    let own = blank()
        .add(
            "/styles",
            NewNode::wire("style").prop(Key::wire("id"), "Brand"),
        )
        .unwrap()
        .file;
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("brand.dotx");
    let options = litchi_ops::CreateOptions::new().flavor(litchi_ops::Flavor::Template);
    litchi_ops::create_with(litchi_core::FileFormat::Docx, &options)
        .unwrap()
        .add(
            "/styles",
            NewNode::wire("style").prop(Key::wire("id"), "Brand"),
        )
        .unwrap()
        .file
        .save_as(&path)
        .unwrap();
    let (template, _) = File::from_template(&path).unwrap();
    let other_prefix = modify(&own, STYLES, |s| {
        s.replace("xmlns:w=", "xmlns:q=").replace("w:", "q:")
    });
    for target in [
        blank()
            .set("/", Props::from_wire([("docDefaults.font", "Georgia")]))
            .unwrap(),
        blank()
            .set("/", Props::from_wire([("locale", "de-DE")]))
            .unwrap(),
        blank()
            .set("/styles/Normal", Props::from_wire([("color", "FF0000")]))
            .unwrap(),
        own,
        template,
        other_prefix,
    ] {
        let before = xml(&target, STYLES);
        for mode in BOTH {
            let (file, warnings) = checked(&target, dump.items(), mode);
            let styles = xml(&file, STYLES);
            assert!(styles.starts_with(before.rsplit_once("</").unwrap().0));
            assert!(file.get("/styles/TableGrid").is_ok());
            assert_eq!(xml(&file, MAIN).matches("</w:tbl>").count(), 2);
            if before.contains("FF0000") {
                assert_eq!(
                    warnings.iter().filter(|w| w.contains("'Normal'")).count(),
                    1
                );
            }
        }
    }
}

#[test]
fn a_same_named_table_style_stays_and_is_reported_once() {
    let file = super::styles::styled();
    let changed = modify(&file, STYLES, |xml| xml.replace("FFD520", "22DD00"));
    let target = modify(&blank(), STYLES, |_| xml(&changed, STYLES));
    let dump = file.dump().unwrap();
    for mode in BOTH {
        let (result, warnings) = checked(&target, dump.items(), mode);
        assert!(parts(&result, STYLES) == parts(&target, STYLES));
        assert_eq!(
            warnings.iter().filter(|w| w.contains("'Report'")).count(),
            1
        );
        assert_eq!(result.text().unwrap(), file.text().unwrap());
    }
}

#[test]
fn missing_defaults_are_copied_but_a_custom_theme_is_preserved() {
    let target = modify(&blank(), STYLES, |s| {
        let start = s.find("<w:docDefaults>").unwrap();
        let end = s.find("</w:docDefaults>").unwrap() + "</w:docDefaults>".len();
        format!("{}{}", &s[..start], &s[end..])
    });
    let target = modify(&target, "word/theme/theme1.xml", |s| {
        s.replace("Cambria", "Georgia")
    });
    let source = super::styles::styled();
    for mode in BOTH {
        let (copy, _) = checked(&target, source.dump().unwrap().items(), mode);
        assert!(xml(&copy, STYLES).contains("<w:docDefaults"));
        assert!(copy.get("/styles/Report").is_ok());
        assert!(parts(&target, "word/theme/theme1.xml") == parts(&copy, "word/theme/theme1.xml"));
    }
}
