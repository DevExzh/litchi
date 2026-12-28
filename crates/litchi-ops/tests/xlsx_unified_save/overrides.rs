use super::{FileFormat, create, member, open_bytes_owner, settings::modify};
use litchi_ops::{Key, Props};

#[test]
fn creating_app_or_theme_reconciles_unused_declarations_and_undo_restores_them() {
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    for (path, mime, key, value) in [
        (
            "docProps/app.xml",
            "extended-properties",
            "extended.application",
            "Kept",
        ),
        (
            "xl/theme/theme1.xml",
            "theme",
            "theme.color.accent1",
            "#FF9900",
        ),
    ] {
        let ty = format!("application/vnd.openxmlformats-officedocument.{mime}+xml");
        for old in [&ty[..], "application/octet-stream"] {
            let input = modify(&blank, |parts| {
                let manifest = parts.get_mut("[Content_Types].xml").unwrap();
                manifest.insert_str(manifest.rfind("</").unwrap(), &format!(r#"<!--keep--><Override PartName="/{path}" ContentType="{old}"/><Override PartName="/unused.xml" ContentType="application/unused"/>"#));
            });
            for eager in [true, false] {
                let file = open_bytes_owner(input.clone(), eager);
                let props = || Props::new().with(Key::wire(key), value);
                let commit = file
                    .edit(|edit| {
                        edit.set("/", props())?;
                        Ok(())
                    })
                    .unwrap();
                let saved = commit.file().to_bytes().unwrap();
                let types = String::from_utf8(member(&saved, "[Content_Types].xml")).unwrap();
                assert!(types.contains("<!--keep-->") && types.contains("application/unused"));
                assert_eq!(types.matches(path).count(), 1);
                assert!(types.contains(&ty));
                let reopened = open_bytes_owner(saved.clone(), eager);
                assert!(reopened.set("/", props()).unwrap().to_bytes().unwrap() == saved);
                let restored = commit.patch().inverse().apply(commit.file()).unwrap();
                assert!(restored.to_bytes().unwrap() == input);
            }
        }
    }
}

#[test]
fn mixed_theme_and_title_keep_unrelated_declarations_in_both_orders() {
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    const KEPT: &str =
        r#"<Override PartName="/extra/unused.xml" ContentType="application/test"/><!--original-->"#;
    let input = modify(&blank, |parts| {
        let manifest = parts.get_mut("[Content_Types].xml").unwrap();
        manifest.insert_str(manifest.rfind("</").unwrap(), KEPT);
    });
    for eager in [true, false] {
        let file = open_bytes_owner(input.clone(), eager);
        let mut assignments = [("theme.color.accent1", "#123456"), ("title", "Kept")];
        for _ in 0..2 {
            let mut props = Props::new();
            for (key, value) in assignments {
                props.push(Key::wire(key), value);
            }
            let commit = file
                .edit(|edit| {
                    edit.set("/", props)?;
                    Ok(())
                })
                .unwrap();
            let saved = commit.file().to_bytes().unwrap();
            let xml = |name| String::from_utf8(member(&saved, name)).unwrap();
            assert!(xml("[Content_Types].xml").contains(KEPT));
            assert!(xml("docProps/core.xml").contains(">Kept<"));
            assert!(xml("xl/theme/theme1.xml").contains("123456"));
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert!(restored.to_bytes().unwrap() == input);
            assignments.reverse();
        }
    }
}

const APP: &str = "application/vnd.openxmlformats-officedocument.extended-properties+xml";
const TYPES: &str = "[Content_Types].xml";

fn declared(blank: &[u8], mapping: &str) -> Vec<u8> {
    modify(blank, |parts| {
        let types = parts.get_mut(TYPES).unwrap();
        types.insert_str(types.rfind("</").unwrap(), mapping);
    })
}

#[test]
fn generated_override_spellings_allow_application_creation() {
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let mut case = 0usize;
    for space in ["", " ", "\t", "\n", "\r", " \r\n\t"] {
        let gap = if space.is_empty() { " " } else { space };
        for (name_quote, type_quote) in [("'", "'"), ("\"", "\""), ("'", "\""), ("\"", "'")] {
            for reversed in [false, true] {
                for prefix in ["", "ct:"] {
                    let tag = format!("{prefix}Override");
                    let ns = if prefix.is_empty() {
                        ""
                    } else {
                        "xmlns:ct='http://schemas.openxmlformats.org/package/2006/content-types' "
                    };
                    for body in [
                        None,
                        Some(""),
                        Some(" \n\t"),
                        Some("<!--inner-->"),
                        Some("<?keep this?>"),
                        Some("<![CDATA[ ]]>"),
                        Some("&#32;&#x9;"),
                        Some(" \n<!--before--><?data x?><![CDATA[ ]]>&#x20;"),
                    ] {
                        let end = body.map_or_else(
                            || "/>".to_owned(),
                            |body| format!(">{body}</{tag}{space}>"),
                        );
                        for (name, ty) in [
                            ("docProps/app.xml", APP),
                            ("docProps/app.xml", "application/old"),
                            ("other.xml", "application/other"),
                        ] {
                            let path = format!(
                                "PartName{space}={space}{name_quote}&#47;{name}{name_quote}"
                            );
                            let mime = format!(
                                "ContentType{space}={space}{type_quote}{}{type_quote}",
                                ty.replace('/', "&#x2f;")
                            );
                            let (a, b) = if reversed { (mime, path) } else { (path, mime) };
                            let mapping = format!("<{tag}{gap}{ns}{a}{gap}{b}{space}{end}");
                            check_mapping(&blank, &mapping, ty, case.is_multiple_of(2));
                            case += 1;
                        }
                    }
                }
            }
        }
    }
    assert_eq!(case, 2304);
}

fn check_mapping(blank: &[u8], mapping: &str, ty: &str, eager: bool) {
    let bytes = declared(blank, &format!("<!--outside-->{mapping}"));
    let file = open_bytes_owner(bytes, eager);
    let saved = file
        .set(
            "/",
            Props::new().with(Key::wire("extended.application"), "Kept"),
        )
        .and_then(|edited| edited.to_bytes())
        .unwrap_or_else(|e| panic!("{mapping:?}: {e}"));
    let types = String::from_utf8(member(&saved, TYPES)).unwrap();
    assert!(types.contains("<!--outside-->"), "{mapping:?}");
    if ty != "application/old" {
        assert!(types.contains(mapping), "{mapping:?}");
    } else {
        assert!(
            types.contains(APP) && !types.contains("&#x2f;old"),
            "{mapping:?}"
        );
    }
    assert!(
        String::from_utf8(member(&saved, "docProps/app.xml"))
            .unwrap()
            .contains(">Kept<")
    );
}

#[test]
fn an_unspliceable_manifest_falls_back_to_typed_creation() {
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    // Unused namespace bindings with character references are legal XML,
    // but the source splice validator requires literal namespace bindings.
    for (name, key, value) in [
        ("docProps/app.xml", "extended.application", "Kept"),
        ("xl/theme/theme1.xml", "theme.color.accent1", "#123456"),
    ] {
        for part in [name, "other.xml"] {
            let input = declared(
                &blank,
                &format!(
                    "<Override xmlns:extra='urn:extra&#49;' PartName='/{part}' ContentType='application/old'/>"
                ),
            );
            for eager in [true, false] {
                let file = open_bytes_owner(input.clone(), eager);
                let saved = file
                    .set("/", Props::new().with(Key::wire(key), value))
                    .unwrap()
                    .to_bytes()
                    .unwrap();
                assert!(
                    String::from_utf8(member(&saved, name))
                        .unwrap()
                        .contains(value.trim_start_matches('#'))
                );
            }
        }
    }
}
