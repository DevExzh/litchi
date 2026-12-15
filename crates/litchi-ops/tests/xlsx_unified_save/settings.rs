use super::*;
use litchi_ops::{BatchMode, ElementKind, Key, NewNode, Props};

fn settings() -> Props<'static> {
    Props::new()
        .with(Key::wire("workbook.date1904"), true)
        .with(Key::wire("firstSheet"), 0)
        .with(Key::wire("calc.mode"), "autoExceptTables")
        .with(Key::wire("extended.application"), "Model & Δ")
        .with(Key::wire("extended.pages"), 0)
        .with(Key::wire("extended.words"), 34)
        .with(Key::wire("extended.characters"), i32::MAX)
        .with(Key::wire("extended.totalTime"), 72)
}

fn check(file: &File) {
    let root = file.root().unwrap();
    let values: std::collections::BTreeMap<_, _> = root
        .view()
        .format()
        .unwrap()
        .map(|prop| (prop.key(), prop.to_string()))
        .collect();
    for (name, value) in settings().iter() {
        assert_eq!(values[name.as_str()], value.to_string(), "{name:?}");
    }
}

#[test]
fn settings_round_trip_with_unchanged_members_and_reversible_history() {
    let bytes = modify(
        &create(FileFormat::Xlsx).unwrap().to_bytes().unwrap(),
        |parts| {
            for name in ["_rels/.rels", "[Content_Types].xml"] {
                let xml = parts.get_mut(name).unwrap();
                let at = xml.rfind("</").unwrap();
                xml.insert_str(at, "<!--retain-->");
            }
        },
    );
    for eager in [true, false] {
        let file = open_bytes_owner(bytes.clone(), eager);
        let commit = file
            .edit(|edit| {
                edit.set("/", settings())?;
                Ok(())
            })
            .unwrap();
        let after = commit.file();
        check(after);
        let saved = after.to_bytes().unwrap();
        for name in [
            "xl/worksheets/sheet1.xml",
            "xl/styles.xml",
            "xl/_rels/workbook.xml.rels",
        ] {
            assert_eq!(member(&saved, name), member(&bytes, name), "{name}");
        }
        for name in ["_rels/.rels", "[Content_Types].xml"] {
            assert!(
                String::from_utf8(member(&saved, name))
                    .unwrap()
                    .contains("<!--retain-->")
            );
        }
        check(&commit.patch().apply(&file).unwrap());
        let restored = commit.patch().inverse().apply(after).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), bytes);
        let reopened = open_bytes_owner(saved.clone(), eager);
        check(&reopened);
        assert_eq!(
            reopened.set("/", settings()).unwrap().to_bytes().unwrap(),
            saved
        );
        let alias = reopened
            .set(
                "/",
                Props::new()
                    .with(Key::wire("calcmode"), "manual")
                    .with(Key::wire("date1904"), false),
            )
            .unwrap();
        let changed =
            String::from_utf8(member(&alias.to_bytes().unwrap(), "xl/workbook.xml")).unwrap();
        assert!(changed.contains("calcMode=\"manual\"") && changed.contains("date1904=\"0\""));
    }
}

#[test]
fn settings_dump_follows_the_sheet_catalog_and_replays() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/",
            NewNode::new(ElementKind::Sheet).prop(Key::wire("name"), "Other"),
        )
        .unwrap()
        .file
        .set("/", settings())
        .unwrap()
        .set("/", Props::new().with(Key::wire("firstSheet"), 1))
        .unwrap();
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty());
    let props = dump.items().last().unwrap().props.as_ref().unwrap();
    assert_eq!(props.len(), 8);
    let replay = create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
}

#[test]
fn invalid_settings_refuse_every_assignment() {
    let file = create(FileFormat::Xlsx).unwrap();
    let bytes = file.to_bytes().unwrap();
    for (key, bad) in [
        ("extended.pages", "-1"),
        ("extended.words", "2147483648"),
        ("extended.characters", "1.5"),
        ("extended.totalTime", "-1"),
        ("workbook.date1904", "sometimes"),
        ("firstSheet", "1"),
        ("firstSheet", "-1"),
        ("calc.mode", "slow"),
    ] {
        let error = file
            .set(
                "/",
                Props::new()
                    .with(Key::wire("extended.application"), "Changed")
                    .with(Key::wire(key), bad),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{key}");
        assert_eq!(error.property_wire(), Some(key));
    }
    assert_eq!(
        file.set("/", settings().with(Key::wire("calcmode"), "auto"))
            .unwrap_err()
            .code(),
        Code::InvalidArgument
    );
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

fn modify(
    bytes: &[u8],
    change: impl FnOnce(&mut std::collections::BTreeMap<String, String>),
) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut parts = std::collections::BTreeMap::new();
    for i in 0..archive.len() {
        let mut file = archive.by_index(i).unwrap();
        let mut text = String::new();
        file.read_to_string(&mut text).unwrap();
        parts.insert(file.name().unwrap().into_owned(), text);
    }
    change(&mut parts);
    zip(&parts
        .iter()
        .map(|(k, v)| (k.as_str(), v.as_bytes()))
        .collect::<Vec<_>>())
}

#[test]
fn shared_parts_and_discarded_relationships_block_equal_and_mixed_sets() {
    let bytes = create(FileFormat::Xlsx)
        .unwrap()
        .set("/", settings())
        .unwrap()
        .to_bytes()
        .unwrap();
    for target in ["../workbook.xml", "../../docProps/app.xml"] {
        for extra in [
            "",
            r#"<Relationship Id="other" Type="urn:test" Target="../styles.xml"/>"#,
        ] {
            let input = modify(&bytes, |parts| {
                parts.insert("xl/worksheets/_rels/sheet1.xml.rels".to_owned(), format!(r#"<Relationships xmlns="{PACKAGE_REL}">{extra}<Relationship Id="other" Type="urn:test" Target="{target}"/></Relationships>"#));
            });
            for eager in [false, true] {
                let file = open_bytes_owner(input.clone(), eager);
                for props in [
                    settings(),
                    Props::new()
                        .with(Key::wire("calc.mode"), "manual")
                        .with(Key::wire("extended.words"), 2),
                ] {
                    let error = file.set("/", props).unwrap_err();
                    assert_eq!(
                        error.code(),
                        Code::UnsupportedCapability,
                        "{target} {error}"
                    );
                }
                assert_eq!(file.to_bytes().unwrap(), input);
            }
        }
    }
}

#[test]
fn opaque_members_survive_attribute_edits_and_block_new_parts_before_commit() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open_bytes_owner(bytes.clone(), eager);
        let error = file.set("/", settings()).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert_eq!(file.to_bytes().unwrap(), bytes);
        let after = file
            .set("/", Props::new().with(Key::wire("calc.mode"), "manual"))
            .unwrap();
        let saved = after.to_bytes().unwrap();
        for name in [
            OPAQUE_MEMBER,
            OPAQUE_NON_PART_MEMBER,
            "docProps/core.xml",
            "xl/worksheets/sheet1.xml",
        ] {
            assert_eq!(member(&saved, name), member(&bytes, name));
        }
    }
}

#[test]
fn conditional_or_hidden_owners_are_refused_even_on_equal_assignments() {
    let bytes = create(FileFormat::Xlsx)
        .unwrap()
        .set("/", settings())
        .unwrap()
        .to_bytes()
        .unwrap();
    for (part, before, replacement) in [
        (
            "xl/workbook.xml",
            "<calcPr",
            r#"<x:calcPr xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/ma&#105;n" calcMode="auto"/><calcPr"#,
        ),
        (
            "xl/workbook.xml",
            "<bookViews>",
            r#"<bookViews><m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice xmlns:v="urn:v" Requires="v"><workbookView firstSheet="0"/></m:Choice><m:Fallback/></m:AlternateContent>"#,
        ),
        (
            "docProps/app.xml",
            "<Application>",
            "<Application><!--owner-->",
        ),
        (
            "docProps/app.xml",
            "<Pages>",
            r#"<Pages xmlns:v="urn:v" v:keep="x">"#,
        ),
    ] {
        let input = modify(&bytes, |parts| {
            let xml = parts.get_mut(part).unwrap();
            assert!(xml.contains(before));
            *xml = xml.replacen(before, replacement, 1);
        });
        for eager in [false, true] {
            let file = open_bytes_owner(input.clone(), eager);
            let error = file.set("/", settings()).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability, "{part} {error}");
            assert_eq!(file.to_bytes().unwrap(), input);
        }
    }
}
