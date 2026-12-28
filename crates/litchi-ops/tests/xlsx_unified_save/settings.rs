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
        .set(
            "/",
            Props::new()
                .with(Key::wire("firstSheet"), 1)
                .with(Key::wire("calc.iterateCount"), 77),
        )
        .unwrap();
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty());
    let late = dump.items().last().unwrap().props.as_ref().unwrap();
    assert_eq!(late.len(), 9);
    assert!(late.get(Key::wire("firstSheet")).is_some());
    assert!(late.get(Key::wire("calc.mode")).is_some());
    assert!(late.get(Key::wire("calc.iterateCount")).is_some());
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

pub(super) fn modify(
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

const THEME: &str = "xl/theme/theme1.xml";
const BOOK_LINKS: &str = "xl/_rels/workbook.xml.rels";

fn policy() -> Props<'static> {
    Props::new()
        .with(Key::wire("calc.iterate"), true)
        .with(Key::wire("calc.iterateCount"), 77)
        .with(Key::wire("calc.iterateDelta"), "0.125")
        .with(Key::wire("calc.fullPrecision"), false)
        .with(Key::wire("theme.color.accent1"), "#1177AA")
        .with(Key::wire("theme.color.accent2"), "#221133")
        .with(Key::wire("theme.color.accent3"), "#334455")
        .with(Key::wire("theme.color.accent4"), "#445566")
        .with(Key::wire("theme.color.accent5"), "#556677")
        .with(Key::wire("theme.color.accent6"), "#667788")
        .with(Key::wire("theme.color.hlink"), "#778899")
        .with(Key::wire("theme.color.folHlink"), "#8899AA")
}

#[test]
fn calculation_and_theme_batch_is_exact_and_reversible() {
    let input = modify(
        &with_theme(&create(FileFormat::Xlsx).unwrap().to_bytes().unwrap()),
        |parts| {
            for member in [BOOK_LINKS, "[Content_Types].xml"] {
                let xml = parts.get_mut(member).unwrap();
                xml.insert_str(xml.rfind("</").unwrap(), "<!--preserve-->");
            }
        },
    );
    for eager in [false, true] {
        let file = open_bytes_owner(input.clone(), eager);
        let edit = file
            .edit(|edit| {
                edit.set(
                    "/",
                    policy()
                        .with(Key::wire("calc.mode"), "manual")
                        .with(Key::wire("extended.words"), 38),
                )?;
                Ok(())
            })
            .unwrap();
        let saved = edit.file().to_bytes().unwrap();
        for name in ["xl/styles.xml", "xl/worksheets/sheet1.xml"] {
            assert_eq!(member(&input, name), member(&saved, name));
        }
        for name in [BOOK_LINKS, "[Content_Types].xml"] {
            assert!(
                String::from_utf8(member(&saved, name))
                    .unwrap()
                    .contains("<!--preserve-->")
            );
        }
        let again = open_bytes_owner(saved.clone(), eager);
        let root = again.root().unwrap();
        let values: std::collections::BTreeMap<_, _> = root
            .view()
            .format()
            .unwrap()
            .map(|p| (p.key(), p.to_string()))
            .collect();
        for (key, value) in policy().iter() {
            assert_eq!(values[key.as_str()], value.to_string());
        }
        assert_eq!(values["calc.mode"], "manual");
        assert_eq!(values["extended.words"], "38");
        assert_eq!(again.set("/", policy()).unwrap().to_bytes().unwrap(), saved);
        let dump = again.dump().unwrap();
        assert!(dump.warnings().is_empty());
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
        let applied = edit.patch().apply(&file).unwrap();
        assert_eq!(applied.to_bytes().unwrap(), saved);
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(&applied)
                .unwrap()
                .to_bytes()
                .unwrap(),
            input
        );
    }
}

#[test]
fn invalid_calculation_or_theme_is_atomic() {
    let file = create(FileFormat::Xlsx).unwrap();
    let too_long = "界".repeat(257);
    for (key, invalid) in [
        ("theme.font.major.latin", ""),
        ("theme.font.minor.latin", too_long.as_str()),
        ("theme.font.minor.eastAsia", "A\tB"),
        ("theme.font.major.eastAsia", "A\u{ffff}"),
        ("calc.iterateCount", "0"),
        ("calc.iterateCount", "32768"),
        ("calc.iterateCount", "-1"),
        ("calc.iterateDelta", "-0.001"),
        ("calc.iterateDelta", "NaN"),
        ("calc.iterateDelta", "inf"),
        ("calc.iterate", "sometimes"),
        ("calc.fullPrecision", "nope"),
        ("theme.color.accent1", "accent2"),
        ("theme.color.accent2", "#12345678"),
        ("theme.color.hlink", "red+tint40"),
        ("theme.color.folHlink", "#FFFFFF00"),
    ] {
        let error = file
            .set("/", settings().with(Key::wire(key), invalid))
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{key} {invalid}");
        assert_eq!(error.property_wire(), Some(key));
    }
    assert_eq!(
        file.set("/", policy().with(Key::wire("iterate"), false))
            .unwrap_err()
            .code(),
        Code::InvalidArgument
    );
}

#[test]
fn hidden_or_duplicate_slots_and_shared_parts_block_equal_writes() {
    let original = themed().set("/", policy()).unwrap().to_bytes().unwrap();
    for (part, before, replacement) in [
        (
            THEME,
            "<a:accent1>",
            "<a:accent1><a:srgbClr val='1177AA'/></a:accent1><a:accent1>",
        ),
        (
            THEME,
            "</a:theme>",
            "<a:extLst><a:ext uri='x'><a:accent1/></a:ext></a:extLst></a:theme>",
        ),
        (THEME, "<a:accent1>", "<a:accent1><a:srgbClr val='1177AA'/>"),
        (
            THEME,
            "<a:accent1>",
            "<a:accent1><mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'><mc:Choice Requires='a'><a:srgbClr val='1177AA'/></mc:Choice></mc:AlternateContent>",
        ),
        ("xl/workbook.xml", "<calcPr", "<calcPr iterate='1'/><calcPr"),
        (
            "xl/workbook.xml",
            "</workbook>",
            "<extLst><ext uri='x'><calcPr iterate='0'/></ext></extLst></workbook>",
        ),
        (
            "xl/workbook.xml",
            "</workbook>",
            "<extLst><ext uri='x'><other iterate='0'/></ext></extLst></workbook>",
        ),
        (
            BOOK_LINKS,
            "</Relationships>",
            r#"<Relationship Id="another" Target="theme/theme1.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"/></Relationships>"#,
        ),
    ] {
        let input = modify(&original, |parts| {
            let xml = parts.get_mut(part).unwrap();
            assert!(xml.contains(before));
            *xml = xml.replacen(before, replacement, 1);
        });
        for eager in [false, true] {
            let file = open_bytes_owner(input.clone(), eager);
            assert_eq!(
                file.set("/", policy().with(Key::wire("extended.pages"), 99))
                    .unwrap_err()
                    .code(),
                Code::UnsupportedCapability,
                "{replacement}"
            );
            assert_eq!(file.to_bytes().unwrap(), input);
        }
    }
}

#[test]
fn dangling_or_discarded_relationship_does_not_acquire_a_new_theme() {
    for (file, code) in [
        (create(FileFormat::Xlsx).unwrap(), Code::UnsupportedProperty),
        (
            themed().set("/", policy()).unwrap(),
            Code::UnsupportedCapability,
        ),
    ] {
        for extra in [
            "",
            r#"<Relationship Id="other" Type="urn:r" Target="../styles.xml"/>"#,
        ] {
            let input = modify(&file.to_bytes().unwrap(), |parts| {
                parts.insert("xl/worksheets/_rels/sheet1.xml.rels".into(),format!(r#"<Relationships xmlns="{PACKAGE_REL}">{extra}<Relationship Id="other" Type="urn:r" Target="../theme/theme1.xml"/></Relationships>"#));
            });
            for eager in [false, true] {
                let file = open_bytes_owner(input.clone(), eager);
                // A discarded duplicate blocks the calculation keys before
                // the edit reaches the missing theme.
                let expected = if extra.is_empty() {
                    code
                } else {
                    Code::UnsupportedCapability
                };
                assert_eq!(file.set("/", policy()).unwrap_err().code(), expected);
                assert_eq!(file.to_bytes().unwrap(), input);
            }
        }
    }
}

#[test]
fn normalized_rgb_equality_keeps_source_lexical_form() {
    let original = themed().set("/", policy()).unwrap().to_bytes().unwrap();
    let input = modify(&original, |parts| {
        let theme = parts.get_mut(THEME).unwrap();
        *theme = theme.replace("1177AA", "&#x20;1177aa  ");
    });
    let file = open_bytes_owner(input.clone(), false);
    assert_eq!(file.set("/", policy()).unwrap().to_bytes().unwrap(), input);
}

#[test]
fn separate_metadata_and_setting_commands_cannot_publish_shared_properties() {
    let source = themed()
        .set(
            "/",
            Props::new()
                .with(Key::wire("title"), "Original")
                .with(Key::wire("extended.company"), "Owner"),
        )
        .unwrap()
        .to_bytes()
        .unwrap();
    for (name, property) in [("core", "title"), ("app", "extended.company")] {
        let input = modify(&source, |parts| {
            parts.insert("xl/worksheets/_rels/sheet1.xml.rels".into(), format!(r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="other" Type="urn:test" Target="../../docProps/{name}.xml"/></Relationships>"#));
        });
        let file = open_bytes_owner(input.clone(), false);
        for setting in [
            Props::new().with(Key::wire("calc.iterate"), true),
            Props::new().with(Key::wire("theme.color.accent2"), "#77AABB"),
        ] {
            for before in [true, false] {
                let error = file
                    .edit(|edit| {
                        let metadata = || Props::new().with(Key::wire(property), "Changed");
                        if before {
                            edit.set("/", metadata())?;
                        }
                        edit.set("/", setting.clone())?;
                        if !before {
                            edit.set("/", metadata())?;
                        }
                        Ok(())
                    })
                    .unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedCapability);
                assert_eq!(file.to_bytes().unwrap(), input);
            }
        }
    }
}

fn themed() -> File {
    open_bytes_owner(
        with_theme(&create(FileFormat::Xlsx).unwrap().to_bytes().unwrap()),
        false,
    )
}

fn with_theme(source: &[u8]) -> Vec<u8> {
    modify(source, |parts| {
        parts.insert(
            THEME.into(),
            litchi_xlsx::package::template::default_theme_xml().into(),
        );
        let types = parts.get_mut("[Content_Types].xml").unwrap();
        types.insert_str(types.rfind("</").unwrap(),r#"<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>"#);
        let links = parts.get_mut(BOOK_LINKS).unwrap();
        links.insert_str(
            links.rfind("</").unwrap(),
            &format!(
                r#"<Relationship Id="palette" Type="{REL}/theme" Target="theme/theme1.xml"/>"#
            ),
        );
    })
}

#[test]
fn prospective_metadata_parts_cannot_acquire_a_second_owner_in_either_order() {
    let source = with_theme(&create(FileFormat::Xlsx).unwrap().to_bytes().unwrap());
    for (name, property) in [
        ("core", "title"),
        ("app", "extended.company"),
        ("custom", "custom.owner"),
    ] {
        let input = modify(&source, |parts| {
            parts.insert("xl/worksheets/_rels/sheet1.xml.rels".into(), format!(r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="other" Type="urn:test" Target="../../docProps/{name}.xml"/></Relationships>"#));
        });
        for eager in [true, false] {
            let file = open_bytes_owner(input.clone(), eager);
            for (key, value) in policy().iter() {
                let command = |props| {
                    let mut item = litchi_ops::BatchItem::new("set");
                    item.path = Some("/".into());
                    item.props = Some(props);
                    item
                };
                let mut items = [
                    command(Props::new().with(Key::wire(key.as_str()), value.clone())),
                    command(Props::new().with(Key::wire(property), "Changed")),
                ];
                for _ in 0..2 {
                    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
                    assert_eq!(
                        error.code(),
                        Code::UnsupportedCapability,
                        "{name} {key:?} {error}"
                    );
                    items.reverse();
                }
            }
            assert_eq!(file.to_bytes().unwrap(), input);
        }
    }
}

fn header_reference(parts: &mut std::collections::BTreeMap<String, String>) {
    let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
    sheet.insert_str(sheet.rfind("</").unwrap(), "<headerFooter><oddHeader>&amp;C&amp;K05+000Heading</oddHeader><oddFooter>&amp;R&amp;K04-025Foot</oddFooter></headerFooter>");
}

#[test]
fn theme_creation_preserves_unrelated_names_and_references() {
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let input = modify(&blank, |parts| {
        header_reference(parts);
        let types = parts.get_mut("[Content_Types].xml").unwrap();
        types.insert_str(types.rfind("</").unwrap(),r#"<!--keep--><Default Extension="jpg" ContentType="image/jpeg"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/octet-stream"/>"#);
        let book = parts.get_mut("xl/workbook.xml").unwrap();
        book.insert_str(
            book.rfind("</").unwrap(),
            r#"<externalReferences><externalReference r:id="rIdTheme&#49;"/></externalReferences>"#,
        );
    });
    for eager in [true, false] {
        let file = open_bytes_owner(input.clone(), eager);
        let result = file.set(
            "/",
            Props::new().with(Key::wire("theme.color.accent1"), "#FF9900"),
        );
        let error = result.unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("theme.color.accent1"));
        assert_eq!(file.to_bytes().unwrap(), input);
    }
}

#[test]
fn existing_theme_changes_only_selected_rgb_and_preserves_all_references() {
    let plain = modify(&themed().to_bytes().unwrap(), |parts| {
        header_reference(parts);
        let styles = parts.get_mut("xl/styles.xml").unwrap();
        *styles = styles.replace("<font/>", r#"<font><color theme="5"/></font>"#);
    });
    let chart = include_bytes!(
        "../../../../test-data/libreoffice-core/chart2/qa/extras/data/xlsx/boxWhisker.xlsx"
    );
    for input in [&plain[..], &chart[..]] {
        let mut original = zip::ZipArchive::new(Cursor::new(input)).unwrap();
        for eager in [false, true] {
            let saved = open_bytes_owner(input.to_vec(), eager)
                .set(
                    "/",
                    Props::new().with(Key::wire("theme.color.accent2"), "#1177AA"),
                )
                .unwrap()
                .to_bytes()
                .unwrap();
            let mut after = zip::ZipArchive::new(Cursor::new(&saved)).unwrap();
            assert_eq!(after.len(), original.len());
            for i in 0..original.len() {
                let mut old = original.by_index(i).unwrap();
                let name = old.name().unwrap().into_owned();
                let mut new = after.by_name(&name).unwrap();
                let mut before = Vec::new();
                let mut current = Vec::new();
                old.read_to_end(&mut before).unwrap();
                new.read_to_end(&mut current).unwrap();
                if name == THEME {
                    let text = std::str::from_utf8(&before).unwrap();
                    let marker = r#"<a:accent2><a:srgbClr val=""#;
                    let start = text.find(marker).unwrap() + marker.len();
                    before[start..start + 6].copy_from_slice(b"1177AA");
                }
                if name == "xl/workbook.xml" {
                    // The theme is no longer the default one of a version.
                    let text = String::from_utf8(before).unwrap();
                    before = text
                        .replace(" defaultThemeVersion=\"166925\"", "")
                        .into_bytes();
                }
                assert_eq!(current, before, "{name}");
            }
        }
    }
}

#[test]
fn dump_warns_about_a_theme_without_opening_its_damaged_payload() {
    let mut damaged = with_theme(&create(FileFormat::Xlsx).unwrap().to_bytes().unwrap());
    // The fixture uses stored ZIP members. Keep its original CRC.
    let start = damaged.windows(6).position(|b| b == b"4472C4").unwrap();
    damaged[start] = b'0';
    for eager in [true, false] {
        let file = open_bytes_owner(damaged.clone(), eager);
        let root = file.root().unwrap();
        assert!(
            root.view()
                .format()
                .unwrap()
                .all(|p| !p.key().starts_with("theme.color."))
        );
        let dump = file.dump().unwrap();
        assert_eq!(dump.warnings().len(), 1);
        assert!(dump.warnings()[0].to_string().contains("palette"));
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
        assert!(
            file.set(
                "/",
                Props::new().with(Key::wire("theme.color.hlink"), "#1177AA")
            )
            .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), damaged);
    }
}

/// Alternating fonts keep these cells in separate native edits. The first
/// value controls how much text every later snapshot must retain.
fn alternating_fonts(book: &File, first_len: usize) -> File {
    use std::fmt::Write as _;

    let input = modify(&book.to_bytes().unwrap(), |parts| {
        let styles = parts.get_mut("xl/styles.xml").unwrap();
        let mut xfs = String::new();
        for font in [1, 2] {
            write!(xfs, r#"<xf numFmtId="0" fontId="{font}" fillId="0" borderId="0" xfId="0" applyFont="1"/>"#).unwrap();
        }
        *styles = styles
            .replace(
                r#"<fonts count="1"><font/></fonts>"#,
                r#"<fonts count="3"><font/><font><b/></font><font><i/></font></fonts>"#,
            )
            .replace(r#"<cellXfs count="1">"#, r#"<cellXfs count="3">"#)
            .replace("</cellXfs>", &format!("{xfs}</cellXfs>"));
        let first = "Z".repeat(first_len);
        let rest = "A".repeat(13_850);
        let mut rows = String::from("<sheetData>");
        for i in 1..=97 {
            let style = 1 + i % 2;
            let text = if i == 1 { &first } else { &rest };
            write!(
                rows,
                r#"<row r="{i}"><c r="A{i}" s="{style}" t="inlineStr">"#
            )
            .unwrap();
            write!(rows, "<is><t>{text}</t></is></c></row>").unwrap();
        }
        rows.push_str("</sheetData>");
        let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
        *sheet = sheet
            .replace("<sheetData/>", &rows)
            .replace(r#"ref="A1""#, r#"ref="A1:A97""#);
    });
    open_bytes_owner(input, false)
}

fn near_budget(book: &File, headroom: usize) -> File {
    // Snapshot overhead depends on enabled formats. Measure the cost of
    // one extra byte in A1 to leave the requested margin. Replay still
    // uses the default limits.
    let blank = create(FileFormat::Xlsx).unwrap();
    let charge = |len| {
        let dump = alternating_fonts(book, len).dump().unwrap();
        blank
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap()
            .diagnostics()
            .snapshot_bytes()
    };
    let limit = litchi_ops::transaction::SemanticLimits::default().max_snapshot_bytes();
    let initial = charge(1024);
    let per_byte = (charge(2048) - initial) / 1024;
    let len = 1024 + (limit - initial - headroom) / per_byte;
    alternating_fonts(book, len)
}

#[test]
fn mode_and_workbook_settings_share_the_last_snapshot() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let mode = || Props::new().with(Key::wire("calc.mode"), "manual");
    let with_tabs = blank
        .add(
            "/",
            NewNode::new(ElementKind::Sheet).prop(Key::wire("name"), "T"),
        )
        .unwrap()
        .file
        .set("/", mode().with(Key::wire("firstSheet"), 1))
        .unwrap();
    let with_app = blank
        .set(
            "/",
            mode().with(Key::wire("extended.application"), "Microsoft Excel"),
        )
        .unwrap();
    for (book, key) in [
        (&with_tabs, "firstSheet"),
        (&with_app, "extended.application"),
    ] {
        let dump = near_budget(book, 4096).dump().unwrap();
        assert!(dump.warnings().is_empty());
        assert_eq!(
            dump.items()
                .iter()
                .filter(|i| i.path.as_deref() == Some("/"))
                .count(),
            1
        );
        let last = dump.items().last().unwrap().props.as_ref().unwrap();
        assert!(last.get(Key::wire(key)).is_some());
        assert!(last.get(Key::wire("calc.mode")).is_some());
        let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let limit = litchi_ops::transaction::SemanticLimits::default().max_snapshot_bytes();
        assert!(limit - replay.diagnostics().snapshot_bytes() < 8192);
        let reopened = open_bytes_owner(replay.file().to_bytes().unwrap(), true);
        assert_eq!(reopened.dump().unwrap().items(), dump.items());
    }
}

#[test]
fn calculation_mode_and_iteration_share_one_workbook_patch_after_a_formula() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let formula = blank
        .set(
            "/sheet[1]/A1",
            Props::new().with(Key::wire("formula"), "1+2"),
        )
        .unwrap();
    for app in [false, true] {
        let mut mode = Props::new().with(Key::wire("calc.mode"), "manual");
        if app {
            mode.push(Key::wire("extended.application"), "Spreadsheet");
        }
        let original = formula.set("/", mode.clone()).unwrap().dump().unwrap();
        let expected = blank.batch(original.items(), BatchMode::Atomic).unwrap();
        let combined = formula
            .set(
                "/",
                mode.with(Key::wire("calc.iterate"), true)
                    .with(Key::wire("calc.iterateCount"), 7)
                    .with(Key::wire("calc.iterateDelta"), "0.5")
                    .with(Key::wire("calc.fullPrecision"), false),
            )
            .unwrap()
            .dump()
            .unwrap();
        assert!(combined.warnings().is_empty());
        assert_eq!(combined.items().len(), original.items().len());
        let replay = blank.batch(combined.items(), BatchMode::Atomic).unwrap();
        assert_eq!(
            replay.diagnostics().snapshot_bytes(),
            expected.diagnostics().snapshot_bytes()
        );
        let reopened = open_bytes_owner(replay.file().to_bytes().unwrap(), true);
        assert_eq!(reopened.dump().unwrap().items(), combined.items());
    }
}

#[test]
fn iteration_alone_warns_when_the_extra_snapshot_would_exceed_the_budget() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let iterative = near_budget(&blank, 4096)
        .set("/", Props::new().with(Key::wire("calc.iterate"), true))
        .unwrap();
    let dump = iterative.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    assert!(dump.warnings()[0].to_string().contains("snapshot"));
    assert_eq!(dump.items().len(), 99);
    assert!(dump.items().iter().all(|i| i.path.as_deref() != Some("/")));
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let reopened = open_bytes_owner(replay.file().to_bytes().unwrap(), true);
    assert_eq!(reopened.dump().unwrap().items(), dump.items());
}

#[test]
fn standalone_iteration_precedes_formula_and_fill_runs_without_an_estimate() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let book = near_budget(&blank, 512 * 1024);
    for (range, key, value) in [
        ("/sheet[1]/A93:A97", "formula", "LEN(A1)"),
        ("/sheet[1]/A1:A97", "fill", "#FFCC00"),
    ] {
        let source = book
            .set(range, Props::new().with(Key::wire(key), value))
            .unwrap()
            .set("/", Props::new().with(Key::wire("calc.iterate"), true))
            .unwrap();
        let dump = source.dump().unwrap();
        assert!(dump.warnings().is_empty());
        let items = dump.items();
        assert_eq!(items[1].path.as_deref(), Some("/"));
        assert!(
            items[1]
                .props
                .as_ref()
                .unwrap()
                .get(Key::wire("calc.iterate"))
                .is_some()
        );
        assert!(items.iter().any(|item| {
            item.props
                .as_ref()
                .is_some_and(|props| props.get(Key::wire(key)).is_some())
        }));

        // The standalone command fits before the cells grow the worksheet.
        // At the end it would retain both full workbook images.
        let mut late = items.to_vec();
        late[1..].rotate_left(1);
        assert_eq!(
            blank.batch(&late, BatchMode::Atomic).unwrap_err().code(),
            Code::LimitExceeded
        );

        let replay = blank.batch(items, BatchMode::Atomic).unwrap();
        let reopened = open_bytes_owner(replay.file().to_bytes().unwrap(), true);
        assert_eq!(reopened.dump().unwrap().items(), items);
    }
}

#[test]
fn calculation_replays_before_large_cells_under_the_default_snapshot_budget() {
    use std::fmt::Write as _;

    let blank = create(FileFormat::Xlsx).unwrap();
    for (contiguous, size, grouped) in [
        (false, 14_000, false),
        (true, 14_000, false),
        (true, 14_106, true),
    ] {
        let input = modify(&blank.to_bytes().unwrap(), |parts| {
            // Spaced cells need individual formatting edits. A dense run of
            // slightly longer strings also needs the shared range assignment.
            let styles = parts.get_mut("xl/styles.xml").unwrap();
            let bold =
                r#"<xf fontId="1" numFmtId="0" fillId="0" borderId="0" xfId="0" applyFont="1"/>"#;
            *styles = styles
                .replace(
                    r#"<fonts count="1"><font/></fonts>"#,
                    r#"<fonts count="2"><font/><font><b/></font></fonts>"#,
                )
                .replace(r#"<cellXfs count="1">"#, r#"<cellXfs count="2">"#)
                .replace("</cellXfs>", &format!("{bold}</cellXfs>"));
            let text = "A".repeat(size - 2);
            let mut rows = String::from("<sheetData>");
            for n in 1..=97 {
                let i = if contiguous { n } else { 2 * n - 1 };
                write!(rows, r#"<row r="{i}"><c r="A{i}" s="1" t="inlineStr">"#).unwrap();
                write!(rows, "<is><t>{n:02}{text}</t></is></c></row>").unwrap();
            }
            rows.push_str("</sheetData>");
            let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
            *sheet = sheet.replace("<sheetData/>", &rows).replace(
                r#"ref="A1""#,
                if contiguous {
                    r#"ref="A1:A97""#
                } else {
                    r#"ref="A1:A193""#
                },
            );
            let book = parts.get_mut("xl/workbook.xml").unwrap();
            book.insert_str(
                book.rfind("</").unwrap(),
                r#"<calcPr iterate="1" iterateCount="77" iterateDelta="0.125" fullPrecision="0"/>"#,
            );
        });
        let dump = open_bytes_owner(input, false).dump().unwrap();
        assert!(dump.warnings().is_empty());
        assert_eq!(dump.items().len(), 100 + usize::from(grouped));
        if grouped {
            assert_eq!(dump.items()[3].path.as_deref(), Some("/sheet[1]/A1:A97"));
        }
        let early = dump.items()[1].props.as_ref().unwrap();
        assert_eq!(early.len(), 4);
        assert!(
            early
                .iter()
                .all(|(key, _)| key.as_str().starts_with("calc."))
        );
        let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let limit = litchi_ops::transaction::SemanticLimits::default().max_snapshot_bytes();
        assert!(replay.diagnostics().snapshot_bytes() <= limit);
        let reopened = open_bytes_owner(replay.file().to_bytes().unwrap(), true);
        assert_eq!(reopened.dump().unwrap().items(), dump.items());
    }
}

#[test]
fn a_palette_and_default_calculation_settings_cost_no_batch_items_at_the_limit() {
    use std::fmt::Write as _;
    let input = modify(&themed().to_bytes().unwrap(), |parts| {
        let mut rows = String::from("<sheetData>");
        for i in 1..=9998 {
            write!(rows, r#"<row r="{i}"><c r="A{i}"><v>{i}</v></c></row>"#).unwrap();
        }
        rows.push_str("</sheetData>");
        let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
        *sheet = sheet
            .replace("<sheetData/>", &rows)
            .replace("ref=\"A1\"", "ref=\"A1:A9998\"");
        let book = parts.get_mut("xl/workbook.xml").unwrap();
        book.insert_str(
            book.rfind("</").unwrap(),
            r#"<calcPr iterate="0" iterateCount="100" iterateDelta="0.001" fullPrecision="1"/>"#,
        );
    });
    let file = open_bytes_owner(input.clone(), false);
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    for source in [
        file.clone(),
        file.set("/", Props::new().with(Key::wire("calc.iterateCount"), 77))
            .unwrap(),
    ] {
        let dump = source.dump().unwrap();
        assert_eq!(dump.items().len(), limit);
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    }

    // With one more cell the name is redundant even on the next dump,
    // after the iteration setting has been omitted.
    let crowded = modify(&input, |parts| {
        let book = parts.get_mut("xl/workbook.xml").unwrap();
        *book = book.replace(r#"iterate="0""#, r#"iterate="1""#);
        let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
        *sheet = sheet.replace("A1:A9998", "A1:A9999").replace(
            "</sheetData>",
            r#"<row r="9999"><c r="A9999"><v>9999</v></c></row></sheetData>"#,
        );
    });
    let dump = open_bytes_owner(crowded, false).dump().unwrap();
    assert_eq!(dump.items().len(), limit);
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.to_string().contains("batch item limit"))
    );
    let blank = create(FileFormat::Xlsx).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let next = open_bytes_owner(replay.file().to_bytes().unwrap(), true)
        .dump()
        .unwrap();
    assert_eq!(next.items(), dump.items());
    blank.batch(next.items(), BatchMode::Atomic).unwrap();

    // Renaming the first sheet consumes the item we could otherwise reuse.
    // With one fewer cell, an existing firstSheet command can carry both.
    for combined in [false, true] {
        let renamed = modify(&input, |parts| {
            let book = parts.get_mut("xl/workbook.xml").unwrap();
            *book = book
                .replace("Sheet1", "Other")
                .replace(r#"iterate="0""#, r#"iterate="1""#);
            if combined {
                *book = book.replace(
                    "<sheets>",
                    r#"<bookViews><workbookView firstSheet="0"/></bookViews><sheets>"#,
                );
                let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
                sheet.replace_range(
                    sheet.rfind("<row ").unwrap()..sheet.find("</sheetData>").unwrap(),
                    "",
                );
                *sheet = sheet.replace("A9998", "A9997");
            }
        });
        let dump = open_bytes_owner(renamed, true).dump().unwrap();
        assert_eq!(dump.items().len(), limit);
        let warned = dump
            .warnings()
            .iter()
            .any(|w| w.to_string().contains("calculation settings"));
        assert_eq!(warned, !combined);
        if combined {
            let last = dump.items().last().unwrap().props.as_ref().unwrap();
            assert!(last.get(Key::wire("firstSheet")).is_some());
            assert!(last.get(Key::wire("calc.iterate")).is_some());
        }
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    }
}

#[test]
fn strict_workbook_accepts_empty_x14_marker_without_changing_the_extension() {
    let input = include_bytes!("../../../../test-data/ooxml/xlsx/SimpleStrict.xlsx");
    let book = "xl/workbook.xml";
    let xml = String::from_utf8(member(input, book)).unwrap();
    assert!(xml.contains("<x14:workbookPr/>"));
    for eager in [false, true] {
        let file = open_bytes_owner(input.to_vec(), eager);
        let updated = file
            .set("/", Props::new().with(Key::wire("calc.iterate"), true))
            .unwrap();
        let saved = updated.to_bytes().unwrap();
        let expected = xml.replace("<calcPr ", "<calcPr iterate=\"1\" ");
        assert_eq!(member(&saved, book), expected.as_bytes());
        let reopened = open_bytes_owner(saved, eager);
        assert!(
            reopened
                .root()
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == "calc.iterate" && p.to_string() == "true")
        );
    }
}

fn expect_properties(file: &File, path: &str, expected: &[(&str, &str)]) {
    let node = file.get(path).unwrap();
    let actual: std::collections::BTreeMap<_, _> = node
        .view()
        .format()
        .unwrap()
        .map(|p| (p.key(), p.to_string()))
        .collect();
    for &(key, value) in expected {
        assert_eq!(actual.get(key).map(String::as_str), Some(value), "{key}");
    }
}

#[test]
fn workbook_flags_round_trip_in_schema_order_and_undo() {
    let bytes = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let change = || {
        props! {
            Key::wire("workbook.dateCompatibility") => true, Key::wire("filterprivacy") => false,
            Key::wire("workbook.showObjects") => "placeholders", Key::wire("lockstructure") => true,
            Key::wire("workbook.lockWindows") => false
        }
    };
    for eager in [false, true] {
        let original = open_bytes_owner(bytes.clone(), eager);
        let edit = original.edit(|e| e.set("/", change())).unwrap();
        let saved = edit.file().to_bytes().unwrap();
        let xml = String::from_utf8(member(&saved, "xl/workbook.xml")).unwrap();
        assert!(xml.find("<workbookPr ").unwrap() < xml.find("<workbookProtection ").unwrap());
        assert!(xml.find("<workbookProtection ").unwrap() < xml.find("<sheets>").unwrap());
        assert!(!xml.contains("date1904"));
        assert!(!xml.contains("lockWindows"));
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let file = open_bytes_owner(saved.clone(), eager);
        expect_properties(
            &file,
            "/",
            &[
                ("workbook.dateCompatibility", "true"),
                ("workbook.filterPrivacy", "false"),
                ("workbook.showObjects", "placeholders"),
                ("workbook.lockStructure", "true"),
            ],
        );
        assert_eq!(file.set("/", change()).unwrap().to_bytes().unwrap(), saved);
        let updated = file
            .set("/", props! {Key::wire("workbook.lockStructure") => false})
            .unwrap();
        expect_properties(
            &updated,
            "/",
            &[
                ("workbook.lockStructure", "false"),
                ("workbook.showObjects", "placeholders"),
            ],
        );
        assert!(
            file.set("/", props! {Key::wire("showobjects") => "hidden"})
                .is_err()
        );
        assert!(file.set("/",props!{Key::wire("lockwindows") => false, Key::wire("workbook.lockWindows") => true}).is_err());
    }
}

#[test]
fn advisory_locks_allow_later_settings_and_omit_absent_defaults() {
    let bytes = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    for eager in [false, true] {
        let original = open_bytes_owner(bytes.clone(), eager);
        let unchanged = original
            .set(
                "/",
                props! {
                    Key::wire("workbook.lockStructure") => false,
                    Key::wire("workbook.lockWindows") => false
                },
            )
            .unwrap();
        assert_eq!(unchanged.to_bytes().unwrap(), bytes);
        let locked = unchanged
            .set("/", props! { Key::wire("workbook.lockStructure") => true })
            .unwrap();
        let file = open_bytes_owner(locked.to_bytes().unwrap(), eager)
            .set("/", props! { Key::wire("workbook.date1904") => true })
            .unwrap()
            .set("/", props! { Key::wire("calc.mode") => "manual" })
            .unwrap()
            .set("/", props! { Key::wire("calc.iterate") => true })
            .unwrap()
            .set("/", props! { Key::wire("firstSheet") => 0 })
            .unwrap();
        expect_properties(
            &open_bytes_owner(file.to_bytes().unwrap(), eager),
            "/",
            &[
                ("workbook.lockStructure", "true"),
                ("workbook.date1904", "true"),
                ("calc.mode", "manual"),
                ("calc.iterate", "true"),
                ("firstSheet", "0"),
            ],
        );
    }
}

#[test]
fn other_workbook_protection_blocks_all_settings_edits() {
    let bytes = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    for restriction in [r#"lockRevision="1""#, r#"workbookPassword="BCDE""#] {
        let input = modify(&bytes, |parts| {
            let book = parts.get_mut("xl/workbook.xml").unwrap();
            *book = book.replace(
                "<sheets>",
                &format!(r#"<workbookProtection lockWindows="1" {restriction}/><sheets>"#),
            );
        });
        let file = open_bytes_owner(input.clone(), false);
        for key in ["workbook.lockWindows", "workbook.date1904", "calc.iterate"] {
            let error = file.set("/", props! {Key::wire(key) => true}).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability);
        }
        assert_eq!(file.to_bytes().unwrap(), input);
    }
}

#[test]
fn malformed_workbook_flags_do_not_hide_other_properties_or_allow_edits() {
    let bytes = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let input = modify(&bytes, |parts| {
        let book = parts.get_mut("xl/workbook.xml").unwrap();
        *book=book.replace("<sheets>",concat!(
            r#"<workbookPr filterPrivacy="1" codeName="X" showObjects="bogus" backupFile="bogus"/>"#,
            r#"<workbookProtection lockWindows="1"/><sheets>"#
        )).replace("</workbook>",r#"<calcPr fullCalcOnLoad="1" refMode="R1C1"/></workbook>"#);
    });
    for eager in [false, true] {
        let file = open_bytes_owner(input.clone(), eager);
        expect_properties(
            &file,
            "/",
            &[
                ("workbook.codeName", "X"),
                ("workbook.filterPrivacy", "true"),
                ("workbook.lockWindows", "true"),
                ("calc.fullCalcOnLoad", "true"),
                ("calc.refMode", "R1C1"),
            ],
        );
        assert!(
            file.root()
                .unwrap()
                .view()
                .format()
                .unwrap()
                .all(|p| !matches!(
                    p.key(),
                    "workbook.showObjects" | "workbook.backupFile" | "workbook.lockStructure"
                ))
        );
        assert!(
            file.set("/", props! {Key::wire("filterprivacy") => false})
                .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), input);
    }
}

#[test]
fn direct_calculation_print_and_protection_properties() {
    let bytes = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    for strong in [false, true] {
        let input = modify(&bytes, |parts| {
            let book = parts.get_mut("xl/workbook.xml").unwrap();
            *book = book
                .replace(
                    "<sheets>",
                    concat!(
                        r#"<workbookPr backupFile="0" codeName="Book&amp;One"/>"#,
                        r#"<workbookProtection workbookPassword="BCDE" lockStructure="1"/><sheets>"#
                    ),
                )
                .replace(
                    "</workbook>",
                    r#"<calcPr fullCalcOnLoad="1" refMode="R1C1"/></workbook>"#,
                );
            let verifier = if strong {
                r#"algorithmName="SHA-512" hashValue="A QI=" saltValue="Aw Q=" spinCount="100000""#
            } else {
                r#"password="aBcD""#
            };
            let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
            *sheet=sheet.replace("</worksheet>",&format!(concat!(
                r#"<sheetProtection sheet="1" {}/><pageSetup paperSize="9" fitToHeight="0"/>"#,
                r#"<rowBreaks count="3" manualBreakCount="2"><brk id="2" man="1"/><brk id="4"/><brk id="8" man="1"/></rowBreaks>"#,
                r#"<colBreaks count="1" manualBreakCount="1"><brk id="1" man="1"/></colBreaks></worksheet>"#),verifier));
        });
        let inactive = modify(&input, |parts| {
            let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
            *sheet = sheet.replace(
                r#"sheetProtection sheet="1""#,
                r#"sheetProtection sheet="0""#,
            );
        });
        for eager in [false, true] {
            let unprotected = open_bytes_owner(inactive.clone(), eager);
            assert!(
                unprotected
                    .get("/Sheet1")
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .all(|p| p.key() != "passwordHash" && !p.key().starts_with("protection."))
            );
            let file = open_bytes_owner(input.clone(), eager);
            expect_properties(
                &file,
                "/",
                &[
                    ("calc.fullCalcOnLoad", "true"),
                    ("calc.refMode", "R1C1"),
                    ("workbook.backupFile", "false"),
                    ("workbook.codeName", "Book&One"),
                    ("workbook.lockStructure", "true"),
                ],
            );
            expect_properties(
                &file,
                "/Sheet1",
                &[
                    ("paperSize", "9"),
                    ("fitToPage", "1x0"),
                    ("rowBreaks", "2,4,8"),
                    ("colBreaks", "1"),
                ],
            );
            if strong {
                expect_properties(
                    &file,
                    "/Sheet1",
                    &[
                        ("protection.algorithm", "SHA-512"),
                        ("protection.hash", "A QI="),
                        ("protection.salt", "Aw Q="),
                        ("protection.spinCount", "100000"),
                    ],
                );
            } else {
                expect_properties(&file, "/Sheet1", &[("passwordHash", "aBcD")]);
            }
            assert!(
                file.set("/", props! {Key::wire("lockstructure") => false})
                    .is_err()
            );
            assert_eq!(file.to_bytes().unwrap(), input);
        }
    }
}

#[test]
fn theme_names_fonts_and_system_colours_round_trip() {
    let input = with_theme(&create(FileFormat::Xlsx).unwrap().to_bytes().unwrap());
    for eager in [true, false] {
        let file = open_bytes_owner(input.clone(), eager);
        let same = file
            .set(
                "/",
                Props::new()
                    .with(Key::wire("theme.color.dk1"), "#000000")
                    .with(Key::wire("theme.color.lt1"), "#FFFFFF"),
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), input);

        let change = || {
            Props::new()
                .with(Key::wire("theme.color.dk1"), "#123456")
                .with(Key::wire("theme.color.dk2"), "#123457")
                .with(Key::wire("theme.color.lt1"), "#123458")
                .with(Key::wire("theme.color.lt2"), "#123459")
                .with(Key::wire("theme.font.major.latin"), "A & B")
                .with(Key::wire("theme.font.minor.latin"), "Calibri Light")
                .with(Key::wire("theme.font.major.eastAsia"), "游明朝")
                .with(Key::wire("theme.font.minor.eastAsia"), "游ゴシック")
        };
        let saved = file.set("/", change()).unwrap().to_bytes().unwrap();
        let after = String::from_utf8(member(&saved, THEME)).unwrap();
        assert!(after.contains(r#"<a:dk1><a:srgbClr val="123456"/></a:dk1>"#));
        assert!(after.contains(r#"<a:latin typeface="A &amp; B"/>"#));
        let reopened = open_bytes_owner(saved.clone(), eager);
        let root = reopened.root().unwrap();
        let values: std::collections::BTreeMap<_, _> = root
            .view()
            .format()
            .unwrap()
            .map(|p| (p.key(), p.to_string()))
            .collect();
        for (key, value) in change().iter() {
            assert_eq!(values[key.as_str()], value.to_string());
        }
        assert_eq!(values["theme.name"], "Office Theme");
        for scheme in [
            "theme.colorScheme",
            "theme.fontScheme",
            "theme.formatScheme",
        ] {
            assert_eq!(values[scheme], "Office");
        }
        assert_eq!(
            reopened.set("/", change()).unwrap().to_bytes().unwrap(),
            saved
        );
    }
}

#[test]
fn repeating_existing_pivot_labels_keeps_the_version_and_cache() {
    let pivot = "xl/pivotTables/pivotTable1.xml";
    let path = "/Sheet2/pivottable[1]";
    let original = include_bytes!("../../../../test-data/ooxml/xlsx/Pivot2_Row.xlsx");
    let labels = r#"<extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}"><x14:pivotField xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" fillDownLabels="1"/></ext></extLst>"#;
    // This report's inner row field comes first in pivotFields.
    for field in [0, 1] {
        let input = modify(original, |parts| {
            let xml = parts.get_mut(pivot).unwrap();
            *xml = xml.replace(r#"updatedVersion="8""#, r#"updatedVersion="4""#);
            let (at, _) = xml.match_indices("</pivotField>").nth(field).unwrap();
            xml.insert_str(at, labels);
        });
        for eager in [true, false] {
            let file = open_bytes_owner(input.clone(), eager);
            expect_properties(&file, path, &[("refreshOnLoad", "false")]);
            let repeat = file
                .get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "repeatLabels")
                .map(|p| p.to_string());
            assert_eq!(repeat.as_deref(), (field == 1).then_some("true"));
            let same = file
                .set(path, props! { Key::wire("repeatLabels") => true })
                .unwrap();
            if field == 1 {
                assert_eq!(same.to_bytes().unwrap(), input);
            } else {
                expect_properties(&same, path, &[("repeatLabels", "true")]);
            }
            let off = file
                .set(path, props! { Key::wire("repeatLabels") => false })
                .unwrap();
            expect_properties(
                &off,
                path,
                &[("repeatLabels", "false"), ("refreshOnLoad", "true")],
            );
            let on = off
                .set(path, props! { Key::wire("repeatLabels") => true })
                .unwrap();
            let xml = String::from_utf8(member(&on.to_bytes().unwrap(), pivot)).unwrap();
            assert!(xml.contains(r#"updatedVersion="4""#));
            assert_eq!(xml.matches(r#"fillDownLabels="1""#).count(), 1);
        }
    }
}

#[test]
fn changing_a_face_discards_only_its_classification() {
    let input = modify(&themed().to_bytes().unwrap(), |parts| {
        let xml = parts.get_mut(THEME).unwrap();
        *xml = xml.replace(" panose=", r#" pitchFamily="34" charset="1" panose="#);
    });
    let before = String::from_utf8(member(&input, THEME)).unwrap();
    let face = r#"<a:latin typeface="Calibri Light" pitchFamily="34" charset="1" panose="020F0302020204030204"/>"#;
    assert!(before.contains(face));
    let file = open_bytes_owner(input.clone(), false);
    let key = "theme.font.major.latin";
    let same = file
        .set("/", props! { Key::wire(key) => "Calibri Light" })
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), input);
    let next = file
        .set("/", props! { Key::wire(key) => "Georgia" })
        .unwrap();
    assert_eq!(
        member(&next.to_bytes().unwrap(), THEME),
        before
            .replace(face, r#"<a:latin typeface="Georgia"/>"#)
            .as_bytes()
    );
}

#[test]
fn east_asian_typefaces_accept_256_characters_and_clear_to_an_absent_value() {
    let key = "theme.font.minor.eastAsia";
    let face = "界".repeat(256);
    let file = themed()
        .set("/", props! { Key::wire(key) => face.as_str() })
        .unwrap();
    expect_properties(&file, "/", &[(key, &face)]);
    let cleared = file.set("/", props! { Key::wire(key) => "" }).unwrap();
    let saved = cleared.to_bytes().unwrap();
    let reopened = open_bytes_owner(saved.clone(), true);
    assert!(
        reopened
            .root()
            .unwrap()
            .view()
            .format()
            .unwrap()
            .all(|p| p.key() != key)
    );
    let same = reopened.set("/", props! { Key::wire(key) => "" }).unwrap();
    assert_eq!(same.to_bytes().unwrap(), saved);
}

#[test]
fn unsupported_theme_colour_does_not_hide_other_slots() {
    let original = themed().to_bytes().unwrap();
    for replacement in [
        r#"<a:sysClr val="windowText"/>"#,
        r#"<a:prstClr val="black"/>"#,
        r#"<a:srgbClr val="123456"><a:tint val="20000"/></a:srgbClr>"#,
    ] {
        let input = modify(&original, |parts| {
            let xml = parts.get_mut(THEME).unwrap();
            *xml = xml
                .replace(
                    r#"<a:sysClr val="windowText" lastClr="000000"/>"#,
                    replacement,
                )
                .replace(r#"name="Office Theme""#, r#"name="""#);
        });
        let file = open_bytes_owner(input, false);
        assert!(
            file.root()
                .unwrap()
                .view()
                .format()
                .unwrap()
                .all(|p| !matches!(
                    p.key(),
                    "theme.color.dk1" | "theme.name" | "theme.font.major.eastAsia"
                ))
        );
        expect_properties(
            &file,
            "/",
            &[
                ("theme.font.major.latin", "Calibri Light"),
                ("theme.color.lt1", "#FFFFFF"),
                ("theme.colorScheme", "Office"),
            ],
        );
        let next = file.set("/",props! { Key::wire("theme.font.major.eastAsia") => "游明朝", Key::wire("theme.color.lt1") => "#223344" }).unwrap();
        expect_properties(
            &next,
            "/",
            &[
                ("theme.font.major.eastAsia", "游明朝"),
                ("theme.color.lt1", "#223344"),
            ],
        );
        assert!(
            String::from_utf8(member(&next.to_bytes().unwrap(), THEME))
                .unwrap()
                .contains(replacement)
        );
    }
}
