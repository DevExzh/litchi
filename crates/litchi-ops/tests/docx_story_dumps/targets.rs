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
            let definitions = before
                .rsplit_once("docDefaults>")
                .unwrap()
                .1
                .rsplit_once("</")
                .unwrap()
                .0;
            assert!(styles.contains(definitions));
            for token in ["Georgia", "de-DE", "FF0000"] {
                if before.contains(token) {
                    assert!(styles.contains(token));
                }
            }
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

#[test]
fn existing_text_precedes_the_appended_mail_merge_table() {
    let target = blank()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Existing"),
        )
        .unwrap()
        .file;
    let source = sample("microsoft-office/word/word-mailmerge-source.docx");
    let dump = source.dump().unwrap();
    for mode in BOTH {
        let (copy, warnings) = checked(&target, dump.items(), mode);
        assert_eq!(
            warnings
                .iter()
                .filter(|w| w.contains("page layout"))
                .count(),
            1
        );
        let main = xml(&copy, MAIN);
        assert!(main.find("Existing").unwrap() < main.find("<w:tbl ").unwrap());
        assert_eq!(
            main.matches("</w:tc>").count(),
            xml(&source, MAIN).matches("</w:tc>").count()
        );
    }
}

#[test]
fn a_tableless_layout_import_does_not_overwrite_the_existing_section() {
    let file = blank()
        .set("/", Props::from_wire([("marginLeft", "1cm")]))
        .unwrap();
    let target = file
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Prefix"),
        )
        .unwrap()
        .file;
    let source = blank()
        .set("/", Props::from_wire([("marginLeft", "2cm")]))
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Added"),
        )
        .unwrap()
        .file;
    for mode in BOTH {
        let (copy, _) = checked(&target, source.dump().unwrap().items(), mode);
        let main = xml(&copy, MAIN);
        assert_eq!(
            xml(&target, MAIN).split_once("<w:sectPr").unwrap().1,
            main.split_once("<w:sectPr").unwrap().1
        );
        assert!(main.split_once("</w:p>").unwrap().0.contains("Prefix"));
        assert!(main.split_once("</w:p>").unwrap().1.contains("Added"));
    }
}

#[test]
fn appended_run_addresses_survive_a_small_staging_window_and_wrapped_blocks() {
    let prefix = r#"<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>Control</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p><w:r><w:t>Prefix</w:t></w:r></w:p>"#;
    let file = modify(&blank(), MAIN, |s| {
        s.replace("<w:body>", &format!("<w:body>{prefix}"))
    });
    let source = modify(&super::styles::styled(), MAIN, |s| {
        s.replace(
            "<w:body>",
            &format!("<w:body>{}", super::paragraph("Added").repeat(60)),
        )
    });
    let dump = source.dump().unwrap();
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_staged_bytes(4096)
        .unwrap()
        .build()
        .unwrap();
    for mode in BOTH {
        let edit = file
            .batch_with_options(
                dump.items(),
                mode,
                litchi_ops::EditOptions::new().semantic_limits(limits),
            )
            .unwrap();
        let xml = xml(edit.file(), MAIN);
        assert!(xml.contains(prefix));
        assert_eq!(xml.matches(">Added<").count(), 60);
        assert_eq!(xml.matches("</w:tbl>").count(), 2);
    }
}

#[test]
fn missing_font_and_spacing_do_not_replace_the_target_language() {
    let target = modify(&blank(), STYLES, |s| {
        let start = s.find("<w:docDefaults>").unwrap();
        let end = s.find("</w:docDefaults>").unwrap() + "</w:docDefaults>".len();
        format!(
            r#"{}<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="de-DE"/></w:rPr></w:rPrDefault></w:docDefaults>{}"#,
            &s[..start],
            &s[end..]
        )
    });
    let source = super::styles::styled()
        .set(
            "/",
            Props::from_wire([
                ("docDefaults.font", "Georgia"),
                ("docDefaults.spaceAfter", "9pt"),
                ("locale", "en-GB"),
            ]),
        )
        .unwrap();
    for mode in BOTH {
        let (copy, _) = checked(&target, source.dump().unwrap().items(), mode);
        for (key, text) in [
            ("docDefaults.font", "Georgia"),
            ("docDefaults.spaceAfter", "9pt"),
            ("locale", "de-DE"),
        ] {
            let saved = copy
                .get("/")
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .map(|p| p.to_string());
            assert_eq!(saved.as_deref(), Some(text), "{key}");
        }
    }
}

#[test]
fn a_header_without_a_table_only_warns_about_missing_typography() {
    let dump = sample("word/review/hdr.docx").dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .all(|w| !w.message().contains("table style"))
    );
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("typography"))
            .count(),
        1
    );
}

#[test]
fn implicit_word_mode_is_twelve_when_settings_exist() {
    let dump = sample("ooxml/docx/table_footnotes.docx").dump().unwrap();
    for mode in BOTH {
        let (copy, _) = checked(&blank(), dump.items(), mode);
        assert!(
            xml(&copy, "word/settings.xml")
                .split_once("compatibilityMode")
                .unwrap()
                .1
                .split_once("/>")
                .unwrap()
                .0
                .contains(r#"w:val="12""#)
        );
    }
}

#[test]
fn plain_text_in_a_long_styled_report_fits_the_batch_limit() {
    let source = modify(&super::styles::styled(), MAIN, |s| {
        s.replace(
            "<w:body>",
            &format!(
                "<w:body>{}",
                "<w:p><w:r><w:t>TAIL</w:t></w:r></w:p>".repeat(9000)
            ),
        )
    });
    let dump = source.dump().unwrap();
    assert!(dump.items().len() <= 10000);
    for mode in BOTH {
        let (copy, _) = checked(&blank(), dump.items(), mode);
        assert_eq!(xml(&copy, MAIN).matches("TAIL").count(), 9000);
        assert_eq!(xml(&copy, MAIN).matches("</w:tbl>").count(), 2);
    }
}

#[test]
fn list_levels_name_omitted_paragraph_style_links() {
    let file = sample("libreoffice-core/sw/qa/extras/ooxmlexport/data/NumberedList.docx");
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("pStyle"))
    );
}

#[test]
fn a_chart_table_after_many_simple_paragraphs_keeps_its_grid_command() {
    let cell = "/body/tbl[2]/tr[1]/tc[1]/p[1]";
    let chart = NewNode::wire("chart").prop(Key::wire("data"), "Sales:1,2,3");
    let file = super::styles::styled().add(cell, chart).unwrap().file;
    let source = modify(&file, MAIN, |s| {
        s.replace(
            "<w:body>",
            &format!("<w:body>{}", super::paragraph("Before").repeat(5100)),
        )
    });
    let dump = source.dump().unwrap();
    assert!(dump.items().len() <= 10000);
    assert!(
        dump.items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("chart"))
    );
}

#[test]
fn style_offsets_include_a_leading_byte_order_mark() {
    let source = sample(
        "Open-XML-SDK/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestDataStorage/O14ISOStrict/Word/sectPr-Previous Section Properties-rsidSelect-004B4C75.docx",
    );
    let target = blank()
        .set("/", Props::from_wire([("docDefaults.font", "Georgia")]))
        .unwrap();
    for mode in BOTH {
        let (copy, _) = checked(&target, source.dump().unwrap().items(), mode);
        assert!(xml(&copy, STYLES).contains("Georgia"));
    }
}

#[test]
fn best_effort_keeps_ordinary_tables_beside_incoming_notes_and_pictures() {
    let target = blank()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Existing"),
        )
        .unwrap()
        .file;
    for path in [
        "microsoft-office/word/word-layout-extensions.docx",
        "ooxml/docx/drawing.docx",
    ] {
        let source = sample(path);
        let dump = source.dump().unwrap();
        let change = target.batch(dump.items(), BatchMode::BestEffort).unwrap();
        assert!(xml(change.file(), MAIN).contains("</w:tbl>"), "{path}");
    }
}

#[test]
fn edited_setting_survives_source_compatibility_mode() {
    let target = blank()
        .set("/", Props::from_wire([("compatibility.mode", "12")]))
        .unwrap();
    let dump = sample("microsoft-office/word/word-tables-layout.docx")
        .dump()
        .unwrap();
    for mode in BOTH {
        let (copy, _) = checked(&target, dump.items(), mode);
        assert!(parts(&copy, "word/settings.xml") == parts(&target, "word/settings.xml"));
    }
}

#[test]
fn two_aliases_of_the_same_destination_name_get_one_warning() {
    let target = super::styles::styled();
    let styles = format!(
        r#"<w:styles {}><w:style w:type="table" w:styleId="Grid"><w:name w:val="Report"/></w:style><w:style w:type="table" w:styleId="Grid2"><w:name w:val="Report"/></w:style></w:styles>"#,
        super::NS
    );
    let items =
        super::import(serde_json::json!({"block/1":super::paragraph("data"), "styles":styles}));
    for mode in BOTH {
        let (copy, warnings) = checked(&target, &items, mode);
        assert!(parts(&copy, STYLES) == parts(&target, STYLES));
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].contains("'Report'"));
    }
}

#[test]
fn a_rejected_destination_leaves_the_dump_ready_for_retry() {
    use litchi_ops::{Code, OpenOptions, SourceMode, open_bytes_with};

    let source = sample("microsoft-office/word/word-mailmerge-source.docx");
    let dump = source.dump().unwrap();
    for owner in [SourceMode::Eager, SourceMode::Auto] {
        let options = OpenOptions::new().source_mode(owner).retain_source(false);
        let readonly = open_bytes_with(source.to_bytes().unwrap(), &options).unwrap();
        for mode in BOTH {
            let mut input = dump.items().iter();
            let error = readonly.batch(input.by_ref(), mode).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability);
            assert_eq!(input.len(), dump.items().len());
            let copy = blank().batch(input, mode).unwrap();
            assert_eq!(copy.file().text().unwrap(), source.text().unwrap());
        }
    }
}

#[test]
fn numbered_headings_keep_their_numbers_beside_customized_defaults() {
    let heading = Props::from_wire([("text", "Scope"), ("style", "Heading1")]);
    let mut source = sample("microsoft-office/word/word-tables-layout.docx");
    for (parent, kind, props) in [
        ("/body", "paragraph", heading),
        (
            "/body",
            "paragraph",
            Props::from_wire([("text", "Use"), ("listStyle", "numbered")]),
        ),
    ] {
        source = source
            .add(parent, NewNode::wire(kind).with_props(props).unwrap())
            .unwrap()
            .file;
    }
    let (_, list) = xml(&source, MAIN)
        .rsplit_once("<w:numId w:val=\"")
        .map(|(_, rest)| ((), rest.split_once('"').unwrap().0.to_owned()))
        .unwrap();
    let source = source
        .set(
            "/styles/Heading1",
            Props::from_wire([("numId", list.as_str()), ("numLevel", "0")]),
        )
        .unwrap();
    let dump = source.dump().unwrap();
    let font = blank()
        .set("/", Props::from_wire([("docDefaults.font", "Georgia")]))
        .unwrap();
    let own = font
        .set("/styles/Heading1", Props::from_wire([("numId", "0")]))
        .unwrap();
    for mode in BOTH {
        for (target, numbered) in [(&font, true), (&own, false)] {
            let (file, _) = checked(target, dump.items(), mode);
            let styles = xml(&file, STYLES);
            let (_, style) = styles.split_once("w:styleId=\"Heading1\"").unwrap();
            let (style, _) = style.split_once("</w:style>").unwrap();
            let used = style.split_once("<w:numId w:val=\"").unwrap().1;
            assert_eq!(!used.starts_with("0\""), numbered, "{style}");
        }
    }
}

#[test]
fn edits_after_the_import_address_its_blocks_and_not_the_existing_text() {
    let node = |kind: &'static str, props: &[(&'static str, &'static str)]| {
        NewNode::wire(kind)
            .with_props(Props::from_wire(props.iter().copied()))
            .unwrap()
    };
    let fill = |file: File, cell: &str| {
        let file = file
            .add("/body", node("paragraph", &[("text", "first")]))
            .unwrap()
            .file
            .add("/body", node("table", &[("rows", "1"), ("cols", "1")]))
            .unwrap()
            .file;
        file.set(
            "/body/tbl[1]/tr[1]/tc[1]",
            Props::from_wire([("text", cell)]),
        )
        .unwrap()
    };
    let source = fill(
        blank()
            .set("/", Props::from_wire([("docDefaults.font", "Georgia")]))
            .unwrap(),
        "incoming",
    )
    .set(
        "/body/tbl[1]",
        Props::from_wire([("style", "TableNormal"), ("align", "center")]),
    );
    let source = source
        .unwrap()
        .add("/body", node("paragraph", &[("text", "marked")]))
        .unwrap()
        .file
        .add("/body/p[2]", node("bookmark", &[("name", "Here")]))
        .unwrap()
        .file;
    let target = fill(blank(), "existing")
        .add("/body", node("paragraph", &[("text", "last")]))
        .unwrap()
        .file;
    let dump = source.dump().unwrap();
    let set = |path: &'static str, text: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([("text", text)]));
        item
    };
    let mut items = dump.items().to_vec();
    assert_eq!(items.last().unwrap().command, "import");
    items.push(set("/body/p[2]", "edited"));
    items.push(set("/body/tbl[1]/tr[1]/tc[1]", "changed"));
    for mode in BOTH {
        let (file, _) = checked(&target, &items, mode);
        let main = xml(&file, MAIN);
        for kept in ["existing", "last", "edited", "changed"] {
            assert_eq!(main.matches(kept).count(), 1, "{kept}: {main}");
        }
        assert!(!main.contains("marked") && !main.contains("incoming"));
    }
}
