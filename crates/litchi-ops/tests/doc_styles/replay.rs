//! Identity, inheritance and history across DOC style assignments.
use super::{
    BatchMode, C, Code, File, FileFormat, HEADING, NORMAL, Props, add, check, create, fixture,
    open_bytes, set, sheet,
};
use litchi_ops::batch::{Options, Unsupported};

fn blank() -> File {
    create(FileFormat::Doc).unwrap()
}

#[test]
fn alias_is_an_additional_name() {
    let doc = blank()
        .batch(
            &[
                add(&[("name", "Legal Heading"), ("id", "lh")]),
                set("/styles/lh", &[("bold", "true")]),
                set(
                    "/body/p[1]",
                    &[("style", "LegalHeading"), ("text", "Label")],
                ),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    for path in ["/styles/lh", "/styles/LegalHeading"] {
        check(&doc, path, "id", "LegalHeading");
    }
    check(&doc, "/body/p[1]", "styleId", "LegalHeading");
    check(&doc, "/body/p[1]/r[1]", "bold", "true");
    let edited = doc.apply(set("/body/p[1]", &[("style", "lh")])).unwrap();
    assert_eq!(edited.file().to_bytes().unwrap(), doc.to_bytes().unwrap());
}

#[test]
fn the_id_of_a_built_in_style_survives_replay() {
    let doc = blank()
        .batch(
            &[
                add(&[("name", "heading 1"), ("id", "Heading1"), ("bold", "true")]),
                add(&[("name", "Text body"), ("id", "TextBody")]),
                set("/body/p[1]", &[("style", "Heading1"), ("text", "Label")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    check(&doc, "/styles/Heading1", "id", "Heading1");
    check(&doc, "/styles/TextBody", "id", "TextBody");
    let dump = doc.dump().unwrap();
    let back = blank()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    check(&back, "/styles/Heading1", "name", "heading 1");
    check(&back, "/body/p[1]", "style", "Heading1");
    assert_eq!(back.dump().unwrap().items(), dump.items());
}

#[test]
fn an_alias_in_capitals_does_not_become_the_id() {
    // Word stored the alias `STRONG` with the style `Strong`.
    let bytes = include_bytes!("../../../../test-data/govdocs1/doc/532241.doc");
    let doc = open_bytes(bytes.to_vec()).unwrap();
    check(&doc, "/styles/Strong", "id", "Strong");
    check(&doc, "/styles/STRONG", "id", "Strong");
}

#[test]
fn word_relative_toggle_is_resolved_before_comparing() {
    let base = fixture();
    let bold = set(NORMAL, &[("bold", "true")]);
    let inherited = base.apply(&bold).unwrap().into_file();
    for path in [HEADING, "/body/p[1]/r[1]"] {
        check(&inherited, path, "bold", "false");
    }
    let on = set(HEADING, &[("bold", "true")]);
    let result = base.batch(&[bold, on.clone()], BatchMode::Atomic).unwrap();
    let doc = result.file();
    for path in [HEADING, "/body/p[1]/r[1]"] {
        check(doc, path, "bold", "true");
    }
    assert!(
        sheet(doc)
            .get(1)
            .unwrap()
            .character_properties()
            .unwrap()
            .starts_with(&[0x35, 8, 1])
    );
    assert_eq!(
        doc.apply(on).unwrap().file().to_bytes().unwrap(),
        doc.to_bytes().unwrap()
    );
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(doc)
            .unwrap()
            .to_bytes()
            .unwrap(),
        base.to_bytes().unwrap()
    );
}

#[test]
fn a_style_font_covers_both_latin_faces_on_replay() {
    let doc = fixture()
        .apply(set("/body/p[1]/r[1]", &[("text", "Café – “x”")]))
        .unwrap()
        .into_file();
    let saved = blank()
        .batch(doc.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    for (file, face) in [(&doc, "Cambria"), (&saved, "Cambria")] {
        for key in ["font.ascii", "font.hAnsi", "font.latin"] {
            check(file, "/body/p[1]/r[1]", key, face);
        }
    }
    let changed = doc
        .apply(set(HEADING, &[("font", "Arial")]))
        .unwrap()
        .into_file();
    check(&changed, HEADING, "font.hAnsi", "Arial");
    check(&changed, "/body/p[1]/r[1]", "font.latin", "Arial");
}

#[test]
fn custom_style_can_use_the_old_name_of_a_renamed_default() {
    let file = blank()
        .batch(
            &[
                set(
                    "/styles/DefaultParagraphFont",
                    &[("name", "Absatz-Standardschriftart")],
                ),
                add(&[("name", "Default Paragraph Font"), ("type", "character")]),
                add(&[
                    ("name", "Header Char"),
                    ("type", "character"),
                    ("basedOn", "Default Paragraph Font"),
                ]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let copy = blank()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    check(
        &copy,
        "/styles/HeaderChar",
        "basedOn",
        "DefaultParagraphFont",
    );
}

#[test]
fn style_items_alone_replay_on_word_sources() {
    for bytes in [
        include_bytes!("../../../../test-data/ole/doc/watermark.doc").as_slice(),
        include_bytes!("../../../../test-data/ole/doc/3endnotes.doc").as_slice(),
    ] {
        let file = open_bytes(bytes.to_vec()).unwrap();
        let items = file
            .dump()
            .unwrap()
            .into_items()
            .into_iter()
            .filter(|i| {
                i.parent.as_deref() == Some("/styles")
                    || i.path.as_deref().is_some_and(|p| p.starts_with("/styles/"))
            })
            .collect::<Vec<_>>();
        assert!(!items.is_empty());
        blank()
            .batch(&items, BatchMode::Atomic)
            .unwrap_or_else(|e| panic!("{e}"));
    }
}

#[test]
fn removal_follows_live_pieces_and_unlink_clears_both_sides() {
    let file = blank()
        .batch(
            &[
                add(&[("name", "Kid")]),
                add(&[("name", "Accent"), ("type", "character"), ("linked", "Kid")]),
                set("/body/p[1]", &[("text", "x"), ("style", "Kid")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    for value in ["none", ""] {
        let unlinked = file
            .apply(set(C, &[("linked", value)]))
            .unwrap()
            .into_file();
        assert_eq!(super::read(&unlinked, "/styles/Kid", "linked"), None);
        let e = unlinked.remove("/styles/Kid").unwrap_err();
        assert!(
            e.message().contains("paragraph 1") && !e.message().contains("Corrupted"),
            "{e}"
        );
        let cleared = unlinked
            .apply(set("/body/p[1]", &[("style", "Normal")]))
            .unwrap()
            .into_file();
        cleared.remove("/styles/Kid").unwrap().remove(C).unwrap();
    }
}

#[test]
fn opposing_effects_and_duplicate_names_report_the_actual_field() {
    let file = blank()
        .batch(
            &[
                add(&[("name", "Émile")]),
                set(NORMAL, &[("dstrike", "true"), ("smallCaps", "true")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    for bad in [("sTrIkE", "true"), ("CaPs", "true"), ("nAme", "émile")] {
        for keys in [[bad, ("italic", "true")], [("italic", "true"), bad]] {
            let item = set(NORMAL, &keys);
            let error = file.apply(&item).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(bad.0));
            let result = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            check(result.file(), NORMAL, "italic", "true");
        }
    }
}

#[test]
fn large_catalogue_has_one_reversible_publication() {
    let file = blank();
    let mut items = Vec::new();
    for n in 0..2000 {
        let mut item = add(&[]);
        item.props = Some(Props::from_wire([("name", format!("Custom{n}"))]));
        items.push(item);
    }
    let result = file.batch(&items, BatchMode::Atomic).unwrap();
    let doc = result.file();
    assert!(doc.to_bytes().unwrap().len() < 250_000);
    check(doc, "/styles/Custom1999", "name", "Custom1999");
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(doc)
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    let dumped = doc.dump().unwrap();
    assert_eq!(
        dumped
            .items()
            .iter()
            .filter(|i| i.parent.as_deref() == Some("/styles"))
            .count(),
        2000
    );
    file.batch(dumped.items(), BatchMode::Atomic).unwrap();
}

#[test]
fn word_97_link_upgrade_retains_odd_character_group_and_padding() {
    let file =
        open_bytes(include_bytes!("../../../../test-data/ole/doc/watermark.doc").to_vec()).unwrap();
    assert_eq!(sheet(&file).header().stdf_size, 10);
    let edited = file
        .batch(
            &[
                add(&[("name", "Link Target")]),
                add(&[
                    ("name", "Pair"),
                    ("type", "character"),
                    ("linked", "LinkTarget"),
                    ("bold", "true"),
                ]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    let styles = sheet(edited.file());
    assert_eq!(styles.header().stdf_size, 18);
    let style = styles.styles().last().unwrap().as_ref().unwrap();
    assert_eq!(
        &style.raw_std[style.raw_std.len() - 6..],
        &[3, 0, 0x35, 8, 1, 0]
    );
    assert_eq!(
        style.post_2000.as_ref().unwrap().linked_style,
        Some(style.index - 1)
    );
}

#[test]
fn equal_display_values_keep_word_palette_and_font_indices() {
    for (bytes, path, key, value) in [
        (
            include_bytes!("../../../../test-data/ole/doc/NoHeadFoot.doc").as_slice(),
            HEADING,
            "color",
            "#365F91",
        ),
        (
            include_bytes!("../../../../test-data/ole/doc/footnote.doc").as_slice(),
            "/styles/Заголовок",
            "font",
            "Arial",
        ),
        (
            include_bytes!("../../../../test-data/ole/doc/duplicate-style-names.doc").as_slice(),
            "/styles/AbsatzStandardschriftart15",
            "name",
            "Absatz-Standardschriftart",
        ),
        (
            include_bytes!("../../../../test-data/govdocs1/doc/102760.doc").as_slice(),
            "/styles/Noindent",
            "color",
            "#000000",
        ),
        (
            include_bytes!("../../../../test-data/poi/test-data/document/test.doc").as_slice(),
            "/styles/DefaultPara",
            "basedOn",
            "Normal",
        ),
    ] {
        let file = open_bytes(bytes.to_vec()).unwrap();
        check(&file, path, key, value);
        let result = file.apply(set(path, &[(key, value)])).unwrap();
        assert!(!result.value().changed, "{key}");
        assert_eq!(result.file().to_bytes().unwrap(), bytes);
    }
}

#[test]
fn consecutive_batches_report_the_refused_item_and_keep_the_prefix_isolated() {
    let file = blank();
    let items = [
        add(&[("name", "Parent")]),
        add(&[("name", "Child"), ("basedOn", "Parent")]),
        set(
            "/styles/Parent",
            &[("italic", "true"), ("BaSedOn", "Child")],
        ),
        set("/styles/Child", &[("bold", "true")]),
    ];
    let err = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(err.item(), Some(2));
    assert_eq!(err.property_wire(), Some("BaSedOn"));
    assert!(file.get("/styles/Parent").is_err());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file
            .batch_with(
                &items,
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        check(result.file(), "/styles/Parent", "italic", "true");
        check(result.file(), "/styles/Child", "bold", "true");
        let litchi_ops::ItemResult::Applied(applied) = &result.value()[2] else {
            panic!("expected an applied item")
        };
        assert_eq!(applied.warnings[0].property_wire(), Some("BaSedOn"));
    }
}

#[test]
fn styles_whose_names_and_ids_collide_replay() {
    let file = blank()
        .batch(
            &[
                add(&[("name", "Foo Bar")]),
                add(&[("name", "Second"), ("id", "sec")]),
                add(&[("name", "Körper"), ("basedOn", "FooBar")]),
                set("/styles/DefaultParagraphFont", &[("name", "Standard")]),
                add(&[("name", "Default Paragraph Font"), ("type", "character")]),
                set(NORMAL, &[("name", "Text body")]),
                add(&[("name", "Normal"), ("bold", "true")]),
                set("/body/p[1]", &[("text", "x"), ("style", "Normal")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let copy = blank()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    check(&copy, "/styles/Normal", "bold", "true");
    check(&copy, "/styles/Körper", "basedOn", "FooBar");
    check(&copy, "/body/p[1]", "styleId", "Normal");
    check(&copy, "/body/p[1]/r[1]", "bold", "true");
}

#[test]
fn renames_in_one_batch_keep_later_paths_and_share_one_publication() {
    let file = blank();
    let mut items = Vec::new();
    for n in 0..400 {
        let mut item = add(&[]);
        item.props = Some(Props::from_wire([("name", format!("Old{n}"))]));
        items.push(item);
    }
    for n in 0..400 {
        let path = format!("/styles/Old{n}");
        let mut item = set(&path, &[]).into_owned();
        item.props = Some(Props::from_wire([("name", format!("New{n}"))]));
        items.push(item);
        let path = format!("/styles/New{n}");
        items.push(set(&path, &[("bold", "true")]).into_owned());
    }
    let result = file.batch(&items, BatchMode::Atomic).unwrap();
    check(result.file(), "/styles/New399", "bold", "true");
    assert!(result.file().to_bytes().unwrap().len() < 120_000);
}

fn remove(path: String) -> litchi_ops::BatchItem<'static> {
    let mut item = litchi_ops::BatchItem::new("remove");
    item.path = Some(path.into());
    item
}

#[test]
fn many_styles_are_removed_in_one_publication_in_dependency_order() {
    let mut items = Vec::new();
    for n in 0..1000 {
        let mut item = add(&[]);
        let base = format!("S{}", n - 1);
        let mut props = vec![("name", format!("S{n}"))];
        if n % 10 != 0 {
            props.push(("basedOn", base));
        }
        item.props = Some(Props::from_wire(props));
        items.push(item);
    }
    let full = blank()
        .batch(&items, BatchMode::Atomic)
        .unwrap()
        .into_file();
    let removals = (0..1000)
        .rev()
        .map(|n| remove(format!("/styles/S{n}")))
        .collect::<Vec<_>>();
    let result = full.batch(&removals, BatchMode::Atomic).unwrap();
    assert!(result.file().get("/styles/S0").is_err());
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), full.to_bytes().unwrap());

    let wrong = [
        remove("/styles/S999".into()),
        remove("/styles/S990".into()),
        remove("/styles/S998".into()),
    ];
    let error = full.batch(&wrong, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert!(error.message().contains("S991"), "{error}");
    // A name is free again once its style is gone.
    let again = [remove("/styles/S999".into()), add(&[("name", "s999")])];
    full.batch(&again, BatchMode::Atomic).unwrap();
}

#[test]
fn skipped_properties_do_not_split_a_large_batch() {
    let mut items = Vec::new();
    for n in 0..600 {
        let mut item = add(&[]);
        item.props = Some(Props::from_wire([
            ("name", format!("S{n}")),
            ("fOnt.eaTheme", "majorEastAsia".to_owned()),
            ("font", "W".repeat(150)),
            ("italic", "true".to_owned()),
        ]));
        items.push(item);
    }
    let options = Options::new().unsupported(Unsupported::Warn);
    let result = blank().batch_with(&items, &options).unwrap();
    check(result.file(), "/styles/S599", "italic", "true");
    let mut alone = items[0].clone();
    let named = |item: &litchi_ops::ItemResult| {
        let litchi_ops::ItemResult::Applied(applied) = item else {
            panic!("expected an applied item")
        };
        applied
            .warnings
            .iter()
            .map(|e| {
                (
                    e.code(),
                    e.property_wire().map(str::to_owned),
                    e.to_string(),
                )
            })
            .collect::<Vec<_>>()
    };
    let single = blank()
        .batch_with(std::slice::from_ref(&alone), &options)
        .unwrap();
    assert_eq!(named(&single.value()[0]).len(), 2);
    assert_eq!(named(&result.value()[0]), named(&single.value()[0]));
    // A style that keeps nothing but refused properties is not changed.
    alone = set(NORMAL, &[("COLOR", "accent1")]).into_owned();
    let nothing = [alone.clone(), alone];
    let kept = blank().batch_with(&nothing, &options).unwrap();
    assert_eq!(kept.file().to_bytes().unwrap(), blank().to_bytes().unwrap());
}

#[test]
fn a_refused_style_leaves_no_font_and_later_items_still_share_a_publication() {
    let mut items = vec![add(&[
        ("name", "Bad"),
        ("font", "Never Used"),
        ("size", "0pt"),
    ])];
    for n in 0..500 {
        let mut item = add(&[]);
        item.props = Some(Props::from_wire([("name", format!("S{n}"))]));
        items.push(item);
    }
    let result = blank()
        .batch_with(&items, &Options::new().mode(BatchMode::BestEffort))
        .unwrap();
    assert!(matches!(
        result.value()[0],
        litchi_ops::ItemResult::Failed(_)
    ));
    let bytes = result.file().to_bytes().unwrap();
    assert!(bytes.len() < 80_000, "{}", bytes.len());
    let face = "Never Used"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect::<Vec<_>>();
    assert!(!bytes.windows(face.len()).any(|w| w == face));
}

#[test]
fn ids_follow_renames_and_removals_inside_a_batch_as_outside() {
    // Each step changes which style keeps the plain id "FooBar".
    let steps = [
        add(&[("name", "Foo Bar")]),
        add(&[("name", "Foo-Bar")]),
        add(&[("name", "Foo  Bar"), ("bold", "true")]),
        set("/styles/FooBar", &[("name", "Other")]),
        set("/styles/FooBar", &[("italic", "true")]),
        remove("/styles/FooBar".into()),
        set("/styles/FooBar", &[("strike", "true")]),
        set("/styles/Other", &[("name", "Foo Bar")]),
        set("/styles/FooBar", &[("caps", "true")]),
    ];
    let together = blank()
        .batch(&steps, BatchMode::Atomic)
        .unwrap()
        .into_file();
    let mut apart = blank();
    for step in &steps {
        apart = apart
            .batch(std::slice::from_ref(step), BatchMode::Atomic)
            .unwrap()
            .into_file();
    }
    assert_eq!(sheet(&together).styles(), sheet(&apart).styles());
}
