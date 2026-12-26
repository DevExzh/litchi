//! ODT page settings address the layout of the first master.

#![cfg(feature = "odt")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, Props, create, open_bytes};

fn flat(styles: &str) -> File {
    open_bytes(
        format!(
            r#"<o:document o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3"
    xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
    xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
    {styles}
    <o:body><o:text><t:p>  keep <t:s/> this  </t:p></o:text></o:body>
    </o:document>"#
        )
        .into_bytes(),
    )
    .unwrap()
}

fn prop(file: &File, name: &str) -> Option<String> {
    file.get("/")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .into_iter()
        .find(|p| p.key() == name)
        .map(|p| p.to_string())
}

#[test]
fn creates_a_layout_and_replays_it_with_metadata_in_one_root_edit() {
    let attrs = [
        ("pageWidth", "11in"),
        ("pageHeight", "8in"),
        ("orientation", "landscape"),
        ("marginTop", "1cm"),
        ("marginBottom", "2cm"),
        ("marginLeft", "3cm"),
        ("marginRight", "4cm"),
        ("direction", "rtl"),
        ("pageNumFmt", "upperRoman"),
        ("columns", "3"),
        ("columnSpace", "1cm"),
        ("columns.separator", "true"),
        ("title", "Title"),
    ];
    for file in [create(FileFormat::Odt).unwrap(), flat("<o:meta/>")] {
        let before = file.to_bytes().unwrap();
        let commit = file
            .edit(|tx| {
                tx.set("/", Props::from_wire(attrs))?;
                Ok(())
            })
            .unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let file = open_bytes(bytes.clone()).unwrap();
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for (name, expected) in attrs {
            let value = prop(&file, name).unwrap();
            if !name.starts_with("pageW") && name != "pageHeight" {
                assert_eq!(value, expected, "{name}");
            }
            assert_eq!(prop(replay.file(), name).as_ref(), Some(&value), "{name}");
        }
        assert_eq!(
            file.set("/", Props::from_wire(attrs))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn follows_the_master_and_preserves_adjacent_layouts_and_indented_text() {
    let other = r#"<s:page-layout s:name="other"><s:page-layout-properties f:margin="9cm"/></s:page-layout>"#;
    let file = flat(&format!(
        r#"<o:automatic-styles>
      {other}
      <s:page-layout s:name="used">
       <s:page-layout-properties f:margin="1cm" f:page-width="20cm" f:page-height="30cm" s:print-orientation="portrait" s:scale-to='85%'>
        <s:columns f:column-count="2"/>
       </s:page-layout-properties>
      </s:page-layout>
    </o:automatic-styles>
    <o:master-styles>
     <s:master-page s:name="One" s:page-layout-name="used"/>
     <s:master-page s:name="Two" s:page-layout-name="used"/>
     <s:master-page s:name="Three" s:page-layout-name="other"/>
    </o:master-styles>"#
    ));
    let original = file.to_bytes().unwrap();
    let same = Props::from_wire([("marginLeft", "10mm"), ("orientation", "portrait")]);
    assert_eq!(file.set("/", same).unwrap().to_bytes().unwrap(), original);
    let mut pairs = [
        ("orientation", "landscape"),
        ("pageWidth", "20cm"),
        ("marginLeft", "15mm"),
    ];
    for _ in 0..2 {
        pairs.reverse();
        let edited = file.set("/", Props::from_wire(pairs)).unwrap();
        for (name, expected) in [
            ("pageWidth", "20cm"),
            ("pageHeight", "20cm"),
            ("marginLeft", "1.5cm"),
            ("marginRight", "1cm"),
        ] {
            assert_eq!(prop(&edited, name).as_deref(), Some(expected), "{name}");
        }
        let bytes = edited.to_bytes().unwrap();
        assert_eq!(
            edited
                .set("/", Props::from_wire(pairs))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let xml = String::from_utf8(bytes).unwrap();
        for keep in [
            other,
            "s:scale-to='85%'",
            "<t:p>  keep <t:s/> this  </t:p>",
            r#"<s:columns f:column-count="2"/>"#,
        ] {
            assert!(xml.contains(keep), "{keep}");
        }
    }
}

#[test]
fn refused_format_names_the_original_key_and_invalid_sizes_are_fatal() {
    let file = create(FileFormat::Odt).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    let mut item = BatchItem::new("set");
    item.path = Some("/".into());
    for (name, value, code) in [
        ("PageNumFMT", "ordinal", Code::UnsupportedProperty),
        ("pageWidth", "0cm", Code::InvalidValue),
        ("orientation", "wrong", Code::InvalidValue),
    ] {
        let props = Props::from_wire([("marginLeft", "1cm"), (name, value)]);
        let error = file.set("/", props.clone()).unwrap_err();
        assert_eq!(error.code(), code);
        assert_eq!(error.property_wire(), Some(name));
        item.props = Some(props);
        let result = file.batch_with(std::slice::from_ref(&item), &options);
        if code == Code::UnsupportedProperty {
            assert_eq!(
                prop(result.unwrap().file(), "marginLeft").as_deref(),
                Some("1cm")
            );
        } else {
            assert_eq!(result.unwrap_err().code(), code);
        }
    }
    assert!(
        file.set(
            "/",
            Props::from_wire([("pageWidth", "10cm"), ("PAGEWIDTH", "10cm")])
        )
        .is_err()
    );
}

#[test]
fn equal_columns_toggle_the_rule_without_touching_other_page_children() {
    let file = flat(
        r#"<o:automatic-styles><s:page-layout s:name="P">
    <s:page-layout-properties><s:columns f:column-count="2" f:column-gap="1cm"/>
    <s:footnote-sep s:width="1pt"/></s:page-layout-properties></s:page-layout></o:automatic-styles>
    <o:master-styles><s:master-page s:name="Default" s:page-layout-name="P"/></o:master-styles>"#,
    );
    for mut pairs in [
        [("columns", "3"), ("columns.separator", "true")],
        [("columns.separator", "true"), ("columns", "3")],
    ] {
        let edited = file.set("/", Props::from_wire(pairs)).unwrap();
        assert_eq!(prop(&edited, "columns.separator").as_deref(), Some("true"));
        assert_eq!(prop(&edited, "columnSpace").as_deref(), Some("1cm"));
        pairs.reverse();
        assert_eq!(
            edited
                .set("/", Props::from_wire(pairs))
                .unwrap()
                .to_bytes()
                .unwrap(),
            edited.to_bytes().unwrap()
        );
        let off = edited
            .set("/", Props::from_wire([("columns.separator", "false")]))
            .unwrap();
        assert_eq!(prop(&off, "columns.separator").as_deref(), Some("false"));
        assert!(
            String::from_utf8(off.to_bytes().unwrap())
                .unwrap()
                .contains(r#"<s:footnote-sep s:width="1pt"/>"#)
        );
    }
}

#[test]
fn ambiguous_or_custom_page_settings_are_never_silently_replaced() {
    let xml = r#"<o:meta/><o:automatic-styles><s:page-layout s:name="P">
    <s:page-layout-properties><s:columns f:column-count="2"><s:column s:rel-width="1*"/><s:column s:rel-width="2*"/></s:columns></s:page-layout-properties></s:page-layout></o:automatic-styles>
    <o:master-styles><s:master-page s:name="Default" s:page-layout-name="P"/></o:master-styles>"#;
    for (file, name, value) in [
        (flat(xml), "ColumnSpace", "2cm"),
        (
            flat(&xml.replace(
                "<s:page-layout-properties>",
                r#"<s:page-layout-properties xmlns:f="urn:other">"#,
            )),
            "MARGINTOP",
            "3cm",
        ),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some("/".into());
        item.props = Some(Props::from_wire([("title", "kept"), (name, value)]));
        let error = file
            .batch(std::slice::from_ref(&item), BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(name));
        let next = file
            .batch_with(&[item], &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(prop(next.file(), "title").as_deref(), Some("kept"));
        assert!(
            String::from_utf8(next.file().to_bytes().unwrap())
                .unwrap()
                .contains(r#"<s:column s:rel-width="2*"/>"#)
        );
    }
}

#[test]
fn page_replay_preserves_literal_and_encoded_whitespace() {
    let xml = String::from_utf8(flat("").to_bytes().unwrap())
        .unwrap()
        .replace(
            "  keep <t:s/> this  ",
            "one two three </t:p><t:p> a  b &amp; c<t:s t:c=\"3\"/>d<t:tab/>e<t:line-break/>f",
        );
    let body = xml.split_once("<o:body>").unwrap().1;
    let source = open_bytes(xml.as_bytes().to_vec()).unwrap();
    let edited = source
        .set("/", Props::from_wire([("orientation", "landscape")]))
        .unwrap();
    assert_eq!(prop(&edited, "pageWidth").as_deref(), Some("29.7cm"));
    let dump = edited.dump().unwrap();
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    // The page edit preserves the original bytes, including collapsible
    // whitespace. Replay writes the text of each run as exposed by get.
    assert!(
        String::from_utf8(edited.to_bytes().unwrap())
            .unwrap()
            .ends_with(body)
    );
    for (path, expected) in [
        ("/body/p[1]/r[1]", "one two three "),
        ("/body/p[2]/r[1]", "a b & c   d\te\nf"),
    ] {
        for file in [&source, &edited, replay.file()] {
            let node = file.get(path).unwrap();
            assert_eq!(node.view().text().unwrap().as_deref(), Some(expected));
        }
    }
    assert_eq!(
        prop(replay.file(), "orientation").as_deref(),
        Some("landscape")
    );
}

fn set_root(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some("/".into());
    item.props = Some(props);
    item
}

#[test]
fn every_page_key_can_return_to_its_original_value_in_a_batch() {
    let cases = [
        ("pageWidth", "21cm", "18cm"),
        ("pageHeight", "29.7cm", "27cm"),
        ("orientation", "portrait", "landscape"),
        ("marginTop", "1cm", "2cm"),
        ("marginBottom", "1cm", "2cm"),
        ("marginLeft", "1cm", "2cm"),
        ("marginRight", "1cm", "2cm"),
        ("columns", "2", "3"),
        ("columnSpace", "1cm", "2cm"),
        ("columns.separator", "false", "true"),
        ("pageNumFmt", "decimal", "lowerRoman"),
        ("direction", "ltr", "rtl"),
    ];
    for file in [create(FileFormat::Odt).unwrap(), flat("<o:meta/>")] {
        let file = file
            .set("/", Props::from_wire(cases.map(|(k, a, _)| (k, a))))
            .unwrap();
        for (key, a, b) in cases {
            let items = [a, b, a].map(|v| set_root(Props::from_wire([(key, v)])));
            let commit = file.batch(&items, BatchMode::Atomic).unwrap();
            assert_eq!(prop(commit.file(), key), prop(&file, key), "{key}");
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(
                restored.to_bytes().unwrap(),
                file.to_bytes().unwrap(),
                "{key}"
            );
        }
    }
}

#[test]
fn one_column_retains_the_gap_silently_and_allows_resetting_the_rule() {
    for blank in [create(FileFormat::Odt).unwrap(), flat("<o:meta/>")] {
        let reset = Props::from_wire([("columns.separator", "false")]);
        assert_eq!(
            blank.set("/", reset).unwrap().to_bytes().unwrap(),
            blank.to_bytes().unwrap()
        );
        let two = blank
            .set(
                "/",
                Props::from_wire([("columns", "2"), ("columns.separator", "true")]),
            )
            .unwrap();
        for pairs in [
            [
                ("columns", "1"),
                ("columns.separator", "false"),
                ("columnSpace", "1cm"),
            ],
            [
                ("columnSpace", "1cm"),
                ("columns.separator", "false"),
                ("columns", "1"),
            ],
        ] {
            let file = two.set("/", Props::from_wire(pairs)).unwrap();
            assert_eq!(prop(&file, "columns").as_deref(), Some("1"));
            assert!(
                file.dump()
                    .unwrap()
                    .warnings()
                    .iter()
                    .all(|w| w.property_wire() != Some("pageLayout"))
            );
            assert_eq!(
                file.set("/", Props::from_wire(pairs))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
            let again = file.set("/", Props::from_wire([("columns", "2")])).unwrap();
            assert_eq!(prop(&again, "columnSpace").as_deref(), Some("1cm"));
            assert_eq!(prop(&again, "columns.separator").as_deref(), Some("false"));
        }
        let item = set_root(Props::from_wire([
            ("columns", "1"),
            ("Columns.Separator", "true"),
            ("marginLeft", "1cm"),
        ]));
        let err = two
            .batch(std::slice::from_ref(&item), BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("Columns.Separator"));
        let kept = two
            .batch_with(&[item], &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(prop(kept.file(), "columns").as_deref(), Some("1"));
        assert_eq!(prop(kept.file(), "marginLeft").as_deref(), Some("1cm"));
    }
}

#[test]
fn facing_pages_and_region_offsets_share_one_layout() {
    let file = flat(
        r#"<o:automatic-styles><s:page-layout s:name="P"><s:page-layout-properties f:margin="2cm"/></s:page-layout></o:automatic-styles><o:master-styles><s:master-page s:name="M" s:page-layout-name="P"><s:header><t:p>Header</t:p></s:header><s:footer><t:p>Footer</t:p></s:footer></s:master-page></o:master-styles>"#,
    );
    let cases = [
        ("marginHeader", "1cm", "2cm"),
        ("marginFooter", "1.3cm", "2cm"),
        ("marginGutter", "0.4cm", "0.3cm"),
        ("mirrorMargins", "true", "false"),
    ];
    let attrs = Props::from_wire(cases.map(|(key, value, _)| (key, value)));
    let before = file.to_bytes().unwrap();
    let changed = file
        .edit(|tx| {
            tx.set("/", attrs.clone())?;
            Ok(())
        })
        .unwrap();
    let bytes = changed.file().to_bytes().unwrap();
    let saved = open_bytes(bytes.clone()).unwrap();
    assert_eq!(saved.set("/", attrs).unwrap().to_bytes().unwrap(), bytes);
    let dump = saved.dump().unwrap();
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for (key, a, b) in cases {
        assert_eq!(prop(&saved, key).as_deref(), Some(a), "{key}");
        assert_eq!(prop(replay.file(), key).as_deref(), Some(a), "{key}");
        let items = [b, a].map(|v| set_root(Props::from_wire([(key, v)])));
        assert_eq!(
            prop(saved.batch(&items, BatchMode::Atomic).unwrap().file(), key).as_deref(),
            Some(a)
        );
    }
    assert_eq!(
        changed
            .patch()
            .inverse()
            .apply(changed.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    for attrs in [
        [("marginTop", "1cm"), ("MarginHeader", "2cm")],
        [("MarginHeader", "2cm"), ("marginTop", "1cm")],
    ] {
        let err = saved.set("/", Props::from_wire(attrs)).unwrap_err();
        assert_eq!(err.property_wire(), Some("MarginHeader"));
    }
}

#[test]
fn offsets_require_an_active_region_and_do_not_move_body_text() {
    let file = create(FileFormat::Odt).unwrap();
    for key in ["marginHeader", "marginFooter"] {
        let item = set_root(Props::from_wire([
            (key, "1cm"),
            ("marginGutter", "0.5cm"),
            ("mirrorMargins", "true"),
        ]));
        let changed = file
            .batch_with(&[item], &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(prop(changed.file(), "marginTop"), None);
        assert_eq!(prop(changed.file(), "marginBottom"), None);
        assert_eq!(
            prop(changed.file(), "marginGutter").as_deref(),
            Some("0.5cm")
        );
        assert_eq!(
            prop(changed.file(), "mirrorMargins").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn offsets_preserve_explicit_heights_and_nested_columns() {
    let file = flat(
        r#"<o:automatic-styles><s:page-layout s:name="P"><s:page-layout-properties f:margin-top="24pt" f:margin-bottom="28pt"><s:columns f:column-count="2"/></s:page-layout-properties><s:footer-style><s:header-footer-properties f:min-height="30pt"/></s:footer-style></s:page-layout></o:automatic-styles><o:master-styles><s:master-page s:name="M" s:page-layout-name="P"><s:header><t:p>Hi</t:p></s:header><s:footer><t:p>Bye</t:p></s:footer></s:master-page></o:master-styles>"#,
    );
    let changes = Props::from_wire([("marginHeader", "24pt"), ("marginFooter", "28pt")]);
    let updated = file.set("/", changes.clone()).unwrap();
    let bytes = updated.to_bytes().unwrap();
    let xml = std::str::from_utf8(&bytes).unwrap();
    assert!(xml.contains(r#"<s:columns f:column-count="2"/>"#));
    assert!(xml.contains(
        r#"<s:header-style><s:header-footer-properties f:min-height="14.15pt"/></s:header-style>"#
    ));
    assert!(xml.contains(
        r#"<s:footer-style><s:header-footer-properties f:min-height="30pt"/></s:footer-style>"#
    ));
    assert_eq!(
        open_bytes(bytes.clone())
            .unwrap()
            .set("/", changes)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn invalid_region_height_does_not_hide_unrelated_page_edits() {
    let file = flat(
        r#"<o:automatic-styles><s:page-layout s:name="P"><s:page-layout-properties f:margin-top="24pt"/><s:header-style><s:header-footer-properties f:min-height="unknown"/></s:header-style></s:page-layout></o:automatic-styles><o:master-styles><s:master-page s:name="M" s:page-layout-name="P"><s:header><t:p>Head</t:p></s:header></s:master-page></o:master-styles>"#,
    );
    assert!(prop(&file, "marginHeader").is_none());
    let attrs = Props::from_wire([("pageWidth", "20cm"), ("margiNHeader", "32pt")]);
    let error = file.set("/", attrs.clone()).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("margiNHeader"));
    let edited = file
        .batch_with(
            &[set_root(attrs)],
            &Options::new().unsupported(Unsupported::Warn),
        )
        .unwrap();
    assert_eq!(prop(edited.file(), "pageWidth").as_deref(), Some("20cm"));
    assert_eq!(prop(edited.file(), "marginTop").as_deref(), Some("24pt"));
}

#[test]
fn offset_edits_keep_region_and_body_boundaries() {
    for (styles, expected) in [
        ("", ["26.15pt", "20.15pt"]),
        (
            r#"<s:header-style><s:header-footer-properties f:min-height="0.5in"/></s:header-style><s:footer-style><s:header-footer-properties f:min-height="42pt"/></s:footer-style>"#,
            ["48pt", "48pt"],
        ),
    ] {
        let file = flat(&format!(
            r#"<o:automatic-styles><s:page-layout s:name="P"><s:page-layout-properties f:margin-top="36pt" f:margin-bottom="30pt"/>{styles}</s:page-layout></o:automatic-styles><o:master-styles><s:master-page s:name="M" s:page-layout-name="P"><s:header><t:p>Header</t:p></s:header><s:footer><t:p>Footer</t:p></s:footer></s:master-page></o:master-styles>"#
        ));
        let same = file
            .set(
                "/",
                Props::from_wire([("marginHeader", "36pt"), ("marginFooter", "30pt")]),
            )
            .unwrap();
        let same_bytes = same.to_bytes().unwrap();
        if styles.is_empty() {
            assert_eq!(
                std::str::from_utf8(&same_bytes)
                    .unwrap()
                    .matches(r#"f:min-height="14.15pt""#)
                    .count(),
                2
            );
        } else {
            assert_eq!(same_bytes, file.to_bytes().unwrap());
        }
        let mut changes = [("marginHeader", "24pt"), ("marginFooter", "24pt")];
        for _ in 0..2 {
            changes.reverse();
            let saved = file.set("/", Props::from_wire(changes)).unwrap();
            let bytes = saved.to_bytes().unwrap();
            let xml = std::str::from_utf8(&bytes).unwrap();
            for (kind, h) in ["header", "footer"].iter().zip(expected) {
                assert!(
                    xml.contains(&format!(
                        r#"<s:{kind}-style><s:header-footer-properties f:min-height="{h}""#
                    )),
                    "{xml}"
                );
            }
            assert_eq!(
                saved
                    .set("/", Props::from_wire(changes))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
        }
    }
}

#[test]
fn offsets_account_for_missing_page_margins() {
    let file = flat(
        r#"<o:automatic-styles><s:page-layout s:name="P"><s:page-layout-properties/></s:page-layout></o:automatic-styles><o:master-styles><s:master-page s:name="M" s:page-layout-name="P"><s:header><t:p>Header</t:p></s:header><s:footer><t:p>Footer</t:p></s:footer></s:master-page></o:master-styles>"#,
    );
    let saved = file
        .set(
            "/",
            Props::from_wire([("marginHeader", "36pt"), ("marginFooter", "30pt")]),
        )
        .unwrap();
    let bytes = saved.to_bytes().unwrap();
    let xml = std::str::from_utf8(&bytes).unwrap();
    for h in ["34.85pt", "40.85pt"] {
        assert!(xml.contains(&format!(r#"f:min-height="{h}""#)), "{xml}");
    }
}

#[test]
fn invalid_stored_offset_names_only_the_unavailable_region() {
    for (key, side, region) in [
        ("marginHEADER", "top", "header"),
        ("marginFOOTER", "bottom", "footer"),
    ] {
        for value in ["bad", "5%", "10000000000pt"] {
            let file = flat(&format!(
                r#"<o:automatic-styles><s:page-layout s:name="P"><s:page-layout-properties f:margin-{side}="{value}"/></s:page-layout></o:automatic-styles><o:master-styles><s:master-page s:name="M" s:page-layout-name="P"><s:{region}><t:p>Text</t:p></s:{region}></s:master-page></o:master-styles>"#
            ));
            let mut pair = [(key, "24pt"), ("pageWidth", "20cm")];
            for _ in 0..2 {
                pair.reverse();
                let props = Props::from_wire(pair);
                let error = file.set("/", props.clone()).unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedProperty);
                assert_eq!(error.property_wire(), Some(key));
                let result = file
                    .batch_with(
                        &[set_root(props)],
                        &Options::new().unsupported(Unsupported::Warn),
                    )
                    .unwrap();
                assert_eq!(prop(result.file(), "pageWidth").as_deref(), Some("20cm"));
            }
        }
    }
}
