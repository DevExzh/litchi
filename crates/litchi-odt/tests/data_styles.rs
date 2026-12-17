use litchi_odt::flat::Document;
const VALUES: &str = include_str!("../../../test-data/odf/odt/uncached-values.fodt");

#[test]
fn empty_fields_and_cells_use_the_writer_display() {
    // Writer separates cells with tabs, while body text exposes one block per line.
    let expected = "Day 2025-04-06\n9,876.50\n12.5%";
    for source in [
        VALUES.to_owned(),
        VALUES.replace("<text:p/>", "\n  "),
        VALUES.replace("<text:p/>", "<text:p>  <text:span/> </text:p>"),
        VALUES.replace(
            "<text:p/>",
            r#"<text:p><text:span text:style-name="T"></text:span></text:p>"#,
        ),
        VALUES.replace(">%<", ">&#37;<"),
        VALUES.replace(">%<", ">&#x25;<"),
        VALUES.replace("><text:p/></table:table-cell>", "/>"),
        VALUES.replace("<text:p/>", "<text:p></text:p>"),
    ] {
        let flat = Document::from_bytes(source.as_bytes()).unwrap();
        assert_eq!(flat.text().unwrap(), expected);
        let package = flat.to_package().unwrap();
        let document = package.document().unwrap();
        assert_eq!(document.text().unwrap(), expected);
        let mut bytes = Vec::new();
        document
            .write_text_to(&mut bytes, Default::default())
            .unwrap();
        assert_eq!(bytes, expected.as_bytes());
        assert_eq!(flat.to_bytes(), source.as_bytes());
    }
}

#[test]
fn existing_results_and_unsupported_formats_are_unchanged() {
    let source = VALUES
        .replace(
            "style:data-style-name=\"Day\"/>",
            "style:data-style-name=\"Day\">Yesterday</text:date>",
        )
        .replacen("<text:p/>", "<text:p>Cached</text:p>", 1)
        .replace("decimal-places=\"1\"", "decimal-places=\"1000000\"");
    let doc = Document::from_bytes(source.as_bytes()).unwrap();
    assert_eq!(doc.text().unwrap(), "Day Yesterday\nCached\n");
}

#[test]
fn decimal_midpoints_grouping_and_suppressed_zeros_follow_writer() {
    let display = |source: &str| {
        Document::from_bytes(source.as_bytes())
            .unwrap()
            .text()
            .unwrap()
    };
    for (amount, rate, formatted) in [
        ("1.2249999999999999", "0.12449999999999999", "1.23\n12.5%"),
        ("9.9999999999999999", "0.125", "10.00\n12.5%"),
        ("2.125", "0.1225", "2.13\n12.3%"),
        ("-0.0001", "-0.0125", "0.00\n-1.3%"),
        ("1.005", "0.0525", "1.01\n5.3%"),
        ("123.455", "0.125", "123.46\n12.5%"),
        ("-0.001", "-0.0002", "0.00\n0.0%"),
        ("999.995", "-0.0", "1,000.00\n0.0%"),
        ("+1.0005E1", "5e-4", "10.01\n0.1%"),
    ] {
        let source = VALUES.replace("9876.5", amount).replace("0.125", rate);
        assert_eq!(display(&source), format!("Day 2025-04-06\n{formatted}"));
    }
    let fractional = VALUES
        .replace("digits=\"1\"", "digits=\"0\"")
        .replace("9876.5", "0.123");
    assert_eq!(display(&fractional), "Day 2025-04-06\n.12\n12.5%");
    let table=VALUES.replace(r#"<text:p>Day <text:date text:date-value="2025-04-06" text:fixed="true" style:data-style-name="Day"/></text:p>"#,"");
    for source in [
        table.clone(),
        table.replace("office:value=", "office:value = "),
        table.replace("<text:p/>", r#"<text:p text:style-name="Standard"/>"#),
    ] {
        assert_eq!(display(&source), "9,876.50\n12.5%");
    }
    for (locale, expected) in [
        (r#"number:language="de" number:country="DE""#, "9.876,50"),
        (r#"number:rfc-language-tag="de-DE""#, "9.876,50"),
        (r#"number:rfc-language-tag="fr-FR""#, "9\u{a0}876,50"),
        (
            r#"number:language="en" number:country="US" number:rfc-language-tag="de-DE""#,
            "9.876,50",
        ),
    ] {
        let source = table.replace(r#"number:language="en" number:country="US""#, locale);
        assert_eq!(display(&source), format!("{expected}\n12.5%"));
    }
}

#[test]
fn date_and_number_displays_require_valid_styles_and_do_not_replace_caches() {
    let display = |source: &str| {
        Document::from_bytes(source.as_bytes())
            .unwrap()
            .text()
            .unwrap()
    };
    assert_eq!(
        display(&VALUES.replace("number:style=\"long\"", "number:style=\"short\"")),
        "Day 25-4-6\n9,876.50\n12.5%"
    );
    assert_eq!(
        display(&VALUES.replace("2025-04-06", "2024-02-29T21:30:00")),
        "Day 2024-02-29\n9,876.50\n12.5%"
    );
    assert_eq!(
        display(
            &VALUES
                .replace("office:value=", "office:value = ")
                .replace("text:date-value", "text:other")
        ),
        "Day \n9,876.50\n12.5%"
    );
    let cached = VALUES
        .replace("<text:p/>", "<text:p>CacheN</text:p>")
        .replace(
            "style:data-style-name=\"Day\"/>",
            "style:data-style-name=\"Day\">CacheD</text:date>",
        );
    assert_eq!(display(&cached), "Day CacheD\nCacheN\nCacheN");
    let bad = VALUES
        .replace("places=\"2\"", "places=\"18446744073709551615\"")
        .replace("digits=\"1\"", "digits=\"99999999\"");
    assert_eq!(display(&bad), "Day 2025-04-06\n\n");
    for bad in ["NaN", "-inf", "1.8e308", "1.2.3", &"9".repeat(5000)] {
        assert_eq!(
            display(&VALUES.replace("9876.5", bad)),
            "Day 2025-04-06\n\n12.5%"
        );
    }
}

#[test]
fn only_percentage_styles_scale_a_percent_token() {
    let source = VALUES
        .replace("0.125", "12.5")
        .replace("value-type=\"percentage\"", "value-type=\"float\"");
    for (style, expected) in [("number-style", "12.5%"), ("percentage-style", "1250.0%")] {
        let xml = source.replace("percentage-style", style);
        let doc = Document::from_bytes(xml.as_bytes()).unwrap();
        assert_eq!(
            doc.text().unwrap(),
            format!("Day 2025-04-06\n9,876.50\n{expected}")
        );
    }
    let xml = VALUES.replace(
        "<text:p/>",
        "<text:p><text:span>Stored</text:span></text:p>",
    );
    assert_eq!(
        Document::from_bytes(xml.as_bytes())
            .unwrap()
            .text()
            .unwrap(),
        "Day 2025-04-06\nStored\nStored"
    );
}

#[test]
fn numeric_literals_keep_nonbreaking_spaces_and_respect_style_kind() {
    for (locale, decimal) in [("en-US", "."), ("de-DE", ",")] {
        for (kind, raw, expected) in [
            ("percentage", "0.1255", "12.6"),
            ("number", "12.55", "12.6"),
            ("number", "0.1255", "0.1"),
        ] {
            let source = VALUES
                .replace("percentage-style", &format!("{kind}-style"))
                .replace(
                    r#"style:name="Rate""#,
                    &format!(r#"style:name="Rate" number:rfc-language-tag="{locale}""#),
                )
                .replace("0.125", raw);
            let source = if kind == "number" {
                source.replace(r#"value-type="percentage""#, r#"value-type="float""#)
            } else {
                source
            };
            for literal in ["&#160;&#37;", "&#xA0;&#x25;", "\u{a0}%", "&#160;%"] {
                let xml = source.replace(">%<", &format!(">{literal}<"));
                let flat = Document::from_bytes(xml.as_bytes()).unwrap();
                let wanted = format!(
                    "Day 2025-04-06\n9,876.50\n{}\u{a0}%",
                    expected.replace('.', decimal)
                );
                assert_eq!(flat.text().unwrap(), wanted);
                let package = flat.to_package().unwrap();
                assert_eq!(package.document().unwrap().text().unwrap(), wanted);
                assert_eq!(flat.to_bytes(), xml.as_bytes());
            }
        }
    }
}

#[test]
fn writer_numeric_literals_accept_unicode_space_separators() {
    let spaces = [
        ' ', '\u{a0}', '\u{1680}', '\u{202f}', '\u{205f}', '\u{3000}',
    ]
    .into_iter()
    .chain('\u{2000}'..='\u{200a}');
    for space in spaces {
        let code = u32::from(space);
        for token in [
            space.to_string(),
            format!("&#{code};"),
            format!("&#x{code:X};"),
        ] {
            for locale in ["de-DE", "fr-FR"] {
                let separator = if locale == "fr-FR" && space == '\u{a0}' {
                    ' '
                } else {
                    space
                };
                let source = VALUES.replace(">%<", &format!(">{token}&#x25;<")).replace(
                    r#"style:name="Rate""#,
                    &format!(r#"style:name="Rate" number:rfc-language-tag="{locale}""#),
                );
                for (kind, display) in [("percentage", "12,5"), ("number", "0,1")] {
                    let xml = source.replace("percentage-style", &format!("{kind}-style"));
                    let doc = Document::from_bytes(xml.as_bytes()).unwrap();
                    assert_eq!(
                        doc.text().unwrap(),
                        format!("Day 2025-04-06\n9,876.50\n{display}{separator}%"),
                        "{kind} {locale} {code:X}"
                    );
                }
            }
        }
    }
}
