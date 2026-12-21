use litchi_drawingml::theme::{self, Color, Face, FontSet, Palette, Slot, System};

fn palette() -> Palette {
    Slot::ALL
        .into_iter()
        .fold(Palette::new("Office"), |palette, slot| {
            let color = if slot == Slot::Dark1 {
                Color::system(System::WindowText, Some("000000")).unwrap()
            } else {
                Color::rgb("4F81BD").unwrap()
            };
            palette.with(slot, color)
        })
}

#[test]
fn theme_schema_model_round_trips_without_package_types() {
    let colors = palette();
    let fonts = FontSet::new("Office", Face::new("Aptos"), Face::new("Aptos"));
    let xml = theme::codec::encode_part("Office", &colors, &fonts, theme::codec::Limits::DEFAULT)
        .unwrap();
    let parsed = theme::codec::read(&xml, theme::codec::Limits::DEFAULT).unwrap();

    assert_eq!(parsed.name, "Office");
    assert_eq!(parsed.colors, colors);
    assert_eq!(parsed.fonts, fonts);
}

#[test]
fn theme_codec_limits_reject_input_and_output_before_retention() {
    let colors = palette();
    let fonts = FontSet::new("Office", Face::new("Aptos"), Face::new("Aptos"));
    let xml = theme::codec::encode_part("Office", &colors, &fonts, theme::codec::Limits::DEFAULT)
        .unwrap();

    let mut input_limits = theme::codec::Limits::DEFAULT;
    input_limits.max_xml_bytes = xml.len() - 1;
    assert!(matches!(
        theme::codec::read(&xml, input_limits),
        Err(litchi_drawingml::Error::Limit {
            kind: litchi_drawingml::LimitKind::XmlBytes,
            observed,
            maximum,
        }) if observed == xml.len() && maximum == xml.len() - 1
    ));

    let mut output_limits = theme::codec::Limits::DEFAULT;
    output_limits.max_xml_bytes = xml.len() - 1;
    assert!(matches!(
        theme::codec::encode_part("Office", &colors, &fonts, output_limits),
        Err(litchi_drawingml::Error::Limit {
            kind: litchi_drawingml::LimitKind::XmlBytes,
            maximum,
            ..
        }) if maximum == xml.len() - 1
    ));
}

#[test]
fn strict_theme_namespace_is_accepted() {
    let xml = br#"<a:theme xmlns:a="http://purl.oclc.org/ooxml/drawingml/main" name="Strict"><a:themeElements><a:clrScheme name="Strict"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="111111"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2><a:accent1><a:srgbClr val="111111"/></a:accent1><a:accent2><a:srgbClr val="222222"/></a:accent2><a:accent3><a:srgbClr val="333333"/></a:accent3><a:accent4><a:srgbClr val="444444"/></a:accent4><a:accent5><a:srgbClr val="555555"/></a:accent5><a:accent6><a:srgbClr val="666666"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme><a:fontScheme name="Strict"><a:majorFont><a:latin typeface="Aptos"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#;
    assert_eq!(
        theme::codec::read(xml, theme::codec::Limits::DEFAULT)
            .unwrap()
            .name,
        "Strict"
    );
}

/// Quick-xml skips a leading byte-order mark without counting it, and the
/// scheme scanner used to splice at its uncounted positions. In an indented
/// theme the splice then dropped three indentation bytes and kept the replaced
/// scheme's last three bytes (`me>`) as text inside `a:themeElements`:
/// well-formed output that the read-back accepted. The replacement of a marked
/// theme must equal the unmarked replacement behind the same mark, compact or
/// indented.
#[test]
fn scheme_replacement_of_a_byte_order_marked_theme_matches_the_unmarked_one() {
    let colors = palette();
    let fonts = FontSet::new("Office", Face::new("Aptos"), Face::new("Aptos"));
    let compact =
        theme::codec::encode_part("Office", &colors, &fonts, theme::codec::Limits::DEFAULT)
            .unwrap();
    let mut indented = Vec::new();
    for (index, byte) in compact.iter().enumerate() {
        if *byte == b'<' && index > 0 && compact[index - 1] == b'>' && compact[index + 1] != b'/' {
            indented.extend_from_slice(b"\n    ");
        }
        indented.push(*byte);
    }
    let replacement_colors = colors
        .clone()
        .with(Slot::Accent1, Color::rgb("123456").unwrap());
    let fragment =
        theme::codec::encode_palette_fragment(&replacement_colors, theme::codec::Limits::DEFAULT)
            .unwrap();
    for plain in [compact, indented] {
        let marked = [b"\xEF\xBB\xBF".as_slice(), plain.as_slice()].concat();
        let expected = theme::codec::replace_scheme(
            &plain,
            b"clrScheme",
            &fragment,
            theme::codec::Limits::DEFAULT,
        )
        .unwrap();
        let replaced = theme::codec::replace_scheme(
            &marked,
            b"clrScheme",
            &fragment,
            theme::codec::Limits::DEFAULT,
        )
        .unwrap();
        assert_eq!(
            String::from_utf8_lossy(&replaced[3..]),
            String::from_utf8_lossy(&expected)
        );
        assert_eq!(&replaced[..3], b"\xEF\xBB\xBF");
        assert_eq!(
            theme::codec::read(&replaced, theme::codec::Limits::DEFAULT)
                .unwrap()
                .colors,
            replacement_colors
        );
    }
}

#[test]
fn typeface_edits_remove_only_obsolete_font_attributes() {
    use theme::codec::{self, Limits};
    let major = Face::new("Aptos").script("Jpan", "Yu Gothic").unwrap();
    let fonts = FontSet::new("Headings", major.clone(), Face::new("Calibri"));
    let source = codec::encode_part("Brand", &palette(), &fonts, Limits::DEFAULT).unwrap();
    let xml = String::from_utf8(source)
        .unwrap()
        .replace(
            "typeface=\"Aptos\"",
            "pitchFamily='34' typeface='Aptos' panose='02110004020202020204' charset='0'",
        )
        .replace(
            "typeface=\"Calibri\"",
            "typeface='Calibri' panose='020F0302020204030204'",
        )
        .replacen(
            "ea typeface=\"\"",
            "ea charset='1' typeface=\"\" pitchFamily='2'",
            1,
        )
        .replace("a:", "d:")
        .replace("xmlns:a=", "xmlns:d=")
        .replace("fmtScheme name=\"Office\"", "fmtScheme name=\"Effects\"");
    let (theme, format) = codec::read_with_format_scheme(xml.as_bytes(), Limits::DEFAULT).unwrap();
    assert_eq!(format.as_deref(), Some("Effects"));
    assert_eq!(theme.fonts, fonts);
    let mut next = major;
    next.latin = "A & B".into();
    next.east_asian = "Yu Mincho".into();
    let fonts = FontSet::new("Headings", next, Face::new("Calibri"));
    let updated = codec::replace_typefaces(xml.as_bytes(), &fonts, Limits::DEFAULT).unwrap();
    let expected = xml
        .replace(
            "pitchFamily='34' typeface='Aptos' panose='02110004020202020204' charset='0'",
            "typeface='A &amp; B'",
        )
        .replace(
            "ea charset='1' typeface=\"\" pitchFamily='2'",
            "ea typeface=\"Yu Mincho\"",
        );
    assert_eq!(updated, expected.as_bytes());
    let larger = FontSet::new(
        "Headings",
        Face::new("Georgia".repeat(24)),
        Face::new("Calibri"),
    );
    assert!(codec::replace_typefaces(xml.as_bytes(), &larger, Limits::new(xml.len())).is_err());
}

#[test]
fn theme_properties_do_not_depend_on_every_slot_being_rgb() {
    use theme::codec::{self, Limits};
    let fonts = FontSet::new("Office", Face::new("Heading"), Face::new("Body"));
    let source = codec::encode_part("Brand", &palette(), &fonts, Limits::DEFAULT).unwrap();
    let xml = String::from_utf8(source)
        .unwrap()
        .replace(
            r#"<a:accent2><a:srgbClr val="4F81BD"/>"#,
            r#"<a:accent2><a:srgbClr val="4F81BD"><a:lumMod val="75000"/></a:srgbClr>"#,
        )
        .replace(
            r#"<a:accent4><a:srgbClr val="4F81BD"/>"#,
            r#"<a:accent4><a:prstClr val="red"/>"#,
        );
    let (theme, format) = codec::read_with_format_scheme(xml.as_bytes(), Limits::DEFAULT).unwrap();
    assert_eq!(theme.name, "Brand");
    assert_eq!(format.as_deref(), Some("Office"));
    assert_eq!(theme.fonts, fonts);
    let colors = palette();
    for slot in Slot::ALL {
        let expected = match slot {
            Slot::Accent2 | Slot::Accent4 => None,
            _ => colors.color(slot),
        };
        assert_eq!(theme.colors.color(slot), expected);
    }
    assert!(codec::read_for_edit(xml.as_bytes(), Limits::DEFAULT).is_err());
}

#[test]
fn missing_east_asian_face_names_the_affected_font() {
    use theme::codec::{self, Limits};
    let fonts = FontSet::new("Office", Face::new("Heading"), Face::new("Body"));
    let source = codec::encode_part("Brand", &palette(), &fonts, Limits::DEFAULT).unwrap();
    let xml = String::from_utf8(source)
        .unwrap()
        .replace(r#"<a:ea typeface=""/>"#, "");
    let update = FontSet::new(
        "Office",
        Face::new("Heading"),
        Face::new("Body").east_asian("Mincho"),
    );
    let error = codec::replace_typefaces(xml.as_bytes(), &update, Limits::DEFAULT).unwrap_err();
    assert!(
        error
            .to_string()
            .contains("minor theme font is missing its East Asian")
    );
}

#[test]
fn rgb_edits_reuse_the_slot_namespace_and_preserve_producer_formatting() {
    use theme::codec::{self, Limits};
    let fonts = FontSet::new("Office", Face::new("Aptos"), Face::new("Calibri"));
    let original = palette();
    let source = codec::encode_part("Brand", &original, &fonts, Limits::DEFAULT).unwrap();
    let xml = String::from_utf8(source)
        .unwrap()
        .replace("a:", "d:")
        .replace("xmlns:a=", "xmlns:d=")
        .replace(codec::NAMESPACE, codec::STRICT_NAMESPACE)
        .replace(
            r#"<d:accent1><d:srgbClr val="4F81BD"/>"#,
            "<d:accent1>\n <d:srgbClr val='4F81BD' />",
        );
    let colors = original
        .clone()
        .with(Slot::Accent1, Color::rgb("123456").unwrap());
    let changed = codec::replace_rgb_slots(xml.as_bytes(), &colors, Limits::DEFAULT).unwrap();
    assert_eq!(changed, xml.replace("'4F81BD'", "'123456'").as_bytes());
    let restored = codec::replace_rgb_slots(&changed, &original, Limits::DEFAULT).unwrap();
    assert_eq!(restored, xml.as_bytes());
    let colors = colors.with(Slot::Dark1, Color::rgb("000000").unwrap());
    let changed = codec::replace_rgb_slots(&changed, &colors, Limits::DEFAULT).unwrap();
    assert!(
        String::from_utf8(changed)
            .unwrap()
            .contains(r#"<d:dk1><d:srgbClr val="000000"/></d:dk1>"#)
    );
}

#[test]
fn colour_slot_writes_preserve_unrelated_transforms_and_replace_targeted_ones() {
    use theme::codec::{self, Limits};
    let fonts = FontSet::new("Office", Face::new("Heading"), Face::new("Body"));
    let source = codec::encode_part("Brand", &palette(), &fonts, Limits::DEFAULT).unwrap();
    let rgb = r#"<a:srgbClr val="4F81BD"/>"#;
    let transformed = r#"<a:srgbClr val="4F81BD"><a:lumMod val="75000"/></a:srgbClr>"#;
    let system = r#"<a:sysClr val="windowText" lastClr="000000"><a:tint val="50000"/></a:sysClr>"#;
    let xml = String::from_utf8(source)
        .unwrap()
        .replace(
            &format!("<a:accent2>{rgb}"),
            &format!("<a:accent2>{transformed}"),
        )
        .replace(r#"<a:sysClr val="windowText" lastClr="000000"/>"#, system)
        .replace(
            &format!("<a:accent4>{rgb}"),
            r#"<a:accent4><a:prstClr val="red"/>"#,
        );
    let (theme, _) = codec::read_with_format_scheme(xml.as_bytes(), Limits::DEFAULT).unwrap();
    let replacement = Color::rgb("112233").unwrap();
    let explicit = r#"<a:srgbClr val="112233"/>"#;
    for (slot, expected) in [
        (
            Slot::Accent1,
            xml.replace(
                &format!("<a:accent1>{rgb}"),
                &format!("<a:accent1>{explicit}"),
            ),
        ),
        (Slot::Accent2, xml.replace(transformed, explicit)),
        (Slot::Dark1, xml.replace(system, explicit)),
    ] {
        let colors = theme.colors.clone().with(slot, replacement.clone());
        let result = codec::replace_rgb_slots(xml.as_bytes(), &colors, Limits::DEFAULT).unwrap();
        assert_eq!(std::str::from_utf8(&result).unwrap(), expected);
    }
}
