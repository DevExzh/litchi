use super::{
    BatchMode, Code, File, FileFormat, Options, Unsupported, create, flat, open_bytes, property,
};
use litchi_ops::{BatchItem, Props};

static DEFAULTS: &[(&str, &str, &str)] = &[
    ("docDefaults.font", "Courier New", "Georgia"),
    ("docDefaults.font.eastAsia", "SimSun", "KaiTi"),
    ("docDefaults.font.complexScript", "Arial", "Tahoma"),
    ("docDefaults.fontSize", "12.5pt", "14pt"),
    ("docDefaults.color", "#2F3640", "#112233"),
    ("docDefaults.bold", "true", "false"),
    ("docDefaults.italic", "false", "true"),
    ("docDefaults.rtl", "true", "false"),
    ("docDefaults.alignment", "center", "justify"),
    ("docDefaults.spaceBefore", "8pt", "0pt"),
    ("docDefaults.spaceAfter", "2pt", "11pt"),
    ("docDefaults.lineSpacing", "1.15x", "16pt"),
    ("defaultTabStop", "36pt", "21pt"),
    ("autoHyphenation", "true", "false"),
    ("kinsoku", "true", "false"),
    ("overflowPunct", "false", "true"),
];

fn set(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some("/".into());
    item.props = Some(props);
    item
}

fn check(file: &File) {
    for &(k, v, _) in DEFAULTS {
        assert_eq!(property(file, k).as_deref(), Some(v), "{k}");
    }
}

#[test]
fn defaults_replay_preserve_explicit_overrides_and_undo() {
    let named = r#"<s:style s:name="keep" s:family="paragraph"><s:text-properties f:font-weight="normal"/></s:style>"#;
    let styles = format!(
        r#"<o:styles xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:default-style s:family="paragraph"><s:text-properties f:font-weight="normal" f:language="en"/></s:default-style>{named}</o:styles>"#
    );
    let custom = super::with_styles("", &styles, r#"<t:p t:style-name="keep">Stay</t:p>"#);
    for file in [create(FileFormat::Odt).unwrap(), flat(""), custom] {
        let before = file.to_bytes().unwrap();
        let values = Props::from_wire(
            DEFAULTS
                .iter()
                .map(|&(k, a, _)| (k, a))
                .chain([("title", "Mixed")]),
        );
        let commit = file
            .edit(|tx| {
                tx.set("/", values.clone())?;
                Ok(())
            })
            .unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let saved = open_bytes(bytes.clone()).unwrap();
        check(&saved);
        if before.starts_with(b"<") && file.text().unwrap().contains("Stay") {
            let xml = std::str::from_utf8(&bytes).unwrap();
            assert!(xml.contains(named) && xml.contains("language=\"en\""));
        }
        assert_eq!(saved.set("/", values).unwrap().to_bytes().unwrap(), bytes);
        let dump = saved.dump().unwrap();
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        check(replay.file());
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
        for &(k, a, b) in DEFAULTS {
            let batch = [b, a].map(|v| set(Props::from_wire([(k, v)])));
            let result = saved.batch(&batch, BatchMode::Atomic).unwrap();
            assert_eq!(property(result.file(), k).as_deref(), Some(a), "{k}");
        }
    }
}

#[test]
fn explicit_script_beats_changed_font_in_both_orders() {
    for rev in [false, true] {
        let mut attrs = [
            ("docDefaults.font", "Arial"),
            ("docDefaults.font.eastAsia", "SimSun"),
        ];
        let file = create(FileFormat::Odt)
            .unwrap()
            .set("/", Props::from_wire(attrs))
            .unwrap();
        attrs[0].1 = "Georgia";
        if rev {
            attrs.reverse();
        }
        let after = file.set("/", Props::from_wire(attrs)).unwrap();
        assert_eq!(
            property(&after, "docDefaults.font.eastAsia").as_deref(),
            Some("SimSun")
        );
        assert_eq!(
            property(&after, "docDefaults.font.complexScript").as_deref(),
            Some("Georgia")
        );
        let bytes = after.to_bytes().unwrap();
        assert_eq!(
            after
                .set("/", Props::from_wire([("docDefaults.font", "Georgia")]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn warning_mode_skips_only_unrepresentable_defaults() {
    let file = create(FileFormat::Odt).unwrap();
    for (name, v, code) in [
        (
            "DocDefaults.font.hANSI",
            "Georgia",
            Code::UnsupportedProperty,
        ),
        (
            "docDefaults.Alignment",
            "distribute",
            Code::UnsupportedProperty,
        ),
        ("docDefaults.Alignment", "wrong", Code::InvalidValue),
        ("docDefaults.lineSpacing", "0x", Code::InvalidValue),
        ("docDefaults.Color", "garbage", Code::InvalidValue),
    ] {
        let values = Props::from_wire([("title", "Kept"), (name, v)]);
        let error = file.set("/", values.clone()).unwrap_err();
        assert_eq!(error.code(), code);
        assert_eq!(error.property_wire(), Some(name));
        let result = file.batch_with(
            &[set(values)],
            &Options::new().unsupported(Unsupported::Warn),
        );
        if code == Code::UnsupportedProperty {
            assert_eq!(
                property(result.unwrap().file(), "title").as_deref(),
                Some("Kept")
            );
        } else {
            assert_eq!(result.unwrap_err().code(), code);
        }
    }
    assert!(
        file.set(
            "/",
            Props::from_wire([("docDefaults.bold", "true"), ("DOCDEFAULTS.BOLD", "true")])
        )
        .is_err()
    );
}

#[test]
fn font_face_identifiers_resolve_once_before_replay() {
    let xml = r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:v="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
        o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3">
        <o:font-face-decls>
          <s:font-face xmlns:g="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" s:name="Latin" g:font-family="Calibri"/>
          <s:font-face s:name="Calibri" v:font-family="&apos;Courier New&apos;"/>
        </o:font-face-decls>
        <o:styles><s:default-style s:family="paragraph"><s:text-properties s:font-name="Latin" s:font-name-complex="Calibri"/></s:default-style></o:styles>
        <o:body><o:text><t:p>Text</t:p></o:text></o:body></o:document>"#;
    let file = open_bytes(xml.as_bytes().to_vec()).unwrap();
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for (key, v) in [
        ("docDefaults.font", "Calibri"),
        ("docDefaults.font.complexScript", "Courier New"),
    ] {
        assert_eq!(property(&file, key).as_deref(), Some(v));
        assert_eq!(property(replay.file(), key).as_deref(), Some(v));
        assert_eq!(
            file.set("/", Props::from_wire([(key, v)]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            xml.as_bytes()
        );
    }
}

#[test]
fn conflicting_script_size_does_not_also_replace_the_font_reference() {
    let styles = r#"<o:styles xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:default-style s:family="paragraph"><s:paragraph-properties f:line-height="0.2777in"/><s:text-properties s:font-name="Serif" f:font-size="12pt" s:font-size-asian="10.5pt"/></s:default-style></o:styles>"#;
    let file = super::with_styles("", styles, "<t:p>Body</t:p>");
    assert_eq!(
        property(&file, "docDefaults.lineSpacing").as_deref(),
        Some("20pt")
    );
    let values = Props::from_wire([
        ("docDefaults.font", "Serif"),
        ("docDefaults.fontSize", "12pt"),
        ("docDefaults.lineSpacing", "20pt"),
    ]);
    let saved = file.set("/", values.clone()).unwrap();
    let bytes = saved.to_bytes().unwrap();
    let xml = std::str::from_utf8(&bytes).unwrap();
    assert!(xml.contains(r#"s:font-size-asian="12pt""#));
    assert!(xml.contains(r#"s:font-name="Serif""#));
    assert!(xml.contains(r#"f:line-height="0.2777in""#));
    assert_eq!(saved.set("/", values).unwrap().to_bytes().unwrap(), bytes);
}

#[test]
fn script_faces_are_declared_and_reused_without_changing_the_body() {
    let file = create(FileFormat::Odt).unwrap();
    let props = Props::from_wire([
        ("docDefaults.font", "Courier New"),
        ("docDefaults.font.eastAsia", "SimSun"),
        ("docDefaults.font.complexScript", "Arial"),
    ]);
    let first = file.set("/", props.clone()).unwrap();
    let second = first
        .set(
            "/",
            Props::from_wire([("docDefaults.font.complexScript", "SimSun")]),
        )
        .unwrap();
    let third = second.set("/", props).unwrap();
    let document = |file: &File| {
        litchi_odt::Package::from_bytes(&file.to_bytes().unwrap())
            .unwrap()
            .document()
            .unwrap()
    };
    let before = document(&file);
    for saved in [first, second, third] {
        let doc = document(&saved);
        let styles = String::from_utf8(doc.get_file("styles.xml").unwrap()).unwrap();
        assert_eq!(styles.matches("svg:font-family=\"SimSun\"").count(), 1);
        assert_eq!(styles.matches("svg:font-family=\"Arial\"").count(), 1);
        assert!(styles.contains(r#"style:font-name-asian="SimSun""#));
        assert!(styles.contains(r#"style:font-name-complex="#));
        assert_eq!(
            doc.get_file("content.xml").unwrap(),
            before.get_file("content.xml").unwrap()
        );
    }
}

#[test]
fn line_spacing_percentages_replay_at_the_reported_precision() {
    for input in ["0.0000001%", "1.12530123%", "1.15x", "115%", "13200%"] {
        let key = "docDefaults.lineSpacing";
        let file = create(FileFormat::Odt)
            .unwrap()
            .set("/", Props::from_wire([(key, input)]))
            .unwrap();
        let reported = property(&file, key).unwrap();
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(property(replay.file(), key).unwrap(), reported, "{input}");
        let same = file.set("/", Props::from_wire([(key, reported)])).unwrap();
        assert_eq!(
            file.to_bytes().unwrap(),
            same.to_bytes().unwrap(),
            "{input}"
        );
    }
}

fn packaged_styles(catalog: &str, defaults: &str) -> File {
    packaged_styles_with_root("", catalog, defaults)
}

fn packaged_styles_with_root(root: &str, catalog: &str, defaults: &str) -> File {
    let styles = format!(
        r#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" {root} office:version="1.3">{catalog}<office:styles><style:default-style style:family="paragraph"><style:text-properties {defaults}/></style:default-style></office:styles></office:document-styles>"#
    );
    packaged_xml(&styles)
}

fn packaged_xml(styles: &str) -> File {
    use soapberry_zip::office::{StreamingArchiveLimits, StreamingArchiveWriter};
    let package = litchi_odt::Package::new().unwrap();
    let doc = package.document().unwrap();
    let mut zip = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    for name in ["mimetype", "content.xml", "META-INF/manifest.xml"] {
        zip.write_stored(name, &doc.get_file(name).unwrap())
            .unwrap();
    }
    zip.write_stored("styles.xml", styles.as_bytes()).unwrap();
    open_bytes(zip.finish_to_bytes().unwrap()).unwrap()
}

fn styles_xml(file: &File) -> String {
    let doc = litchi_odt::Package::from_bytes(&file.to_bytes().unwrap())
        .unwrap()
        .document()
        .unwrap();
    String::from_utf8(doc.get_file("styles.xml").unwrap()).unwrap()
}

#[test]
fn simultaneous_script_faces_reserve_distinct_identifiers() {
    let file = packaged_styles(
        r#"<office:font-face-decls><style:font-face style:name="SimSun" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" svg:font-family="Verdana"/></office:font-face-decls>"#,
        "",
    );
    for mut pair in [
        [
            ("docDefaults.font.eastAsia", "SimSun"),
            ("docDefaults.font.complexScript", "SimSun-1"),
        ],
        [
            ("docDefaults.font.eastAsia", "SimSun-1"),
            ("docDefaults.font.complexScript", "SimSun"),
        ],
    ] {
        for _ in 0..2 {
            pair.reverse();
            let together = file
                .batch(&[set(Props::from_wire(pair))], BatchMode::Atomic)
                .unwrap();
            let mut sequential = file.clone();
            for kv in pair {
                sequential = sequential.set("/", Props::from_wire([kv])).unwrap();
            }
            for (k, v) in pair {
                assert_eq!(property(&sequential, k).as_deref(), Some(v));
                assert_eq!(property(together.file(), k).as_deref(), Some(v));
            }
            assert_eq!(
                styles_xml(together.file())
                    .matches("style:name=\"SimSun-1\"")
                    .count(),
                1
            );
        }
    }
}

#[test]
fn font_catalog_inherits_scoped_names_for_read_reuse_and_replay() {
    let faces = r#"<office:font-face-decls xmlns:v="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0"><s:font-face s:name="Asian" v:font-family="SimSun"/><style:font-face xmlns:v="urn:other" xmlns:x="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" style:name="CT" v:font-family="Wrong" x:font-family="Tahoma"/></office:font-face-decls>"#;
    let file = packaged_styles(
        faces,
        r#"style:font-name-asian="Asian" style:font-name-complex="CT""#,
    );
    let attrs = [
        ("docDefaults.font.eastAsia", "SimSun"),
        ("docDefaults.font.complexScript", "Tahoma"),
    ];
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for (k, v) in attrs {
        assert_eq!(property(&file, k).as_deref(), Some(v));
        assert_eq!(property(replay.file(), k).as_deref(), Some(v));
    }
    let edited = packaged_styles(faces, "")
        .set("/", Props::from_wire(attrs))
        .unwrap();
    let styles = styles_xml(&edited);
    assert!(styles.contains(faces));
    assert!(styles.contains(r#"style:font-name-asian="Asian""#));
    assert!(styles.contains(r#"style:font-name-complex="CT""#));
}

#[test]
fn replay_preserves_partial_and_distinct_script_defaults() {
    let sets = [
        r#"fo:font-family="Courier" fo:font-size="16pt" style:font-size-asian="10.5pt" style:font-size-complex="11pt""#,
        r#"fo:font-weight="bold" style:font-weight-asian="normal" style:font-weight-complex="normal" fo:font-style="italic" style:font-style-asian="normal" style:font-style-complex="normal""#,
        r#"fo:font-size="12pt" fo:font-style="normal" fo:font-weight="normal""#,
        r#"style:font-size-asian="14pt" style:font-weight-complex="bold" style:font-style-asian="italic""#,
        r#"fo:font-size="10.12530123pt" style:font-size-asian="10.12530123pt" style:font-size-complex="10.12530123pt""#,
    ];
    for attrs in sets {
        let file = packaged_styles("", attrs);
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let styles = styles_xml(replay.file());
        let text = styles
            .split("<style:text-properties ")
            .nth(1)
            .unwrap()
            .split("/>")
            .next()
            .unwrap();
        let mut actual: Vec<_> = text.split_whitespace().collect();
        let mut expected: Vec<_> = attrs.split_whitespace().collect();
        actual.sort_unstable();
        expected.sort_unstable();
        assert_eq!(actual, expected);
    }
}

#[test]
fn unsupported_script_values_warn_without_blocking_replay() {
    let file = packaged_styles(
        "",
        r#"fo:font-weight="bold" style:font-weight-asian="unknown" fo:font-style="italic""#,
    );
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.property_wire() == Some("docDefaults"))
    );
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        property(replay.file(), "docDefaults.italic").as_deref(),
        Some("true")
    );
    let xml = styles_xml(replay.file());
    assert!(xml.contains(r#"fo:font-weight="bold""#));
    assert!(!xml.contains("font-weight-asian"));
}

#[test]
fn unrepresentable_default_face_warns_even_without_other_properties() {
    for key in [
        "fo:font-family",
        "style:font-family-asian",
        "style:font-family-complex",
    ] {
        let file = packaged_styles("", &format!(r#"{key}="{}""#, "x".repeat(257)));
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|e| e.property_wire() == Some("docDefaults"))
        );
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert!(property(replay.file(), "docDefaults.font").is_none());
    }
}

#[test]
fn dump_warns_once_about_unrepresented_language_and_relative_sizes() {
    for attrs in [
        r#"fo:language="fr" fo:country="FR" style:language-asian="ja" style:country-asian="JP" style:language-complex="ar" style:country-complex="EG""#,
        r#"style:rfc-language-tag="fr-CA""#,
        r#"style:script-asian="Hant""#,
        r#"style:country-complex="EG""#,
        r#"style:font-size-rel="2pt""#,
        r#"style:font-size-rel-asian="2pt""#,
        r#"style:font-size-rel-complex="1pt" fo:font-style="italic""#,
        "",
    ] {
        let file = packaged_styles("", attrs);
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.property_wire() == Some("docDefaults"))
                .count(),
            usize::from(!attrs.is_empty()),
            "{attrs}"
        );
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        if attrs.contains("italic") {
            assert_eq!(
                property(replay.file(), "docDefaults.italic").as_deref(),
                Some("true")
            );
        }
    }
}

#[test]
fn face_suffixes_cannot_displace_existing_or_staged_families() {
    for (lower, upper) in [
        ("4294967295", "4294967296"),
        ("18446744073709551615", "18446744073709551616"),
    ] {
        let occupied = format!("SimSun-{upper}");
        let file = packaged_styles(
            &format!(
                r#"<office:font-face-decls xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"><style:font-face style:name="SimSun-{lower}" svg:font-family="Verdana"/><style:font-face style:name="{occupied}" svg:font-family="Courier"/></office:font-face-decls>"#
            ),
            &format!(r#"style:font-name="{occupied}""#),
        );
        let east = "docDefaults.font.eastAsia";
        let complex = "docDefaults.font.complexScript";
        for mut pair in [
            [(east, "SimSun"), (complex, &occupied[..])],
            [(complex, "SimSun"), (east, &occupied[..])],
        ] {
            for _ in 0..2 {
                pair.reverse();
                let saved = file.set("/", Props::from_wire(pair)).unwrap();
                assert_eq!(
                    property(&saved, "docDefaults.font").as_deref(),
                    Some("Courier")
                );
                for (k, v) in pair {
                    assert_eq!(property(&saved, k).as_deref(), Some(v));
                }
                assert_eq!(
                    styles_xml(&saved)
                        .matches(&format!(r#"style:name="{occupied}""#))
                        .count(),
                    1
                );
            }
        }
    }
}

#[test]
fn face_lookup_uses_all_root_svg_aliases_and_the_nearest_override() {
    let aliases = r#"xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:drawsvg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0""#;
    let catalog = r#"<office:font-face-decls><style:font-face style:name="Asian" drawsvg:font-family="SimSun"/><style:font-face xmlns:drawsvg="urn:other" style:name="CT" drawsvg:font-family="Wrong" svg:font-family="Tahoma"/></office:font-face-decls>"#;
    let defaults = r#"style:font-name-asian="Asian" style:font-name-complex="CT""#;
    let attrs = [
        ("docDefaults.font.eastAsia", "SimSun"),
        ("docDefaults.font.complexScript", "Tahoma"),
    ];
    let packaged = packaged_styles_with_root(aliases, catalog, defaults);
    let styles = styles_xml(&packaged);
    let flat = styles
        .replace("office:document-styles", "office:document")
        .replace(
            "office:version=",
            r#"office:mimetype="application/vnd.oasis.opendocument.text" office:version="#,
        )
        .replace(
            "</office:document>",
            "<office:body><office:text/></office:body></office:document>",
        );
    for file in [packaged, open_bytes(flat.into_bytes()).unwrap()] {
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for (key, value) in attrs {
            assert_eq!(property(&file, key).as_deref(), Some(value));
            assert_eq!(property(replay.file(), key).as_deref(), Some(value));
        }
        assert_eq!(
            file.set("/", Props::from_wire(attrs))
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
    let saved = packaged_styles_with_root(aliases, catalog, "")
        .set("/", Props::from_wire(attrs))
        .unwrap();
    assert!(styles_xml(&saved).contains(catalog));
    for (k, v) in attrs {
        assert_eq!(property(&saved, k).as_deref(), Some(v));
    }
}

fn settings_files(parts: &str) -> [File; 2] {
    let root = r#"xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:v="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" o:version="1.3""#;
    let styles = format!("<o:document-styles {root}>{parts}</o:document-styles>");
    let flat = format!(
        r#"<o:document {root} o:mimetype="application/vnd.oasis.opendocument.text">{parts}<o:body><o:text/></o:body></o:document>"#
    );
    [
        packaged_xml(&styles),
        open_bytes(flat.into_bytes()).unwrap(),
    ]
}

const STYLE_NS: &str = r#"xmlns="urn:oasis:names:tc:opendocument:xmlns:style:1.0""#;
const FO_NS: &str = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";

#[test]
fn settings_resolve_element_and_attribute_names_in_scope() {
    for (catalog, face, props, attrs) in [
        (
            STYLE_NS,
            "font-face",
            "text-properties",
            format!(r#"xmlns:f="{FO_NS}" f:language="fr""#),
        ),
        (
            "",
            "font-face",
            "s:text-properties",
            format!(r#"xmlns:x="{FO_NS}" x:language="fr""#),
        ),
        (
            STYLE_NS,
            "s:font-face",
            "s:text-properties",
            r#"xmlns:q="urn:other" f:language="fr""#.into(),
        ),
    ] {
        let face_ns = if catalog.is_empty() { STYLE_NS } else { "" };
        let parts = format!(
            r#"<o:font-face-decls {catalog}>
            <font-face name="SimSun" v:font-family="Wrong"/>
            <font-face xmlns="urn:other" s:name="SimSun" v:font-family="Wrong"/>
            <{face} {face_ns} s:name="SimSun" v:font-family="Georgia"/>
            <s:font-face s:name="SimSun-1" v:font-family="Verdana"/>
            </o:font-face-decls><o:styles><default-style {STYLE_NS} s:family="paragraph">
            <{props} {attrs} s:font-name="SimSun" font-size="33pt" f:font-size="12pt"/>
            <paragraph-properties f:margin-top="6pt"/></default-style></o:styles>"#
        );
        for file in settings_files(&parts) {
            let dump = file.dump().unwrap();
            let replay = create(FileFormat::Odt)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap();
            let updated = file
                .set(
                    "/",
                    Props::from_wire([("docDefaults.font.eastAsia", "SimSun")]),
                )
                .unwrap();
            for doc in [&file, replay.file(), &updated] {
                assert_eq!(
                    property(doc, "docDefaults.font").as_deref(),
                    Some("Georgia")
                );
                assert_eq!(
                    property(doc, "docDefaults.fontSize").as_deref(),
                    Some("12pt")
                );
                assert_eq!(
                    property(doc, "docDefaults.spaceBefore").as_deref(),
                    Some("6pt")
                );
            }
            assert_eq!(
                property(&updated, "docDefaults.font.eastAsia").as_deref(),
                Some("SimSun")
            );
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|w| w.property_wire() == Some("docDefaults"))
                    .count(),
                1
            );
        }
    }
}

#[test]
fn layout_scopes_preserve_margins_and_warn_only_for_geometry() {
    for (declarations, properties, region, expected) in [
        (
            "",
            format!(r#"xmlns:f="{FO_NS}" f:margin-top="36pt""#),
            r#"f:min-height="12pt""#,
            1,
        ),
        (
            r#"xmlns:q="urn:other""#,
            r#"f:margin-top="36pt""#.into(),
            r#"v:height="24pt""#,
            1,
        ),
        (
            STYLE_NS,
            format!(r#"xmlns:x="{FO_NS}" x:margin-top="36pt""#),
            r#"xmlns:q="urn:other""#,
            0,
        ),
        (STYLE_NS, r#"f:margin-top="36pt""#.into(), STYLE_NS, 0),
    ] {
        let name = if declarations == STYLE_NS {
            "page-layout"
        } else {
            "s:page-layout"
        };
        let parts = format!(
            r#"<o:automatic-styles><{name} {declarations} s:name="P"><s:page-layout-properties {properties}/><s:header-style><s:header-footer-properties {region}/></s:header-style></{name}></o:automatic-styles><o:master-styles><s:master-page s:name="M" s:page-layout-name="P"/></o:master-styles>"#
        );
        for file in settings_files(&parts) {
            let dump = file.dump().unwrap();
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|w| w.property_wire() == Some("pageLayout"))
                    .count(),
                expected,
                "{properties}"
            );
            let replay = create(FileFormat::Odt)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap();
            for doc in [&file, replay.file()] {
                assert_eq!(property(doc, "marginTop").as_deref(), Some("1.27cm"));
            }
            let saved = file
                .set("/", Props::from_wire([("marginTop", "2cm")]))
                .unwrap();
            assert_eq!(property(&saved, "marginTop").as_deref(), Some("2cm"));
            assert_eq!(
                saved
                    .set("/", Props::from_wire([("marginTop", "2cm")]))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                saved.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn unreadable_settings_warn_once_per_group() {
    let parts = r#"<o:styles><s:default-style s:family="paragraph"><s:text-properties f:font-size="9pt"/></s:default-style><s:default-style s:family="paragraph"><s:text-properties f:language="fr"/></s:default-style></o:styles><o:automatic-styles><s:page-layout s:name="P"><s:page-layout-properties f:margin-top="1cm"/><s:footer-style><s:header-footer-properties f:min-height="22pt"/></s:footer-style></s:page-layout></o:automatic-styles><o:master-styles><s:master-page s:name="M" s:page-layout-name="missing"/></o:master-styles>"#;
    for file in settings_files(parts) {
        let dump = file.dump().unwrap();
        for key in ["pageLayout", "docDefaults"] {
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|w| w.property_wire() == Some(key))
                    .count(),
                1,
                "{key}"
            );
        }
    }
}

#[path = "settings_names.rs"]
mod settings_names;

#[test]
fn optional_settings_never_displace_numbering_or_body_content() {
    let styles = r#"<o:styles xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <t:list-style s:name="N"><t:list-level-style-number t:level="1" s:num-format="1" s:num-suffix="."/></t:list-style>
        <s:default-style s:family="paragraph"><s:text-properties f:font-size="14pt"/></s:default-style>
    </o:styles>"#;
    let numbering = format!(
        "{}</o:styles>",
        styles.split("<s:default-style").next().unwrap()
    );
    for (empty, room) in [(9995, true), (9998, false)] {
        let body = format!(
            r#"{}<t:list t:style-name="N"><t:list-item><t:p>Last</t:p></t:list-item></t:list>"#,
            "<t:p/>".repeat(empty)
        );
        let source = super::with_styles("", styles, &body);
        let dump = source.dump().unwrap();
        let control = super::with_styles("", &numbering, &body).dump().unwrap();
        assert_eq!(
            dump.items().len(),
            control.items().len() + usize::from(room)
        );
        assert_eq!(&dump.items()[..control.items().len()], control.items());
        if room {
            assert_eq!(dump.items()[1].kind.as_deref(), Some("abstractNum"));
        } else {
            assert!(
                dump.warnings()
                    .iter()
                    .any(|w| w.property_wire() == Some("docDefaults"))
            );
        }
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let text = replay.file().text().unwrap();
        assert_eq!(text.lines().count(), empty + 1);
        assert!(text.ends_with("Last"));
        assert_eq!(
            property(replay.file(), "docDefaults.fontSize").as_deref(),
            room.then_some("14pt")
        );
    }
}
