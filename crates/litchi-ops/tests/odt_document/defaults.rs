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
    ("trackRevisions", "true", "false"),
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
fn tracking_keeps_the_table_and_protected_tracking_names_the_requested_alias() {
    let keep = r#"<t:changed-region t:id="keep"><t:insertion><o:change-info/></t:insertion></t:changed-region>"#;
    for protection in ["", r#"t:protection-key="AQID""#] {
        let file = super::with_body(
            "",
            &format!(
                r#"<t:tracked-changes t:track-changes="false" {protection}>{keep}</t:tracked-changes><t:p>Still here</t:p>"#
            ),
        );
        let props = Props::from_wire([("title", "Kept"), ("TrackChanges", "true")]);
        let result = file
            .batch_with(
                &[set(props)],
                &Options::new().unsupported(Unsupported::Warn),
            )
            .unwrap();
        let saved = result.file();
        assert_eq!(property(saved, "title").as_deref(), Some("Kept"));
        assert_eq!(
            property(saved, "trackRevisions").as_deref(),
            Some(if protection.is_empty() {
                "true"
            } else {
                "false"
            })
        );
        assert!(
            String::from_utf8(saved.to_bytes().unwrap())
                .unwrap()
                .contains(keep)
        );
    }
}

#[test]
fn tracking_uses_expanded_names_and_skips_protected_replay() {
    for locked in [true, false] {
        let key = if locked {
            r#" x:protection-key="AQID""#
        } else {
            ""
        };
        let file = super::with_body(
            "",
            &format!(
                r#"<t:tracked-changes xmlns:x="urn:oasis:names:tc:opendocument:xmlns:text:1.0" x:track-changes="true"{key}/><t:p>Body</t:p>"#
            ),
        );
        assert_eq!(property(&file, "trackRevisions").as_deref(), Some("true"));
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            property(replay.file(), "trackRevisions").as_deref(),
            (!locked).then_some("true")
        );
        if !locked {
            let edited = file
                .set("/", Props::from_wire([("trackRevisions", "false")]))
                .unwrap();
            assert_eq!(
                property(&edited, "trackRevisions").as_deref(),
                Some("false")
            );
            assert!(
                String::from_utf8(edited.to_bytes().unwrap())
                    .unwrap()
                    .contains(r#"x:track-changes="false""#)
            );
        }
    }
}
