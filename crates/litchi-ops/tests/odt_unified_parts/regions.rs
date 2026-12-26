use super::{open, parts, prop, reopen, text};
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, Code, Key, NewNode, Props, create};

#[test]
fn first_even_and_default_survive_replay() {
    let mut file = create(FileFormat::Odt).unwrap();
    for kind in ["footer", "header"] {
        for role in ["default", "first", "even"] {
            let add = NewNode::wire(kind)
                .prop(Key::wire("type"), role)
                .prop(Key::wire("text"), role)
                .prop(Key::wire("field"), "pagenumber")
                .prop(Key::wire("bold"), true)
                .prop(Key::wire("italic"), false)
                .prop(Key::wire("size"), "14pt")
                .prop(Key::wire("font"), "Noto Sans")
                .prop(Key::wire("color"), "#123456")
                .prop(Key::wire("direction"), "rtl")
                .prop(Key::wire("align"), "right");
            let result = file.add("/", add).unwrap();
            assert_eq!(text(&result.file, &result.path.to_string()), role);
            file = result.file;
        }
    }
    let file = reopen(&file);
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for f in [&file, replay.file()] {
        for kind in ["header", "footer"] {
            for role in ["default", "first", "even"] {
                let path = format!("/{kind}[@type={role}]");
                assert_eq!(text(f, &path), role);
                for (key, value) in [
                    ("field", "page"),
                    ("bold", "true"),
                    ("italic", "false"),
                    ("font", "Noto Sans"),
                    ("size", "14pt"),
                    ("color", "#123456"),
                    ("direction", "rtl"),
                    ("align", "right"),
                ] {
                    assert_eq!(prop(f, &path, key).as_deref(), Some(value), "{path} {key}");
                }
            }
        }
    }
}

#[test]
fn formatting_keeps_fields_and_reverses_exactly() {
    let file = open("odf/corpus/writer-header-footer.odt");
    let before = file.to_bytes().unwrap();
    let path = "/header[1]";
    let props = [
        ("bold", "true"),
        ("italic", "true"),
        ("size", "10.5pt"),
        ("color", "#009933"),
        ("font", "Liberation Serif"),
        ("align", "center"),
        ("direction", "rtl"),
    ];
    let commit = file
        .edit(|tx| {
            tx.set(path, Props::from_wire(props))?;
            Ok(())
        })
        .unwrap();
    let after = reopen(commit.file());
    assert_eq!(text(&after, path), "Header\t1\tTest");
    assert_eq!(text(&after, "/footer[1]"), "Footer\t1\tBottom");
    for (key, value) in props {
        assert_eq!(prop(&after, path, key).as_deref(), Some(value));
        assert_eq!(
            prop(&after, "/footer[1]", key),
            prop(&file, "/footer[1]", key)
        );
    }
    let again = after
        .set(path, Props::from_wire(props.into_iter().rev()))
        .unwrap();
    assert_eq!(after.to_bytes().unwrap(), again.to_bytes().unwrap());
    assert_eq!(
        before,
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap()
    );
}

#[test]
fn region_sets_observe_the_preceding_batch_item() {
    let file = parts();
    let path = "/header[2]";
    let first = [
        ("direction", "rtl"),
        ("align", "center"),
        ("font", "Arial"),
        ("bold", "true"),
        ("italic", "false"),
        ("size", "13pt"),
        ("color", "#AABBCC"),
        ("type", "even"),
        ("text", "a"),
    ];
    let second = [
        ("direction", "ltr"),
        ("align", "left"),
        ("font", "Noto Sans"),
        ("bold", "false"),
        ("italic", "true"),
        ("size", "14pt"),
        ("color", "#112233"),
        ("type", "first"),
        ("text", "b"),
    ];
    let file = file.set(path, Props::from_wire(first)).unwrap();
    let batch = [second, first].map(|props| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire(props));
        item
    });
    let result = file.batch(&batch, BatchMode::Atomic).unwrap();
    let edited = reopen(result.file());
    assert_eq!(text(&edited, path), "a");
    for (key, value) in &first[..8] {
        assert_eq!(prop(&edited, path, key).as_deref(), Some(*value), "{key}");
    }
    assert_eq!(text(&edited, "/header[3]"), "First top");
    for input in [
        [("bold", "true"), ("BOLD", "false")],
        [("type", "default"), ("text", "bad")],
    ] {
        let err = file.set(path, Props::from_wire(input)).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
    }
}

#[test]
fn flat_master_and_body_styles_stay_independent() {
    let flat = r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <office:automatic-styles><style:style style:name="P" style:family="paragraph"><style:text-properties fo:font-weight="bold"/></style:style></office:automatic-styles>
        <office:master-styles><style:master-page style:name="Standard">
        <style:header><text:p text:style-name="P">One</text:p><text:p>Two</text:p></style:header>
        <style:footer><text:p text:style-name="P">Foot</text:p></style:footer>
        </style:master-page></office:master-styles>
        <office:body><office:text><text:p text:style-name="P">Body</text:p></office:text></office:body></office:document>"#;
    let file = super::open_bytes(flat.as_bytes().to_vec()).unwrap();
    assert_eq!(prop(&file, "/header[1]", "bold"), None);
    let changed = reopen(
        &file
            .set("/header[1]", Props::from_wire([("bold", "false")]))
            .unwrap(),
    );
    assert_eq!(
        prop(&changed, "/header[1]", "bold").as_deref(),
        Some("false")
    );
    for other in ["/footer[1]", "/body/p[1]"] {
        assert_eq!(prop(&changed, other, "bold").as_deref(), Some("true"));
    }
}

#[test]
fn field_without_literal_text_gets_a_live_element() {
    let file = create(FileFormat::Odt)
        .unwrap()
        .add(
            "/",
            NewNode::wire("footer").prop(Key::wire("field"), "numPages"),
        )
        .unwrap()
        .file;
    assert_eq!(
        prop(&reopen(&file), "/footer[1]", "field").as_deref(),
        Some("numpages")
    );
}

#[test]
fn warnings_skip_only_the_unsupported_property() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = parts();
    let path = "/header[1]";
    let options = Options::new().unsupported(Unsupported::Warn);
    for (key, value, code) in [
        ("TyPe", "even", Code::UnsupportedProperty),
        ("TeXt", "replace field", Code::UnsupportedProperty),
        ("aLIgn", "distribute", Code::UnsupportedProperty),
        ("cOlOr", "#11223380", Code::UnsupportedProperty),
        ("cOlOr", "garbage", Code::InvalidValue),
        ("DirectION", "wrong", Code::InvalidValue),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        let props = Props::from_wire([(key, value), ("italic", "true")]);
        let err = file.set(path, props.clone()).unwrap_err();
        assert_eq!(err.code(), code, "{key}");
        assert_eq!(err.property_wire(), Some(key));
        item.props = Some(props);
        let result = file.batch_with(&[item], &options);
        if code == Code::UnsupportedProperty {
            assert_eq!(
                prop(result.unwrap().file(), path, "italic").as_deref(),
                Some("true")
            );
        } else {
            assert_eq!(result.unwrap_err().code(), code);
        }
    }
}
