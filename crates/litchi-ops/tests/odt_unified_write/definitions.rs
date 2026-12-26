use super::{File, open_bytes, prop, regressions::document};
use litchi_ops::{BatchItem, BatchMode, Code, Props};

const LEVEL: &str = "/numbering/abstractNum[1]/level[1]";
const AUTO: &str = "/numbering/abstractNum[2]/level[1]";

fn lists() -> File {
    let source = document(
        r#"<style:style style:name="Label" style:family="text"><style:text-properties fo:font-style="italic"/></style:style><text:list-style style:name="Common"><text:list-level-style-number text:level="1" text:style-name="Label" style:num-format="1" style:num-suffix="."><style:list-level-properties text:space-before="12pt" text:min-label-width="18pt"/></text:list-level-style-number></text:list-style>"#,
        r#"<text:list text:style-name="Auto"><text:list-item><text:p>one</text:p></text:list-item></text:list>"#,
    );
    let flat = String::from_utf8(source.to_bytes().unwrap()).unwrap();
    open_bytes(flat.replace("<office:automatic-styles/>", r#"<office:automatic-styles>
        <text:list-style style:name="Auto">
          <text:list-level-style-bullet text:level="1" text:bullet-char="•">
            <style:list-level-properties text:list-level-position-and-space-mode="label-alignment">
              <style:list-level-label-alignment fo:text-indent="-9pt" fo:margin-left="24pt" text:label-followed-by="space"/>
            </style:list-level-properties>
            <!--retain--><style:text-properties fo:font-weight="bold" fo:letter-spacing="1pt"/>
          </text:list-level-style-bullet>
          <text:list-level-style-image text:level="2" xlink:href="Pictures/dot.png"/>
        </text:list-style></office:automatic-styles>"#).into_bytes()).unwrap()
}

#[test]
fn common_and_automatic_levels() {
    let file = lists();
    assert_eq!(file.query("level").unwrap().count(), 3);
    assert_eq!(prop(&file, LEVEL, "format").as_deref(), Some("decimal"));
    assert_eq!(prop(&file, LEVEL, "italic").as_deref(), Some("true"));
    for (key, expected) in [
        ("lvlText", "•"),
        ("indent", "480"),
        ("hanging", "180"),
        ("suff", "space"),
    ] {
        assert_eq!(prop(&file, AUTO, key).as_deref(), Some(expected));
    }
    let image = "/numbering/abstractNum[2]/level[2]";
    assert_eq!(prop(&file, image, "format").as_deref(), Some("picture"));
    assert_eq!(prop(&file, image, "lvlText"), None);
}

#[test]
fn level_edits_are_atomic_and_keep_other_styles_and_unknown_bytes() {
    let source = lists();
    let changes = [
        ("format", "upperRoman"),
        ("lvlText", "(%1)"),
        ("start", "3"),
        ("justification", "right"),
        ("suff", "tab"),
        ("indent", "720"),
        ("hanging", "180"),
        ("font", "Times New Roman"),
        ("size", "16pt"),
        ("color", "#123456"),
        ("bold", "false"),
        ("italic", "true"),
    ];
    for path in [LEVEL, AUTO] {
        let edit = source
            .edit(|tx| {
                tx.set(path, Props::from_wire(changes))?;
                Ok(())
            })
            .unwrap();
        let doc = super::reopen(edit.file());
        for (key, value) in changes {
            assert_eq!(
                prop(&doc, path, key).as_deref(),
                Some(value),
                "{path} {key}"
            );
        }
        let bytes = doc.to_bytes().unwrap();
        let xml = std::str::from_utf8(&bytes).unwrap();
        assert!(xml.contains("<!--retain-->") && xml.contains("fo:letter-spacing=\"1pt\""));
        let other = if path == AUTO { LEVEL } else { AUTO };
        assert_eq!(prop(&doc, other, "format"), prop(&source, other, "format"));
        assert_eq!(
            doc.set(path, Props::from_wire(changes.into_iter().rev()))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source.to_bytes().unwrap()
        );
    }
}

#[test]
fn level_text_and_format_are_validated_together() {
    let file = lists();
    for props in [
        [("format", "bullet"), ("lvlText", "■")],
        [("lvlText", "■"), ("format", "bullet")],
    ] {
        let doc = file.set(LEVEL, Props::from_wire(props)).unwrap();
        assert_eq!(prop(&doc, LEVEL, "lvlText").as_deref(), Some("■"));
        assert_eq!(prop(&doc, LEVEL, "start"), None);
    }
    for (key, value, code) in [
        ("start", "32768", Code::InvalidValue),
        ("suff", "bad", Code::InvalidValue),
        ("LvLText", "%2", Code::UnsupportedProperty),
        ("isLgl", "true", Code::UnsupportedProperty),
        ("color", "#11223344", Code::UnsupportedProperty),
    ] {
        let err = file
            .set(LEVEL, Props::from_wire([("indent", "700"), (key, value)]))
            .unwrap_err();
        assert_eq!(err.code(), code, "{key}: {err}");
        assert_eq!(err.property().unwrap().as_str(), key);
    }
}

#[test]
fn a_second_set_reads_the_new_level() {
    let file = lists();
    let mut first = BatchItem::new("set");
    first.path = Some(LEVEL.into());
    let mut last = first.clone();
    first.props = Some(Props::from_wire([
        ("format", "upperLetter"),
        ("start", "7"),
        ("lvlText", "-%1-"),
        ("indent", "800"),
        ("hanging", "200"),
        ("bold", "true"),
        ("italic", "false"),
        ("font", "Calibri"),
        ("size", "20pt"),
        ("color", "#FF3344"),
        ("justification", "left"),
        ("suff", "tab"),
    ]));
    let expected = [
        ("format", "decimal"),
        ("start", "1"),
        ("lvlText", "%1."),
        ("indent", "600"),
        ("hanging", "360"),
        ("bold", "false"),
        ("italic", "true"),
        ("font", "Times New Roman"),
        ("size", "12pt"),
        ("color", "#002233"),
        ("justification", "right"),
        ("suff", "space"),
    ];
    last.props = Some(Props::from_wire(expected));
    let replay = file.batch(&[first, last], BatchMode::Atomic).unwrap();
    let doc = replay.file();
    for (key, want) in expected {
        assert_eq!(prop(doc, LEVEL, key).as_deref(), Some(want), "{key}");
    }
}

#[test]
fn alternate_declarations_and_shared_character_styles() {
    let style = r#"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>
    <text:list-style style:name="A"><text:list-level-style-number text:level="1" style:num-format="1" text:style-name="B">
      <style:text-properties fo:font-weight="normal" style:font-weight-complex="normal"/>
    </text:list-level-style-number><text:list-level-style-number text:level="2" style:num-format="1" text:style-name="B"/></text:list-style>"#;
    let file = document(style, "");
    assert_eq!(prop(&file, LEVEL, "bold").as_deref(), Some("false"));
    let first = file
        .set(LEVEL, Props::from_wire([("bold", "true")]))
        .unwrap();
    assert_ne!(first.to_bytes().unwrap(), file.to_bytes().unwrap());
    let next = first
        .set(LEVEL, Props::from_wire([("bold", "true")]))
        .unwrap();
    assert_eq!(next.to_bytes().unwrap(), first.to_bytes().unwrap());
    let changed = first
        .set(LEVEL, Props::from_wire([("bold", "false")]))
        .unwrap();
    assert_eq!(prop(&changed, LEVEL, "bold").as_deref(), Some("false"));
    assert_eq!(
        prop(&changed, "/numbering/abstractNum[1]/level[2]", "bold").as_deref(),
        Some("true")
    );
}

#[test]
fn a_referenced_automatic_character_style_is_not_discarded() {
    let source = String::from_utf8(lists().to_bytes().unwrap()).unwrap();
    let file=open_bytes(source
        .replace("<office:automatic-styles>", r#"<office:automatic-styles><style:style style:name="Character" style:family="text"><style:text-properties fo:font-size="16pt"/></style:style>"#)
        .replace("text:bullet-char=",r#"text:style-name="Character" text:bullet-char="#).into_bytes()).unwrap();
    assert_eq!(prop(&file, AUTO, "size").as_deref(), Some("16pt"));
    let err = file
        .set(AUTO, Props::from_wire([("Bold", "false")]))
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property().unwrap().as_str(), "Bold");
    let changed = file
        .set(AUTO, Props::from_wire([("indent", "360")]))
        .unwrap();
    assert_eq!(prop(&changed, AUTO, "size").as_deref(), Some("16pt"));
}

#[test]
fn a_bullet_template_uses_a_number_placeholder() {
    let xml=String::from_utf8(lists().to_bytes().unwrap()).unwrap().replace(
        "text:bullet-char=",
        r#"xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" loext:num-list-format="%1%." style:num-suffix="." text:bullet-char="#,
    );
    let file = open_bytes(xml.as_bytes().to_vec()).unwrap();
    let text = prop(&file, AUTO, "lvlText").unwrap();
    assert_eq!(text, "•.");
    let same = file
        .set(AUTO, Props::from_wire([("lvlText", text)]))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), xml.as_bytes());
}

#[test]
fn staged_level_labels_count_towards_the_edit_limit() {
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_staged_bytes(1)
        .unwrap()
        .build()
        .unwrap();
    let error = lists()
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| edit.set(LEVEL, Props::from_wire([("lvlText", "Step %1")])),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);
}

#[test]
fn a_matching_multilevel_template_is_preserved() {
    let source = document(
        r#"<text:list-style style:name="A">
        <text:list-level-style-number xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" text:level="2" style:num-format="a" text:display-levels="2" style:num-suffix="." loext:num-list-format="%1%.%2%."/>
        </text:list-style>"#,
        "",
    );
    let same = source
        .set(LEVEL, Props::from_wire([("lvlText", "%1.%2.")]))
        .unwrap();
    assert_eq!(source.to_bytes().unwrap(), same.to_bytes().unwrap());
    let changed = source
        .set(LEVEL, Props::from_wire([("lvlText", "%2.")]))
        .unwrap();
    assert_eq!(prop(&changed, LEVEL, "lvlText").as_deref(), Some("%2."));
    assert!(
        !String::from_utf8(changed.to_bytes().unwrap())
            .unwrap()
            .contains("num-list-format")
    );
}

#[test]
fn create_and_replay_a_definition_with_several_levels() {
    use super::{FileFormat, NewNode};
    use litchi_ops::Key;
    let empty = litchi_ops::create(FileFormat::Odt).unwrap();
    let mut definition = NewNode::wire("abstractNum");
    for (k, v) in [
        ("name", "Count"),
        ("type", "multi"),
        ("format", "upperLetter"),
        ("start", "4"),
        ("indent", "720"),
        ("text", "(%1)"),
        ("level1.format", "lowerRoman"),
        ("level1.text", "%1.%2."),
        ("level2.format", "bullet"),
        ("level2.text", "■"),
        ("level2.bold", "true"),
    ] {
        definition = definition.prop(Key::wire(k), v);
    }
    let created = empty.add("/numbering", definition).unwrap();
    assert_eq!(created.path.to_string(), "/numbering/abstractNum[2]");
    let file = super::reopen(&created.file);
    let dumped = file.dump().unwrap();
    let replay = empty.batch(dumped.items(), BatchMode::Atomic).unwrap();
    for f in [&file, replay.file()] {
        assert_eq!(prop(f, AUTO, "start").as_deref(), Some("4"));
        assert_eq!(prop(f, AUTO, "format").as_deref(), Some("upperLetter"));
        assert_eq!(prop(f, AUTO, "lvlText").as_deref(), Some("(%1)"));
        let second = "/numbering/abstractNum[2]/level[2]";
        assert_eq!(prop(f, second, "format").as_deref(), Some("lowerRoman"));
        assert_eq!(prop(f, second, "lvlText").as_deref(), Some("%1.%2."));
        let third = "/numbering/abstractNum[2]/level[3]";
        assert_eq!(prop(f, third, "format").as_deref(), Some("bullet"));
        assert_eq!(prop(f, third, "lvlText").as_deref(), Some("■"));
        assert_eq!(prop(f, third, "bold").as_deref(), Some("true"));
    }
}

#[test]
fn atomic_definition_warnings_keep_the_other_assignments() {
    use litchi_ops::{
        ItemResult,
        batch::{Options, Unsupported},
    };
    let mut item = BatchItem::new("add");
    item.parent = Some("/numbering".into());
    item.kind = Some("abstractNum".into());
    item.props = Some(Props::from_wire([
        ("start", "7"),
        ("Level2.FORMAT", "ordinal"),
    ]));
    let blank = litchi_ops::create(super::FileFormat::Odt).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = blank
            .batch_with(
                [&item],
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        let ItemResult::Applied(result) = &batch.value()[0] else {
            panic!("definition rejected")
        };
        assert_eq!(result.warnings[0].property_wire(), Some("Level2.FORMAT"));
        assert_eq!(prop(batch.file(), AUTO, "start").as_deref(), Some("7"));
    }
}

#[test]
fn paragraphs_use_the_created_list_including_after_replay() {
    use super::{FileFormat, NewNode};
    use litchi_ops::Key;
    let blank = litchi_ops::create(FileFormat::Odt).unwrap();
    let added = blank
        .add(
            "/numbering",
            NewNode::wire("abstractNum")
                .prop(Key::wire("format"), "upperRoman")
                .prop(Key::wire("start"), 3),
        )
        .unwrap()
        .file;
    let mut file = added
        .add(
            "/numbering",
            NewNode::wire("abstractNum")
                .prop(Key::wire("format"), "lowerLetter")
                .prop(Key::wire("start"), 6),
        )
        .unwrap()
        .file;
    for (text, id) in [("one", "1"), ("two", "1"), ("new", "2")] {
        file = file
            .add(
                "/body",
                NewNode::wire("paragraph")
                    .prop(Key::wire("text"), text)
                    .prop(Key::wire("numId"), id),
            )
            .unwrap()
            .file;
    }
    let dump = file.dump().unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    for f in [&file, replay.file()] {
        assert_eq!(prop(f, "/body/p[3]", "numId").as_deref(), Some("2"));
        assert_eq!(
            prop(f, "/body/p[3]", "numFmt").as_deref(),
            Some("lowerLetter")
        );
        assert_eq!(prop(f, "/body/p[3]", "start"), None);
        for p in ["/body/p[1]", "/body/p[2]"] {
            assert_eq!(
                prop(f, p, "numId").as_deref(),
                Some("1"),
                "{p} {:?} {:?}",
                prop(f, p, "listStyle"),
                prop(f, p, "numFmt")
            );
            assert_eq!(prop(f, p, "numFmt").as_deref(), Some("upperRoman"));
            assert_eq!(
                f.set(p, Props::from_wire([("numId", "1")]))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                f.to_bytes().unwrap()
            );
        }
    }
}
