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
