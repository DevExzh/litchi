use super::{Code, prop, regressions::document};
use litchi_ops::{
    BatchItem, BatchMode, ItemResult, Key, Props,
    batch::{Options, Unsupported},
    props,
};

const P: &str = "/body/p[1]";
fn set(path: &'static str, args: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire(
        args.iter().copied().chain([("shading", "112233")]),
    ));
    item
}

#[test]
fn warnings_name_the_supplied_key_and_apply_the_supported_remainder() {
    let src = document("", "<text:p>one</text:p>");
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (name, value) in [
        ("listStyle", "upperRoman"),
        ("listStyle", "roman"),
        ("numLevel", "1"),
        ("numLevel", "9"),
        ("pbdr.left", "triple;8;112233"),
        ("BORDER.Top", "single;8;auto"),
        ("border.top", "single"),
        ("border.left", "single;4"),
        ("tabs", "720:bar"),
        ("tabstops", "-720"),
        ("tabs", "720:num"),
        ("tabs", "720:left:heavy"),
    ] {
        let item = set(P, &[(name, value)]);
        let error = src.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{name}={value}");
        assert_eq!(error.property_wire(), Some(name));
        let edit = src.apply_with(&item, &warn).unwrap();
        assert_eq!(edit.value().warnings.len(), 1);
        assert_eq!(prop(edit.file(), P, "shading").as_deref(), Some("#112233"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = src
                .batch_with(
                    [&item],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            let ItemResult::Applied(result) = &edit.value()[0] else {
                panic!("batch refused {name}")
            };
            assert_eq!(result.warnings[0].property_wire(), Some(name));
            assert_eq!(prop(edit.file(), P, "shading").as_deref(), Some("#112233"));
        }
    }
    for args in [
        [("border.left", "none"), ("pbdr.left", "none")],
        [("listStyle", "bullet"), ("start", "3")],
        [("start", "3"), ("listStyle", "none")],
    ] {
        let item = set(P, &args);
        assert!(src.apply(&item).is_err());
        let result = src.apply_with(&item, &warn).unwrap();
        assert_eq!(result.value().warnings.len(), 1);
        assert_eq!(
            prop(result.file(), P, "shading").as_deref(),
            Some("#112233")
        );
    }
    for pair in [
        ("start", "40000"),
        ("tabs", "50000"),
        ("border.top", "garbage"),
    ] {
        let item = set(P, &[pair]);
        assert_eq!(
            src.apply_with(&item, &warn).unwrap_err().code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn list_ownership_refusals_do_not_hide_other_properties() {
    let src = document(
        r#"<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1"/></text:list-style>"#,
        r#"<text:p><office:annotation><text:p>comment</text:p></office:annotation></text:p><text:list text:style-name="L"><text:list-item><text:p>numbered</text:p></text:list-item></text:list>"#,
    );
    for (path, k, v) in [
        ("/body/p[1]/comment[1]/p[1]", "listStyle", "ordered"),
        ("/body/list[1]/listItem[1]/p[1]", "listStyle", "none"),
        ("/body/list[1]/listItem[1]/p[1]", "numLevel", "2"),
        ("/body/list[1]/listItem[1]/p[1]", "start", "5"),
    ] {
        let edit = src
            .apply_with(
                set(path, &[(k, v)]),
                &Options::new().unsupported(Unsupported::Warn),
            )
            .unwrap();
        assert_eq!(edit.value().warnings[0].property_wire(), Some(k));
        assert_eq!(
            prop(edit.file(), path, "shading").as_deref(),
            Some("#112233")
        );
    }
}

#[test]
fn fractional_padding_keeps_source_units_and_unwritable_edges_warn_once() {
    let doc = document(
        r##"<style:style style:family="paragraph" style:name="P"><style:paragraph-properties fo:padding="0.0138in" fo:border="0.06pt solid #000000"/></style:style>"##,
        r#"<text:p text:style-name="P">one</text:p><text:p text:style-name="P">two</text:p>"#,
    );
    let value = prop(&doc, P, "padding.left").unwrap();
    assert_eq!(value, "0.99pt");
    assert_eq!(
        doc.set(P, props! {Key::wire("padding.left")=>value})
            .unwrap()
            .to_bytes()
            .unwrap(),
        doc.to_bytes().unwrap()
    );
    assert_eq!(
        doc.dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|e| e.property_wire().is_some_and(|s| s.starts_with("border.")))
            .count(),
        1
    );
}

#[test]
fn a_numbered_paragraph_with_extra_markup_keeps_it_in_warning_mode() {
    let source = document(
        r#"<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1"/></text:list-style>"#,
        r#"<text:numbered-paragraph xml:id="keep" text:list-id="group" text:style-name="L"><text:number>9</text:number><text:p>nine</text:p></text:numbered-paragraph>"#,
    );
    let edit = source
        .apply_with(
            set(P, &[("ListStyle", "none")]),
            &Options::new().unsupported(Unsupported::Warn),
        )
        .unwrap();
    assert_eq!(edit.value().warnings[0].property_wire(), Some("ListStyle"));
    let bytes = edit.file().to_bytes().unwrap();
    let xml = String::from_utf8_lossy(&bytes);
    assert!(xml.contains("xml:id=\"keep\"") && xml.contains("<text:number>9</text:number>"));
    assert_eq!(prop(edit.file(), P, "shading").as_deref(), Some("#112233"));
}

/// A second collection beside one under another prefix would be invalid.
#[test]
fn tab_stops_under_an_alternate_prefix_are_kept_and_named() {
    const STYLE: &str = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    let style = |name: &str| {
        format!(
            r#"<style:style style:name="{name}" style:family="paragraph"><style:paragraph-properties><q:tab-stops xmlns:q="{STYLE}"><q:tab-stop q:position="2cm"/></q:tab-stops></style:paragraph-properties></style:style>"#
        )
    };
    let source = document(
        &style("Named"),
        r#"<text:p text:style-name="P1">one</text:p>"#,
    );
    let xml = String::from_utf8(source.to_bytes().unwrap()).unwrap();
    let named = xml.replace(
        "<office:automatic-styles/>",
        &format!(
            "<office:automatic-styles>{}</office:automatic-styles>",
            style("P1")
        ),
    );
    let source = litchi_ops::open_bytes(named.into_bytes()).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (path, key) in [(P, "tabs"), (P, "TabStops"), ("/styles/Named", "tabs")] {
        let item = set(path, &[(key, "720")]);
        let error = source.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{path} {key}");
        assert_eq!(error.property_wire(), Some(key));
        let edit = source.apply_with(&item, &warn).unwrap();
        assert_eq!(edit.value().warnings[0].property_wire(), Some(key));
        assert_eq!(
            prop(edit.file(), path, "shading").as_deref(),
            Some("#112233")
        );
        let after = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
        assert_eq!(
            after.matches("tab-stops xmlns:q").count(),
            if path == P { 3 } else { 2 },
            "{path}"
        );
        assert!(!after.contains("<style:tab-stops"), "{path}");
    }
    let dump = source.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|warning| warning.to_string().contains("tabs"))
    );
}
