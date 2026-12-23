use super::*;
use litchi_ops::Key;

const SHAPE: &str = "/Sheet1/shape[1]";
const PICTURE: &str = "/Sheet1/picture[1]";

#[test]
fn formatting_survives_reopen_and_undo() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("text"), "First\nSecond")
                .prop(Key::wire("fill"), "#123456")
                .prop(Key::wire("font.name"), "Liberation Sans")
                .prop(Key::wire("valign"), "ctr")
                .prop(Key::wire("font.bold"), true)
                .prop(Key::wire("align"), "centre")
                .prop(Key::wire("margin"), "1,2pt,3,4"),
        )
        .must()
        .file;
    let file = reopen(&file, false);
    let commit=file.edit(|tx|{
        tx.set(SHAPE,props!{Key::wire("font.size")=>"16pt",Key::wire("color")=>"#22BB44",Key::wire("underline")=>"dbl",Key::wire("italic")=>true,Key::wire("shadow")=>"#110033"})?;
        Ok(())
    }).must();
    let updated = reopen(commit.file(), true);
    assert_eq!(prop(&updated, SHAPE, "fill").as_deref(), Some("#123456"));
    for (key, expected) in [
        ("font", "Liberation Sans"),
        ("valign", "middle"),
        ("bold", "true"),
        ("italic", "true"),
        ("underline", "double"),
        ("align", "center"),
        ("color", "#22BB44"),
        ("margin", "1pt,2pt,3pt,4pt"),
        ("shadow", "#110033"),
    ] {
        let got = prop(&updated, SHAPE, key).unwrap();
        assert_eq!(got, expected, "{key}");
        assert_eq!(
            updated
                .set(SHAPE, props! {Key::wire(key)=>got})
                .must()
                .to_bytes()
                .must(),
            updated.to_bytes().must(),
            "{key}"
        );
    }
    assert!(part(&updated, "content.xml").contains("fo:font-size=\"16pt\""));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
    for props in [
        props! {Key::wire("font.bold")=>false,Key::wire("bold")=>true},
        props! {Key::wire("bold")=>true,Key::wire("font.bold")=>false},
    ] {
        assert!(updated.set(SHAPE, props).is_err());
    }
}

#[test]
fn pictures_and_shapes_share_one_style_publication() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("opacity"), "70%"),
        )
        .must()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("shape").prop(Key::wire("text"), "Shape"),
        )
        .must()
        .file;
    let commit = file
        .edit(|tx| {
            tx.set(
                PICTURE,
                props! {Key::wire("opacity")=>"0.5",Key::wire("shadow")=>"true"},
            )?;
            tx.set(SHAPE, props! {Key::wire("bold")=>true})?;
            Ok(())
        })
        .must();
    assert_eq!(commit.diagnostics().commits(), 1);
    let updated = reopen(commit.file(), false);
    assert_eq!(prop(&updated, PICTURE, "opacity").as_deref(), Some("0.5"));
    assert_eq!(prop(&updated, SHAPE, "bold").as_deref(), Some("true"));
    let xml = part(&updated, "content.xml");
    assert!(xml.contains("draw:image-opacity=\"50%\""));
    assert!(xml.contains("draw:shadow=\"visible\""));
    assert_eq!(
        updated
            .dump()
            .must()
            .warnings()
            .iter()
            .filter(|e| e.to_string().contains("drawings"))
            .count(),
        1
    );
}

#[test]
fn shared_paragraph_and_span_styles_in_flat_sheets() {
    let xml=include_str!("../../../../test-data/odf/ods/sheet-shapes.fods")
      .replace("<office:body>",r#"<office:automatic-styles xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><style:style style:name="para" style:family="paragraph"><style:text-properties fo:font-weight="bold" fo:font-style="italic"/></style:style><style:style style:name="span" style:family="text"><style:text-properties fo:font-weight="normal"/></style:style></office:automatic-styles><office:body>"#)
      .replace("<text:p>Quarterly totals",r#"<text:p text:style-name="para">Quarterly <text:span text:style-name="span">totals</text:span>"#)
      .replace("<text:p>Go",r#"<text:p text:style-name="para">Go"#);
    let path = "/Shapes/shape[1]";
    let file = litchi_ops::open_bytes(xml.as_bytes().to_vec()).must();
    assert_eq!(prop(&file, path, "bold"), None);
    let updated = file
        .set(
            path,
            props! {Key::wire("bold")=>true,Key::wire("italic")=>false},
        )
        .must();
    assert_eq!(prop(&updated, path, "bold").as_deref(), Some("true"));
    assert_eq!(prop(&updated, path, "italic").as_deref(), Some("false"));
    assert_eq!(
        prop(&updated, "/Shapes/shape[2]", "italic").as_deref(),
        Some("true")
    );
    let bytes = updated.to_bytes().must();
    assert!(
        std::str::from_utf8(&bytes)
            .unwrap()
            .contains(r#"<text:p text:style-name="para">Go</text:p>"#)
    );
    assert_eq!(
        updated
            .set(
                path,
                props! {Key::wire("italic")=>false,Key::wire("bold")=>true}
            )
            .must()
            .to_bytes()
            .must(),
        bytes
    );
}

#[test]
fn equal_follow_up_preserves_add_in_either_order() {
    for props in [
        props! { Key::wire("bold") => true, Key::wire("align") => "center" },
        props! { Key::wire("align") => "center", Key::wire("bold") => true },
    ] {
        let commit = workbook()
            .edit(|tx| {
                tx.add(
                    "/Sheet1",
                    NewNode::wire("shape")
                        .prop(Key::wire("text"), "One")
                        .prop(Key::wire("bold"), true)
                        .prop(Key::wire("align"), "center"),
                )?;
                tx.set(SHAPE, props)?;
                Ok(())
            })
            .must();
        assert_eq!(prop(commit.file(), SHAPE, "text").as_deref(), Some("One"));
        assert_eq!(prop(commit.file(), SHAPE, "bold").as_deref(), Some("true"));
        let updated = commit
            .file()
            .edit(|tx| {
                tx.set(SHAPE, props! {Key::wire("bold")=>false})?;
                tx.set(SHAPE, props! {Key::wire("bold")=>true})?;
                Ok(())
            })
            .must();
        assert_eq!(prop(updated.file(), SHAPE, "bold").as_deref(), Some("true"));
    }
}

#[test]
fn drawings_are_children_of_an_empty_sheet() {
    let empty = litchi_ops::create(FileFormat::Ods).must();
    for node in [
        NewNode::wire("shape").prop(Key::wire("text"), "Hello"),
        NewNode::wire("shape")
            .prop(Key::wire("text"), "Hello")
            .prop(Key::wire("bold"), true),
    ] {
        let added = empty.add("/Sheet1", node).must().file;
        assert_eq!(
            prop(&reopen(&added, false), SHAPE, "text").as_deref(),
            Some("Hello")
        );
        let xml = part(&added, "content.xml");
        assert!(xml.find("</table:shapes>").unwrap() < xml.find("</table:table>").unwrap());
    }
    let picture = empty
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("opacity"), "42%"),
        )
        .must()
        .file;
    assert_eq!(
        prop(&reopen(&picture, true), PICTURE, "opacity").as_deref(),
        Some("0.42")
    );
}

#[test]
fn dump_warns_once_per_sheet_with_drawings() {
    let xml = include_str!("../../../../test-data/odf/ods/sheet-shapes.fods").replace(
        "</office:spreadsheet>",
        r#"<table:table table:name="Empty"/>
            <table:table table:name="Other"><table:shapes><draw:rect/></table:shapes></table:table>
            </office:spreadsheet>"#,
    );
    let file = litchi_ops::open_bytes(xml.into_bytes()).must();
    let warnings: Vec<_> = file
        .dump()
        .must()
        .warnings()
        .iter()
        .map(ToString::to_string)
        .filter(|s| s.contains("drawings"))
        .collect();
    assert_eq!(warnings.len(), 2);
    assert!(warnings[0].contains("/sheet[1]"));
    assert!(warnings[1].contains("/sheet[3]"));
}
