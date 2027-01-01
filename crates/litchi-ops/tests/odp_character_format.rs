//! ODP character formatting through derived automatic styles:
//! bold, italic, underline, size, colour and font on runs and
//! paragraphs. A set never changes a style other markup may share; it
//! copies the node's automatic style under a new name, merges the
//! properties, and points the node at the copy. Every other byte of
//! `content.xml` keeps its source.

#![cfg(feature = "odp")]

use litchi_ops::vocab::tokens::Underline;
use litchi_ops::{Code, File, keys, props};

fn open(relative: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative);
    litchi_ops::open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"))
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

fn content(file: &File) -> String {
    let package = litchi_odp::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    package.presentation().unwrap().content_xml().to_owned()
}

fn reopen(file: &File) -> File {
    litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap()
}

const RUN: &str = "/slide[1]/shape[2]/p[1]/r[1]";

#[test]
fn run_formatting_derives_a_style_and_keeps_the_rest() {
    let file = open("odf/corpus/impress-basic.odp");
    // `T1` sets 24pt and nothing else.
    assert_eq!(prop(&file, RUN, "size").as_deref(), Some("24pt"));
    // The frame inherits normal weight from the Default-outline1 presentation style.
    assert_eq!(prop(&file, RUN, "bold").as_deref(), Some("false"));
    let source = content(&file);
    let changed = file
        .set(
            RUN,
            props! { keys::odp::run::UNDERLINE => Underline::Single, litchi_ops::Key::wire("bold") => true, litchi_ops::Key::wire("italic") => true, litchi_ops::Key::wire("color") => "C00000", litchi_ops::Key::wire("font") => "Liberation Serif" },
        )
        .unwrap();
    let changed = reopen(&changed);
    assert_eq!(prop(&changed, RUN, "bold").as_deref(), Some("true"));
    assert_eq!(prop(&changed, RUN, "italic").as_deref(), Some("true"));
    assert_eq!(prop(&changed, RUN, "size").as_deref(), Some("24pt"));
    assert_eq!(prop(&changed, RUN, "color").as_deref(), Some("#C00000"));
    assert_eq!(
        prop(&changed, RUN, "font").as_deref(),
        Some("Liberation Serif")
    );
    assert_eq!(prop(&changed, RUN, "underline").as_deref(), Some("true"));
    assert_eq!(
        changed.get(RUN).unwrap().get(keys::run::UNDERLINE).unwrap(),
        Some(Underline::Single)
    );
    let cleared = changed
        .set(RUN, props! { keys::odp::run::UNDERLINE => Underline::None })
        .unwrap();
    let cleared = reopen(&cleared);
    assert_eq!(prop(&cleared, RUN, "underline").as_deref(), Some("false"));
    assert_eq!(
        cleared.get(RUN).unwrap().get(keys::run::UNDERLINE).unwrap(),
        Some(Underline::None)
    );
    let style = prop(&changed, RUN, "style").unwrap();
    assert_ne!(style, "T1");
    // The other runs that share T1 keep it, and their formatting.
    assert_eq!(
        prop(&changed, "/slide[1]/shape[2]/p[2]/r[1]", "style").as_deref(),
        Some("T1")
    );
    assert_eq!(
        prop(&changed, "/slide[1]/shape[2]/p[2]/r[1]", "bold").as_deref(),
        Some("false")
    );
    // Only the span's start tag and the new style differ.
    let after = content(&changed);
    let definition = after
        .find(&format!("<style:style style:name=\"{style}\""))
        .unwrap();
    let end = definition + after[definition..].find("</style:style>").unwrap() + 14;
    let without = format!("{}{}", &after[..definition], &after[end..]);
    let without = without.replacen(
        &format!("text:style-name=\"{style}\">Eins"),
        "text:style-name=\"T1\">Eins",
        1,
    );
    assert_eq!(without, source);
}

#[test]
fn paragraph_formatting_and_no_ops() {
    let file = open("odf/corpus/impress-basic.odp");
    let title = "/slide[1]/shape[1]/p[1]";
    let changed = file
        .set(title, props! { litchi_ops::Key::wire("underline") => true, litchi_ops::Key::wire("size") => "40pt" })
        .unwrap();
    assert_eq!(prop(&changed, title, "underline").as_deref(), Some("true"));
    assert_eq!(prop(&changed, title, "size").as_deref(), Some("40pt"));
    let style = prop(&changed, title, "style").unwrap();
    assert_ne!(style, "P1");
    // The derived paragraph style keeps P1's paragraph properties.
    let after = content(&changed);
    let at = after
        .find(&format!("<style:style style:name=\"{style}\""))
        .unwrap();
    assert!(after[at..].starts_with(&format!(
        "<style:style style:name=\"{style}\" style:family=\"paragraph\"><style:paragraph-properties fo:margin-left=\"0cm\""
    )));
    // A value the style already has is an exact no-op.
    let same = file
        .set(RUN, props! { litchi_ops::Key::wire("size") => "24pt" })
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    // A set of the text and the formatting of one run in one call.
    let both = file
        .set(RUN, props! { litchi_ops::Key::wire("text") => "One", litchi_ops::Key::wire("bold") => true })
        .unwrap();
    assert_eq!(prop(&both, RUN, "bold").as_deref(), Some("true"));
    assert_eq!(
        both.get(RUN).unwrap().view().text().unwrap().as_deref(),
        Some("One")
    );
}

#[test]
fn batches_and_refusals() {
    let file = open("odf/corpus/impress-basic.odp");
    let commit = file
        .edit(|tx| {
            for paragraph in 1..=4 {
                tx.set(
                    format!("/slide[1]/shape[2]/p[{paragraph}]/r[1]").as_str(),
                    props! { litchi_ops::Key::wire("bold") => true },
                )?;
            }
            tx.set(RUN, props! { litchi_ops::Key::wire("italic") => true })?;
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
    for paragraph in 1..=4 {
        let path = format!("/slide[1]/shape[2]/p[{paragraph}]/r[1]");
        assert_eq!(prop(commit.file(), &path, "bold").as_deref(), Some("true"));
    }
    assert_eq!(prop(commit.file(), RUN, "italic").as_deref(), Some("true"));
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());

    // A text set followed by formatting of the same story resolves against
    // the text set's result.
    let commit = file
        .edit(|tx| {
            tx.set(
                "/slide[1]/shape[2]/p[1]",
                props! { litchi_ops::Key::wire("text") => "Plain" },
            )?;
            tx.set(
                "/slide[1]/shape[2]/p[1]/r[1]",
                props! { litchi_ops::Key::wire("bold") => true },
            )?;
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 2);
    assert_eq!(
        prop(commit.file(), "/slide[1]/shape[2]/p[1]/r[1]", "bold").as_deref(),
        Some("true")
    );

    let error = file
        .set(RUN, props! { litchi_ops::Key::wire("color") => "accent1" })
        .map(drop)
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue, "{error}");
    let error = file
        .set(
            "/slide[1]/shape[1]",
            props! { litchi_ops::Key::wire("textWarp") => "archUp" },
        )
        .map(drop)
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty, "{error}");
}

/// A shape, a table cell and the notes take formatting as a
/// whole; every run then reads it, and the inverse restores the bytes.
#[test]
fn shapes_cells_and_notes_take_formatting_as_a_whole() {
    let file = open("odf/corpus/impress-basic.odp")
        .set(
            "/slide[1]/notes",
            props! { litchi_ops::Key::wire("text") => "Speaker notes" },
        )
        .unwrap();
    let file = reopen(&file);
    let shape = "/slide[1]/shape[2]";
    assert_eq!(prop(&file, shape, "size"), None, "the levels differ");
    let commit = file
        .edit(|tx| {
            tx.set(shape, props! { litchi_ops::Key::wire("bold") => true, litchi_ops::Key::wire("size") => "20pt" })?;
            tx.set("/slide[1]/notes", props! { litchi_ops::Key::wire("italic") => true })?;
            Ok(())
        })
        .unwrap();
    let changed = reopen(commit.file());
    assert_eq!(prop(&changed, shape, "bold").as_deref(), Some("true"));
    assert_eq!(prop(&changed, shape, "size").as_deref(), Some("20pt"));
    // The spans' T1..T4 set the size, so they take the new one too.
    for path in [
        "/slide[1]/shape[2]/p[1]/r[1]",
        "/slide[1]/shape[2]/p[3]/r[1]",
    ] {
        assert_eq!(
            prop(&changed, path, "size").as_deref(),
            Some("20pt"),
            "{path}"
        );
        assert_eq!(
            prop(&changed, path, "bold").as_deref(),
            Some("true"),
            "{path}"
        );
    }
    assert_eq!(
        prop(&changed, "/slide[1]/notes", "italic").as_deref(),
        Some("true")
    );
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
    // The same values again: an exact no-op.
    let again = commit
        .file()
        .set(shape, props! { litchi_ops::Key::wire("bold") => true })
        .unwrap();
    assert_eq!(again.to_bytes().unwrap(), commit.file().to_bytes().unwrap());

    let table = open("odf/odp/cellspan.odp");
    let cell = "/slide[1]/table[1]/tr[1]/tc[2]";
    let changed = table
        .set(cell, props! { litchi_ops::Key::wire("underline") => true, litchi_ops::Key::wire("color") => "1F4E79" })
        .unwrap();
    let changed = reopen(&changed);
    assert_eq!(prop(&changed, cell, "underline").as_deref(), Some("true"));
    assert_eq!(prop(&changed, cell, "color").as_deref(), Some("#1F4E79"));
    assert_eq!(
        prop(&changed, "/slide[1]/table[1]/tr[1]/tc[1]", "underline"),
        None
    );
}

/// A flat presentation with a common paragraph style, a link and a field.
const FLAT: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8"?>"#,
    r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
    r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" "#,
    r#"xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" "#,
    r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
    r#"xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" "#,
    r#"xmlns:xlink="http://www.w3.org/1999/xlink" "#,
    r#"xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" "#,
    r#"office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.presentation">"#,
    r#"<office:styles>"#,
    r#"<style:style style:name="Emphasis" style:family="paragraph"><style:text-properties fo:font-weight="bold" fo:font-size="28pt"/></style:style>"#,
    r#"</office:styles>"#,
    r#"<office:automatic-styles>"#,
    r#"<style:style style:name="P1" style:family="paragraph" style:parent-style-name="Emphasis"><style:paragraph-properties fo:text-align="center"/></style:style>"#,
    r#"</office:automatic-styles>"#,
    r#"<office:body><office:presentation><draw:page draw:name="One">"#,
    r#"<draw:frame draw:name="Box" svg:x="1cm" svg:y="1cm" svg:width="10cm" svg:height="3cm"><draw:text-box>"#,
    r#"<text:p text:style-name="P1">See <text:a xlink:href="https://example.com">the site</text:a> on page <text:page-number>1</text:page-number></text:p>"#,
    r#"</draw:text-box></draw:frame></draw:page></office:presentation></office:body></office:document>"#,
);

#[test]
fn links_fields_and_common_styles() {
    let file = litchi_ops::open_bytes(FLAT.as_bytes().to_vec()).unwrap();
    let paragraph = "/slide[1]/shape[1]/p[1]";
    // P1 sets no character property; its parent common style does.
    assert_eq!(prop(&file, paragraph, "bold").as_deref(), Some("true"));
    assert_eq!(prop(&file, paragraph, "size").as_deref(), Some("28pt"));
    assert_eq!(
        prop(&file, "/slide[1]/shape[1]", "bold").as_deref(),
        Some("true")
    );
    let link = "/slide[1]/shape[1]/p[1]/r[2]";
    let field = "/slide[1]/shape[1]/p[1]/r[4]";
    let changed = file
        .edit(|tx| {
            tx.set(link, props! { litchi_ops::Key::wire("italic") => true })?;
            tx.set(field, props! { litchi_ops::Key::wire("color") => "C00000" })?;
            Ok(())
        })
        .unwrap()
        .into_file();
    let changed = litchi_ops::open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(prop(&changed, link, "italic").as_deref(), Some("true"));
    assert_eq!(
        prop(&changed, link, "link").as_deref(),
        Some("https://example.com")
    );
    assert_eq!(prop(&changed, field, "color").as_deref(), Some("#C00000"));
    assert_eq!(
        changed
            .get(field)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("1")
    );
    // Typing over a field inside a formatting span leaves the span in place.
    let literal = changed
        .set(field, props! { litchi_ops::Key::wire("text") => "2" })
        .unwrap();
    assert_eq!(prop(&literal, field, "color").as_deref(), Some("#C00000"));
    assert!(
        !String::from_utf8(literal.to_bytes().unwrap())
            .unwrap()
            .contains("text:page-number")
    );
}

#[test]
fn a_created_deck_takes_run_formatting() {
    let deck = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    let deck = deck
        .add("/", litchi_ops::NewNode::wire("slide"))
        .unwrap()
        .file;
    let deck = deck
        .add(
            "/slide[1]",
            litchi_ops::NewNode::wire("shape")
                .prop(litchi_ops::Key::wire("text"), "Hello")
                .prop(litchi_ops::Key::wire("width"), "8cm")
                .prop(litchi_ops::Key::wire("height"), "2cm"),
        )
        .unwrap()
        .file;
    let path = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    let changed = deck
        .set(path, props! { litchi_ops::Key::wire("bold") => true, litchi_ops::Key::wire("size") => "24pt" })
        .unwrap_or_else(|error| {
            panic!(
                "{error}: {:?}",
                std::error::Error::source(&error).map(ToString::to_string)
            )
        });
    assert_eq!(prop(&changed, path, "bold").as_deref(), Some("true"));
}

#[test]
fn shape_text_overrides_spans_without_changing_shared_styles() {
    use litchi_ops::Key;
    let xml = FLAT.replace("See ", r##"See <text:span text:style-name="T">a</text:span><text:span text:style-name="T">b</text:span>"##)
        .replace("</office:automatic-styles>",r##"<style:style style:name="T" style:family="text"><style:text-properties fo:background-color="#123456" fo:letter-spacing="2pt" style:text-line-through-style="none"/></style:style></office:automatic-styles>"##)
        .replace("</draw:page>", r#"<draw:frame><draw:text-box><text:p text:style-name="P1"><text:span text:style-name="T">sibling</text:span></text:p></draw:text-box></draw:frame></draw:page>"#);
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let shape = "/slide[1]/shape[1]";
    let run = "/slide[1]/shape[1]/p[1]/r[2]";
    let sibling = "/slide[1]/shape[2]";
    assert_eq!(prop(&file, shape, "highlight"), None);
    let edit = || {
        props! {
            Key::wire("strike") => "double", Key::wire("align") => "right",
            Key::wire("highlight") => "#445566", Key::wire("spacing") => -0.5,
            Key::wire("cap") => "all", Key::wire("lang") => "fr-CA",
            Key::wire("font.latin") => "Liberation Sans", Key::wire("font.ea") => "Noto Serif",
            Key::wire("font.cs") => "Amiri", Key::wire("direction") => "rtl",
            Key::wire("lineSpacing") => "120%", Key::wire("spaceBefore") => "3pt",
            Key::wire("spaceAfter") => "4pt"
        }
    };
    let commit = file.edit(|tx| tx.set(shape, edit()).map(drop)).unwrap();
    let updated = reopen(commit.file());
    for (name, value) in [
        ("strike", "double"),
        ("highlight", "#445566"),
        ("spacing", "-0.5"),
        ("cap", "all"),
        ("lang", "fr-CA"),
        ("font.latin", "Liberation Sans"),
        ("font.ea", "Noto Serif"),
        ("font.cs", "Amiri"),
    ] {
        for path in [shape, run] {
            assert_eq!(
                prop(&updated, path, name).as_deref(),
                Some(value),
                "{path} {name}"
            );
        }
    }
    assert_eq!(prop(&updated, shape, "direction").as_deref(), Some("rtl"));
    assert_eq!(prop(&updated, shape, "align").as_deref(), Some("right"));
    assert_eq!(
        prop(&updated, shape, "lineSpacing").as_deref(),
        Some("120%")
    );
    assert_eq!(
        prop(&updated, run, "style"),
        prop(&updated, "/slide[1]/shape[1]/p[1]/r[3]", "style")
    );
    assert_eq!(
        prop(&updated, sibling, "highlight").as_deref(),
        Some("#123456")
    );
    assert_eq!(prop(&updated, sibling, "align").as_deref(), Some("center"));
    assert_eq!(
        updated.set(shape, edit()).unwrap().to_bytes().unwrap(),
        updated.to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}

#[test]
fn paragraph_and_run_styles_survive_reopening() {
    use litchi_ops::Key;
    let file = open("odf/corpus/impress-basic.odp");
    let p = "/slide[1]/shape[2]/p[1]";
    let updated=file.set(p,props!{ Key::wire("align") => "center", Key::wire("marginLeft") => "1cm",
        Key::wire("marginRight") => "2cm",Key::wire("indent") => "-3pt",Key::wire("lineSpacing") => "20pt"}).unwrap();
    let updated = reopen(
        &updated
            .set(
                RUN,
                props! {Key::wire("superscript")=>true,Key::wire("highlight")=>"#AAFF33"},
            )
            .unwrap(),
    );
    assert_eq!(prop(&updated, p, "marginLeft").as_deref(), Some("1cm"));
    assert_eq!(prop(&updated, p, "marginRight").as_deref(), Some("2cm"));
    assert_eq!(prop(&updated, RUN, "superscript").as_deref(), Some("true"));
    assert_eq!(prop(&updated, "/slide[1]/shape[2]", "highlight"), None);
    assert_eq!(prop(&updated, "/slide[1]/shape[2]", "align"), None);
    let lowered = updated
        .set(RUN, props! {Key::wire("subscript")=>true})
        .unwrap();
    assert_eq!(prop(&lowered, RUN, "superscript").as_deref(), Some("false"));
    let raised = lowered
        .set(RUN, props! {Key::wire("baseline")=>"12%"})
        .unwrap();
    assert_eq!(prop(&raised, RUN, "baseline").as_deref(), Some("12%"));
    assert!(
        raised
            .set(
                RUN,
                props! {Key::wire("superscript")=>true,Key::wire("subscript")=>true}
            )
            .is_err()
    );
}

#[test]
fn nested_spans_are_never_reported_as_uniform() {
    let xml = FLAT
        .replace("</office:styles>",r#"<style:style style:family="text" style:name="inner"><style:text-properties fo:text-transform="none"/></style:style></office:styles>"#)
        .replace(
            "See ",
            r#"<text:span>outer<text:span text:style-name="inner">inner</text:span></text:span>"#,
        )
        .replace(
            "fo:font-weight=",
            r#"fo:text-transform="uppercase" fo:font-weight="#,
        );
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let shape = "/slide[1]/shape[1]";
    assert_eq!(prop(&file, shape, "cap"), None);
    let changed = file
        .set(shape, props! {litchi_ops::Key::wire("cap")=>"small"})
        .unwrap();
    assert_eq!(
        prop(&reopen(&changed), shape, "cap").as_deref(),
        Some("small")
    );
}

#[test]
fn inherited_values_and_empty_text_boxes() {
    use litchi_ops::{Key, NewNode};
    let xml=FLAT.replace("<office:styles>",r##"<office:styles><style:style style:name="Master" style:family="presentation"><style:text-properties fo:background-color="#44CC11"/></style:style>"##)
        .replace("<draw:frame ",r#"<draw:frame presentation:style-name="Master" "#);
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let shape = "/slide[1]/shape[1]";
    assert_eq!(prop(&file, shape, "highlight").as_deref(), Some("#44CC11"));
    let equal = file
        .set(
            shape,
            props! {Key::wire("highlight")=>"#44CC11",Key::wire("align")=>"center"},
        )
        .unwrap();
    assert_eq!(equal.to_bytes().unwrap(), file.to_bytes().unwrap());
    let file = file
        .add(
            "/slide[1]",
            NewNode::wire("textbox")
                .prop(Key::wire("width"), "6cm")
                .prop(Key::wire("height"), "4cm")
                .prop(Key::wire("textDirection"), "eaVert")
                .prop(Key::wire("strike"), "single")
                .prop(Key::wire("align"), "center"),
        )
        .unwrap()
        .file;
    let new = "/slide[1]/shape[2]";
    let changed = file
        .set(new, props! {Key::wire("text")=>"first\nsecond"})
        .unwrap();
    assert_eq!(prop(&changed, new, "strike").as_deref(), Some("single"));
    assert_eq!(
        prop(&changed, new, "textDirection").as_deref(),
        Some("eaVert")
    );
    let changed=changed.set(new,props!{Key::wire("text")=>"one\ntwo\nthree",Key::wire("align")=>"left",Key::wire("textDirection")=>"horizontal"}).unwrap();
    assert_eq!(prop(&changed, new, "align").as_deref(), Some("left"));
    assert_eq!(
        prop(&changed, new, "textDirection").as_deref(),
        Some("horizontal")
    );
    let next = changed
        .add(
            new,
            NewNode::wire("paragraph")
                .prop(Key::wire("text"), "four")
                .prop(Key::wire("align"), "right"),
        )
        .unwrap()
        .file;
    assert_eq!(
        prop(&next, "/slide[1]/shape[2]/p[4]", "align").as_deref(),
        Some("right")
    );
    assert_eq!(prop(&next, new, "align"), None);
    assert_eq!(prop(&next, shape, "highlight").as_deref(), Some("#44CC11"));
}

const BOX: &str = "/slide[1]/shape[1]";
const FIRST: &str = "/slide[1]/shape[1]/p[1]/r[1]";

fn text_fixture(styles: &str, body: &str) -> File {
    let xml = FLAT.replace(
        "</office:automatic-styles>",
        &format!("{styles}</office:automatic-styles>"),
    );
    let (head, rest) = xml.split_once("<draw:text-box>").unwrap();
    let (_, tail) = rest.split_once("</draw:text-box>").unwrap();
    litchi_ops::open_bytes(
        format!("{head}<draw:text-box>{body}</draw:text-box>{tail}").into_bytes(),
    )
    .unwrap()
}

#[test]
fn impress_link_inside_a_styled_span_keeps_its_formatting() {
    use litchi_ops::Key;
    let file = text_fixture(
        r##"<style:style style:name="T2" style:family="text"><style:text-properties fo:color="#ff0000" fo:font-size="20pt"/></style:style>"##,
        r#"<text:p text:style-name="P1">see <text:span text:style-name="T2"><text:a xlink:href="https://example.com/" xlink:type="simple">link</text:a></text:span></text:p>"#,
    );
    let link = "/slide[1]/shape[1]/p[1]/r[2]";
    assert_eq!(prop(&file, link, "size").as_deref(), Some("20pt"));
    assert_eq!(prop(&file, link, "color").as_deref(), Some("#FF0000"));
    let edited = file
        .set(
            BOX,
            props! {Key::wire("bold")=>false, Key::wire("color")=>"00FF00"},
        )
        .unwrap()
        .set(
            "/slide[1]/shape[1]/p[1]",
            props! {Key::wire("underline")=>"single"},
        )
        .unwrap()
        .set(link, props! {Key::wire("size")=>"30pt"})
        .unwrap();
    let edited = reopen(&edited);
    for (key, value) in [
        ("size", "30pt"),
        ("color", "#00FF00"),
        ("bold", "false"),
        ("underline", "true"),
    ] {
        assert_eq!(prop(&edited, link, key).as_deref(), Some(value));
    }
    assert!(
        String::from_utf8(edited.to_bytes().unwrap())
            .unwrap()
            .contains(
                r#"<text:a xlink:href="https://example.com/" xlink:type="simple">link</text:a>"#
            )
    );
}

#[test]
fn nested_styles_keep_unrelated_keys() {
    use litchi_ops::Key;
    let file = text_fixture(
        r#"<style:style style:family="text" style:name="It"><style:text-properties fo:font-style="italic"/></style:style><style:style style:family="text" style:name="Inner" style:parent-style-name="It"/>"#,
        r#"<text:p text:style-name="P1"><text:span>outer <text:span text:style-name="Inner">inner</text:span></text:span></text:p>"#,
    );
    for target in [BOX, "/slide[1]/shape[1]/p[1]", FIRST] {
        assert_eq!(prop(&file, target, "bold").as_deref(), Some("true"));
        let edited = file
            .set(target, props! {Key::wire("underline")=>"single"})
            .unwrap();
        assert_eq!(prop(&edited, FIRST, "underline").as_deref(), Some("true"));
        assert_eq!(prop(&edited, target, "italic"), None);
        let changed = edited
            .set(target, props! {Key::wire("italic")=>false})
            .unwrap();
        assert_eq!(
            prop(&reopen(&changed), FIRST, "italic").as_deref(),
            Some("false")
        );
        assert_eq!(prop(&changed, target, "underline").as_deref(), Some("true"));
    }
}

#[test]
fn a_reused_fill_cannot_be_an_in_place_target() {
    use litchi_odf_common::flat::{Limits, Parts};
    use litchi_ops::Key;
    let mut styles = String::new();
    let mut frames = String::new();
    for (name, color) in [("g1", "0000FF"), ("g2", "ff0000")] {
        styles.push_str(&format!(r##"<style:style style:name="{name}" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#{color}"/></style:style>"##));
    }
    for name in ["g1", "g2", "g2"] {
        frames.push_str(&format!(r#"<draw:frame draw:style-name="{name}"><draw:text-box><text:p>box</text:p></draw:text-box></draw:frame>"#));
    }
    let (head, rest) = FLAT.split_once("<draw:frame").unwrap();
    let (_, tail) = rest.split_once("</draw:frame>").unwrap();
    let xml = format!("{head}{frames}{tail}").replace(
        "</office:automatic-styles>",
        &format!("{styles}</office:automatic-styles>"),
    );
    let limits = Limits::default();
    let bytes = Parts::split(xml.as_bytes(), &limits)
        .unwrap()
        .to_bytes(&limits)
        .unwrap();
    for source in [bytes, xml.into_bytes()] {
        let file = litchi_ops::open_bytes(source).unwrap();
        let mut edits = [(BOX, "00FF00"), ("/slide[1]/shape[2]", "0000FF")];
        for _ in 0..2 {
            let result = file
                .edit(|tx| {
                    for (path, value) in edits {
                        tx.set(path, props! {Key::wire("fill")=>value})?;
                    }
                    Ok(())
                })
                .unwrap();
            let output = reopen(result.file());
            for (i, color) in ["#00FF00", "#0000FF", "#FF0000"].iter().enumerate() {
                assert_eq!(
                    prop(&output, &format!("/slide[1]/shape[{}]", i + 1), "fill")
                        .as_ref()
                        .unwrap(),
                    color
                );
            }
            edits.reverse();
        }
    }
}

fn styled_run(attrs: &str) -> File {
    text_fixture(
        &format!(
            r#"<style:style style:name="T" style:family="text"><style:text-properties {attrs}/></style:style>"#
        ),
        r#"<text:p><text:span text:style-name="T">Mixed case</text:span></text:p>"#,
    )
}

#[test]
fn impress_gets_only_the_selected_capitalization() {
    use litchi_ops::Key;
    for attrs in [
        "",
        r#"fo:font-variant="small-caps""#,
        r#"fo:text-transform="none""#,
        r#"fo:text-transform="none" fo:font-variant="normal""#,
    ] {
        let mut file = styled_run(attrs);
        for (mode, expected, other) in [
            ("all", r#"fo:text-transform="uppercase""#, "fo:font-variant"),
            (
                "small",
                r#"fo:font-variant="small-caps""#,
                "fo:text-transform",
            ),
            ("none", r#"fo:text-transform="none""#, "fo:font-variant"),
        ] {
            file=file.set(FIRST,props!{Key::wire("cap")=>mode,Key::wire("spacing")=>2.5,Key::wire("font.ea")=>"Noto Sans",Key::wire("font.cs")=>"Amiri",Key::wire("lang")=>"zh-Hans-CN",Key::wire("strike")=>"double"}).unwrap();
            assert_eq!(prop(&file, FIRST, "cap").as_deref(), Some(mode));
            let name = prop(&file, FIRST, "style").unwrap();
            let xml = String::from_utf8(file.to_bytes().unwrap()).unwrap();
            let tag = xml
                .split_once(&format!(r#"style:name="{name}""#))
                .unwrap()
                .1
                .split_once("</style:style>")
                .unwrap()
                .0;
            assert!(
                tag.contains(expected) && !tag.contains(other),
                "{attrs}: {tag}"
            );
        }
    }
}

#[test]
fn references_take_priority_in_either_attribute_order() {
    use litchi_ops::Key;
    let family = r#"fo:language="ca" fo:country="ES" style:font-family-asian="Family" style:font-family-complex="Other""#;
    let names = r#"style:rfc-language-tag="ca-ES-valencia" style:font-name-asian="Face" style:font-name-complex="CS""#;
    for attrs in [format!("{family} {names}"), format!("{names} {family}")] {
        let file = styled_run(&attrs);
        for (key, want) in [
            ("lang", "ca-ES-valencia"),
            ("font.ea", "Face"),
            ("font.cs", "CS"),
        ] {
            assert_eq!(prop(&file, BOX, key).as_deref(), Some(want));
            let edited = file.set(BOX, props! {Key::wire(key)=>want}).unwrap();
            assert_eq!(
                file.to_bytes().unwrap() == edited.to_bytes().unwrap(),
                key == "lang"
            );
            let same = edited.set(BOX, props! {Key::wire(key)=>want}).unwrap();
            assert_eq!(edited.to_bytes().unwrap(), same.to_bytes().unwrap());
        }
        let edited = file.set(BOX, props! {Key::wire("lang")=>"ca-ES"}).unwrap();
        assert_ne!(file.to_bytes().unwrap(), edited.to_bytes().unwrap());
        assert_eq!(prop(&edited, BOX, "lang").as_deref(), Some("ca-ES"));
    }
}

#[test]
fn old_and_new_inherited_values_are_exact_noops() {
    use litchi_ops::Key;
    let file = open("odf/corpus/impress-basic.odp");
    let bytes = file.to_bytes().unwrap();
    for key in ["bold", "italic", "underline", "size", "color", "font"] {
        let value = prop(&file, BOX, key).unwrap();
        let edited = file.set(BOX, props! {Key::wire(key)=>value}).unwrap();
        assert!(edited.to_bytes().unwrap() == bytes, "{key}");
    }
    let source = FLAT.replace(
        r#"fo:font-weight="bold""#,
        r#"fo:font-weight="bold" style:font-weight-asian="bold" style:font-weight-complex="bold""#,
    );
    let file = litchi_ops::open_bytes(source.into_bytes()).unwrap();
    for props in [
        props! {Key::wire("bold")=>true,Key::wire("align")=>"center"},
        props! {Key::wire("align")=>"center",Key::wire("bold")=>true},
    ] {
        assert_eq!(
            file.set(BOX, props).unwrap().to_bytes().unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn paragraph_spacing_rejects_negative_lengths() {
    use litchi_ops::Key;
    for key in ["spaceBefore", "spaceAfter"] {
        assert_eq!(
            styled_run("")
                .set(BOX, props! {Key::wire(key)=>"-1cm"})
                .map(drop)
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn direct_and_inherited_scripts_do_not_leak_across_language_changes() {
    use litchi_ops::Key;
    let lang = r#"fo:language="zh" fo:script="Hant" fo:country="TW""#;
    let inherited = text_fixture(
        &format!(
            r#"<style:style style:name="H" style:family="paragraph"><style:text-properties {lang}/></style:style>"#
        ),
        "<text:p text:style-name=\"H\">text</text:p>",
    );
    for file in [styled_run(lang), inherited] {
        assert_eq!(prop(&file, FIRST, "lang").as_deref(), Some("zh-Hant-TW"));
        let simplified = file
            .set(FIRST, props! {Key::wire("lang")=>"zh-TW"})
            .unwrap();
        assert_eq!(
            prop(&reopen(&simplified), FIRST, "lang").as_deref(),
            Some("zh-TW")
        );
        let edited = file
            .set(FIRST, props! {Key::wire("lang")=>"en-US"})
            .unwrap();
        assert_eq!(
            prop(&reopen(&edited), FIRST, "lang").as_deref(),
            Some("en-US")
        );
        let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
        assert!(!xml.split("<style:text-properties").any(|tag| {
            tag.split('>')
                .next()
                .is_some_and(|t| t.contains("Hant") && t.contains("language=\"en\""))
        }));
    }
}

#[test]
fn independent_styles_batch_and_overlapping_reads_see_pending_changes() {
    use litchi_ops::Key;
    let shapes=r#"<draw:frame><draw:text-box><text:p text:style-name="P1">another</text:p></draw:text-box></draw:frame>"#.repeat(49);
    let file = litchi_ops::open_bytes(
        FLAT.replace("</draw:page>", &format!("{shapes}</draw:page>"))
            .into_bytes(),
    )
    .unwrap();
    let result = file
        .edit(|tx| {
            for i in 1..=50 {
                tx.set(
                    format!("/slide[1]/shape[{i}]").as_str(),
                    props! {Key::wire("align")=>"end"},
                )?;
            }
            Ok(())
        })
        .unwrap();
    assert_eq!(result.diagnostics().commits(), 1);
    let result = file
        .edit(|tx| {
            tx.set(
                BOX,
                props! {Key::wire("bold")=>false,Key::wire("align")=>"end"},
            )?;
            tx.set(
                BOX,
                props! {Key::wire("bold")=>true,Key::wire("align")=>"center"},
            )?;
            Ok(())
        })
        .unwrap();
    assert_eq!(prop(result.file(), BOX, "align").as_deref(), Some("center"));
    assert_eq!(prop(result.file(), BOX, "bold").as_deref(), Some("true"));
}

#[test]
fn excessive_offsets_and_unreadable_letter_spacing_are_refused() {
    use litchi_ops::Key;
    for (key, value) in [
        ("baseline", "500%"),
        ("baseline", "-101%"),
        ("spacing", "1e300"),
    ] {
        assert!(
            styled_run("")
                .set(FIRST, props! {Key::wire(key)=>value})
                .is_err(),
            "{key} {value}"
        );
    }
}

#[test]
fn a_shape_font_shortcut_sees_the_preceding_run_override() {
    use litchi_ops::Key;
    let file = styled_run("");
    for key in ["font.latin", "font"] {
        let commit = file
            .edit(|tx| {
                tx.set(FIRST, props! {Key::wire(key)=>"Liberation Sans"})?;
                tx.set(BOX, props! {Key::wire(key)=>"Liberation Serif"})?;
                Ok(())
            })
            .unwrap();
        assert_eq!(
            prop(commit.file(), FIRST, key).as_deref(),
            Some("Liberation Serif")
        );
    }
}

#[test]
fn independent_replacements_keep_new_text_and_overrides_in_one_batch() {
    use litchi_ops::Key;
    let frame = r#"<draw:frame><draw:text-box><text:p>old</text:p></draw:text-box></draw:frame>"#;
    let xml = FLAT.replace("</draw:page>", &format!("{}{}</draw:page>", frame, frame));
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let edited = file.edit(|tx|{
        for i in 2..=3 {
            tx.set(format!("/slide[1]/shape[{i}]").as_str(), props!{ Key::wire("text")=>format!("new {i}\nnext"),Key::wire("align")=>"right"})?;
        }
        Ok(())
    }).unwrap();
    assert_eq!(edited.diagnostics().commits(), 1);
    for i in 2..=3 {
        let path = format!("/slide[1]/shape[{i}]");
        assert_eq!(
            prop(edited.file(), &path, "align").as_deref(),
            Some("right")
        );
        assert_eq!(
            edited
                .file()
                .get(path.as_str())
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(format!("new {i}\nnext").as_str())
        );
    }
    assert_eq!(
        edited
            .patch()
            .inverse()
            .apply(edited.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}

#[path = "odp_character_format/inline.rs"]
mod inline;

#[path = "odp_character_format/batches.rs"]
mod batches;

#[path = "odp_character_format/scripts.rs"]
mod scripts;

#[path = "odp_character_format/runs.rs"]
mod runs;

#[path = "odp_character_format/cells.rs"]
mod cells;

#[path = "odp_character_format/hyperlinks.rs"]
mod hyperlinks;
