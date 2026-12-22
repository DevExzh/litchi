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
    // The field still refuses a text set, inside its formatting span.
    let error = changed
        .set(field, props! { litchi_ops::Key::wire("text") => "2" })
        .map(drop)
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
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
    let error = file
        .set(shape, props! {litchi_ops::Key::wire("cap")=>"small"})
        .map(drop)
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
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
