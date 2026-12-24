//! Values and keys that OfficeCLI scripts use: taken where they can be
//! written, else left out alone when unsupported properties are skipped.
use super::{NAMESPACES, package};
use crate::batch::{Options, Unsupported};
use crate::{BatchItem, Code, File, Props};

fn body(xml: &str) -> File {
    let xml = format!("<w:document {NAMESPACES}><w:body>{xml}<w:sectPr/></w:body></w:document>");
    crate::open_bytes(package(&xml, None)).unwrap()
}

fn read(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap_or_else(|e| panic!("{path}: {e}"));
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn item<'a>(
    command: &'static str,
    path: &'static str,
    props: &[(&'a str, &'a str)],
) -> BatchItem<'a> {
    let mut item = BatchItem::new(command);
    if command == "add" {
        item.parent = Some(path.into());
        item.kind = Some("paragraph".into());
    } else {
        item.path = Some(path.into());
    }
    item.props = Some(Props::from_wire(props.iter().copied()));
    item
}

/// Applies `item` skipping unsupported properties; the skipped keys.
fn skipping(file: &File, item: &BatchItem<'_>) -> (File, Vec<String>) {
    let options = Options::new().unsupported(Unsupported::Warn);
    let commit = file.apply_with(item, &options).unwrap();
    let keys = commit
        .value()
        .warnings
        .iter()
        .map(|warning| {
            assert_eq!(warning.code(), Code::UnsupportedProperty);
            warning.property_wire().unwrap().to_owned()
        })
        .collect();
    (commit.into_file(), keys)
}

const TEXT: &str = "<w:p><w:r><w:t>One</w:t></w:r></w:p>";

#[test]
fn underline_takes_the_spellings_of_officecli() {
    let file = body(TEXT);
    for (given, stored) in [
        ("true", "single"),
        ("1", "single"),
        ("false", "none"),
        ("0", "none"),
        ("wavy", "wave"),
        ("Dashed", "dash"),
        ("longdash", "dashLong"),
        ("dashdot", "dotDash"),
        ("dashdotdot", "dotDotDash"),
        ("word", "words"),
        ("dotted-heavy", "dottedHeavy"),
        ("doubleWave", "wavyDouble"),
    ] {
        for path in ["/body/p[1]", "/body/p[1]/r[1]"] {
            let set = file
                .set(path, Props::from_wire([("underline", given)]))
                .unwrap_or_else(|e| panic!("{path} {given}: {e}"));
            assert_eq!(
                read(&set, "/body/p[1]/r[1]", "underline").as_deref(),
                Some(stored),
                "{path} {given}"
            );
        }
    }
}

#[test]
fn a_value_that_is_not_written_is_skipped_alone() {
    let file = body(TEXT);
    for (key, value) in [
        ("color", "FFFFFF;themeColor=background1"),
        ("underline", ""),
    ] {
        for (path, other) in [("/body/p[1]", "size"), ("/body/p[1]/r[1]", "bold")] {
            let props = [
                (key, value),
                (other, if other == "size" { "14pt" } else { "true" }),
            ];
            assert_eq!(
                file.set(path, Props::from_wire(props)).unwrap_err().code(),
                Code::UnsupportedProperty
            );
            let (next, skipped) = skipping(&file, &item("set", path, &props));
            assert_eq!(skipped, [key]);
            assert!(read(&next, "/body/p[1]/r[1]", other).is_some(), "{path}");
        }
    }
    let error = file
        .apply_with(
            item("set", "/body/p[1]", &[("underline", "zigzag")]),
            &Options::new().unsupported(Unsupported::Warn),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn the_last_of_repeated_paragraph_formatting_wins() {
    let file = body(TEXT);
    let next = file
        .set(
            "/body/p[1]",
            Props::from_wire([("bold", "true"), ("align", "center"), ("bold", "false")]),
        )
        .unwrap();
    assert_eq!(
        read(&next, "/body/p[1]/r[1]", "bold").as_deref(),
        Some("false")
    );
}

#[test]
fn a_new_text_box_paragraph_goes_on_without_its_list() {
    let boxed = r#"<w:p><w:r><w:t>host</w:t></w:r></w:p>"#;
    let file = body(boxed)
        .add(
            "/body",
            crate::NewNode::wire("textbox").prop(crate::Key::wire("text"), "in"),
        )
        .unwrap()
        .into_file();
    let props = [
        ("text", "new"),
        ("listStyle", "bullet"),
        ("start", "3"),
        ("align", "center"),
    ];
    let (next, skipped) = skipping(&file, &item("add", "/body/textbox[1]", &props));
    assert_eq!(skipped, ["listStyle", "start"]);
    let path = "/body/textbox[1]/p[2]";
    assert_eq!(
        next.get(path).unwrap().view().text().unwrap().as_deref(),
        Some("new")
    );
    assert_eq!(read(&next, path, "align").as_deref(), Some("center"));
}
