//! Ordinary paths that name one element by the identifier stored in the file.
use super::{NAMESPACES, package};
use crate::{Code, File, Key, NewNode, Props};

const LEVELS: &str = r#"<w:p w14:paraId="1A2B3C4D"><w:r><w:t>One</w:t></w:r></w:p><w:p w14:paraId="00000002"><w:r><w:t>Two</w:t></w:r></w:p>"#;

fn body(xml: &str) -> File {
    let xml = format!("<w:document {NAMESPACES}><w:body>{xml}<w:sectPr/></w:body></w:document>");
    crate::open_bytes(package(&xml, None)).unwrap()
}

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap_or_else(|e| panic!("{path}: {e}"));
    let value = node
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string());
    value
}

fn code(file: &File, path: &str) -> Code {
    file.get(path)
        .err()
        .unwrap_or_else(|| panic!("{path}"))
        .code()
}

fn add(file: &File, parent: &str, kind: &str, props: &[(&str, &str)]) -> File {
    let node = NewNode::wire(kind)
        .with_props(Props::from_wire(props.iter().copied()))
        .unwrap();
    file.add(parent, node)
        .unwrap_or_else(|e| panic!("{kind}: {e}"))
        .into_file()
}

#[test]
fn levels_below_an_identified_definition_are_numbered_from_zero() {
    let file = crate::create(litchi_core::FileFormat::Docx).unwrap();
    let file = add(
        &file,
        "/numbering",
        "abstractNum",
        &[("id", "100"), ("type", "multilevel")],
    );
    let set = |path: &str| {
        file.set(path, crate::props! { Key::wire("lvlText") => "Step %4" })
            .unwrap()
    };
    let native = set("/numbering/abstractNum[@id=100]/level[3]");
    let position = native
        .get("/numbering/abstractNum[@id=100]")
        .unwrap()
        .view()
        .path()
        .to_string();
    // The position after the third counts from one.
    let ordinary = format!("{position}/level[4]");
    assert_eq!(value(&native, &ordinary, "lvlText").unwrap(), "Step %4");
    assert_ne!(
        value(&native, &format!("{position}/level[3]"), "lvlText").unwrap(),
        "Step %4"
    );
    for same in [
        ordinary.as_str(),
        "/numbering/abstractNum[@id=100]/level[@ilvl=3]",
        "/numbering/abstractNum[@id=100]/lvl[3]",
    ] {
        assert_eq!(
            set(same).to_bytes().unwrap(),
            native.to_bytes().unwrap(),
            "{same}"
        );
    }
    assert_eq!(
        code(&file, "/numbering/abstractNum[@id=100]/level[9]"),
        Code::PathNotFound
    );
    assert_eq!(
        code(&file, "/numbering/abstractNum[@id=101]"),
        Code::PathNotFound
    );
    for zero in ["level[0]", "lvl[0]", "level[@ilvl=0]"] {
        let node = file.get(format!("/numbering/abstractNum[@id=100]/{zero}").as_str());
        assert_eq!(
            node.unwrap().view().path().to_string(),
            format!("{position}/level[1]")
        );
    }
    for refused in [
        format!("{position}/level[0]"),
        "/numbering/abstractNum[@id=100]/level[1]/level[0]".to_owned(),
        "/body/p[0]".to_owned(),
    ] {
        assert_eq!(code(&file, &refused), Code::InvalidPath, "{refused}");
    }
    // A raw path keeps counting positions.
    let raw = crate::path::raw::path("/numbering/abstractNum[@id=100]/level[3]").unwrap();
    assert_eq!(
        file.get(raw).unwrap().view().path().to_string(),
        format!("{position}/level[3]")
    );
}

#[test]
fn documented_identifiers_name_one_element() {
    let file = add(
        &body(LEVELS),
        "/body/p[1]",
        "comment",
        &[("text", "Check"), ("author", "Ada")],
    );
    let file = add(&file, "/body/p[2]", "footnote", &[("text", "Below")]);
    let comment = value(&file, "/comments/comment[1]", "id").unwrap();
    for (path, want) in [
        ("/body/p[@paraId=1A2B3C4D]".to_owned(), "/body/p[1]"),
        (
            "/body/p[@paraId=1A2B3C4D]/r[1]".to_owned(),
            "/body/p[1]/r[1]",
        ),
        (
            format!("/comments/comment[@commentId={comment}]"),
            "/comments/comment[1]",
        ),
        (
            "/footnote[@footnoteId=1]".to_owned(),
            "/footnotes/footnote[1]",
        ),
    ] {
        let node = file.get(path.as_str());
        let node = node.unwrap_or_else(|e| panic!("{path}: {e}"));
        assert_eq!(node.view().path().to_string(), want, "{path}");
    }
    assert_eq!(code(&file, "/body/p[@paraId=7FFFFFFF]"), Code::PathNotFound);
    assert_eq!(code(&file, "/body/p[@textId=00000001]"), Code::InvalidPath);
}

#[test]
fn a_repeated_identifier_is_refused_on_an_ordinary_path_only() {
    let file = body(&LEVELS.replace("00000002", "1A2B3C4D"));
    let path = "/body/p[@paraId=1A2B3C4D]";
    assert_eq!(code(&file, path), Code::InvalidPath);
    assert!(
        file.set(path, crate::props! { Key::wire("align") => "center" })
            .is_err()
    );
    let raw = crate::path::raw::path(path).unwrap();
    assert_eq!(
        file.get(raw).unwrap().view().path().to_string(),
        "/body/p[1]"
    );

    let marks = r#"<w:p><w:ins w:id="5" w:author="Ada"><w:r><w:t>a</w:t></w:r></w:ins><w:del w:id="5" w:author="Ada"><w:r><w:delText>b</w:delText></w:r></w:del></w:p>"#;
    let file = body(marks);
    assert_eq!(code(&file, "/revision[@id=5]"), Code::InvalidPath);
    assert_eq!(code(&file, "/revision[@author=Ada]"), Code::InvalidPath);
    assert_eq!(code(&file, "/revision[@author=Bob]"), Code::PathNotFound);
    for path in [
        "/revision[@author=Ada][@type=del]",
        "/revision[@id=5][@type=del]",
    ] {
        assert_eq!(value(&file, path, "type").as_deref(), Some("del"), "{path}");
    }
}

#[test]
fn the_forms_view_lists_content_controls_and_form_fields() {
    use crate::view::Mode;
    let file = add(
        &body(LEVELS),
        "/body",
        "formfield",
        &[("name", "Email"), ("text", "a@example.com")],
    );
    let file = add(
        &file,
        "/body",
        "formfield",
        &[("name", "Agree"), ("type", "checkbox"), ("checked", "true")],
    );
    assert_eq!(
        file.view(Mode::Forms).unwrap().trim_end(),
        "[/formfield[1]] text Email a@example.com\n[/formfield[2]] checkbox Agree true"
    );
    let json = serde_json::to_value(file.view_json(Mode::Forms).unwrap()).unwrap();
    assert_eq!(json["forms"][0]["value"], "a@example.com");
    assert_eq!(json["forms"][1]["checked"], true);
    assert!(body(LEVELS).view(Mode::Forms).unwrap().is_empty());

    let controls = r#"<w:sdt><w:sdtPr><w:alias w:val="Name"/><w:tag w:val="n"/><w:text/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Ada</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p><w:r><w:t>in </w:t></w:r><w:sdt><w:sdtPr><w:tag w:val="ok"/><w14:checkbox><w14:checked w14:val="1"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt></w:p><w:sdt><w:sdtPr><w:tag w:val="due"/><w:date w:fullDate="2026-02-01T00:00:00Z"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>"#;
    let file = add(
        &body(controls),
        "/body",
        "formfield",
        &[("name", "Last"), ("text", "z")],
    );
    assert_eq!(
        file.view(Mode::Forms).unwrap().trim_end(),
        "[/body/sdt[1]] text Name Ada\n[/body/p[1]/sdt[1]] checkbox ok true\n[/body/sdt[2]] date due 2026-02-01T00:00:00Z\n[/formfield[1]] text Last z"
    );
}
