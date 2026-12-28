//! Explicit no-fill overrides a coloured parent. An absent operand inherits.
use super::{BatchMode, File, FileFormat, add, check, create, open_bytes, read, set};

const P: &str = "/body/p[2]";
const R: &str = "/body/p[2]/r[1]";
const CHILD: &str = "/styles/Child";

fn paragraph() -> super::BatchItem<'static> {
    let mut item = add(&[("text", "Example")]);
    item.kind = Some("paragraph".into());
    item.parent = Some("/body".into());
    item
}

fn shaded(kind: &str, target: &str) -> File {
    let mut items = vec![
        add(&[("name", "Parent"), ("type", kind), ("shading", "00FF00")]),
        add(&[("name", "Child"), ("type", kind), ("basedOn", "Parent")]),
        paragraph(),
    ];
    if kind == "paragraph" {
        items.push(set(P, &[("style", "Child")]));
    } else {
        let name = if target == R { "Parent" } else { "Child" };
        items.push(set(R, &[("rStyle", name)]));
    }
    let base = create(FileFormat::Doc)
        .unwrap()
        .batch(&items, BatchMode::Atomic)
        .unwrap()
        .into_file();
    assert_eq!(read(&base, CHILD, "shading"), None);
    let edit = base.apply(set(target, &[("shading", "auto")])).unwrap();
    open_bytes(edit.file().to_bytes().unwrap()).unwrap()
}

fn verify(kind: &str, target: &str) {
    let file = shaded(kind, target);
    let (path, selector) = if kind == "paragraph" {
        (P, "p")
    } else {
        (R, "r")
    };
    let dump = file.dump().unwrap();
    let blank = create(FileFormat::Doc).unwrap();
    for doc in [
        &file,
        blank.batch(dump.items(), BatchMode::Atomic).unwrap().file(),
        blank
            .batch(dump.items(), BatchMode::BestEffort)
            .unwrap()
            .file(),
    ] {
        check(doc, "/styles/Parent", "shading", "#00FF00");
        check(doc, target, "shading", "auto");
        check(doc, path, "shading", "auto");
        let query = format!("{selector}[shading=auto]");
        assert_eq!(doc.query(query.as_str()).unwrap().count(), 1);
        if target == CHILD {
            assert_eq!(doc.query("style[shading=auto]").unwrap().count(), 1);
        }
        let same = doc.apply(set(target, &[("shading", "auto")])).unwrap();
        assert_eq!(same.file().to_bytes().unwrap(), doc.to_bytes().unwrap());
    }
}

#[test]
fn paragraph_style_clears_parent() {
    verify("paragraph", CHILD);
}

#[test]
fn paragraph_clears_inherited_fill() {
    verify("paragraph", P);
}

#[test]
fn run_clears_character_style() {
    verify("character", R);
}

#[test]
fn character_style_clears_parent() {
    verify("character", CHILD);
}

#[cfg(feature = "conversion")]
#[test]
fn no_fill_overrides_survive_docx_and_rtf_conversion() {
    use std::io::{Cursor, Read};
    for (kind, target) in [
        ("paragraph", CHILD),
        ("paragraph", P),
        ("character", CHILD),
        ("character", R),
    ] {
        let source = shaded(kind, target);
        let bytes = source.convert_to(FileFormat::Docx).unwrap().output;
        let part = if target == CHILD {
            "word/styles.xml"
        } else {
            "word/document.xml"
        };
        let mut xml = String::new();
        zip::ZipArchive::new(Cursor::new(bytes))
            .unwrap()
            .by_name(part)
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        assert!(
            xml.contains(r#"<w:shd w:val="clear" w:color="auto" w:fill="auto""#),
            "{kind} {target}: {xml}"
        );
        let rtf = String::from_utf8(source.convert_to(FileFormat::Rtf).unwrap().output).unwrap();
        let control = if kind == "paragraph" {
            r"\cbpat0"
        } else {
            r"\chcbpat0"
        };
        let body = rtf.rsplit_once(r"\pard").unwrap().1;
        assert!(body.contains(control), "{kind} {target}: {rtf}");
    }
}

fn explicit_on_blank(path: &str) {
    let blank = create(FileFormat::Doc)
        .unwrap()
        .apply(paragraph())
        .unwrap()
        .into_file();
    assert_eq!(read(&blank, path, "shading"), None);
    let explicit = blank.apply(set(path, &[("shading", "auto")])).unwrap();
    check(explicit.file(), path, "shading", "auto");
    let repeated = explicit
        .file()
        .apply(set(path, &[("shading", "auto")]))
        .unwrap();
    assert_eq!(
        explicit.file().to_bytes().unwrap(),
        repeated.file().to_bytes().unwrap()
    );
    let back = explicit.patch().inverse().apply(explicit.file()).unwrap();
    assert_eq!(back.to_bytes().unwrap(), blank.to_bytes().unwrap());
}

#[test]
fn unshaded_paragraph_can_explicitly_disable_shading() {
    explicit_on_blank(P);
}

#[test]
fn unshaded_run_can_explicitly_disable_shading() {
    explicit_on_blank(R);
}
