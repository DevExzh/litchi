//! Document defaults and the direct formatting of parentless styles.
use super::*;

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    create(FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file()
}

fn private_style(normal: &[(&str, &str)]) -> File {
    let mut items = vec![
        set("/body/p[1]", &[("text", "Hello")]),
        add(&[
            ("name", "Private"),
            ("size", "27pt"),
            ("bold", "true"),
            ("color", "#ABCDEF"),
        ]),
    ];
    let mut second = BatchItem::new("add");
    second.parent = Some("/body".into());
    second.kind = Some("paragraph".into());
    second.props = Some(Props::from_wire([("text", "Second"), ("style", "Private")]));
    items.push(second);
    if !normal.is_empty() {
        items.push(set(NORMAL, normal));
    }
    create(FileFormat::Doc)
        .unwrap()
        .batch(&items, BatchMode::Atomic)
        .unwrap()
        .into_file()
}

#[test]
fn header_fonts_do_not_select_a_private_style() {
    for face in ["font", "font.ea", "font.cs", "font.hAnsi"] {
        let file = private_style(&[(face, "Arial")]);
        for doc in [&file, &replay(&file)] {
            for key in [
                "docDefaults.fontSize",
                "docDefaults.bold",
                "docDefaults.color",
            ] {
                assert_eq!(read(doc, "/", key), None, "{face} {key}");
            }
            for (key, value) in [("size", "27pt"), ("bold", "true"), ("color", "#ABCDEF")] {
                assert_eq!(read(doc, "/body/p[1]/r[1]", key), None, "{face} {key}");
                check(doc, "/styles/Private", key, value);
                check(doc, "/body/p[2]/r[1]", key, value);
            }
        }
    }
}

#[test]
fn default_faces_and_normal_faces_are_independent() {
    let initial = create(FileFormat::Doc).unwrap();
    let first = initial
        .apply(set(
            NORMAL,
            &[
                ("font", "Arial"),
                ("font.ea", "SimSun"),
                ("font.cs", "Tahoma"),
            ],
        ))
        .unwrap();
    let change = set(
        "/",
        &[
            ("docDefaults.font", "Georgia"),
            ("docDefaults.font.eastAsia", "SimHei"),
        ],
    );
    let after = first.file().apply(&change).unwrap();
    for file in [after.file(), &replay(after.file())] {
        check(file, "/", "docDefaults.font", "Georgia");
        check(file, "/", "docDefaults.font.eastAsia", "SimHei");
        check(file, NORMAL, "font", "Arial");
        check(file, NORMAL, "font.ea", "SimSun");
        check(file, NORMAL, "font.cs", "Tahoma");
    }
    assert!(after.file().apply(&change).unwrap().patch().is_noop());
    assert_eq!(
        after
            .patch()
            .inverse()
            .apply(after.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        first.file().to_bytes().unwrap()
    );
}
