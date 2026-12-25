//! Fields and links of binary Word documents, with the keys and results of
//! DOCX.
#![cfg(all(feature = "doc", feature = "docx"))]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props, batch, create, open_bytes};

fn node(kind: &str, props: &[(&str, &str)]) -> NewNode<'static> {
    props
        .iter()
        .fold(NewNode::wire(kind.to_owned()), |node, (key, value)| {
            node.prop(Key::wire((*key).to_owned()), (*value).to_owned())
        })
}

fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    node.view().text().unwrap().unwrap_or_default().into_owned()
}

fn format(file: &File, path: &str) -> Vec<(String, String)> {
    let node = file.get(path).unwrap();
    let mut out: Vec<_> = node
        .view()
        .format()
        .unwrap()
        .map(|p| (p.key().to_owned(), p.to_string()))
        .collect();
    out.sort();
    out
}

fn undone(before: &File, json: &str) -> File {
    let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = before.batch(&commands, BatchMode::Atomic).unwrap();
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == before.to_bytes().unwrap());
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

type Case = (&'static str, &'static [(&'static str, &'static str)]);

const FIELDS: &[Case] = &[
    ("field", &[("fieldType", "date"), ("format", "yyyy-MM")]),
    ("page", &[]),
    ("numpages", &[("fldLock", "true")]),
    (
        "field",
        &[
            ("type", "if"),
            ("condition", "1 = 1"),
            ("trueText", "yes"),
            ("falseText", "a \"no\""),
        ],
    ),
    ("seq", &[("identifier", "Figure"), ("superscript", "true")]),
    (
        "field",
        &[
            ("type", "mergefield"),
            ("fieldName", "First Name"),
            ("text", "Ann"),
        ],
    ),
    ("field", &[("instr", "QUOTE \"x\""), ("text", "x")]),
    ("ref", &[("bookmark", "here"), ("hyperlink", "true")]),
    ("pageref", &[("name", "here")]),
    ("styleref", &[("styleName", "Heading 1")]),
];

const CHANGES: &[(usize, &[(&str, &str)])] = &[
    (1, &[("fieldType", "time")]),
    (1, &[("format", "HH")]),
    (2, &[("fieldType", "section"), ("text", "4")]),
    (4, &[("trueText", "ja"), ("expression", "2 > 1")]),
    (5, &[("id", "Table"), ("text", "9")]),
    (6, &[("name", "Other"), ("format", "#,##0")]),
    (7, &[("instruction", "QUOTE \"y\"")]),
    (8, &[("hyperlink", "false")]),
    (9, &[("name", "there")]),
];

const REFUSED: &[(usize, (&str, &str))] = &[
    (2, ("name", "x")),
    (2, ("hyperlink", "true")),
    (2, ("fldLock", "true")),
    (4, ("fieldType", "nonsense")),
    (6, ("vertAlign", "subscript")),
];

#[test]
fn fields_read_as_in_docx() {
    let mut doc = create(FileFormat::Doc).unwrap();
    let mut docx = create(FileFormat::Docx).unwrap();
    for (kind, props) in FIELDS {
        doc = doc.add("/body", node(kind, props)).unwrap().file;
        docx = docx.add("/body", node(kind, props)).unwrap().file;
    }
    let same = |doc: &File, docx: &File| {
        for index in 1..=FIELDS.len() {
            let path = format!("/field[{index}]");
            assert_eq!(
                format(doc, &path),
                format(docx, &path),
                "{:?}",
                FIELDS[index - 1]
            );
            assert_eq!(text(doc, &path), text(docx, &path));
        }
    };
    doc = open_bytes(doc.to_bytes().unwrap()).unwrap();
    same(&doc, &docx);
    for (index, props) in CHANGES {
        let path = format!("/field[{index}]");
        let props = || Props::from_wire(props.iter().copied());
        doc = doc.set(path.as_str(), props()).unwrap();
        docx = docx.set(path.as_str(), props()).unwrap();
        let again = doc.set(path.as_str(), props()).unwrap();
        assert!(again.to_bytes().unwrap() == doc.to_bytes().unwrap());
    }
    doc = open_bytes(doc.to_bytes().unwrap()).unwrap();
    same(&doc, &docx);
    for (index, (key, value)) in REFUSED {
        let path = format!("/field[{index}]");
        for file in [&doc, &docx] {
            let error = file
                .set(path.as_str(), Props::from_wire([(*key, *value)]))
                .expect_err(key);
            assert_eq!(
                (error.code(), error.property_wire()),
                (Code::UnsupportedProperty, Some(*key)),
                "{path} {key}"
            );
        }
    }
    for case in [&[("type", "if")][..], &[], &[("type", "nonsense")]] {
        let errors = [&doc, &docx].map(|file| {
            let error = file.add("/body", node("field", case)).unwrap_err();
            (error.code(), error.property_wire().map(str::to_owned))
        });
        assert_eq!(errors[0], errors[1]);
    }
}

#[test]
fn fields_go_into_every_story() {
    let file = undone(
        &create(FileFormat::Doc).unwrap(),
        r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Before after"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"Page "}},
        {"command":"add","parent":"/header[1]/p[1]","type":"page","props":{}},
        {"command":"add","parent":"/body/p[2]","type":"numpages","props":{},"index":0},
        {"command":"set","path":"/","props":{"title":"Report"}},
        {"command":"add","parent":"/header[1]/p[1]","type":"field","props":{"fieldType":"title"}},
        {"command":"set","path":"/field[1]","props":{"text":"12"}}
    ]"#,
    );
    assert_eq!(text(&file, "/header[1]"), "Page  PAGE 1 TITLE Report");
    assert_eq!(text(&file, "/field[1]"), "12");
    let removed = undone(&file, r#"[{"command":"remove","path":"/field[1]"}]"#);
    assert_eq!(text(&removed, "/body/p[2]"), "Before after");
}

#[test]
fn links_take_the_formatting_of_docx() {
    let mut doc = create(FileFormat::Doc).unwrap();
    let mut docx = create(FileFormat::Docx).unwrap();
    let looks: &[&[(&str, &str)]] = &[
        &[],
        &[("bold", "true"), ("size", "14")],
        &[("color", "#FF0000"), ("italic", "true"), ("font", "Arial")],
        &[("underline", "double")],
    ];
    let paragraph = || node("paragraph", &[("text", "See ")]);
    doc = doc.add("/body", paragraph()).unwrap().file;
    docx = docx.add("/body", paragraph()).unwrap().file;
    for (index, look) in looks.iter().enumerate() {
        let mut props = vec![("url", "https://example.org/"), ("text", "link")];
        props.extend(*look);
        doc = doc
            .add("/body/p[2]", node("hyperlink", &props))
            .unwrap()
            .file;
        docx = docx
            .add("/body/p[1]", node("hyperlink", &props))
            .unwrap()
            .file;
        assert_eq!(
            format(&doc, &format!("/body/p[2]/hyperlink[{}]", index + 1)),
            format(&docx, &format!("/body/p[1]/hyperlink[{}]", index + 1)),
            "{look:?}"
        );
    }
    let styled = undone(
        &doc,
        r#"[
        {"command":"add","parent":"/styles","type":"style","props":{"id":"Hyperlink","name":"Hyperlink","type":"character","color":"0563C1","underline":"single"}},
        {"command":"add","parent":"/body/p[2]","type":"hyperlink","props":{"anchor":"x","rStyle":"Hyperlink"}}
    ]"#,
    );
    let read = format(&styled, "/body/p[2]/hyperlink[5]");
    for (key, value) in [
        ("rStyle", "Hyperlink"),
        ("color", "#0563C1"),
        ("underline", "single"),
    ] {
        assert!(
            read.contains(&(key.to_owned(), value.to_owned())),
            "{read:?}"
        );
    }
}

/// New content cannot go between two characters of a field, and can go
/// directly before and after it.
fn assert_no_position_inside(file: &File, parent: &str, allowed: &[usize], last: usize) {
    let before = file.to_bytes().unwrap();
    let mut seen = [0; 2];
    for index in 0..=last {
        for (kind, props) in [
            ("run", r#""text":"X""#),
            ("break", r#""type":"line""#),
            ("break", r#""type":"page""#),
            ("field", r#""fieldType":"page""#),
            ("hyperlink", r#""url":"https://example.org/","text":"X""#),
            ("footnote", r#""text":"X""#),
            ("endnote", r#""text":"X""#),
        ] {
            let json = format!(
                r#"[{{"command":"add","parent":"{parent}","type":"{kind}","index":{index},"props":{{{props}}}}}]"#
            );
            let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default());
            let result = file.batch(items.unwrap(), BatchMode::Atomic);
            let inside = !allowed.contains(&index);
            assert!(!inside || result.is_err(), "{json}");
            // Links, notes and page breaks do not go into every story, and
            // runs not into cells.
            let everywhere = kind == "field"
                || props.contains("line")
                || kind == "run" && !parent.contains("/tbl");
            assert!(inside || !everywhere || result.is_ok(), "{json}");
            if everywhere && let Err(error) = &result {
                assert_eq!(error.code(), Code::UnsupportedCapability, "{json}");
            }
            seen[usize::from(inside)] += 1;
        }
    }
    assert!(seen[0] != 0 && seen[1] != 0);
    assert!(file.to_bytes().unwrap() == before);
}

#[test]
fn nothing_goes_into_a_field_of_the_body() {
    let file = undone(
        &create(FileFormat::Doc).unwrap(),
        r#"[
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"pre"}},
        {"command":"add","parent":"/body/p[1]","type":"field","props":{"instruction":"QUOTE \"res\"","text":"res"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"post"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"One","outlineLvl":"0"}},
        {"command":"add","parent":"/body","type":"toc","props":{}}
    ]"#,
    );
    assert_no_position_inside(&file, "/body/p[1]", &[0, 1, 6, 7], 7);
    // The entries hold a link with a page number field in it.
    let file = file
        .refresh(&litchi_ops::refresh::Options::new())
        .unwrap()
        .file()
        .clone();
    assert_no_position_inside(&file, "/body/p[3]", &[0], 9);
}

#[test]
fn nothing_goes_into_a_field_of_a_footer_a_note_or_a_cell() {
    let file = undone(
        &create(FileFormat::Doc).unwrap(),
        r#"[
        {"command":"add","parent":"/","type":"footer","props":{"text":"Page ","field":"page"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"Page ","field":"page"}},
        {"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"Page "}},
        {"command":"add","parent":"/footnote[1]/p[1]","type":"field","props":{"fieldType":"page"}}
    ]"#,
    );
    assert_no_position_inside(&file, "/footer[1]/p[1]", &[0, 1, 6], 6);
    assert_no_position_inside(&file, "/header[1]/p[1]", &[0, 1, 6], 6);
    assert_no_position_inside(&file, "/footnote[1]/p[1]", &[0, 1, 2, 7], 7);
    let source = include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.doc");
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    let file = undone(
        &open_bytes(source.to_vec()).unwrap(),
        &format!(
            r#"[{{"command":"add","parent":"{cell}","type":"field","index":0,"props":{{"fieldType":"page"}}}}]"#
        ),
    );
    assert_no_position_inside(&file, cell, &[0, 5], 5);
}
