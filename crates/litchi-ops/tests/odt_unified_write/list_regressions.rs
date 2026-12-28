use super::{File, FileFormat, open_bytes, prop, regressions::document};
use litchi_ops::{BatchItem, BatchMode, Code, Key, NewNode, Props};
use std::io::{Cursor, Read, Write};

const SECOND: &str = "/numbering/abstractNum[2]/level[1]";
const FIRST: &str = "/numbering/abstractNum[1]/level[1]";
fn blank() -> File {
    litchi_ops::create(FileFormat::Odt).unwrap()
}

pub(super) fn part(file: &File, name: &str) -> String {
    let mut z = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut s = String::new();
    z.by_name(name).unwrap().read_to_string(&mut s).unwrap();
    s
}

pub(super) fn modify(file: &File, mut f: impl FnMut(&str, String) -> Option<String>) -> File {
    let mut z = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut w = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..z.len() {
        let mut entry = z.by_index(i).unwrap();
        let mut data = String::new();
        entry.read_to_string(&mut data).unwrap();
        let name = entry.name().unwrap();
        if let Some(s) = f(&name, data) {
            w.start_file(
                name,
                zip::write::SimpleFileOptions::default()
                    .compression_method(zip::CompressionMethod::Stored),
            )
            .unwrap();
            w.write_all(s.as_bytes()).unwrap();
        }
    }
    open_bytes(w.finish().unwrap().into_inner()).unwrap()
}

fn add(kind: &'static str, props: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some(
        if kind == "abstractNum" {
            "/numbering"
        } else {
            "/body"
        }
        .into(),
    );
    item.kind = Some(kind.into());
    item.props = Some(Props::from_wire(props.iter().copied()));
    item
}

#[test]
fn labels_reject_illegal_xml_before_publication() {
    for (fmt, key, value) in [
        ("decimal", "TeXt", "\u{1}%1"),
        ("decimal", "LeVeL0.TeXt", "%1\u{ffff}"),
        ("bullet", "text", "\0"),
        ("bullet", "text", "\u{8}"),
        ("none", "text", "\u{b}"),
    ] {
        let src = blank();
        let before = src.to_bytes().unwrap();
        let error = src
            .add(
                "/numbering",
                NewNode::wire("abstractNum")
                    .prop(Key::wire("format"), fmt)
                    .prop(Key::wire(key), value),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(key));
        assert_eq!(src.to_bytes().unwrap(), before);
    }
    let error = blank()
        .set(FIRST, Props::from_wire([("LvLTeXt", "%1\u{1}")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("LvLTeXt"));
}

#[test]
fn missing_prefixes_are_bound_for_add_and_layout_only_sets() {
    let src = modify(&blank(), |name, s| {
        Some(if name == "content.xml" {
            s.replace(
                " xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\"",
                "",
            )
        } else if name == "styles.xml" {
            let mut s = s.replace(
                " xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\"",
                "",
            );
            let end = s.find("</text:list-style>").unwrap();
            let start = s.find("<style:list-level-properties").unwrap();
            s.replace_range(start..end,r#"<style:list-level-properties text:space-before="12pt" text:min-label-width="8pt"/></text:list-level-style-number>"#);
            s
        } else {
            s
        })
    });
    let created = src
        .add("/numbering", NewNode::wire("abstractNum"))
        .unwrap()
        .file;
    assert!(part(&created, "content.xml").contains("xmlns:text="));
    for (key, value) in [
        ("indent", "440"),
        ("justification", "right"),
        ("hanging", "120"),
    ] {
        let changed = src.set(FIRST, Props::from_wire([(key, value)])).unwrap();
        assert!(part(&changed, "styles.xml").contains("xmlns:fo="), "{key}");
    }
}

#[test]
fn untouched_level_attributes_and_children_keep_exact_spelling() {
    let file = document(
        r#"<text:list-style style:name="One"><text:list-level-style-number xmlns:test="urn:test"
test:q='X &amp; Y' text:level="1" style:num-format="1" ><style:list-level-properties test:foo='foo' /><test:child test:id="x">opaque</test:child></text:list-level-style-number></text:list-style>"#,
        "",
    );
    let edited = file
        .set(
            FIRST,
            Props::from_wire([("start", "3"), ("justification", "right")]),
        )
        .unwrap();
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert!(xml.contains("test:q='X &amp; Y'") && xml.contains("test:foo='foo'"));
    assert!(xml.contains(r#"<test:child test:id="x">opaque</test:child>"#));
}

#[test]
fn staged_labels_have_the_same_paths_as_sequential_edits() {
    let defs = [
        add(
            "abstractNum",
            &[("type", "single"), ("level0.bold", "true")],
        ),
        add(
            "abstractNum",
            &[("type", "single"), ("level0.italic", "true")],
        ),
    ];
    let batch = blank().batch(&defs, BatchMode::Atomic).unwrap();
    let mut seq = blank();
    for item in defs {
        seq = seq.apply(item).unwrap().file().clone();
    }
    let path = "/styles/character:LitchiLabel2_0_0";
    for f in [&seq, batch.file()] {
        assert_eq!(prop(f, path, "italic").as_deref(), Some("true"));
        f.set(path, Props::from_wire([("bold", "true")])).unwrap();
    }
}

#[test]
fn missing_styles_warns_on_the_label_key_and_keeps_the_indent() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = modify(&blank(), |name, s| (name != "styles.xml").then_some(s));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for p in [
            [("LeVel0.BoLD", "true"), ("indent", "987")],
            [("indent", "987"), ("LeVel0.BoLD", "true")],
        ] {
            let item = add("abstractNum", &p);
            let err = file.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("LeVel0.BoLD"));
            let edit = file
                .batch_with(
                    [item],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            assert_eq!(prop(edit.file(), FIRST, "indent").as_deref(), Some("987"));
        }
    }
}
fn replay(file: &File) -> File {
    blank()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap()
        .file()
        .clone()
}

#[test]
fn definition_names_share_the_dump_budget() {
    for n in [255, 256, 8192] {
        let name = "x".repeat(n);
        let f = blank()
            .add(
                "/numbering",
                NewNode::wire("abstractNum").prop(Key::wire("name"), name.clone()),
            )
            .unwrap()
            .file;
        assert_eq!(
            prop(&replay(&f), "/numbering/abstractNum[2]", "name"),
            Some(name)
        );
    }
}

#[test]
fn a_matching_style_name_does_not_pin_a_generic_edit() {
    for name in ["litchi_NumberA", "litchi_NumberDot.x"] {
        let file = document(
            &format!(
                r#"<text:list-style style:name="{name}"><text:list-level-style-bullet text:level="1" text:bullet-char="•"/></text:list-style>"#
            ),
            &format!(
                r#"<text:numbered-paragraph text:style-name="{name}" text:list-id="seq"><text:p>one</text:p></text:numbered-paragraph>"#
            ),
        );
        let path = "/body/p[1]";
        if let Some(id) = prop(&file, path, "numId") {
            assert_eq!(
                file.set(path, Props::from_wire([("numId", id)]))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
        for assignment in [("listStyle", "ordered"), ("numLevel", "1")] {
            let updated = file.set(path, Props::from_wire([assignment])).unwrap();
            assert_eq!(
                prop(&updated, path, assignment.0).as_deref(),
                Some(assignment.1)
            );
        }
    }
}

#[test]
fn edited_implicit_styles_remain_bound_after_replay() {
    let p = add("paragraph", &[("listStyle", "ordered"), ("text", "One")]);
    let doc = blank().batch([&p, &p], BatchMode::Atomic).unwrap();
    for (fmt, text) in [("decimal", "Part %1:"), ("upperRoman", "(%1)")] {
        let file = doc
            .file()
            .set(
                SECOND,
                Props::from_wire([("start", "12"), ("format", fmt), ("lvlText", text)]),
            )
            .unwrap();
        for f in [&file, &replay(&file)] {
            for path in ["/body/p[1]", "/body/p[2]"] {
                assert_eq!(prop(f, path, "numId").as_deref(), Some("1"));
                assert_eq!(prop(f, path, "numFmt").as_deref(), Some(fmt));
            }
            assert_eq!(prop(f, SECOND, "start").as_deref(), Some("12"));
            f.set("/body/p[1]", Props::from_wire([("listStyle", "none")]))
                .unwrap();
        }
    }
}

#[test]
fn automatic_lists_in_styles_follow_body_styles_and_edit_their_own_part() {
    let src = modify(&blank(), |name, s| {
        let n = if name == "content.xml" { 3 } else { 7 };
        Some(s.replace("<office:automatic-styles/>",&format!(r#"<office:automatic-styles><text:list-style style:name="Shared"><text:list-level-style-number text:level="1" style:num-format="1" text:start-value="{n}"/></text:list-style></office:automatic-styles>"#)))
    });
    assert_eq!(src.query("abstractNum").unwrap().count(), 3);
    assert_eq!(prop(&src, SECOND, "start").as_deref(), Some("3"));
    let last = "/numbering/abstractNum[3]/level[1]";
    assert_eq!(prop(&src, last, "start").as_deref(), Some("7"));
    let edit = src.set(last, Props::from_wire([("start", "9")])).unwrap();
    assert_eq!(part(&src, "content.xml"), part(&edit, "content.xml"));
    assert_eq!(prop(&edit, last, "start").as_deref(), Some("9"));
    let next = edit
        .add("/numbering", NewNode::wire("abstractNum"))
        .unwrap();
    assert_eq!(
        prop(&next.file, &format!("{}/level[1]", next.path), "start").as_deref(),
        Some("1")
    );
}

#[test]
fn label_fonts_are_declared_in_both_parts_and_reused() {
    let doc = blank()
        .batch(
            [
                add(
                    "abstractNum",
                    &[
                        ("format", "bullet"),
                        ("text", "\u{f0fc}"),
                        ("level0.font", "Wingdings"),
                        ("type", "single"),
                    ],
                ),
                add(
                    "abstractNum",
                    &[("level0.font", "Wingdings"), ("type", "single")],
                ),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    for name in ["content.xml", "styles.xml"] {
        let s = part(doc.file(), name);
        assert_eq!(
            s.matches("svg:font-family=\"Wingdings\"").count(),
            1,
            "{name}"
        );
        assert!(s.contains("style:font-charset=\"x-symbol\""));
        assert!(s.contains("style:font-name=\"Wingdings\""));
    }
    let f = doc
        .file()
        .set(SECOND, Props::from_wire([("font", "Courier New")]))
        .unwrap();
    assert!(part(&f, "styles.xml").contains("style:font-name=\"Courier New\""));
    assert_eq!(prop(&f, SECOND, "font").as_deref(), Some("Courier New"));
}

#[test]
fn flat_label_font_has_one_shared_declaration() {
    let f = document(
        r#"<text:list-style style:name="N"><text:list-level-style-number text:level="1" style:num-format="1"/></text:list-style>"#,
        "",
    );
    let edited = f.set(FIRST, Props::from_wire([("font", "Arial")])).unwrap();
    let raw = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert_eq!(raw.matches("svg:font-family=\"Arial\"").count(), 1);
    assert_eq!(prop(&edited, FIRST, "font").as_deref(), Some("Arial"));
}

#[test]
fn explicit_replay_continues_across_plain_and_differently_numbered_paragraphs() {
    let p = add("paragraph", &[("numId", "1"), ("text", "Item")]);
    let d = add("abstractNum", &[("type", "single"), ("start", "3")]);
    let doc = blank()
        .batch([&d, &d, &p, &p, &p, &p], BatchMode::Atomic)
        .unwrap();
    for key in [("listStyle", "none"), ("numId", "2")] {
        let edited = doc
            .file()
            .set("/body/p[2]", Props::from_wire([key]))
            .unwrap();
        let rebuilt = replay(&edited);
        assert_eq!(prop(&rebuilt, "/body/p[3]", "start").as_deref(), Some("4"));
        assert_eq!(prop(&rebuilt, "/body/p[4]", "start"), None);
    }
}

#[test]
fn compact_definition_dump_keeps_typed_values_and_omits_redundant_defaults() {
    let d = add(
        "abstractNum",
        &[("type", "single"), ("format", "upperRoman"), ("start", "3")],
    );
    let f = blank().batch([&d, &d], BatchMode::Atomic).unwrap();
    let dump = f.file().dump().unwrap();
    let p = dump.items()[1].props.as_ref().unwrap();
    assert_eq!(p.get(Key::wire("level0.indent")), None);
    assert_eq!(
        p.get(Key::wire("level0.start")),
        Some(&litchi_ops::PropValue::Int(3))
    );
    assert_eq!(
        prop(&replay(f.file()), SECOND, "indent").as_deref(),
        Some("720")
    );
}

#[test]
fn label_fonts_can_create_missing_containers_and_reuse_an_existing_face() {
    let src = modify(&blank(), |_, s| {
        Some(
            s.replace("<office:font-face-decls/>", "")
                .replace("<office:automatic-styles/>", ""),
        )
    });
    let d = add(
        "abstractNum",
        &[("type", "single"), ("level0.font", "Arial")],
    );
    let created = src.apply(&d).unwrap();
    let again = created.file().apply(&d).unwrap();
    for name in ["content.xml", "styles.xml"] {
        let xml = part(again.file(), name);
        assert_eq!(xml.matches("svg:font-family=\"Arial\"").count(), 1);
    }
}

#[test]
fn an_unaffordable_definition_name_gets_an_explicit_warning() {
    let f = blank()
        .add(
            "/numbering",
            NewNode::wire("abstractNum").prop(Key::wire("name"), "X".repeat(65536)),
        )
        .unwrap()
        .file;
    let dump = f.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.to_string().contains("name"))
    );
    blank().batch(dump.items(), BatchMode::Atomic).unwrap();
}

#[test]
fn replay_restarts_adjacent_independent_lists_using_the_same_definition() {
    for start in ["0", "3", "32767"] {
        let d = add("abstractNum", &[("type", "single"), ("start", start)]);
        let p = add("paragraph", &[("numId", "1"), ("text", "Item")]);
        let gap = add("paragraph", &[("text", "Gap")]);
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/body/p[2]".into());
        let f = blank()
            .batch([&d, &p, &gap, &p, &p, &remove], BatchMode::Atomic)
            .unwrap();
        let rebuilt = replay(f.file());
        assert_eq!(
            prop(&rebuilt, "/body/p[2]", "start").as_deref(),
            Some(start)
        );
        assert_eq!(prop(&rebuilt, "/body/p[3]", "start"), None);
    }
}

fn with_master_lists() -> File {
    modify(&blank(), |part, xml| {
        if part != "styles.xml" {
            return Some(xml);
        }
        Some(xml.replace("<office:automatic-styles/>",r#"<office:automatic-styles><text:list-style style:name="Head"><text:list-level-style-number text:level="1" style:num-format="1" text:start-value="7"/></text:list-style><text:list-style style:name="Foot"><text:list-level-style-number text:level="1" style:num-format="1" text:start-value="5"/></text:list-style></office:automatic-styles>"#))
    })
}

#[test]
fn appending_definitions_preserves_queried_master_paths() {
    let src = with_master_lists();
    let mut items = vec![
        add("abstractNum", &[("type", "single"), ("start", "13")]),
        add("abstractNum", &[("type", "single"), ("start", "14")]),
    ];
    for (node, start) in src.query("abstractNum").unwrap().skip(1).zip(["33", "45"]) {
        let mut edit = BatchItem::new("set");
        edit.path = Some(format!("{}/level[1]", node.unwrap().path()).into());
        edit.props = Some(Props::from_wire([("start", start)]));
        items.push(edit);
    }
    items.push(add("paragraph", &[("text", "item"), ("numId", "1")]));
    items.push(add(
        "paragraph",
        &[("text", "other"), ("listStyle", "ordered")],
    ));
    let batch = src.batch(&items, BatchMode::Atomic).unwrap();
    let doc = open_bytes(batch.file().to_bytes().unwrap()).unwrap();
    for (i, (name, start)) in [
        ("Head", "33"),
        ("Foot", "45"),
        ("litchi_Number1", "13"),
        ("litchi_Number2", "14"),
    ]
    .into_iter()
    .enumerate()
    {
        let path = format!("/numbering/abstractNum[{}]", i + 2);
        assert_eq!(prop(&doc, &path, "styleName").as_deref(), Some(name));
        assert_eq!(
            prop(&doc, &format!("{path}/level[1]"), "start").as_deref(),
            Some(start)
        );
    }
    assert_eq!(prop(&doc, "/body/p[1]", "numId").as_deref(), Some("1"));
    let added = doc.add("/numbering", NewNode::wire("abstractNum")).unwrap();
    assert_eq!(added.path.to_string(), "/numbering/abstractNum[7]");
}

#[test]
fn label_face_lookup_uses_scoped_names_and_matching_families() {
    for (face, font, expected) in [
        (
            r#"<s:font-face xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" s:name="Wingdings" svg:font-family="Wingdings"/>"#,
            "Wingdings",
            "Wingdings",
        ),
        (
            r#"<style:font-face style:name="Courier New" svg:font-family="Arial"/>"#,
            "Courier New",
            "Courier New-1",
        ),
        (
            r#"<style:font-face style:name="Wingdings" svg:font-family="Wingdings" style:font-charset="UTF-8"/>"#,
            "Wingdings",
            "Wingdings-1",
        ),
        (
            "<style:font-face style:name=\"A\tB\" svg:font-family=\"Other\"/>",
            "A B",
            "A B-1",
        ),
    ] {
        let source = modify(&blank(), |_, s| {
            Some(s.replace(
                "<office:font-face-decls/>",
                &format!("<office:font-face-decls>{face}</office:font-face-decls>"),
            ))
        });
        let add = add("abstractNum", &[("type", "single"), ("level0.font", font)]);
        let doc = source.batch([&add, &add], BatchMode::Atomic).unwrap();
        for part_name in ["content.xml", "styles.xml"] {
            let xml = part(doc.file(), part_name);
            assert!(xml.contains(face));
            assert_eq!(
                xml.matches(":font-face ").count(),
                if expected == font { 1 } else { 2 }
            );
            assert!(xml.contains(&format!("style:font-name=\"{expected}\"")));
        }
        assert_eq!(prop(doc.file(), SECOND, "font").as_deref(), Some(font));
        let same = doc
            .file()
            .set(SECOND, Props::from_wire([("font", font)]))
            .unwrap();
        assert!(same.to_bytes().unwrap() == doc.file().to_bytes().unwrap());
    }
}

#[test]
fn attribute_whitespace_in_font_names_is_refused_before_staging() {
    for value in ["A\tB", "A\rB", "A\nB"] {
        for (key, err) in [
            (
                "FoNt",
                blank()
                    .set(FIRST, Props::from_wire([("FoNt", value)]))
                    .unwrap_err(),
            ),
            (
                "LeVeL0.FoNt",
                blank()
                    .apply(add("abstractNum", &[("LeVeL0.FoNt", value)]))
                    .unwrap_err(),
            ),
        ] {
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(key));
        }
    }
}

#[test]
fn generic_paragraph_changes_survive_definition_edits() {
    for explicit in [false, true] {
        let d = add("abstractNum", &[("type", "single")]);
        let p = add(
            "paragraph",
            &[
                ("text", "Item"),
                if explicit {
                    ("numId", "1")
                } else {
                    ("listStyle", "ordered")
                },
            ],
        );
        let doc = blank()
            .batch(
                if explicit {
                    vec![&d, &p, &p]
                } else {
                    vec![&p, &p]
                },
                BatchMode::Atomic,
            )
            .unwrap();
        let changed = doc
            .file()
            .set(SECOND, Props::from_wire([("start", "12")]))
            .unwrap();
        for src in [doc.file(), &changed] {
            for (key, v) in [("listStyle", "bullet"), ("numLevel", "1")] {
                let edited = src.set("/body/p[1]", Props::from_wire([(key, v)])).unwrap();
                assert_eq!(prop(&edited, "/body/p[1]", key).as_deref(), Some(v));
                assert_eq!(
                    prop(&edited, "/body/p[2]", "listStyle").as_deref(),
                    Some("ordered")
                );
                assert_eq!(prop(&edited, SECOND, "start"), prop(src, SECOND, "start"));
            }
        }
    }
}

#[test]
fn flat_labels_create_missing_common_styles_on_set_and_add() {
    let raw = String::from_utf8(document("", "").to_bytes().unwrap()).unwrap();
    let xml=raw.replace("<office:styles></office:styles>","").replace("<office:automatic-styles/>",r#"<office:automatic-styles><text:list-style style:name="N"><text:list-level-style-number text:level="1" style:num-format="1"/></text:list-style></office:automatic-styles>"#);
    let src = open_bytes(xml.into_bytes()).unwrap();
    for (k, v) in [
        ("FoNt", "Arial"),
        ("BoLd", "true"),
        ("italic", "true"),
        ("size", "13pt"),
        ("color", "#123456"),
    ] {
        let set = src
            .set(FIRST, Props::from_wire([(k, v), ("indent", "987")]))
            .unwrap();
        let add = src
            .add(
                "/numbering",
                NewNode::wire("abstractNum")
                    .prop(Key::wire("indent"), 987i64)
                    .prop(Key::wire(format!("level0.{k}")), v),
            )
            .unwrap();
        for (doc, path) in [(&set, FIRST), (&add.file, SECOND)] {
            assert_eq!(prop(doc, path, "indent").as_deref(), Some("987"));
            assert!(prop(doc, path, &k.to_lowercase()).is_some());
        }
    }
}

#[test]
fn omitted_master_definitions_warn_once_even_with_a_plain_body() {
    let src = with_master_lists()
        .set(SECOND, Props::from_wire([("start", "17")]))
        .unwrap();
    let dump = src.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|e| e.property_wire() == Some("numbering"))
            .count(),
        1
    );
    replay(&src);
    let flat = document(
        r#"<text:list-style style:name="N"><text:list-level-style-number text:level="1" style:num-format="1"/></text:list-style>"#,
        "",
    );
    assert!(
        !flat
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.property_wire() == Some("numbering"))
    );
}

#[test]
fn switching_a_single_level_paragraph_detaches_its_counter() {
    let d = add("abstractNum", &[("type", "single"), ("start", "12")]);
    let p = add("paragraph", &[("text", "Item"), ("numId", "1")]);
    let doc = blank().batch([&d, &p, &p], BatchMode::Atomic).unwrap();
    let edited = doc
        .file()
        .set("/body/p[1]", Props::from_wire([("numLevel", "1")]))
        .unwrap();
    let xml = part(&edited, "content.xml");
    assert!(!xml.contains("text:continue-list="));
    assert_eq!(prop(&edited, "/body/p[2]", "numId").as_deref(), Some("1"));
}

#[test]
fn public_master_ids_do_not_move_with_body_only_bindings() {
    let src = with_master_lists();
    let result = src.add("/numbering", NewNode::wire("abstractNum")).unwrap();
    for path in ["/numbering/num[2]", "/numbering/num[3]"] {
        assert_eq!(
            prop(&result.file, path, "abstractNumId"),
            prop(&src, path, "abstractNumId")
        );
    }
}

#[test]
fn replay_separates_native_lists_with_generated_style_names() {
    let src=document(
        r#"<text:list-style style:name="litchi_NumberA"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style>"#,
        &r#"<text:list text:style-name="litchi_NumberA"><text:list-item><text:p>Item</text:p></text:list-item></text:list>"#.repeat(2));
    assert_eq!(
        prop(&replay(&src), "/body/p[2]", "start").as_deref(),
        Some("1")
    );
}

#[test]
fn multilevel_template_keeps_a_numeric_suffix() {
    let doc = blank()
        .apply(add("abstractNum", &[("level1.text", "%1.%23")]))
        .unwrap();
    let level = "/numbering/abstractNum[2]/level[2]";
    assert_eq!(
        prop(doc.file(), level, "lvlText").as_deref(),
        Some("%1.%23")
    );
    assert_eq!(
        prop(&replay(doc.file()), level, "lvlText").as_deref(),
        Some("%1.%23")
    );
}
