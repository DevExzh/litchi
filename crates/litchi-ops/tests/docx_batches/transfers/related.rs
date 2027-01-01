//! Reopen the copied objects and check independent editing and exact undo.
use super::super::main_document_xml;
use super::{BatchMode, Code, Options, Unsupported, applied, check, failed, items, parts};
use std::collections::{BTreeMap, HashSet};

const VISUAL: &[u8] =
    include_bytes!("../../../../../test-data/microsoft-office/word/word-visual-objects.docx");

#[test]
fn drawings_share_media_but_own_editable_parts() {
    let source = litchi_ops::open_bytes(VISUAL).unwrap();
    let copy = check(
        &source,
        r#"[
        {"command":"add","parent":"/body/p[1]","from":"/body/p[3]/picture[1]","props":{"width":"2cm"}},
        {"command":"add","parent":"/body/p[1]","from":"/body/p[9]/chart[1]","props":{"title":"Copied chart"}},
        {"command":"add","parent":"/body/p[1]","from":"/body/p[7]/ole[1]"},
        {"command":"add","parent":"/body","from":"/body/p[1]"}
    ]"#,
    );
    let before = parts(&source);
    let after = parts(&copy);
    for (name, data) in &before {
        if !matches!(
            name.as_str(),
            "word/document.xml" | "word/_rels/document.xml.rels" | "[Content_Types].xml"
        ) {
            assert_eq!(&after[name], data, "{name}");
        }
    }
    for folder in ["word/charts/", "word/embeddings/", "word/media/"] {
        let n = |p: &BTreeMap<String, Vec<u8>>| {
            p.keys().filter(|name| name.starts_with(folder)).count()
        };
        assert_eq!(
            n(&after),
            n(&before) * if folder == "word/media/" { 1 } else { 3 }
        );
    }
    let xml = main_document_xml(&copy);
    for key in [
        "wp:docPr id",
        "wp14:anchorId",
        "wp14:editId",
        "ObjectID",
        "ShapeID",
    ] {
        let mut seen = HashSet::new();
        for id in xml.split(&format!("{key}=\"")).skip(1) {
            assert!(seen.insert(id.split('"').next().unwrap()), "{key}");
        }
        assert!(seen.len() >= 3, "{key}");
    }
}

#[test]
fn a_refused_override_keeps_no_parts_and_warnings_keep_the_copy() {
    let file = litchi_ops::open_bytes(VISUAL).unwrap();
    let json = r#"[{"command":"add","from":"/body/p[9]/chart[1]","parent":"/body/p[1]","props":{"width":"2cm","MiSsInG":1}}]"#;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let commit = file.batch_with(items(json), &opts).unwrap();
        assert_eq!(
            applied(&commit.value()[0]).warnings[0].property_wire(),
            Some("MiSsInG")
        );
        assert_eq!(commit.file().query("chart").unwrap().count(), 2);
        let bad = json.replace("2cm", "garbage");
        match file.batch_with(items(&bad), &opts) {
            Err(e) => assert_eq!(e.code(), Code::InvalidValue),
            Ok(c) => {
                failed(&c.value()[0], 0, Code::InvalidValue);
                assert_eq!(c.file().to_bytes().unwrap(), VISUAL);
            },
        }
    }
}

#[test]
fn links_notes_and_comment_threads_have_their_own_references() {
    let source = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/microsoft-office/word/word-text-structure.docx")
            .as_slice(),
    )
    .unwrap();
    let copy = check(
        &source,
        r#"[
        {"command":"add","parent":"/body/p[1]","from":"/body/p[11]/hyperlink[1]"},
        {"command":"add","parent":"/body","from":"/body/p[12]"},
        {"command":"add","parent":"/body","from":"/body/p[5]","props":{"align":"center"}}
    ]"#,
    );
    for k in ["hyperlink", "footnote", "comment"] {
        assert_eq!(copy.query(k).unwrap().count(), 2, "{k}");
    }
    let threads = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/microsoft-office/word/word-review-controls.docx")
            .as_slice(),
    )
    .unwrap();
    let copy = check(
        &threads,
        r#"[{"command":"add","parent":"/body","from":"/body/p[6]"}]"#,
    );
    let after = parts(&copy);
    let meta = |name| std::str::from_utf8(&after[name]).unwrap();
    assert_eq!(
        meta("word/commentsExtended.xml")
            .matches("paraIdParent=")
            .count(),
        2
    );
    for name in ["word/commentsIds.xml", "word/commentsExtensible.xml"] {
        let durable: HashSet<_> = meta(name)
            .split("durableId=\"")
            .skip(1)
            .map(|s| &s[..8])
            .collect();
        assert_eq!(durable.len(), 4);
    }
}

#[test]
fn compatibility_branches_share_new_drawing_and_paragraph_identifiers() {
    let file = litchi_ops::open_bytes(VISUAL).unwrap();
    let copied = check(
        &file,
        r#"[{"command":"add","parent":"/body","from":"/body/p[4]"}]"#,
    );
    let xml = main_document_xml(&copied);
    let mut branches = xml.split("<mc:AlternateContent>").skip(1);
    let original = branches.next().unwrap();
    let copy = branches.next().unwrap();
    for key in ["anchorId", "paraId", "textId"] {
        let values = |s: &str| {
            s.split("</mc:AlternateContent>")
                .next()
                .unwrap()
                .split(&format!("{key}=\""))
                .skip(1)
                .map(|s| s[..8].to_owned())
                .collect::<Vec<_>>()
        };
        let old = values(original);
        let new = values(copy);
        assert_eq!(old.len(), new.len());
        assert!(!old.is_empty());
        for (i, id) in new.iter().enumerate() {
            assert!(!old.contains(id));
            assert_eq!(
                new.iter().position(|v| v == id),
                old.iter().position(|v| v == &old[i])
            );
        }
    }
}

#[test]
fn removing_a_copy_releases_its_chart_but_keeps_the_shared_picture() {
    let source = litchi_ops::open_bytes(VISUAL).unwrap();
    let result = check(
        &source,
        r#"[
          {"command":"add","parent":"/body","from":"/body/p[3]"},
          {"command":"add","parent":"/body/p[10]","from":"/body/p[9]/chart[1]"},
          {"command":"remove","path":"/body/p[10]"}
        ]"#,
    );
    let before = parts(&source);
    let after = parts(&result);
    let retained = |parts: BTreeMap<String, Vec<u8>>| {
        parts
            .into_iter()
            .filter(|(name, _)| {
                ["word/charts/", "word/embeddings/", "word/media/"]
                    .iter()
                    .any(|prefix| name.starts_with(prefix))
            })
            .collect::<BTreeMap<_, _>>()
    };
    assert_eq!(retained(after), retained(before));
}

#[test]
fn subdocument_links_have_an_independent_edge_to_the_same_child() {
    let bytes =
        include_bytes!("../../../../../test-data/microsoft-office/word/word-master-document.docx");
    let source = litchi_ops::open_bytes(bytes.as_slice()).unwrap();
    let copy = check(
        &source,
        r#"[{"command":"add","parent":"/body","from":"/body/p[4]"}]"#,
    );
    let xml = main_document_xml(&copy);
    let ids = xml
        .split("<w:subDoc r:id=\"")
        .skip(1)
        .map(|s| s.split('"').next().unwrap())
        .collect::<HashSet<_>>();
    assert_eq!(ids.len(), 2, "{xml}");
    let archive = parts(&copy);
    let rels = std::str::from_utf8(&archive["word/_rels/document.xml.rels"]).unwrap();
    for id in ids {
        let edge = rels
            .split("<Relationship ")
            .find(|s| {
                s.split("/>")
                    .next()
                    .unwrap()
                    .contains(&format!("Id=\"{id}\""))
            })
            .unwrap()
            .split("/>")
            .next()
            .unwrap();
        assert!(
            edge.contains("relationships/subDocument\"")
                && edge.contains("word-master-document/CHILD\"")
                && edge.contains("TargetMode=\"External\"")
        );
    }
}

#[test]
fn copying_a_heading_leaves_bookmarks_on_the_original() {
    let xml = super::super::XML.replace(
        "<w:body><w:p>",
        r#"<w:body><w:p><w:bookmarkStart w:name="_Toc1" w:id="41"/><w:bookmarkStart w:name="range" w:id="42"></w:bookmarkStart>"#,
    ).replace("tail</w:t></w:r>", r#"tail</w:t></w:r><w:bookmarkEnd w:id="41"/>"#)
    .replace("second</w:t></w:r>", r#"second</w:t></w:r><w:bookmarkEnd w:id="42"></w:bookmarkEnd>"#);
    let file = litchi_ops::open_bytes(super::super::bytes_with_xml(&xml)).unwrap();
    let copy = check(
        &file,
        r#"[
        {"command":"add","parent":"/body","from":"/body/p[1]"},
        {"command":"add","parent":"/body","from":"/body/p[2]"}
    ]"#,
    );
    assert_eq!(main_document_xml(&copy), xml.replace("<w:sectPr/>",
        "<w:p><w:r><w:t>FIRST_PRIVATE</w:t></w:r><w:r><w:t>tail</w:t></w:r></w:p><w:p><w:r><w:t>second</w:t></w:r></w:p><w:sectPr/>"));
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/microsoft-office/word/word-math-navigation.docx")
            .as_slice(),
    )
    .unwrap();
    let copy = check(
        &file,
        r#"[{"command":"add","parent":"/body","from":"/body/p[6]"}]"#,
    );
    let xml = main_document_xml(&copy);
    assert_eq!(xml.matches("w:name=\"_Toc242967666\"").count(), 1);
    assert_eq!(
        xml.matches("TOC_SOURCE_H1_005").count(),
        main_document_xml(&file)
            .matches("TOC_SOURCE_H1_005")
            .count()
            + 1
    );
}

#[test]
fn replacing_story_text_releases_only_the_last_use_of_a_picture() {
    let source = litchi_ops::open_bytes(VISUAL).unwrap();
    let file = check(
        &source,
        r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"Top"}},
        {"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"Note"}},
        {"command":"add","parent":"/footnote[1]","from":"/body/p[3]"},
        {"command":"swap","path":"/body/p[3]","path2":"/header[1]/p[1]"}
    ]"#,
    );
    let before = parts(&file);
    let cleared = check(
        &file,
        r#"[{"command":"set","path":"/header[1]","props":{"text":"heading"}}]"#,
    );
    let after = parts(&cleared);
    let images =
        |p: &BTreeMap<String, Vec<u8>>| p.keys().filter(|k| k.starts_with("word/media/")).count();
    assert_eq!(images(&after), images(&before));
    assert_eq!(after["word/footnotes.xml"], before["word/footnotes.xml"]);
    for (path, xml) in &after {
        if path.starts_with("word/_rels/header") {
            assert!(!std::str::from_utf8(xml).unwrap().contains("/image\""));
        }
    }
    let last = check(
        &cleared,
        r#"[{"command":"set","path":"/footnote[1]","props":{"text":"new"}}]"#,
    );
    assert_eq!(images(&parts(&last)) + 1, images(&before));
    let again = last
        .apply(&items(r#"[{"command":"set","path":"/footnote[1]","props":{"text":"new"}}]"#)[0])
        .unwrap();
    assert_eq!(again.file().to_bytes().unwrap(), last.to_bytes().unwrap());
}

#[test]
fn a_comment_picture_survives_an_equal_set_and_is_released_by_replacement() {
    let original = include_bytes!("../../../../../test-data/ooxml/docx/testComment.docx");
    let file = litchi_ops::open_bytes(original.as_slice()).unwrap();
    let same = file
        .set(
            "/comments/comment[1]",
            litchi_ops::Props::from_wire([("text", "comment content\n")]),
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), original);
    let changed = check(
        &file,
        r#"[{"command":"set","path":"/comments/comment[1]","props":{"text":"Reviewed"}}]"#,
    );
    let archive = parts(&changed);
    assert!(!archive.contains_key("word/media/image1.png"));
    assert!(
        archive
            .get("word/_rels/comments.xml.rels")
            .is_none_or(|rels| !std::str::from_utf8(rels).unwrap().contains("image1.png"))
    );
    assert_eq!(main_document_xml(&file), main_document_xml(&changed));
}

#[test]
fn embedded_equations_anchor_runs_at_the_selected_edge() {
    for bytes in [
        include_bytes!(
            "../../../../../test-data/libreoffice-core/sw/qa/core/data/ooxml/pass/fdo78906.docx"
        )
        .as_slice(),
        include_bytes!(
            "../../../../../test-data/libreoffice-core/sw/qa/extras/ooxmlexport/data/mathtype.docx"
        )
        .as_slice(),
    ] {
        let file = litchi_ops::open_bytes(bytes).unwrap();
        let result = check(
            &file,
            r#"[
            {"command":"add","parent":"/body/p[1]","type":"run","after":"/body/p[1]/equation[1]","props":{"text":"AFTER"}},
            {"command":"add","parent":"/body/p[1]","type":"run","before":"/body/p[1]/equation[1]","props":{"text":"BEFORE"}}
        ]"#,
        );
        let xml = main_document_xml(&result);
        assert!(xml.find("BEFORE").unwrap() < xml.find("<w:object").unwrap());
        assert!(xml.find("AFTER").unwrap() > xml.find("</w:object>").unwrap());
        let after = parts(&result);
        for (name, data) in parts(&file) {
            if name != "word/document.xml" {
                assert_eq!(after[&name], data, "{name}");
            }
        }
    }
}
