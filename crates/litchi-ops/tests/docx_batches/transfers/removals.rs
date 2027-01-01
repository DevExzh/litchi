//! A removed paragraph takes its contents and leaves surviving range anchors at the cut.
use super::super::{XML, bytes_with_xml, main_document_xml};
use super::{check, items, open, parts};
use litchi_ops::{File, OpenOptions, SourceMode};
use std::io::{Cursor, Write as _};

fn with_xml(file: &File, xml: String, mode: SourceMode) -> File {
    let mut data = parts(file);
    data.insert("word/document.xml".into(), xml.into_bytes());
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in data {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(&bytes).unwrap();
    }
    let bytes = zip.finish().unwrap().into_inner();
    litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(mode)).unwrap()
}

const FIRST: &str = r#"[{"command":"remove","path":"/body/p[1]"}]"#;
const SECOND: &str = r#"[{"command":"remove","path":"/body/p[2]"}]"#;

#[test]
fn both_ends_shorten_and_the_last_paragraph_takes_the_range() {
    let start =
        r#"<a:bookmarkStart a:id="7" a:name="Here"/><w:permStart w:id="7" w:edGrp="everyone"/>"#;
    let end = r#"<w:bookmarkEnd w:id="7"/><w:permEnd w:id="7"/>"#;
    let xml = XML.replace("<w:body><w:p>", &format!(r#"<w:body><w:p xmlns:a="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{start}"#))
        .replace("<w:p><w:r><w:t>second", "<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>second")
        .replace("<w:sectPr/>", &format!("<w:p><w:r><w:t>third</w:t></w:r>{end}</w:p><w:p/><w:sectPr/>"));
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let left = check(&file, FIRST);
    let xml = main_document_xml(&left);
    assert!(
        xml.contains("<w:p><w:pPr><w:keepNext/></w:pPr><a:bookmarkStart"),
        "{xml}"
    );
    assert!(xml.contains(r#"a:name="Here""#));
    assert!(xml.find("permStart").unwrap() < xml.find("second").unwrap());
    let right = check(&left, SECOND);
    let xml = main_document_xml(&right);
    assert!(xml.contains("</w:p><w:bookmarkEnd"), "{xml}");
    assert!(xml.contains("permEnd"));
    let last = check(&right, FIRST);
    let xml = main_document_xml(&last);
    assert!(!xml.contains("bookmark") && !xml.contains("perm"), "{xml}");
    let chain = check(
        &file,
        r#"[
        {"command":"remove","path":"/body/p[1]"},
        {"command":"remove","path":"/body/p[2]"},
        {"command":"remove","path":"/body/p[1]"}
    ]"#,
    );
    assert_eq!(main_document_xml(&chain), xml);
}

#[test]
fn a_comment_survives_until_its_reference_is_deleted() {
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = open(false).apply(&items(r#"[{"command":"add","parent":"/body/p[2]","type":"comment","props":{"text":"Note","author":"Ada"}}]"#)[0]).unwrap().into_file();
        let mut xml = main_document_xml(&file);
        let at = xml.find("<w:commentRangeStart").unwrap();
        let mark = xml
            .drain(at..at + xml[at..].find("/>").unwrap() + 2)
            .collect::<String>();
        xml.insert_str(xml.find("<w:r>").unwrap(), &mark);
        let file = with_xml(&file, xml, mode);
        let short = check(&file, FIRST);
        let xml = main_document_xml(&short);
        assert!(xml.find("commentRangeStart").unwrap() < xml.find("second").unwrap());
        assert_eq!(super::content(&short, "/comments/comment[1]"), "Note");
        for deleted in [check(&short, FIRST), check(&file, SECOND)] {
            assert!(!main_document_xml(&deleted).contains("comment"));
            assert!(deleted.get("/comments/comment[1]").is_err());
        }
    }
}

#[test]
fn a_comment_marked_after_the_removed_paragraph_keeps_its_text() {
    let file = open(false).apply(&items(r#"[{"command":"add","parent":"/body/p[2]","type":"comment","props":{"text":"Note","author":"Ada"}}]"#)[0]).unwrap().into_file();
    let xml = main_document_xml(&file);
    let take = |xml: &mut String, name: &str| {
        let at = xml.find(name).unwrap();
        xml.drain(at..at + xml[at..].find("/>").unwrap() + 2)
            .collect::<String>()
    };
    for inside in [false, true] {
        let mut xml = xml.clone();
        let start = take(&mut xml, "<w:commentRangeStart");
        let end = take(&mut xml, "<w:commentRangeEnd");
        let at = xml.find("</w:p>").unwrap();
        xml.insert_str(if inside { at } else { at + 6 }, &end);
        xml.insert_str(at, &start);
        let file = with_xml(&file, xml, SourceMode::Auto);
        let edited = check(&file, FIRST);
        let xml = main_document_xml(&edited);
        assert!(!xml.contains("commentRange"), "{xml}");
        assert!(xml.contains("commentReference"), "{xml}");
        assert_eq!(super::content(&edited, "/comments/comment[1]"), "Note");
    }
}

#[test]
fn accepting_a_deletion_shortens_crossing_bookmarks_and_drops_enclosed_ones() {
    let xml = XML.replace("<w:body><w:p>", r#"<w:body><w:p>
        <w:bookmarkStart w:id="3" w:name="Left"/>
        <w:r><w:t>left</w:t></w:r>
        <w:del w:id="9" w:author="Ada" xmlns:b="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <b:bookmarkEnd b:id="3"/><b:bookmarkStart b:id="5" b:name="Gone"/>
          <w:r><w:delText>old</w:delText></w:r>
          <w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" id="Box"/></w:pict></w:r>
          <b:bookmarkStart b:id="4" b:name="Right"/><b:bookmarkEnd b:id="5"/>
        </w:del>"#).replace("tail</w:t></w:r>",r#"tail</w:t></w:r><w:bookmarkEnd w:id="4"/>"#);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    for path in ["/revision", "/revision[1]"] {
        let edited = check(
            &file,
            &format!(r#"[{{"command":"set","path":"{path}","props":{{"action":"accept"}}}}]"#),
        );
        let xml = main_document_xml(&edited);
        for lost in ["w:del", "w:pict", "Gone", "old"] {
            assert!(!xml.contains(lost), "{xml}");
        }
        assert!(xml.contains("xmlns:b="));
        assert!(xml.find("b:bookmarkEnd").unwrap() < xml.find("b:bookmarkStart").unwrap());
        assert!(xml.find("Right").unwrap() < xml.find("FIRST_PRIVATE").unwrap());
        assert_eq!(edited.query("bookmark").unwrap().count(), 2);
    }
}

#[test]
fn text_kept_between_two_deletions_keeps_its_bookmark() {
    let deleted = |id: u8, marker: &str| {
        format!(
            r#"<w:del w:id="{id}" w:author="Ada">{marker}<w:r><w:delText>old</w:delText></w:r></w:del>"#
        )
    };
    let start = deleted(8, r#"<w:bookmarkStart w:id="3" w:name="Kept"/>"#);
    let end = deleted(9, r#"<w:bookmarkEnd w:id="3"/>"#);
    for (between, count) in [("<w:r><w:t>stays</w:t></w:r>", 1), ("", 0)] {
        let xml = XML.replace(
            "<w:body><w:p>",
            &format!("<w:body><w:p>{start}{between}{end}"),
        );
        let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        let edited = check(
            &file,
            r#"[{"command":"set","path":"/revision","props":{"action":"accept"}}]"#,
        );
        assert_eq!(edited.query("bookmark").unwrap().count(), count);
        let xml = main_document_xml(&edited);
        assert!(!xml.contains("<w:del"), "{xml}");
        if count == 1 {
            let (_, kept) = xml.split_once("Kept").unwrap();
            let (_, kept) = kept.split_once("/>").unwrap();
            assert!(kept.starts_with(between), "{xml}");
            assert!(kept[between.len()..].starts_with("<w:bookmarkEnd"), "{xml}");
        }
    }
}

fn document_with_object() -> (File, String, std::ops::Range<usize>) {
    let file = litchi_ops::open_bytes(
        include_bytes!(
            "../../../../../test-data/libreoffice-core/sw/qa/core/data/ooxml/pass/fdo78906.docx"
        )
        .as_slice(),
    )
    .unwrap();
    let xml = main_document_xml(&file);
    let start = xml[..xml.find("<w:object").unwrap()]
        .rfind("<w:r ")
        .unwrap();
    let end = xml[start..].find("</w:r>").unwrap() + start + 6;
    (file, xml, start..end)
}

#[test]
fn accepting_an_embedded_equation_deletion_keeps_only_shared_parts() {
    let (file, xml, range) = document_with_object();
    let object = &xml[range];
    for shared in [false, true] {
        let other = if shared { object } else { "" };
        let source = with_xml(
            &file,
            xml.replace(
                object,
                &format!(r#"<w:del w:id="12" w:author="Ada">{object}</w:del>{other}"#),
            ),
            SourceMode::Auto,
        );
        let edited = check(
            &source,
            r#"[{"command":"set","path":"/revision","props":{"action":"accept"}}]"#,
        );
        let result = parts(&edited);
        for name in ["word/media/image1.wmf", "word/embeddings/oleObject1.bin"] {
            assert_eq!(result.contains_key(name), shared);
            if shared {
                assert_eq!(result[name], parts(&file)[name]);
            }
        }
        let doc = main_document_xml(&edited);
        assert_eq!(doc.matches("<w:object").count(), usize::from(shared));
        assert!(!doc.contains("<w:del "));
    }
}

#[test]
fn a_deleted_vml_fill_releases_its_image_unless_another_shape_uses_it() {
    let (file, xml, range) = document_with_object();
    let fill =
        r#"<w:r><w:pict><v:rect id="A"><v:fill type="frame" r:id="rId5"/></v:rect></w:pict></w:r>"#;
    for other in [String::new(), fill.replace("id=\"A\"", "id=\"B\"")] {
        let content = format!(r#"<w:del w:id="12" w:author="Ada">{fill}</w:del>{other}"#);
        let source = with_xml(
            &file,
            xml.replace(&xml[range.clone()], &content),
            SourceMode::Auto,
        );
        let edited = check(
            &source,
            r#"[{"command":"set","path":"/revision","props":{"action":"accept"}}]"#,
        );
        assert_eq!(
            parts(&edited).contains_key("word/media/image1.wmf"),
            !other.is_empty()
        );
        assert!(main_document_xml(&edited).contains(&other));
    }
}

#[test]
fn shortening_in_a_cell_or_block_control_stays_inside_its_owner() {
    for (prefix, suffix, path) in [
        (
            "<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>",
            "</w:tc></w:tr></w:tbl>",
            "/body/tbl[1]/tr[1]/tc[1]",
        ),
        (
            "<w:sdt><w:sdtPr/><w:sdtContent>",
            "</w:sdtContent></w:sdt>",
            "/body/sdt[1]",
        ),
    ] {
        let xml = XML.replace("<w:body><w:p>", &format!(r#"<w:body>{prefix}<w:p><w:bookmarkStart w:id="7" w:name="Here"/>"#))
            .replace("</w:p><w:sectPr/>", &format!(r#"<w:bookmarkEnd w:id="7"/></w:p>{suffix}<w:p><w:r><w:t>Outside</w:t></w:r></w:p><w:sectPr/>"#));
        let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        let short = check(
            &file,
            &format!(r#"[{{"command":"remove","path":"{path}/p[1]"}}]"#),
        );
        let xml = main_document_xml(&short);
        let marked = &xml[xml.find("bookmarkStart").unwrap()..xml.find("bookmarkEnd").unwrap()];
        assert!(
            marked.contains("second") && !marked.contains("Outside"),
            "{xml}"
        );
        assert!(xml.contains(&format!("{suffix}<w:p><w:r><w:t>Outside")));
    }
}
