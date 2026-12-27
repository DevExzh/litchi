use super::{BatchMode, NS, blank, import, modify, paragraph};
use base64::{Engine, engine::general_purpose::STANDARD};
use litchi_ops::File;
use serde_json::{Value, json};
use std::io::{Cursor, Write};

const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// The file with one more part of a declared type.
pub(super) fn with_part(file: &File, name: &str, content_type: &str, data: &[u8]) -> File {
    let file = modify(file, "[Content_Types].xml", |s| {
        s.replace(
            "</Types>",
            &format!(r#"<Override PartName="/{name}" ContentType="{content_type}"/></Types>"#),
        )
    });
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..zip.len() {
        writer.raw_copy_file(zip.by_index(i).unwrap()).unwrap();
    }
    writer
        .start_file(name, zip::write::SimpleFileOptions::default())
        .unwrap();
    writer.write_all(data).unwrap();
    litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).unwrap()
}

pub(super) fn related(file: &File, kind: &str, target: &str, external: bool) -> File {
    let mode = if external {
        r#" TargetMode="External""#
    } else {
        ""
    };
    modify(file, "word/_rels/document.xml.rels", |s| {
        s.replace(
            "</Relationships>",
            &format!(
                r#"<Relationship Id="added" Type="{RELATIONSHIPS}/{kind}" Target="{target}"{mode}/></Relationships>"#
            ),
        )
    })
}

fn embedding(data: &[u8]) -> Value {
    let block = format!(
        r#"<w:p {NS}><w:r><w:object><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" Type="Embed" ProgID="Word.Document.12" r:id="p"/></w:object></w:r></w:p>"#
    );
    json!({
        "block/1": block,
        "package/body/p": "embeddings/1.docx",
        "embeddings/1.docx": format!(
            "data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,{}",
            STANDARD.encode(data)
        ),
    })
}

#[test]
fn an_embedded_file_travels_as_it_is() {
    let plain = blank();
    let docx = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    let bytes = plain.to_bytes().unwrap();
    let nested = with_part(&plain, "word/embeddings/inner.docx", docx, &bytes);
    let linked = related(&plain, "image", "https://example.org/a.png", true);
    for file in [plain, nested, linked] {
        let data = file.to_bytes().unwrap();
        let change = blank()
            .batch(&import(embedding(&data)), BatchMode::Atomic)
            .unwrap();
        let stored = super::parts(change.file(), "word/embeddings/");
        assert_eq!(stored.len(), 1);
        assert!(stored.iter().all(|part| *part == data));
    }
    for data in [&b"PK"[..], b"text", &bytes[..bytes.len() / 2]] {
        super::admission::refuses(embedding(data), "embeddings/1.docx", "payload");
    }
}

#[test]
fn an_svg_image_names_nothing_outside_itself() {
    let picture = |inner: &str| {
        let svg = format!(
            r#"<svg xmlns="http://www.w3.org/2000/svg" width="9" height="9">{inner}</svg>"#
        );
        let block = format!(
            r#"<w:p {NS}><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="i"/></w:drawing></w:r></w:p>"#
        );
        json!({"block/1": block, "image/body/i": "media/1.svg", "media/1.svg": STANDARD.encode(svg)})
    };
    let own = import(picture(r##"<g id="a"/><use href="#a" fill="url(#a)"/>"##));
    blank().batch(&own, BatchMode::Atomic).unwrap();
    for inner in [
        r#"<image href="file:///example.png"/>"#,
        r#"<image href="https://example.org/a.png"/>"#,
        "<style>@import url(https://example.org/a.css);</style>",
        r#"<g onload="0"/>"#,
    ] {
        super::admission::refuses(picture(inner), "media/1.svg", "SVG");
    }
}

#[test]
fn ranges_and_note_numbers_must_pair() {
    let block = |inner: &str| json!({"block/1": format!("<w:p {NS}>{inner}</w:p>")});
    let start = r#"<w:bookmarkStart w:id="1" w:name="A"/>"#;
    let end = |id: u32| format!(r#"<w:bookmarkEnd w:id="{id}"/>"#);
    for inner in [
        end(1),
        format!("{start}{}", end(2)),
        format!("{start}{}{}", end(1), end(1)),
    ] {
        super::admission::refuses(block(&inner), "block/1", "");
    }
    let note = r#"<w:footnoteReference w:id="1"/>"#;
    let notes = |separator: i32| {
        let mut props = block(note);
        props["footnotes/n"] = json!(format!(
            r#"<w:footnotes {NS}><w:footnote w:type="separator" w:id="{separator}"><w:p/></w:footnote><w:footnote w:id="1"><w:p/></w:footnote></w:footnotes>"#
        ));
        props
    };
    super::admission::refuses(notes(1), "footnotes/n", "");
    // The number of a separator is taken, but no note.
    let mut both = notes(-1);
    both["block/2"] = json!(format!(
        r#"<w:p {NS}><w:footnoteReference w:id="-1"/></w:p>"#
    ));
    super::admission::refuses(both.clone(), "block/2", "reference");
    // Spelled with a reference it is the same type.
    both["footnotes/n"] = json!(
        both["footnotes/n"]
            .as_str()
            .unwrap()
            .replace("sepa", "sep&#97;")
    );
    super::admission::refuses(both.clone(), "block/2", "reference");
    // The entry that refers is at fault wherever it stands.
    for order in [
        ["block/1", "block/2", "footnotes/n"],
        ["block/1", "footnotes/n", "block/2"],
        ["footnotes/n", "block/2", "block/1"],
    ] {
        let mut items = import(both.clone());
        let mut props = litchi_ops::Props::new();
        for key in order {
            props = props.with(
                litchi_ops::Key::wire(key),
                both[key].as_str().unwrap().to_owned(),
            );
        }
        items.last_mut().unwrap().props = Some(props);
        let error = blank().batch(&items, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.property_wire(), Some("block/2"), "{order:?}");
    }
    for order in [["block/1", "block/2"], ["block/2", "block/1"]] {
        let mut items = import(block(note));
        let mut props = litchi_ops::Props::new();
        for key in order {
            props = props.with(
                litchi_ops::Key::wire(key),
                block(note)["block/1"].as_str().unwrap().to_owned(),
            );
        }
        items.last_mut().unwrap().props = Some(props);
        let error = blank().batch(&items, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.property_wire(), Some("block/1"), "{order:?}");
    }
    let control =
        r#"<w:sdt><w:sdtPr><w:id w:val="4"/></w:sdtPr><w:sdtContent><w:r/></w:sdtContent></w:sdt>"#;
    for props in [
        notes(-1),
        block(r#"<w:hyperlink w:anchor="Gone"/>"#),
        block(r#"<w:pPr><w:numPr><w:numId w:val="987654"/></w:numPr></w:pPr>"#),
        block(&control.repeat(2)),
        json!({
            "block/1": format!("<w:p {NS}>{start}</w:p>"),
            "block/2": paragraph("between"),
            "block/3": format!("<w:p {NS}>{}</w:p>", end(1)),
        }),
    ] {
        blank().batch(&import(props), BatchMode::Atomic).unwrap();
    }
}
