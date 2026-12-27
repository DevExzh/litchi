use super::{BatchMode, NS, blank, import, modify, paragraph};
use base64::{Engine, engine::general_purpose::STANDARD};
use litchi_core::FileFormat;
use litchi_ops::File;
use serde_json::{Value, json};
use std::io::{Cursor, Write};

const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// The file with one more part of a declared type.
fn with_part(file: &File, name: &str, content_type: &str, data: &[u8]) -> File {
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

fn related(file: &File, kind: &str, target: &str, external: bool) -> File {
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
fn an_embedded_package_holds_nothing_further() {
    let plain = blank();
    let bytes = plain.to_bytes().unwrap();
    let link = |target| related(&plain, "hyperlink", target, true);
    for (what, file) in [
        ("plain", plain.clone()),
        ("web link", link("https://example.org/a")),
        ("mail link", link("mailto:someone@example.org")),
    ] {
        let change = blank()
            .batch(
                &import(embedding(&file.to_bytes().unwrap())),
                BatchMode::Atomic,
            )
            .unwrap_or_else(|error| panic!("{what}: {error:?}"));
        assert_eq!(super::parts(change.file(), "word/embeddings/").len(), 1);
    }
    let docx = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    let named = with_part(&plain, "word/embeddings/inner.docx", docx, &bytes);
    let disguised = with_part(&plain, "word/other.xml", "application/xml", &bytes);
    let sheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    let second = with_part(&plain, "word/book.xml", sheet, b"<workbook/>");
    let active = "application/vnd.ms-office.activeX+xml";
    let active = with_part(&plain, "word/activeX/a.xml", active, b"<a/>");
    for (what, file) in [
        (
            "inner package",
            related(&named, "package", "embeddings/inner.docx", false),
        ),
        ("inner package without a relationship", named),
        ("package that claims to be markup", disguised),
        ("second main part", second),
        ("active content", active),
        ("external image", {
            related(&plain, "image", "https://example.org/a.png", true)
        }),
        ("file link", link("file:///example.docx")),
        ("frame", link("about:blank?a")),
        ("alternative content", {
            related(&plain, "aFChunk", "document.xml", false)
        }),
    ] {
        super::admission::refuses(
            embedding(&file.to_bytes().unwrap()),
            "embeddings/1.docx",
            "payload",
        );
        println!("{what} is refused");
    }
    // A damaged main part does not open as a file here.
    for text in ["not a document", "<document/>", "<w:document"] {
        let mut zip = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for i in 0..zip.len() {
            let part = zip.by_index(i).unwrap();
            if part.name().unwrap() == "word/document.xml" {
                writer
                    .start_file(
                        "word/document.xml",
                        zip::write::SimpleFileOptions::default(),
                    )
                    .unwrap();
                writer.write_all(text.as_bytes()).unwrap();
            } else {
                writer.raw_copy_file(part).unwrap();
            }
        }
        super::admission::refuses(
            embedding(&writer.finish().unwrap().into_inner()),
            "embeddings/1.docx",
            "payload",
        );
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
    ] {
        super::admission::refuses(picture(inner), "media/1.svg", "SVG");
    }
}

#[test]
fn only_what_word_repairs_is_refused() {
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

#[test]
fn a_dump_leaves_out_an_embedding_with_another_inside() {
    let block = embedding(&[])["block/1"].as_str().unwrap().to_owned();
    let docx = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    let inner = blank().to_bytes().unwrap();
    let nested = with_part(&blank(), "word/embeddings/a.docx", docx, &inner);
    for (data, kept) in [(inner, true), (nested.to_bytes().unwrap(), false)] {
        let file = with_part(&blank(), "word/embeddings/x.docx", docx, &data);
        let file = related(&file, "package", "embeddings/x.docx", false);
        let file = modify(&file, "word/document.xml", |s| {
            let block = block.replace(r#"r:id="p""#, r#"r:id="added""#);
            s.replace("<w:body>", &format!("<w:body>{block}"))
        });
        let dump = file.dump().unwrap();
        let import = dump.items().iter().any(|item| item.command == "import");
        assert_eq!(import, kept);
        let warned = dump.warnings().iter().any(|w| {
            w.message()
                .contains("1 DOCX embedded objects starting at /body/p[1]")
        });
        assert_eq!(warned, !kept, "{:?}", dump.warnings());
        blank().batch(dump.items(), BatchMode::Atomic).unwrap();
        assert_eq!(file.format(), Some(FileFormat::Docx));
    }
}
