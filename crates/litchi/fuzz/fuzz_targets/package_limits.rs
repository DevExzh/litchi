#![no_main]

mod generated;
use libfuzzer_sys::{
    arbitrary::{Arbitrary, Result, Unstructured},
    fuzz_target,
};
use litchi::{FileFormat, OpenOptions, open_bytes_with};
use soapberry_zip::{CompressionMethod, ZipArchiveWriter};
use std::fmt::Write as _;
use std::io::Write as _;

#[derive(Debug)]
struct Shape {
    parts: usize,
    depth: usize,
    namespaces: usize,
    words: usize,
    word: u16,
    compress: bool,
    wide_descriptor: bool,
    attachment: bool,
}

impl<'a> Arbitrary<'a> for Shape {
    fn arbitrary(u: &mut Unstructured<'a>) -> Result<Self> {
        Ok(Self {
            parts: u.int_in_range(0..=6)?,
            depth: u.int_in_range(1..=4)?,
            namespaces: u.int_in_range(1..=4)?,
            words: u.int_in_range(1..=24)?,
            word: u.arbitrary()?,
            compress: u.arbitrary()?,
            wide_descriptor: u.arbitrary()?,
            attachment: u.arbitrary()?,
        })
    }
}

const TYPES: &[u8] = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="zip" ContentType="application/zip"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"></Override></Types>"#;
const RELS: &[u8] = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;

fn package(shape: &Shape) -> Vec<u8> {
    let mut document = String::from(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#,
    );
    for i in 0..shape.namespaces {
        write!(
            document,
            r#" xmlns:p{i}="urn:example:{i}" p{i}:label="{i}""#
        )
        .unwrap();
    }
    document.push_str(r#" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="p0"#);
    for i in 1..shape.namespaces {
        write!(document, " p{i}").unwrap();
    }
    document.push_str(r#""><w:body>"#);
    for _ in 0..shape.depth {
        document.push_str("<w:sdt><w:sdtContent>");
    }
    document.push_str("<w:p><w:r><w:t>");
    for _ in 0..shape.words {
        write!(document, "Note {} ", shape.word).unwrap();
    }
    document.push_str("</w:t></w:r></w:p>");
    for _ in 0..shape.depth {
        document.push_str("</w:sdtContent></w:sdt>");
    }
    document.push_str("</w:body></w:document>");

    let mut zip = ZipArchiveWriter::new(Vec::new());
    zip.write_stored_file("[Content_Types].xml", TYPES).unwrap();
    zip.write_stored_file("_rels/.rels", RELS).unwrap();
    let method = if shape.compress {
        CompressionMethod::Deflate
    } else {
        CompressionMethod::Store
    };
    let mut entry = if shape.wide_descriptor {
        zip.start_file_owned_zip64("word/document.xml", method)
    } else {
        zip.start_file_owned("word/document.xml", method)
    }
    .unwrap();
    entry.write_all(document.as_bytes()).unwrap();
    let mut zip = entry.finish().unwrap();
    for i in 0..shape.parts {
        let name = format!("customXml/item{i}.xml");
        zip.write_stored_file(&name, b"<note/>").unwrap();
    }
    if shape.attachment {
        let mut attachment = ZipArchiveWriter::new(Vec::new());
        attachment
            .write_stored_file("note.txt", b"Attachment")
            .unwrap();
        zip.write_stored_file("word/embeddings/notes.zip", &attachment.finish().unwrap())
            .unwrap();
    }
    zip.finish().unwrap()
}

fuzz_target!(|shape: Shape| {
    let bytes = package(&shape);
    let members = 3 + shape.parts + usize::from(shape.attachment);
    let member_limit = |n| {
        litchi::opc::SourceLimits::builder()
            .max_members(n)
            .unwrap()
            .max_parts(n)
            .unwrap()
            .max_relationship_parts(n)
            .unwrap()
            .build()
            .unwrap()
    };
    let fewer = OpenOptions::new().ooxml_limits(member_limit(members - 1));
    assert!(open_bytes_with(bytes.as_slice(), &fewer).is_err());
    let exact = OpenOptions::new().ooxml_limits(member_limit(members));
    assert_eq!(
        open_bytes_with(bytes.as_slice(), &exact).unwrap().format(),
        Some(FileFormat::Docx)
    );
    let short = litchi::opc::SourceLimits::builder()
        .max_content_types_bytes(TYPES.len() - 1)
        .unwrap()
        .build()
        .unwrap();
    assert!(open_bytes_with(bytes.as_slice(), &OpenOptions::new().ooxml_limits(short)).is_err());
    for limits in [
        litchi::opc::SourceLimits::builder()
            .max_depth(1)
            .unwrap()
            .build()
            .unwrap(),
        litchi::opc::SourceLimits::builder()
            .max_xml_attribute_bytes(1)
            .unwrap()
            .max_relationship_target_bytes(1)
            .unwrap()
            .build()
            .unwrap(),
    ] {
        let limited = OpenOptions::new().ooxml_limits(limits);
        assert!(
            open_bytes_with(bytes.as_slice(), &limited).is_err(),
            "accepted XML with profile {limits:?}"
        );
    }
    generated::round_trip(&bytes, FileFormat::Docx, FileFormat::Doc);
});
