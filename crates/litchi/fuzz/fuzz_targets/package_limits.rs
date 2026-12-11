#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi::{Code, FileFormat, OpenOptions, open_bytes_with};
use soapberry_zip::office::StreamingArchiveWriter;

fuzz_target!(|data: &[u8]| {
    let Some((&choice, payload)) = data.split_first() else {
        return;
    };
    if payload.len() > 2048 {
        return;
    }
    let mut writer = StreamingArchiveWriter::new(Default::default());
    let types = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#;
    let rels = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;
    let document = br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>"#;
    writer.write_stored("[Content_Types].xml", types).unwrap();
    writer.write_deflated("_rels/.rels", rels).unwrap();
    writer
        .write_deflated("word/document.xml", document)
        .unwrap();
    for i in 0..(choice % 5) {
        let name = format!("customXml/item{i}.xml");
        let xml = format!(
            "<item>{}</item>",
            payload
                .iter()
                .map(|b| char::from(b'a' + b % 26))
                .collect::<String>()
        );
        writer.write_deflated(&name, xml.as_bytes()).unwrap();
    }
    let bytes = writer.finish_to_bytes().unwrap();
    let len = bytes.len() as u64;
    let under = OpenOptions::new().max_input_bytes(len - 1);
    assert_eq!(
        open_bytes_with(bytes.as_slice(), &under)
            .unwrap_err()
            .code(),
        Code::LimitExceeded
    );
    let members = 3 + usize::from(choice % 5);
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
    let exact = OpenOptions::new()
        .max_input_bytes(len)
        .ooxml_limits(member_limit(members));
    assert_eq!(
        open_bytes_with(bytes, &exact).unwrap().format(),
        Some(FileFormat::Docx)
    );
});
