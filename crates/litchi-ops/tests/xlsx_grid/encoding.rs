//! A wide worksheet still resolves its hyperlinks through its own relationships.

use super::*;
use litchi_ops::{OpenOptions, SourceMode, open_bytes_with};
use std::io::{Cursor, Read as _, Write as _};

#[test]
fn utf16_hyperlinks_use_the_sheet_relationships_and_replay() {
    let bytes = new()
        .set(
            "/Sheet1/A1",
            props! { Key::wire("value")=>"Go", Key::wire("link")=>"https://example.org/", Key::wire("tooltip")=>"図📈" },
        )
        .unwrap()
        .to_bytes()
        .unwrap();
    for (encoding, mark) in [("UTF-16LE", true), ("UTF-16BE", false)] {
        let encode = |u: u16| {
            if mark {
                u.to_le_bytes()
            } else {
                u.to_be_bytes()
            }
        };
        let mut input = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for i in 0..input.len() {
            let mut part = input.by_index(i).unwrap();
            let name = "xl/worksheets/sheet1.xml";
            if part.name().unwrap() != name {
                out.raw_copy_file(part).unwrap();
                continue;
            }
            let mut xml = String::new();
            part.read_to_string(&mut xml).unwrap();
            out.start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            if mark {
                out.write_all(&encode(0xfeff)).unwrap();
            }
            out.write_all(
                &xml.replace("UTF-8", encoding)
                    .encode_utf16()
                    .flat_map(encode)
                    .collect::<Vec<_>>(),
            )
            .unwrap();
        }
        let source = out.finish().unwrap().into_inner();
        let check = |file: &File| {
            assert_eq!(
                read(file, "/Sheet1/A1", "link").as_deref(),
                Some("https://example.org/")
            );
            assert_eq!(
                read(file, "/Sheet1/hyperlink[1]", "tooltip").as_deref(),
                Some("図📈")
            );
            assert_eq!(
                file.query("hyperlink")
                    .unwrap()
                    .collect::<litchi_ops::Result<Vec<_>>>()
                    .unwrap()
                    .len(),
                1
            );
        };
        let book = litchi_ops::open_bytes(source.clone()).unwrap();
        check(&book);
        check(
            &open_bytes_with(
                source.clone(),
                &OpenOptions::default().source_mode(SourceMode::Eager),
            )
            .unwrap(),
        );
        assert_eq!(book.to_bytes().unwrap(), source);
        let dump = book.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            check(new().batch(dump.items(), mode).unwrap().file());
        }
    }
}
