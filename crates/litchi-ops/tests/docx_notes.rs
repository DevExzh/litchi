//! Whole-note writes through the source-backed and eager DOCX owners.
#![cfg(feature = "docx")]

use litchi_ops::{File, Key, OpenOptions, Props, SourceMode};
use std::io::{Cursor, Read as _, Write as _};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const SETTERS: [(&str, &str); 7] = [
    ("text", "Changed & <safe>"),
    ("bold", "true"),
    ("italic", "true"),
    ("underline", "double"),
    ("size", "17.5pt"),
    ("color", "#A03020"),
    ("font", "Liberation Serif"),
];

fn package(kind: &str, notes: &str, shared: bool) -> Vec<u8> {
    let document = format!(
        r#"<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>Body</w:t></w:r><w:r><w:{kind}Reference w:id="7"/></w:r><w:r><w:t>After</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
    );
    let types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/{kind}s.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}s+xml"/></Types>"#
    );
    let root = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdN" Type="{R}/{kind}s" Target="{kind}s.xml"/><Relationship Id="rIdG" Type="{R}/glossaryDocument" Target="glossary/document.xml"/></Relationships>"#
    );
    let other = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdN" Type="{R}/{kind}s" Target="../{kind}s.xml"/></Relationships>"#
    );
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut member = |name: &str, data: &str| {
        zip.start_file(
            name,
            zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored),
        )
        .unwrap();
        if notes.contains(STRICT) {
            zip.write_all(
                data.replace(W, STRICT)
                    .replace(R, "http://purl.oclc.org/ooxml/officeDocument/relationships")
                    .as_bytes(),
            )
            .unwrap();
        } else {
            zip.write_all(data.as_bytes()).unwrap();
        }
    };
    member("[Content_Types].xml", &types);
    member("_rels/.rels", &root);
    member("word/document.xml", &document);
    member("word/_rels/document.xml.rels", &rels);
    member(
        "word/glossary/document.xml",
        &format!(r#"<w:glossaryDocument xmlns:w="{W}"/>"#),
    );
    member(&format!("word/{kind}s.xml"), notes);
    if shared {
        member("word/glossary/_rels/document.xml.rels", &other);
    }
    zip.finish().unwrap().into_inner()
}

fn notes(kind: &str, content: &str) -> String {
    format!(
        r#"<w:{kind}s xmlns:w="{W}" xmlns:mc="{MC}"><w:{kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}><w:{kind} w:id="7"><w:p><w:r><w:{kind}Ref/></w:r>{content}</w:p></w:{kind}><w:{kind} w:id="12"><w:p><w:r><w:t>Other</w:t></w:r></w:p></w:{kind}></w:{kind}s>"#
    )
}

fn open(eager: bool, bytes: Vec<u8>) -> File {
    if eager {
        litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(SourceMode::Eager))
            .unwrap()
    } else {
        litchi_ops::open_bytes(bytes).unwrap()
    }
}

fn part(bytes: &[u8], name: &str) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut text = String::new();
    zip.by_name(name)
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

fn props<'a>(pairs: &[(&'static str, &'a str)]) -> Props<'a> {
    pairs
        .iter()
        .map(|&(key, value)| (Key::wire(key), value))
        .collect()
}

#[test]
fn every_text_run_including_complex_script_changes_and_reopens() {
    let content = r#"<w:r><w:t/></w:r><w:r><w:rPr><w:u w:val="single" w:color="0000FF"/></w:rPr><w:t>One</w:t></w:r><w:r><w:rPr><w:rFonts w:asciiTheme="majorAscii" w:cstheme="minorBidi"/><w:bCs w:val="0"/><w:iCs w:val="0"/><w:szCs w:val="18"/><w:rtl/></w:rPr><w:t>عربي</w:t></w:r><w:r><w:t></w:t></w:r>"#;
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}s/{kind}[1]");
        let input = package(kind, &notes(kind, content), false);
        for eager in [false, true] {
            let file = open(eager, input.clone());
            let changed = file.set(path.as_str(), props(&SETTERS[1..])).unwrap();
            let bytes = changed.to_bytes().unwrap();
            let xml = part(&bytes, &format!("word/{kind}s.xml"));
            for tag in [
                "<w:b/>",
                "<w:i/>",
                "<w:bCs",
                "<w:iCs",
                "<w:sz ",
                "<w:szCs ",
                "w:val=\"35\"",
                "w:val=\"double\"",
                "w:val=\"A03020\"",
                "w:ascii=\"Liberation Serif\"",
                "w:hAnsi=\"Liberation Serif\"",
                "w:cs=\"Liberation Serif\"",
                "w:eastAsia=\"Liberation Serif\"",
            ] {
                assert_eq!(
                    xml.matches(tag).count(),
                    if tag == "w:val=\"35\"" { 4 } else { 2 },
                    "{tag}: {xml}"
                );
            }
            for unchanged in [
                "<w:rtl/>",
                "w:color=\"0000FF\"",
                "<w:r><w:t/></w:r>",
                "<w:r><w:t></w:t></w:r>",
                "<w:t>Other</w:t>",
                "<w:separator/>",
            ] {
                assert!(xml.contains(unchanged), "{xml}");
            }
            assert!(!xml.contains("Theme=") && !xml.contains("cstheme="));
            for name in [
                "word/document.xml",
                "word/glossary/document.xml",
                "word/_rels/document.xml.rels",
                "_rels/.rels",
                "[Content_Types].xml",
            ] {
                assert_eq!(part(&input, name), part(&bytes, name), "{name}");
            }
            let reopened = open(eager, bytes.clone());
            assert_eq!(
                property(&reopened, &path, "text").as_deref(),
                Some("Oneعربي")
            );
            for (key, value) in &SETTERS[1..] {
                assert_eq!(property(&reopened, &path, key).as_deref(), Some(*value));
            }
            let again = reopened.set(path.as_str(), props(&SETTERS[1..])).unwrap();
            assert!(again.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn plain_text_is_exact_and_mixed_edits_are_atomic() {
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        let input = package(
            kind,
            &notes(
                kind,
                r#"<w:r><w:t>A &amp; </w:t></w:r><w:r><w:t>B</w:t></w:r>"#,
            ),
            false,
        );
        for eager in [false, true] {
            let file = open(eager, input.clone());
            let same = file
                .set(path.as_str(), props(&[("text", "A & B")]))
                .unwrap();
            assert!(same.to_bytes().unwrap() == input);
            for pair in [
                ("size", "12.25pt"),
                ("font", " "),
                ("text", "line\nbreak"),
                ("text", "tab\t"),
                ("text", "\u{ffff}"),
                ("text", ""),
            ] {
                assert!(
                    file.set(path.as_str(), props(&[("bold", "true"), pair]))
                        .is_err(),
                    "{pair:?}"
                );
            }
            let edited = file.set(path.as_str(), props(&SETTERS)).unwrap();
            let reopened = open(eager, edited.to_bytes().unwrap());
            for (key, value) in SETTERS {
                assert_eq!(property(&reopened, &path, key).as_deref(), Some(value));
            }
            let cleared = reopened.set(path.as_str(), props(&[("text", "")])).unwrap();
            assert_eq!(property(&cleared, &path, "text").as_deref(), Some(""));
            assert!(file.to_bytes().unwrap() == input);
        }
    }
}

#[test]
fn generated_notes_check_each_assignment_in_isolation() {
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}s/{kind}[1]");
        let run = "<w:r><w:t>Original</w:t></w:r>";
        let plain = notes(kind, run);
        let mut cases=vec![
            (plain.clone(),true,false),
            (plain.replace("w:","prefix:").replace("xmlns:w=","xmlns:prefix="),true,false),
            (plain.replace("<w:r><w:t>",&format!("<w:r xmlns:w=\"{W}\"><w:t>")),true,false),
            (plain.replace("Original","عربي"),true,false),
            (plain.replace("Original","中文"),true,false),
            (plain.replace("Original","A &amp; B &#x26;"),true,false),
            (plain.replace(run,&format!("<w:r><w:t/></w:r>{run}")),true,false),
            (plain.replace(run,&format!("{run}<w:r><w:t/></w:r>")),true,false),
            (plain.replace(run,&format!("{run}</w:p><w:p>{run}")),true,false),
            (plain.replace(run,&format!(r#"<w:bookmarkStart w:id="2" w:name="Here"/>{run}<w:bookmarkEnd w:id="2"/>"#)),true,false),
            (plain.replace(run,&format!(r#"<w:commentRangeStart w:id="2"/>{run}<w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>"#)),true,false),
            (plain.replace(run,r#"<w:r><w:rPr><w:rtl/><w:cs/></w:rPr><w:t>עברית</w:t></w:r>"#),true,false),
            (plain.replace(run,r#"<w:r><w:rPr><w:rtl/><w:cs/></w:rPr><w:t>RTL</w:t></w:r>"#),true,false),
            (plain.replace(run,&format!("<w:fldSimple w:instr=\"DATE\">{run}</w:fldSimple>")),false,false),
            (plain.replace(run,&format!("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>{run}")),false,false),
            (plain.replace(run,&format!("<w:sdt><w:sdtContent>{run}</w:sdtContent></w:sdt>")),false,false),
            (plain.replace(run,&format!("<mc:AlternateContent><mc:Choice Requires=\"w\">{run}</mc:Choice><mc:Fallback>{run}</mc:Fallback></mc:AlternateContent>")),false,false),
            (plain.replace("Original","<![CDATA[Original]]>"),false,false),
            (plain.replace("w:id=\"7\"","w:id=\"7\" w:type=\"separator\"").replace("w:id=\"12\"","w:id=\"0\""),false,false),
            (plain.replace("w:id=\"12\"","w:id=\"7\""),false,false),
            (plain.replace("w:id=\"7\"","w:id=\"7\" xmlns:id=\"12\""),false,false),
            (plain.replace("w:id=\"7\"","w:id=\"7\" xmlns:x=\"urn:test\" x:id=\"12\""),false,false),
            (plain.replace("w:id=\"7\"","w:id=\"7\" xmlns:x=\"urn:&#x61;\""),false,false),
            (plain.replace(W,&W.replace("word","&#119;ord")),false,false),
            (plain.replace("w:id=\"7\"","w:id=\"7\" xmlns:type=\"normal\""),false,false),
            (plain.clone(),false,true),
        ];
        for wrapper in ["ins", "del", "moveFrom", "moveTo", "hyperlink"] {
            cases.push((
                plain.replace(run, &format!("<w:{wrapper}>{run}</w:{wrapper}>")),
                false,
                false,
            ));
        }
        for (index, (xml, accept, shared)) in cases.into_iter().enumerate() {
            let input = package(kind, &xml, shared);
            for eager in [false, true] {
                let file = open(eager, input.clone());
                for (key, value) in SETTERS {
                    let result = file.set(path.as_str(), props(&[(key, value)]));
                    if accept {
                        let edited = result
                            .unwrap_or_else(|e| panic!("{kind} {index} {key} {eager}: {e:?}"));
                        let bytes = edited.to_bytes().unwrap();
                        let reopened = open(eager, bytes.clone());
                        assert_eq!(
                            property(&reopened, &path, key).as_deref(),
                            Some(value),
                            "{index} {key}"
                        );
                        let equal = reopened.set(path.as_str(), props(&[(key, value)])).unwrap();
                        assert!(equal.to_bytes().unwrap() == bytes, "{index} {key}");
                    } else {
                        assert!(result.is_err(), "{kind} {index} {key} {eager}");
                    }
                }
                assert!(file.to_bytes().unwrap() == input);
            }
        }
    }
}

#[test]
fn replay_restores_note_text_format_and_reference_position() {
    use litchi_ops::BatchMode;
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        let xml = notes(kind, "<w:r><w:t>Old</w:t></w:r>");
        let input = package(kind, &xml, false);
        let file = open(false, input)
            .set(path.as_str(), props(&SETTERS))
            .unwrap();
        let dump = file.dump().unwrap();
        assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
        let rebuilt = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap()
            .into_file();
        let bytes = rebuilt.to_bytes().unwrap();
        let main = part(&bytes, "word/document.xml");
        let mark = main.find(&format!("{kind}Reference w:id=")).unwrap();
        assert!(main.find("Body").unwrap() < mark && main.find("After").unwrap() > mark);
        let reopened = open(true, bytes);
        for (key, value) in SETTERS {
            assert_eq!(
                property(&reopened, &format!("/{kind}[1]"), key).as_deref(),
                Some(value)
            );
        }
        assert_eq!(dump.items(), reopened.dump().unwrap().items());
    }
}

#[test]
fn strict_notes_never_publish_unreadable_assignments() {
    for kind in ["footnote", "endnote"] {
        let xml = notes(kind, "<w:r><w:t>Strict</w:t></w:r>").replace(W, STRICT);
        let bytes = package(kind, &xml, false);
        let path = format!("/{kind}s/{kind}[1]");
        for eager in [false, true] {
            let file = open(eager, bytes.clone());
            for (key, value) in SETTERS {
                let result = file.set(path.as_str(), props(&[(key, value)]));
                if let Ok(changed) = result {
                    let reopened = open(eager, changed.to_bytes().unwrap());
                    assert_eq!(property(&reopened, &path, key).as_deref(), Some(value));
                } else {
                    assert!(file.to_bytes().unwrap() == bytes);
                }
            }
        }
    }
}
