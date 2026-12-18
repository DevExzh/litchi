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
    package_with(kind, notes, shared, None, None)
}

fn package_with(
    kind: &str,
    notes: &str,
    shared: bool,
    reference: Option<&str>,
    style: Option<&str>,
) -> Vec<u8> {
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
    let mut rels = rels;
    let mut types = types;
    if let Some(style) = style {
        member(
            "word/styles.xml",
            &format!(r#"<w:styles xmlns:w="{W}">{style}</w:styles>"#),
        );
        rels = rels.replace(
            "</Relationships>",
            &format!(
                r#"<Relationship Id="s1" Type="{R}/styles" Target="styles.xml"/></Relationships>"#
            ),
        );
        types=types.replace("</Types>",r#"<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#);
    }
    let document = match reference {
        Some(markup) => document.replace(&format!(r#"<w:{kind}Reference w:id="7"/>"#), markup),
        None => document,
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
        let accepted = [
            plain.clone(),
            plain.replace("w:", "prefix:").replace("xmlns:w=", "xmlns:prefix="),
            plain.replace("<w:r><w:t>", &format!("<w:r xmlns:w=\"{W}\"><w:t>")),
            plain.replace("Original", "عربي"),
            plain.replace("Original", "中文"),
            plain.replace("Original", "A &amp; B &#x26;"),
            plain.replace(run, &format!("<w:r><w:t/></w:r>{run}")),
            plain.replace(run, &format!("{run}<w:r><w:t/></w:r>")),
            plain.replace(run, &format!("{run}</w:p><w:p>{run}")),
            plain.replace(run, &format!(r#"<w:bookmarkStart w:id="2" w:name="Here"/>{run}<w:bookmarkEnd w:id="2"/>"#)),
            plain.replace(run, &format!(r#"<w:commentRangeStart w:id="2"/>{run}<w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>"#)),
            plain.replace(run, r#"<w:r><w:rPr><w:rtl/><w:cs/></w:rPr><w:t>עברית</w:t></w:r>"#),
            plain.replace(run, r#"<w:r><w:rPr><w:rtl/><w:cs/></w:rPr><w:t>RTL</w:t></w:r>"#),
            plain.replace("Original", "<![CDATA[Original]]>"),
            plain.replace("w:id=\"7\"", "w:id=\"7\" xmlns:id=\"12\""),
            plain.replace("w:id=\"7\"", "w:id=\"7\" xmlns:x=\"urn:test\" x:id=\"12\""),
            plain.replace("w:id=\"7\"", "w:id=\"7\" xmlns:type=\"normal\""),
            // A repeated property reads from its first occurrence, and a
            // foreign element or attribute is not a Word property.
            plain.replace(run, r#"<w:r><w:rPr><w:b/><w:b w:val="0"/></w:rPr><w:t>Original</w:t></w:r>"#),
            plain.replace(run, r#"<w:r><w:rPr><w:b xmlns:w="urn:foreign"/></w:rPr><w:t>Original</w:t></w:r>"#),
            plain.replace(run, r#"<w:r><w:rPr><w:b xmlns:q="urn:foreign" q:val="0"/></w:rPr><w:t>Original</w:t></w:r>"#),
        ];
        let refused = [
            plain.replace(run, &format!("<w:fldSimple w:instr=\"DATE\">{run}</w:fldSimple>")),
            plain.replace(run, &format!("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>{run}")),
            plain.replace(run, &format!("<w:sdt><w:sdtContent>{run}</w:sdtContent></w:sdt>")),
            plain.replace(run, &format!("<mc:AlternateContent><mc:Choice Requires=\"w\">{run}</mc:Choice><mc:Fallback>{run}</mc:Fallback></mc:AlternateContent>")),
            plain.replace("w:id=\"7\"", "w:id=\"7\" w:type=\"separator\"").replace("w:id=\"12\"", "w:id=\"-2\""),
            plain.replace("w:id=\"12\"", "w:id=\"7\""),
            plain.replace("w:id=\"7\"", "w:id=\"7\" xmlns:x=\"urn:&#x61;\""),
            plain.replace(W, &W.replace("word", "&#119;ord")),
        ];
        let wrapped = ["ins", "del", "moveFrom", "moveTo", "hyperlink"]
            .map(|tag| plain.replace(run, &format!("<w:{tag}>{run}</w:{tag}>")));
        let cases = accepted
            .into_iter()
            .map(|xml| (xml, true, false))
            .chain(
                refused
                    .into_iter()
                    .chain(wrapped)
                    .map(|xml| (xml, false, false)),
            )
            .chain([(plain, false, true)]);
        for (index, (xml, accept, shared)) in cases.enumerate() {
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
fn strict_notes_write_text_and_refuse_unreadable_formatting() {
    for kind in ["footnote", "endnote"] {
        let xml = notes(kind, "<w:r><w:t>Strict</w:t></w:r>").replace(W, STRICT);
        let bytes = package(kind, &xml, false);
        let path = format!("/{kind}s/{kind}[1]");
        for eager in [false, true] {
            let file = open(eager, bytes.clone());
            for (key, value) in SETTERS {
                // A write that the note cannot read back is refused rather
                // than saved; the eager owner does not find Strict notes.
                let Ok(changed) = file.set(path.as_str(), props(&[(key, value)])) else {
                    assert!(eager || key != "text");
                    continue;
                };
                let reopened = open(eager, changed.to_bytes().unwrap());
                assert_eq!(property(&reopened, &path, key).as_deref(), Some(value));
            }
        }
    }
}

#[test]
fn equality_uses_the_visible_text_and_keeps_unwritten_script_defaults() {
    let kind = "footnote";
    let path = "/footnote[7]";
    for eager in [false, true] {
        let runs = r#"<w:r><w:t/></w:r><w:r><w:rPr><w:b w:val="1"/><w:color w:val="FF0000"/></w:rPr><w:t>Word</w:t></w:r><w:r><w:t/></w:r>"#;
        let input = package(kind, &notes(kind, runs), false);
        let file = open(eager, input.clone());
        assert_eq!(property(&file, path, "bold").as_deref(), Some("true"));
        assert_eq!(property(&file, path, "color").as_deref(), Some("#FF0000"));
        let same = file
            .set(
                path,
                props(&[("text", "Word"), ("bold", "true"), ("color", "#FF0000")]),
            )
            .unwrap();
        assert!(same.to_bytes().unwrap() == input);

        let xml = notes(kind, "<w:r><w:t><![CDATA[Word]]></w:t></w:r>");
        let file = open(eager, package(kind, &xml, false));
        assert_eq!(property(&file, path, "text").as_deref(), Some("Word"));
        let cleared = file.set(path, props(&[("text", "")])).unwrap();
        assert_eq!(property(&cleared, path, "text").as_deref(), Some(""));

        let xml = notes(
            kind,
            "<w:hyperlink><w:r><w:t>Link</w:t></w:r></w:hyperlink>",
        );
        let input = package(kind, &xml, false);
        let file = open(eager, input.clone());
        let same = file.set(path, props(&[("text", "Link")])).unwrap();
        assert!(same.to_bytes().unwrap() == input);
    }
}

#[test]
fn setting_the_first_runs_style_also_changes_later_runs() {
    let xml = notes(
        "endnote",
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><w:r><w:rPr><w:b w:val="0"/><w:bCs w:val="0"/><w:rtl/></w:rPr><w:t>ب</w:t></w:r>"#,
    );
    let file = open(false, package("endnote", &xml, false));
    let changed = file.set("/endnote[7]", props(&[("bold", "true")])).unwrap();
    let bytes = changed.to_bytes().unwrap();
    let after = part(&bytes, "word/endnotes.xml");
    assert!(!after.contains("w:val=\"0\""));
    assert!(after.contains("<w:bCs"));
    assert!(after.contains("<w:rtl/>"));
    let same = open(true, bytes.clone())
        .set("/endnote[7]", props(&[("bold", "true")]))
        .unwrap();
    assert!(same.to_bytes().unwrap() == bytes);
}

#[test]
fn ordered_note_updates_invert_across_body_edits() {
    use litchi_ops::{BatchItem, BatchMode};
    let input = package(
        "footnote",
        &notes("footnote", "<w:r><w:t>First</w:t></w:r>"),
        false,
    );
    let commands: Vec<BatchItem<'_>> = serde_json::from_str(r##"[
        {"command":"set","path":"/footnote[7]","props":{"bold":true,"size":"12pt"}},
        {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"Updated"}},
        {"command":"set","path":"/footnotes/footnote[1]","props":{"text":"Second","color":"#A03020"}},
        {"command":"add","parent":"/body/p[1]","type":"endnote","props":{"text":"End"}},
        {"command":"set","path":"/endnote[1]","props":{"italic":true,"underline":"double"}}
    ]"##).unwrap();
    for eager in [false, true] {
        let file = open(eager, input.clone());
        let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        assert!(commit.patch().apply(&file).unwrap().to_bytes().unwrap() == bytes);
        assert!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == input
        );
        let reopened = open(eager, bytes);
        for (path, key, expected) in [
            ("/footnote[7]", "text", "Second"),
            ("/footnote[7]", "bold", "true"),
            ("/footnote[7]", "size", "12pt"),
            ("/footnote[7]", "color", "#A03020"),
            ("/endnote[1]", "italic", "true"),
            ("/endnote[1]", "underline", "double"),
        ] {
            assert_eq!(property(&reopened, path, key).as_deref(), Some(expected));
        }
    }
}

#[test]
fn note_identity_ignores_declarations_and_validates_before_equality() {
    for kind in ["footnote", "endnote"] {
        for declaration in ["12", "&#49;2"] {
            let xml = notes(kind, "<w:r><w:t>Wrong</w:t></w:r>")
                .replace(
                    "w:id=\"7\"",
                    &format!(r#"w:id="7" xmlns:id="{declaration}""#),
                )
                .replace(
                    "<w:r><w:t>Other",
                    &format!("<w:r><w:{kind}Ref/></w:r><w:r><w:t>Other"),
                );
            let references =
                format!(r#"<w:{kind}Reference w:id="7"/><w:{kind}Reference w:id="12"/>"#);
            for eager in [false, true] {
                let file = open(
                    eager,
                    package_with(kind, &xml, false, Some(&references), None),
                );
                let path = format!("/{kind}[12]");
                assert_eq!(property(&file, &path, "text").as_deref(), Some("Other"));
                if declaration == "12" {
                    let other = file
                        .set(path.as_str(), props(&[("text", "Wrong")]))
                        .unwrap();
                    assert!(file.to_bytes().unwrap() != other.to_bytes().unwrap());
                } else {
                    for text in ["Wrong", "Other"] {
                        assert!(file.set(path.as_str(), props(&[("text", text)])).is_err());
                    }
                }
            }
        }
    }
}

#[test]
fn replacement_preserves_the_first_real_runs_properties() {
    for kind in ["footnote", "endnote"] {
        let xml = notes(
            kind,
            r#"<w:r><w:rPr><w:vanish/></w:rPr><w:t/></w:r><w:r><w:t>Visible</w:t></w:r>"#,
        );
        let path = format!("/{kind}[7]");
        let formatted = open(false, package(kind, &xml, false))
            .set(
                path.as_str(),
                props(&[("bold", "true"), ("size", "19pt"), ("color", "#0000AA")]),
            )
            .unwrap()
            .set("/body/p[1]/r[1]", props(&[("text", "Updated")]))
            .unwrap();
        // The empty hidden run comes first, so the text would be hidden.
        assert!(
            formatted
                .set(path.as_str(), props(&[("text", "Second")]))
                .is_err()
        );
        let saved = part(&formatted.to_bytes().unwrap(), &format!("word/{kind}s.xml"));
        let file = open(
            false,
            package(
                kind,
                &saved.replace(r#"<w:r><w:rPr><w:vanish/></w:rPr><w:t/></w:r>"#, ""),
                false,
            ),
        )
        .set(path.as_str(), props(&[("text", "Second")]))
        .unwrap();
        let bytes = file.to_bytes().unwrap();
        let xml = part(&bytes, &format!("word/{kind}s.xml"));
        let before = xml
            .split("Second")
            .next()
            .unwrap()
            .rsplit("<w:r>")
            .next()
            .unwrap();
        assert!(!before.contains("vanish"));
        let reopened = open(true, bytes);
        for (key, want) in [
            ("text", "Second"),
            ("bold", "true"),
            ("size", "19pt"),
            ("color", "#0000AA"),
        ] {
            assert_eq!(property(&reopened, &path, key).as_deref(), Some(want));
        }
    }
}

#[test]
fn latin_equality_depends_on_inherited_script_selection() {
    let style = r#"<w:style w:type="character" w:styleId="Rtl"><w:rPr><w:cs/><w:rtl/><w:bCs w:val="0"/><w:iCs w:val="0"/><w:szCs w:val="18"/></w:rPr></w:style><w:style w:type="character" w:styleId="Based"><w:basedOn w:val="Rtl"/></w:style>"#;
    let props_to_set = [
        ("bold", "true"),
        ("italic", "true"),
        ("size", "24pt"),
        ("font", "Liberation Serif"),
    ];
    for (reference, text) in [("", "café"), (r#"<w:rStyle w:val="Based"/>"#, "Latin")] {
        let xml = notes(
            "footnote",
            &format!(
                r#"<w:r><w:rPr>{reference}<w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif"/><w:b/><w:i/><w:sz w:val="48"/></w:rPr><w:t>{text}</w:t></w:r>"#
            ),
        );
        let bytes = package_with("footnote", &xml, false, None, Some(style));
        let file = open(false, bytes.clone());
        let edited = file
            .set("/footnote[7]", props(&props_to_set))
            .unwrap()
            .to_bytes()
            .unwrap();
        if reference.is_empty() {
            assert!(bytes == edited);
        } else {
            let xml = part(&edited, "word/footnotes.xml");
            for key in [
                "<w:bCs",
                "<w:iCs",
                "w:szCs w:val=\"48\"",
                "w:cs=\"Liberation Serif\"",
            ] {
                assert!(xml.contains(key), "{xml}");
            }
        }
    }
}

#[test]
fn native_note_replacement_removes_controls_and_supports_normal_zero() {
    use litchi_docx::document::NoteKind;
    for (kind, k) in [
        ("footnote", NoteKind::Footnote),
        ("endnote", NoteKind::Endnote),
    ] {
        for tag in ["br", "tab", "cr", "noBreakHyphen", "softHyphen"] {
            let xml = notes(
                kind,
                &format!("<w:r><w:t>A</w:t><w:{tag}/><w:t>B</w:t></w:r>"),
            )
            .replace("w:id=\"7\"", "w:id=\"0\"");
            let bytes = package_with(
                kind,
                &xml,
                false,
                Some(&format!("<w:{kind}Reference w:id=\"0\"/>")),
                None,
            );
            let pkg = litchi_docx::Package::from_bytes(&bytes).unwrap();
            let mut edit = pkg.edit().unwrap();
            edit.set_note_text(k, 0, "AB").unwrap();
            let changed = edit.commit().unwrap().into_package().to_bytes().unwrap();
            let xml = part(&changed, &format!("word/{kind}s.xml"));
            assert!(xml.contains(">AB</w:t>") && !xml.contains(&format!("<w:{tag}/>")));
        }
    }
}

#[test]
fn replacement_refuses_an_invisible_first_run_and_drops_hidden_later_runs() {
    let style = r#"<w:style w:type="character" w:styleId="Hidden"><w:rPr><w:vanish/></w:rPr></w:style><w:style w:type="character" w:styleId="Child"><w:basedOn w:val="Hidden"/></w:style>"#;
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        for hidden in [
            "<w:r><w:rPr><w:vanish/></w:rPr><w:t>Secret</w:t></w:r>",
            "<w:r><w:rPr><w:vanish/></w:rPr><w:tab/></w:r>",
            "<w:r><w:rPr><w:vanish/></w:rPr><w:t/></w:r>",
            r#"<w:r><w:rPr><w:rStyle w:val="Child"/></w:rPr><w:t>Secret</w:t></w:r>"#,
        ] {
            let visible = "<w:r><w:rPr><w:b/></w:rPr><w:t>Matter</w:t></w:r>";
            for eager in [false, true] {
                // The replacement keeps the first run's properties, which
                // would hide the new text.
                for content in [hidden.to_owned(), format!("{hidden}{visible}")] {
                    let xml = notes(kind, &content);
                    let input = package_with(kind, &xml, false, None, Some(style));
                    let file = open(eager, input.clone());
                    let failure = file
                        .set(path.as_str(), props(&[("text", "Changed")]))
                        .unwrap_err();
                    assert_eq!(failure.code(), litchi_ops::Code::UnsupportedCapability);
                    assert!(file.to_bytes().unwrap() == input);
                }
                let xml = notes(kind, &format!("{visible}{hidden}"));
                let file = open(eager, package_with(kind, &xml, false, None, Some(style)));
                let bytes = file
                    .set(path.as_str(), props(&[("text", "Changed")]))
                    .unwrap()
                    .to_bytes()
                    .unwrap();
                let part = part(&bytes, &format!("word/{kind}s.xml"));
                assert!(
                    !part.contains("vanish") && !part.contains("Child") && !part.contains("Secret")
                );
                let after = open(eager, bytes);
                assert_eq!(property(&after, &path, "text").as_deref(), Some("Changed"));
                assert_eq!(property(&after, &path, "bold").as_deref(), Some("true"));
            }
        }
    }
}

#[test]
fn flattened_controls_do_not_make_a_replacement_equal() {
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        for (control, expected, tag) in [
            (r#"</w:t><w:br w:type="page"/><w:t>"#, "A\nB", "<w:br/>"),
            (r#"</w:t><w:br w:type="column"/><w:t>"#, "A\nB", "<w:br/>"),
            (r#"</w:t><w:br w:clear="all"/><w:t>"#, "A\nB", "<w:br/>"),
            ("</w:t><w:cr/><w:t>", "A\nB", "<w:br/>"),
            (
                r#"</w:t><w:ptab w:alignment="right" w:relativeTo="margin" w:leader="dot"/><w:t>"#,
                "A\tB",
                "<w:tab/>",
            ),
            ("&#10;", "A\nB", "<w:br/>"),
            ("&#9;", "A\tB", "<w:tab/>"),
        ] {
            let xml = notes(kind, &format!("<w:r><w:t>A{control}B</w:t></w:r>"));
            let file = open(false, package(kind, &xml, false));
            let changed = file
                .set(path.as_str(), props(&[("text", expected)]))
                .unwrap()
                .to_bytes()
                .unwrap();
            let contents = part(&changed, &format!("word/{kind}s.xml"));
            assert!(
                contents.contains(tag) && !contents.contains(control),
                "{contents}"
            );
            let after = open(true, changed.clone());
            assert_eq!(property(&after, &path, "text").as_deref(), Some(expected));
            let same = after
                .set(path.as_str(), props(&[("text", expected)]))
                .unwrap();
            assert!(same.to_bytes().unwrap() == changed);
        }
    }
}

#[test]
fn direct_text_splices_preserve_ranges_spacing_and_nontext_metadata() {
    let w14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    let start = r#"<w:permStart w:id="2" w:edGrp="everyone"/>"#;
    let end = r#"<w:permEnd w:id="2"/>"#;
    let glow = r#"<w14:glow w14:rad="100"><w14:srgbClr w14:val="FF0000"/></w14:glow>"#;
    for kind in ["footnote", "endnote"] {
        let marker = format!(r#"<w:r><w:{kind}Ref/><w:t xml:space="preserve"> </w:t></w:r>"#);
        let ppr = "<w:pPr><x:extLst/></w:pPr>";
        let xml = notes(
            kind,
            &format!("{start}<w:r><w:rPr>{glow}</w:rPr><w:t>Old</w:t></w:r>{end}"),
        )
        .replace(
            &format!(r#"xmlns:mc="{MC}""#),
            &format!(
                r#"xmlns:mc="{MC}" xmlns:x="urn:other" xmlns:w14="{w14}" mc:Ignorable="x w14""#
            ),
        )
        .replace(
            &format!("<w:r><w:{kind}Ref/></w:r>"),
            &format!("{ppr}{marker}"),
        );
        for eager in [false, true] {
            let file = open(eager, package(kind, &xml, false));
            let path = format!("/{kind}[7]");
            let changed = file
                .set(path.as_str(), props(&[("text", "Changed")]))
                .unwrap()
                .to_bytes()
                .unwrap();
            let contents = part(&changed, &format!("word/{kind}s.xml"));
            for kept in [start, end, glow, &marker, ppr] {
                assert!(contents.contains(kept), "{contents}");
            }
            assert_eq!(
                property(&open(eager, changed), &path, "text").as_deref(),
                Some("Changed")
            );
        }
    }
}

#[test]
fn ordinary_script_and_punctuation_assignments_are_byte_exact() {
    for kind in ["footnote", "endnote"] {
        for text in ["Jean’s Café", "A—B", "€10", "Καφές", "Москва", "手"] {
            let body = format!(
                r#"<w:r><w:rPr><w:rFonts w:ascii="Serif" w:hAnsi="Serif" w:eastAsia="Serif"/><w:b/><w:i/><w:sz w:val="48"/></w:rPr><w:t>{text}</w:t></w:r>"#
            );
            let bytes = package(kind, &notes(kind, &body), false);
            let file = open(false, bytes.clone());
            let same = file
                .set(
                    format!("/{kind}[7]").as_str(),
                    props(&[
                        ("bold", "true"),
                        ("italic", "true"),
                        ("size", "24pt"),
                        ("font", "Serif"),
                    ]),
                )
                .unwrap();
            assert!(same.to_bytes().unwrap() == bytes, "{kind} {text}");
        }
    }
}

#[test]
fn positional_and_identity_setters_use_the_same_guarded_payload() {
    for kind in ["footnote", "endnote"] {
        let xml = notes(kind, "<w:r><w:t>Original</w:t></w:r>");
        let input = package(kind, &xml, false);
        for eager in [false, true] {
            let file = open(eager, input.clone());
            let update = || props(&[("text", "Second")]);
            let by_index = file
                .set(format!("/{kind}s/{kind}[2]").as_str(), update())
                .unwrap();
            let by_id = file.set(format!("/{kind}[12]").as_str(), update()).unwrap();
            assert!(by_index.to_bytes().unwrap() == by_id.to_bytes().unwrap());
            let missing = file
                .set(format!("/{kind}s/{kind}[3]").as_str(), update())
                .unwrap_err();
            assert_eq!(missing.code(), litchi_ops::Code::PathNotFound);
        }
    }
}

#[test]
fn equality_cannot_disguise_a_hidden_suffix() {
    let xml = notes(
        "footnote",
        "<w:r><w:t>Visible</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:t>Secret</w:t></w:r>",
    );
    let bytes = package("footnote", &xml, false);
    let file = open(false, bytes.clone());
    let shown = file
        .set("/footnote[7]", props(&[("text", "VisibleSecret")]))
        .unwrap()
        .to_bytes()
        .unwrap();
    assert!(shown != bytes);
    let saved = part(&shown, "word/footnotes.xml");
    assert!(
        saved.contains(">VisibleSecret</w:t>") && !saved.contains("vanish"),
        "{saved}"
    );
    assert!(file.to_bytes().unwrap() == bytes);
    let changed = file.set("/footnote[7]", props(&[("text", "New")])).unwrap();
    assert_eq!(
        property(&changed, "/footnote[7]", "text").as_deref(),
        Some("New")
    );
}

#[test]
fn equivalent_controls_preserve_mixed_note_formatting() {
    for kind in ["footnote", "endnote"] {
        for (control, text) in [
            (format!(r#"<a:tab xmlns:a="{W}"/>"#), "A\tB"),
            (format!(r#"<w:br xmlns:w="{W}"/>"#), "A\nB"),
            (
                format!(r#"<w:br xmlns:a="{W}" a:type="textWrapping" w:clear="n&#111;ne"/>"#),
                "A\nB",
            ),
            ("<w:softHyphen/>".into(), "A\u{ad}B"),
            ("<w:noBreakHyphen/>".into(), "A\u{2011}B"),
        ] {
            let body = format!(
                r#"<w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><w:r>{control}</w:r><w:r><w:rPr><w:i/></w:rPr><w:t>B</w:t></w:r>"#
            );
            let input = package(kind, &notes(kind, &body), false);
            for eager in [false, true] {
                let file = open(eager, input.clone());
                let path = format!("/{kind}s/{kind}[1]");
                let result = file.set(path.as_str(), props(&[("text", text)])).unwrap();
                assert!(result.to_bytes().unwrap() == input, "{control}");
            }
        }
    }
}

#[test]
fn style_branches_that_disagree_refuse_writes_they_affect() {
    let choice = |fallback: &str| {
        format!(
            r#"<mc:AlternateContent xmlns:mc="{MC}" xmlns:x="urn:extra"><mc:Choice Requires="x"><w:b/></mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#
        )
    };
    let style = |props: &str| {
        format!(r#"<w:style w:type="character" w:styleId="Look"><w:rPr>{props}</w:rPr></w:style>"#)
    };
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        let content = r#"<w:r><w:rPr><w:rStyle w:val="Look"/><w:b/></w:rPr><w:t>Secret</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Shown</w:t></w:r>"#;
        let xml = notes(kind, content);
        // Consumers that pick different branches disagree about whether the
        // first run, and so the new text, is shown.
        for styles in [
            style(&choice("<w:vanish/>")),
            choice(&style("<w:vanish/>")),
            style(&choice("<w:webHidden/>")),
        ] {
            let input = package_with(kind, &xml, false, None, Some(&styles));
            let file = open(false, input.clone());
            for text in ["SecretShown", "Updated"] {
                let failure = file
                    .set(path.as_str(), props(&[("text", text)]))
                    .unwrap_err();
                assert_eq!(failure.code(), litchi_ops::Code::UnsupportedCapability);
            }
            assert!(file.to_bytes().unwrap() == input);
        }
        // They also disagree about whether bold needs its complex-script
        // counterpart.
        let styles = style(&choice("<w:cs/>"));
        let file = open(true, package_with(kind, &xml, false, None, Some(&styles)));
        assert!(file.set(path.as_str(), props(&[("bold", "true")])).is_err());
        // A style the note does not use does not matter.
        let unused = styles.replace("\"Look\"", "\"Unused\"");
        let file = open(true, package_with(kind, &xml, false, None, Some(&unused)));
        let edit = file
            .set(path.as_str(), props(&[("text", "Updated")]))
            .unwrap();
        assert_eq!(property(&edit, &path, "text").as_deref(), Some("Updated"));
        assert_eq!(property(&edit, &path, "bold").as_deref(), Some("true"));
    }
}

#[test]
fn neither_wrappers_nor_fields_bypass_visibility_on_equal_writes() {
    let style =
        r#"<w:style w:type="character" w:styleId="Look"><w:rPr><w:webHidden/></w:rPr></w:style>"#;
    for hidden in [
        "<w:vanish/>",
        "<w:webHidden/>",
        r#"<w:rStyle w:val="Look"/>"#,
    ] {
        for (before, after) in [
            ("<w:hyperlink>", "</w:hyperlink>"),
            ("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>"),
            ("<w:ins>", "</w:ins>"),
            (
                "",
                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            ),
        ] {
            let body = format!(
                "{before}<w:r><w:rPr>{hidden}</w:rPr><w:t>Secret</w:t></w:r>{after}<w:r><w:t>Shown</w:t></w:r>"
            );
            let bytes = package_with(
                "footnote",
                &notes("footnote", &body),
                false,
                None,
                Some(style),
            );
            let file = open(false, bytes.clone());
            let failure = file
                .set("/footnotes/footnote[1]", props(&[("text", "SecretShown")]))
                .unwrap_err();
            assert_eq!(failure.code(), litchi_ops::Code::UnsupportedCapability);
            assert!(file.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn toggle_cancellation_preserves_the_first_visible_run() {
    let styles = r#"<w:style w:type="paragraph" w:styleId="P"><w:rPr><w:vanish/></w:rPr></w:style><w:style w:type="character" w:styleId="C"><w:rPr><w:vanish/></w:rPr></w:style>"#;
    let later = r#"<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>Last</w:t></w:r>"#;
    for suffix in ["", later] {
        let xml = notes(
            "endnote",
            &format!(
                r#"<w:r><w:rPr><w:rStyle w:val="C"/><w:b/></w:rPr><w:t>First</w:t></w:r>{suffix}"#
            ),
        )
        .replace(
            "<w:p><w:r><w:endnoteRef/>",
            r#"<w:p><w:pPr><w:pStyle w:val="P"/></w:pPr><w:r><w:endnoteRef/>"#,
        );
        let bytes = package_with("endnote", &xml, false, None, Some(styles));
        let file = open(false, bytes);
        let result = file
            .set("/endnote[7]", props(&[("text", "Updated")]))
            .unwrap();
        assert_eq!(
            property(&result, "/endnote[7]", "bold").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn nonbreaking_reference_spacing_and_property_extensions_survive() {
    let para = r#"<w:pPr><x:extLst><x:ext x:uri="item"/></x:extLst><w15:collapsed/></w:pPr>"#;
    let effects = r#"<w14:ligatures w14:val="standard"/><w14:shadow><w14:srgbClr w14:val="000000"/></w14:shadow><w14:glow><w14:srgbClr w14:val="00FF00"><w14:tint w14:val="50000"/></w14:srgbClr></w14:glow>"#;
    let marker = r#"<w:r><w:footnoteRef/><w:t xml:space="preserve">&#160;</w:t></w:r>"#;
    let xml=notes("footnote",&format!("<w:r><w:rPr>{effects}</w:rPr><w:t>Old</w:t></w:r>"))
        .replace("<w:r><w:footnoteRef/></w:r>",&format!("{para}{marker}"))
        .replace("<w:footnotes ",r#"<w:footnotes xmlns:x="urn:x" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="x w14 w15" "#);
    let input = package("footnote", &xml, false);
    let file = open(false, input);
    let edited = file
        .set("/footnote[7]", props(&[("text", "Updated")]))
        .unwrap();
    assert_eq!(
        part(&edited.to_bytes().unwrap(), "word/footnotes.xml"),
        xml.replace("<w:t>Old", r#"<w:t xml:space="preserve">Updated"#)
    );
}

#[test]
fn font_equality_uses_the_effective_hint_and_language() {
    for (text, lang, east) in [
        ("Aﬁ", "en-US", true),
        ("Aﬀ", "en-US", true),
        ("A¡", "en-US", true),
        ("AΩ", "en-US", true),
        ("café", "en-US", false),
        ("café", "fr-FR", false),
        ("AÀ", "en-US", false),
        ("café", "zh-CN", true),
        ("AŌ", "zh-TW", true),
        ("A€", "en-US", true),
    ] {
        let style = format!(
            r#"<w:style w:type="character" w:styleId="Base"><w:rPr><w:rFonts w:hint="eastAsia"/><w:lang w:eastAsia="{lang}"/></w:rPr></w:style><w:style w:type="character" w:styleId="Hint"><w:basedOn w:val="Base"/></w:style>"#
        );
        let body = format!(
            r#"<w:r><w:rPr><w:rStyle w:val="Hint"/><w:rFonts w:ascii="Serif" w:hAnsi="Serif" w:eastAsia="Other" w:cs="Other"/></w:rPr><w:t>{text}</w:t></w:r>"#
        );
        let bytes = package_with(
            "footnote",
            &notes("footnote", &body),
            false,
            None,
            Some(&style),
        );
        let file = open(false, bytes.clone());
        let edit = file
            .set("/footnote[7]", props(&[("font", "Serif")]))
            .unwrap();
        let out = edit.to_bytes().unwrap();
        assert_eq!(out != bytes, east, "{text}, {lang}");
        if east {
            assert!(part(&out, "word/footnotes.xml").contains(r#"w:eastAsia="Serif""#));
        }
    }
}

#[test]
fn paragraph_tab_stops_do_not_force_equal_content_to_be_rewritten() {
    let xml = notes("footnote", "<w:r><w:t>A</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>B</w:t></w:r>")
        .replace("<w:r><w:footnoteRef/>", r#"<w:pPr><w:tabs><w:tab w:val="right" w:pos="3456"/></w:tabs></w:pPr><w:r><w:footnoteRef/>"#);
    let original = package("footnote", &xml, false);
    let file = open(false, original.clone());
    let result = file.set("/footnote[7]", props(&[("text", "AB")])).unwrap();
    assert!(original == result.to_bytes().unwrap());
}

#[test]
fn ambiguous_styles_cannot_redirect_visibility_resolution() {
    let xml = notes(
        "footnote",
        r#"<w:r><w:rPr><w:rStyle w:val="Look"/></w:rPr><w:t>Secret</w:t></w:r>"#,
    );
    for styles in [
        r#"<w:style xmlns:x="urn:other" w:type="character" x:styleId="False" w:styleId="Look"><w:rPr><w:vanish/></w:rPr></w:style>"#,
        r#"<w:style w:type="character" w:styleId="Look"><w:rPr><w:vanish w:val="0"/><w:vanish/></w:rPr></w:style>"#,
        r#"<w:style w:type="character" w:styleId="Look"><w:rPr/></w:style><w:style w:type="character" w:styleId="Look"><w:rPr><w:vanish/></w:rPr></w:style>"#,
    ] {
        let file = open(
            false,
            package_with("footnote", &xml, false, None, Some(styles)),
        );
        let failure = file
            .set("/footnote[7]", props(&[("text", "Updated")]))
            .unwrap_err();
        assert_eq!(failure.code(), litchi_ops::Code::UnsupportedCapability);
    }
}

#[test]
fn equality_compares_what_the_note_shows() {
    let field = |result: &str| {
        format!(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
        )
    };
    let shown = "<w:r><w:t>Shown</w:t></w:r>";
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        // Equal visible text is no change, whatever wraps it.
        for (content, text) in [
            (field(""), ""),
            (format!("{}{shown}", field("")), "Shown"),
            (field(shown), "Shown"),
            (
                format!(r#"<w:fldSimple w:instr="DATE">{shown}</w:fldSimple>"#),
                "Shown",
            ),
            (format!("<w:ins>{shown}</w:ins>"), "Shown"),
            (
                format!("<w:sdt><w:sdtPr/><w:sdtContent>{shown}</w:sdtContent></w:sdt>"),
                "Shown",
            ),
            (
                format!("<w:del><w:r><w:delText>Old</w:delText></w:r></w:del>{shown}"),
                "Shown",
            ),
            (
                "<w:r><w:t>A</w:t><w:softHyphen/><w:t>B</w:t></w:r>".into(),
                "A\u{ad}B",
            ),
            ("<w:r><w:t><![CDATA[A & B]]></w:t></w:r>".into(), "A & B"),
        ] {
            let input = package(kind, &notes(kind, &content), false);
            for eager in [false, true] {
                let file = open(eager, input.clone());
                assert_eq!(property(&file, &path, "text").as_deref(), Some(text));
                let same = file.set(path.as_str(), props(&[("text", text)])).unwrap();
                assert!(same.to_bytes().unwrap() == input, "{content}");
            }
        }
        // Text the reader flattens is not equal: a page break, a symbol, a
        // second paragraph or a field without a stored result.
        for (content, text) in [
            (
                r#"<w:r><w:t>A</w:t><w:br w:type="page"/><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>B</w:t></w:r>"#.to_owned(),
                "A\nB",
            ),
            (
                r#"<w:r><w:t>A</w:t><w:sym w:font="Symbol" w:char="F0B7"/><w:t>B</w:t></w:r>"#.into(),
                "AB",
            ),
            ("<w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r>".into(), "AB"),
        ] {
            let input = package(kind, &notes(kind, &content), false);
            let file = open(false, input.clone());
            if let Ok(changed) = file.set(path.as_str(), props(&[("text", text)])) {
                let bytes = changed.to_bytes().unwrap();
                assert!(bytes != input, "{content}");
                let after = open(true, bytes);
                assert_eq!(property(&after, &path, "text").as_deref(), Some(text));
            }
        }
    }
}

#[test]
fn hiding_elsewhere_does_not_block_a_replacement() {
    let unused =
        r#"<w:style w:type="character" w:styleId="Gone"><w:rPr><w:vanish/></w:rPr></w:style>"#;
    let mark_only = r#"<w:pPr><w:rPr><w:webHidden/></w:rPr></w:pPr>"#;
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        let reference = format!("<w:r><w:{kind}Ref/></w:r>");
        for (spacing, paragraph) in [
            ("", mark_only),
            ("<w:t xml:space=\"preserve\">&#x202f;</w:t>", ""),
            ("<w:t xml:space=\"preserve\">&#x2003;</w:t>", ""),
            ("<w:t xml:space=\"preserve\">&#160;</w:t>", ""),
        ] {
            let xml = notes(kind, "<w:r><w:t>Old</w:t></w:r>").replace(
                &reference,
                &format!("{paragraph}<w:r><w:{kind}Ref/>{spacing}</w:r>"),
            );
            for eager in [false, true] {
                let file = open(eager, package_with(kind, &xml, false, None, Some(unused)));
                let changed = file.set(path.as_str(), props(&[("text", "New")])).unwrap();
                assert_eq!(property(&changed, &path, "text").as_deref(), Some("New"));
                let saved = part(&changed.to_bytes().unwrap(), &format!("word/{kind}s.xml"));
                assert!(saved.contains(paragraph) && saved.contains(spacing));
            }
        }
        // Branches of a run's own properties that disagree about hiding it.
        let branches = r#"<w:r><w:rPr><mc:AlternateContent xmlns:x="urn:extra"><mc:Choice Requires="x"><w:b/></mc:Choice><mc:Fallback><w:vanish/></mc:Fallback></mc:AlternateContent></w:rPr><w:t>Old</w:t></w:r>"#;
        let file = open(false, package(kind, &notes(kind, branches), false));
        let failure = file
            .set(path.as_str(), props(&[("text", "New")]))
            .unwrap_err();
        assert_eq!(failure.code(), litchi_ops::Code::UnsupportedCapability);
    }
}
