//! Note formatting and text writes through the source-backed and eager
//! DOCX owners.
#![cfg(feature = "docx")]

use litchi_ops::{File, Key, OpenOptions, Props, SourceMode};
use std::io::{Cursor, Read as _, Write as _};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const SETTERS: [(&str, &str); 6] = [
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
fn every_run_including_empty_and_complex_script_ones_changes_and_reopens() {
    let content = r#"<w:r><w:t/></w:r><w:r><w:rPr><w:u w:val="single" w:color="0000FF"/></w:rPr><w:t>One</w:t></w:r><w:r><w:rPr><w:rFonts w:asciiTheme="majorAscii" w:cstheme="minorBidi"/><w:bCs w:val="0"/><w:iCs w:val="0"/><w:szCs w:val="18"/><w:rtl/></w:rPr><w:t>عربي</w:t></w:r><w:r><w:t></w:t></w:r>"#;
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}s/{kind}[1]");
        let input = package(kind, &notes(kind, content), false);
        for eager in [false, true] {
            let file = open(eager, input.clone());
            let changed = file.set(path.as_str(), props(&SETTERS)).unwrap();
            let bytes = changed.to_bytes().unwrap();
            let xml = part(&bytes, &format!("word/{kind}s.xml"));
            for tag in [
                "<w:b/>",
                "<w:i/>",
                "<w:sz ",
                "w:val=\"double\"",
                "w:val=\"A03020\"",
                "w:ascii=\"Liberation Serif\"",
                "w:hAnsi=\"Liberation Serif\"",
                "w:cs=\"Liberation Serif\"",
                "w:eastAsia=\"Liberation Serif\"",
            ] {
                assert_eq!(xml.matches(tag).count(), 4, "{tag}: {xml}");
            }
            for unchanged in [
                "<w:rtl/>",
                "w:color=\"0000FF\"",
                "<w:t>Other</w:t>",
                "<w:separator/>",
            ] {
                assert!(xml.contains(unchanged), "{xml}");
            }
            assert!(xml.contains(&format!("<w:r><w:{kind}Ref/></w:r>")), "{xml}");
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
            for (key, value) in SETTERS {
                assert_eq!(property(&reopened, &path, key).as_deref(), Some(value));
            }
            let again = reopened.set(path.as_str(), props(&SETTERS)).unwrap();
            assert!(again.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn formatting_survives_a_later_text_write() {
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        // The run the replacement keeps is empty or hidden; visibility does
        // not decide which runs get the formatting.
        for content in [
            r#"<w:r><w:t/></w:r><w:r><w:t>Word</w:t></w:r>"#,
            r#"<w:r><w:rPr><w:vanish/></w:rPr><w:t/></w:r><w:r><w:t>Word</w:t></w:r>"#,
            r#"<w:r><w:tab/></w:r><w:r><w:t>Word</w:t></w:r>"#,
        ] {
            let input = package(kind, &notes(kind, content), false);
            for eager in [false, true] {
                let file = open(eager, input.clone());
                let together = file
                    .set(
                        path.as_str(),
                        props(&[("bold", "true"), ("text", "New"), ("color", "#0000AA")]),
                    )
                    .unwrap();
                let separate = file
                    .set(
                        path.as_str(),
                        props(&[("bold", "true"), ("color", "#0000AA")]),
                    )
                    .unwrap()
                    .set(path.as_str(), props(&[("text", "New")]))
                    .unwrap();
                for edited in [together, separate] {
                    let reopened = open(eager, edited.to_bytes().unwrap());
                    for (key, want) in [("text", "New"), ("bold", "true"), ("color", "#0000AA")] {
                        assert_eq!(
                            property(&reopened, &path, key).as_deref(),
                            Some(want),
                            "{content} {key}"
                        );
                    }
                }
            }
        }
    }
}

#[test]
fn text_writes_keep_the_first_runs_properties() {
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        let input = package(
            kind,
            &notes(
                kind,
                r#"<w:r><w:t>A &amp; </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>B</w:t></w:r>"#,
            ),
            false,
        );
        for eager in [false, true] {
            let file = open(eager, input.clone());
            let same = file
                .set(path.as_str(), props(&[("text", "A & B")]))
                .unwrap();
            assert!(same.to_bytes().unwrap() == input);
            let edited = file
                .set(path.as_str(), props(&[("text", "Changed & <safe>")]))
                .unwrap();
            let xml = part(&edited.to_bytes().unwrap(), &format!("word/{kind}s.xml"));
            assert!(
                xml.contains(&format!(
                    "<w:r><w:{kind}Ref/></w:r><w:r><w:t xml:space=\"preserve\">Changed &amp; &lt;safe&gt;</w:t></w:r></w:p>"
                )),
                "{xml}"
            );
            for pair in [("size", "12.25pt"), ("font", " ")] {
                assert!(
                    file.set(path.as_str(), props(&[("text", "New"), pair]))
                        .is_err(),
                    "{pair:?}"
                );
            }
            assert!(file.to_bytes().unwrap() == input);
        }
    }
}

#[test]
fn formatting_reaches_runs_in_wrappers_and_refuses_unreadable_properties() {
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
            plain.replace("Original", "<![CDATA[Original]]>"),
            plain.replace(run, &format!("<w:r><w:t/></w:r>{run}")),
            plain.replace(run, &format!("{run}<w:r><w:t/></w:r>")),
            plain.replace(run, &format!("{run}</w:p><w:p>{run}")),
            plain.replace(run, &format!("<w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r>{run}")),
            plain.replace(run, &format!(r#"<w:bookmarkStart w:id="2" w:name="Here"/>{run}<w:bookmarkEnd w:id="2"/>"#)),
            plain.replace(run, &format!(r#"<w:commentRangeStart w:id="2"/>{run}<w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>"#)),
            plain.replace(run, r#"<w:r><w:rPr><w:rtl/><w:cs/></w:rPr><w:t>עברית</w:t></w:r>"#),
            plain.replace(run, &format!("{run}<w:fldSimple w:instr=\"DATE\">{run}</w:fldSimple>")),
            plain.replace(run, &format!("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>{run}")),
            plain.replace(run, &format!("{run}<w:sdt><w:sdtContent>{run}</w:sdtContent></w:sdt>")),
            plain.replace(run, &format!("<w:ins w:id=\"3\">{run}</w:ins>")),
            plain.replace(run, &format!("<w:hyperlink>{run}</w:hyperlink>")),
            // A tracked property change keeps its snapshot of the old
            // properties.
            plain.replace(run, r#"<w:r><w:rPr><w:rPrChange w:id="4"><w:rPr/></w:rPrChange></w:rPr><w:t>Original</w:t></w:r>"#),
            // A repeated property reads from its first occurrence, and a
            // foreign element or attribute is not a Word property.
            plain.replace(run, r#"<w:r><w:rPr><w:b/><w:b w:val="0"/></w:rPr><w:t>Original</w:t></w:r>"#),
            plain.replace(run, r#"<w:r><w:rPr><w:b xmlns:w="urn:foreign"/></w:rPr><w:t>Original</w:t></w:r>"#),
        ];
        let refused = [
            // The note getter reads no run inside a simple field or a
            // content control, so the value could not read back.
            plain.replace(
                run,
                &format!("<w:fldSimple w:instr=\"DATE\">{run}</w:fldSimple>"),
            ),
            plain.replace(
                run,
                &format!("<w:sdt><w:sdtContent>{run}</w:sdtContent></w:sdt>"),
            ),
        ];
        let cases = accepted
            .into_iter()
            .map(|xml| (xml, true))
            .chain(refused.into_iter().map(|xml| (xml, false)));
        for (index, (xml, accept)) in cases.enumerate() {
            let input = package(kind, &xml, false);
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
                        assert!(
                            !part(&bytes, &format!("word/{kind}s.xml"))
                                .contains("Original</w:t></w:r><w:r><w:t>Original")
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
fn style_branches_that_disagree_refuse_formatting_they_affect() {
    let choice = |choice: &str, fallback: &str| {
        format!(
            r#"<mc:AlternateContent xmlns:mc="{MC}" xmlns:x="urn:extra"><mc:Choice Requires="x">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#
        )
    };
    let style = |props: &str| {
        format!(r#"<w:style w:type="character" w:styleId="Look"><w:rPr>{props}</w:rPr></w:style>"#)
    };
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        let content = r#"<w:r><w:rPr><w:rStyle w:val="Look"/><w:b/></w:rPr><w:t>Text</w:t></w:r>"#;
        let xml = notes(kind, content);
        // Consumers that pick different branches disagree about whether
        // bold needs its complex-script counterpart.
        for styles in [
            style(&choice("<w:cs/>", "")),
            choice(&style("<w:cs/>"), &style("")),
        ] {
            let input = package_with(kind, &xml, false, None, Some(&styles));
            let file = open(false, input.clone());
            assert!(file.set(path.as_str(), props(&[("bold", "true")])).is_err());
            // Color takes no script decision.
            let edit = file
                .set(path.as_str(), props(&[("color", "#A03020")]))
                .unwrap();
            assert_eq!(property(&edit, &path, "color").as_deref(), Some("#A03020"));
            assert!(file.to_bytes().unwrap() == input);
        }
        // A style the note does not use does not matter.
        let unused = style(&choice("<w:cs/>", "")).replace("\"Look\"", "\"Unused\"");
        let file = open(true, package_with(kind, &xml, false, None, Some(&unused)));
        let edit = file.set(path.as_str(), props(&[("bold", "true")])).unwrap();
        assert_eq!(property(&edit, &path, "bold").as_deref(), Some("true"));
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
fn a_compatibility_block_refuses_only_the_values_it_may_replace() {
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        let content = r#"<w:r><w:rPr><mc:AlternateContent><mc:Choice Requires="w"><w:b/><w:cs/></mc:Choice></mc:AlternateContent></w:rPr><w:t>Text</w:t></w:r>"#;
        let input = package(kind, &notes(kind, content), false);
        for eager in [false, true] {
            let file = open(eager, input.clone());
            assert!(file.set(path.as_str(), props(&[("bold", "true")])).is_err());
            for (key, value) in [("color", "#A03020"), ("italic", "true"), ("size", "9pt")] {
                let edit = file.set(path.as_str(), props(&[(key, value)])).unwrap();
                let xml = part(&edit.to_bytes().unwrap(), &format!("word/{kind}s.xml"));
                assert!(xml.contains("<mc:Choice Requires=\"w\"><w:b/><w:cs/></mc:Choice>"));
                assert_eq!(property(&edit, &path, key).as_deref(), Some(value));
            }
            // Italic already stated directly needs the script the block may
            // select.
            let stated = open(
                eager,
                package(
                    kind,
                    &notes(kind, &content.replace("<w:rPr>", "<w:rPr><w:i/>")),
                    false,
                ),
            );
            assert!(
                stated
                    .set(path.as_str(), props(&[("italic", "true")]))
                    .is_err()
            );
        }
    }
}
