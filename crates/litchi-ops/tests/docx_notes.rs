//! Note formatting and text writes through the source-backed and eager
//! DOCX owners.
#![cfg(feature = "docx")]

use litchi_ops::{File, Key, OpenOptions, Props, SourceMode};
use std::io::{Cursor, Read as _, Write as _};

#[path = "docx_notes/slots.rs"]
mod slots;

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

/// The six settable values without underline, which the getter omits.
const READABLE: &[(&str, &str)] = &[
    ("bold", "true"),
    ("italic", "true"),
    ("size", "17.5pt"),
    ("color", "#A03020"),
    ("font", "Liberation Serif"),
];

fn props<'a>(pairs: &[(&'static str, &'a str)]) -> Props<'a> {
    pairs
        .iter()
        .map(|&(key, value)| (Key::wire(key), value))
        .collect()
}

#[test]
fn every_run_gets_both_script_slots_and_a_repeat_keeps_the_bytes() {
    let content = r#"<w:r><w:t/></w:r><w:r><w:rPr><w:u w:val="single" w:color="0000FF"/></w:rPr><w:t>One</w:t></w:r><w:r><w:rPr><w:rFonts w:asciiTheme="majorAscii" w:cstheme="minorBidi"/><w:bCs w:val="0"/><w:iCs w:val="0"/><w:szCs w:val="18"/><w:rtl/></w:rPr><w:t>عربي</w:t></w:r><w:r><w:tab/></w:r>"#;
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
                "<w:bCs/>",
                "<w:i/>",
                "<w:iCs/>",
                r#"<w:sz w:val="35"/>"#,
                r#"<w:szCs w:val="35"/>"#,
                "w:val=\"double\"",
                "w:val=\"A03020\"",
                r#"w:ascii="Liberation Serif" w:hAnsi="Liberation Serif" w:eastAsia="Liberation Serif" w:cs="Liberation Serif""#,
            ] {
                assert_eq!(xml.matches(tag).count(), 4, "{tag}: {xml}");
            }
            for unchanged in ["<w:rtl/>", "w:color=\"0000FF\"", "<w:t>Other</w:t>"] {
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
            for (key, value) in READABLE {
                assert_eq!(property(&reopened, &path, key).as_deref(), Some(*value));
            }
            // The getter lists the same properties as before.
            assert_eq!(property(&reopened, &path, "underline"), None);
            let again = reopened.set(path.as_str(), props(&SETTERS)).unwrap();
            assert!(again.to_bytes().unwrap() == bytes);
            for (key, value) in SETTERS {
                let one = reopened.set(path.as_str(), props(&[(key, value)])).unwrap();
                assert!(one.to_bytes().unwrap() == bytes, "{key}");
            }
        }
    }
}

#[test]
fn formatting_survives_a_later_text_write_in_any_script() {
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        // The run the replacement keeps is empty, hidden, tab-only or
        // states conflicting complex-script values.
        for content in [
            r#"<w:r><w:t/></w:r><w:r><w:t>Word</w:t></w:r>"#,
            r#"<w:r><w:rPr><w:vanish/></w:rPr><w:t/></w:r><w:r><w:t>Word</w:t></w:r>"#,
            r#"<w:r><w:tab/></w:r><w:r><w:t>Word</w:t></w:r>"#,
            r#"<w:r><w:rPr><w:rFonts w:cs="Other"/><w:b/><w:bCs w:val="0"/><w:szCs w:val="18"/></w:rPr><w:t>Word</w:t></w:r>"#,
        ] {
            let input = package(kind, &notes(kind, content), false);
            for eager in [false, true] {
                let file = open(eager, input.clone());
                let format = [
                    ("bold", "true"),
                    ("size", "19pt"),
                    ("font", "DejaVu Sans"),
                    ("color", "#0000AA"),
                ];
                for text in ["New", "العربية"] {
                    let mut together = format.to_vec();
                    together.insert(1, ("text", text));
                    let edits = [
                        file.set(path.as_str(), props(&together)).unwrap(),
                        file.set(path.as_str(), props(&format))
                            .unwrap()
                            .set(path.as_str(), props(&[("text", text)]))
                            .unwrap(),
                    ];
                    for edited in edits {
                        let bytes = edited.to_bytes().unwrap();
                        let xml = part(&bytes, &format!("word/{kind}s.xml"));
                        let kept = xml
                            .split(text)
                            .next()
                            .unwrap()
                            .rsplit("<w:r>")
                            .next()
                            .unwrap();
                        for tag in [
                            "<w:b/>",
                            "<w:bCs/>",
                            r#"<w:sz w:val="38"/>"#,
                            r#"<w:szCs w:val="38"/>"#,
                            r#"w:cs="DejaVu Sans""#,
                        ] {
                            assert!(kept.contains(tag), "{content} {text} {tag}: {kept}");
                        }
                        let reopened = open(eager, bytes);
                        for (key, want) in [("text", text), ("bold", "true"), ("color", "#0000AA")]
                        {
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
fn only_plain_notes_are_admitted() {
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}s/{kind}[1]");
        let run = "<w:r><w:t>Original</w:t></w:r>";
        let plain = notes(kind, run);
        let accepted = [
            plain.clone(),
            plain.replace("w:", "prefix:").replace("xmlns:w=", "xmlns:prefix="),
            plain.replace("<w:r><w:t>", &format!("<w:r xmlns:w=\"{W}\"><w:t>")),
            plain.replace("Original", "عربي"),
            plain.replace("Original", "A &amp; B &#x26;"),
            plain.replace("Original", "<![CDATA[Original]]>"),
            plain.replace(run, &format!("<w:r><w:t/></w:r>{run}")),
            plain.replace(run, &format!("{run}<w:r><w:tab/><w:br/></w:r>")),
            plain.replace(run, &format!("{run}</w:p><w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr>{run}")),
            plain.replace(run, &format!("<w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r>{run}")),
            plain.replace(run, &format!(r#"<w:bookmarkStart w:id="2" w:name="Here"/><w:proofErr w:type="spellStart"/>{run}<w:bookmarkEnd w:id="2"/>"#)),
            plain.replace(run, r#"<w:r><w:rPr><w:rPrChange w:id="4"><w:rPr/></w:rPrChange></w:rPr><w:t>Original</w:t></w:r>"#),
            plain.replace(run, r#"<w:r><w:rPr><w:b xmlns:q="urn:foreign" q:val="0"/><x:ext xmlns:x="urn:x"/></w:rPr><w:t>Original</w:t></w:r>"#),
            plain.replace(&format!("<w:r><w:{kind}Ref/></w:r>"), &format!("<w:r><w:rPr><w:rStyle w:val=\"Mark\"/><w:vertAlign w:val=\"superscript\"/></w:rPr><w:{kind}Ref/></w:r>")),
            plain.replace(run, &format!(r#"<w:pPr><w:pStyle w:val="Note"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:pBdr><w:top w:val="single"/></w:pBdr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs><w:rPr><w:ins w:id="5"/><w:b/></w:rPr><w:pPrChange w:id="6"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange></w:pPr>{run}"#)),
        ];
        // Each refused note keeps a readable run, so only the structure
        // decides.
        let refused = [
            plain.replace(run, &format!("{run}<w:fldSimple w:instr=\"DATE\">{run}</w:fldSimple>")),
            plain.replace(run, &format!("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>DATE</w:instrText></w:r>{run}")),
            plain.replace(run, &format!("{run}<w:sdt><w:sdtContent>{run}</w:sdtContent></w:sdt>")),
            plain.replace(run, &format!("{run}<w:ins w:id=\"3\">{run}</w:ins>")),
            plain.replace(run, &format!("{run}<w:del w:id=\"3\"><w:r><w:delText>x</w:delText></w:r></w:del>")),
            plain.replace(run, &format!("{run}<w:moveTo w:id=\"3\">{run}</w:moveTo>")),
            plain.replace(run, &format!("{run}<w:hyperlink>{run}</w:hyperlink>")),
            plain.replace(run, &format!("{run}<w:r><w:ruby><w:rubyBase>{run}</w:rubyBase></w:ruby></w:r>")),
            plain.replace(run, &format!("{run}<w:r><w:drawing/></w:r>")),
            plain.replace(run, &format!("{run}<w:r><w:sym w:font=\"Symbol\" w:char=\"F0B7\"/></w:r>")),
            plain.replace(run, &format!("{run}<w:r><w:commentReference w:id=\"2\"/></w:r>")),
            plain.replace(run, &format!("{run}<w:r><x:extra xmlns:x=\"urn:x\"/></w:r>")),
            plain.replace(run, &format!("{run}<mc:AlternateContent><mc:Choice Requires=\"w\">{run}</mc:Choice></mc:AlternateContent>")),
            plain.replace(run, r#"<w:r><mc:AlternateContent><mc:Choice Requires="w"><w:t>A</w:t></mc:Choice><mc:Fallback><w:t>B</w:t></mc:Fallback></mc:AlternateContent><w:t>Original</w:t></w:r>"#),
            plain.replace(run, r#"<w:r><w:rPr><mc:AlternateContent><mc:Choice Requires="w"><w:caps/></mc:Choice></mc:AlternateContent></w:rPr><w:t>Original</w:t></w:r>"#),
            plain.replace(run, &format!("<w:pPr><mc:AlternateContent><mc:Choice Requires=\"w\"><w:keepNext/></mc:Choice></mc:AlternateContent></w:pPr>{run}")),
            // A reference mark only by its local name is foreign content.
            plain.replace(&format!("<w:r><w:{kind}Ref/></w:r>"), &format!("<w:r><x:{kind}Ref xmlns:x=\"urn:x\"/></w:r>")),
            // A repeated identifier, or one the catalog reads otherwise.
            plain.replace("w:id=\"12\"", "w:id=\"7\""),
            plain.replace("w:id=\"7\"", "w:id=\"7\" xmlns:id=\"12\""),
            plain.replace(&format!("<w:{kind} w:id=\"12\">"), &format!("<w:{kind} w:id=\"&#55;\">")),
            plain.replace(&format!("<w:{kind} w:id=\"12\">"), &format!("<w:{kind} w:id=\"12\" xmlns:type=\"separator\">")),
            // Readers matching attributes by local name, or finding notes
            // below the root, select another physical note.
            plain
                .replace("xmlns:mc=", "xmlns:x=\"urn:x\" xmlns:mc=")
                .replace(&format!("<w:{kind} w:id=\"7\">"), &format!("<w:sectPrHolder><w:{kind} w:id=\"7\"><w:p><w:r><w:t>Shadow</w:t></w:r></w:p></w:{kind}></w:sectPrHolder><w:{kind} w:id=\"7\" x:type=\"separator\">")),
            plain
                .replace("xmlns:mc=", "xmlns:x=\"urn:x\" xmlns:mc=")
                .replace(&format!("<w:{kind} w:id=\"12\">"), &format!("<w:{kind} w:id=\"12\" x:type=\"separator\">")),
            // Compatibility markup elsewhere in the part.
            plain.replace(&format!("<w:{kind} w:id=\"12\">"), &format!("<mc:AlternateContent><mc:Choice Requires=\"w\"><w:{kind} w:id=\"20\"><w:p/></w:{kind}></mc:Choice></mc:AlternateContent><w:{kind} w:id=\"12\">")),
            // Namespace declarations written with references.
            plain.replace(run, &format!("{run}<w:r><w:rPr><z:sz xmlns:z=\"{}&#110;\" z:val=\"18\"/></w:rPr><w:t>Last</w:t></w:r>", &W[..W.len() - 1])),
            plain.replace(&format!("xmlns:mc=\"{MC}\""), &format!("xmlns:mc=\"{}&#54;\"", &MC[..MC.len() - 1])),
            // The reference mark's run holds anything besides the mark.
            plain.replace(&format!("<w:{kind}Ref/>"), &format!("<w:{kind}Ref/><w:t>Marked</w:t>")),
            plain.replace(&format!("<w:{kind}Ref/>"), &format!("<w:t>Marked</w:t><w:{kind}Ref/>")),
            plain.replace(&format!("<w:{kind}Ref/>"), &format!("<w:{kind}Ref/><w:tab/>")),
            plain.replace(&format!("<w:{kind}Ref/>"), &format!("<w:{kind}Ref/><![CDATA[Marked]]>")),
            plain.replace(&format!("<w:{kind}Ref/>"), &format!("<w:{kind}Ref/><w:{kind}Ref/>")),
            // Content inside property containers.
            plain.replace(run, "<w:r><w:rPr><w:r><w:t>Marked</w:t></w:r></w:rPr><w:t>Original</w:t></w:r>"),
            plain.replace(run, "<w:r><w:rPr>Marked</w:rPr><w:t>Original</w:t></w:r>"),
            plain.replace(run, &format!("<w:pPr><w:fldSimple w:instr=\"PAGE\">{run}</w:fldSimple></w:pPr>{run}")),
            plain.replace(run, &format!("<w:pPr><w:rPr><w:t>Marked</w:t></w:rPr></w:pPr>{run}")),
            plain.replace(run, &format!("<w:pPr><w:sectPr/></w:pPr>{run}")),
        ];
        let cases = accepted
            .into_iter()
            .map(|xml| (xml, true, false))
            .chain(refused.into_iter().map(|xml| (xml, false, false)))
            // A notes part the glossary shares.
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
                        if key != "underline" {
                            assert_eq!(
                                property(&reopened, &path, key).as_deref(),
                                Some(value),
                                "{index} {key}"
                            );
                        }
                        let equal = reopened.set(path.as_str(), props(&[(key, value)])).unwrap();
                        assert!(equal.to_bytes().unwrap() == bytes, "{index} {key}");
                    } else {
                        let error = result
                            .err()
                            .unwrap_or_else(|| panic!("{kind} {index} {key} {eager}"));
                        // The selector resolves, so the refusal names the
                        // reason rather than a missing note.
                        assert_eq!(
                            error.code(),
                            litchi_ops::Code::UnsupportedCapability,
                            "{kind} {index} {key}: {error:?}"
                        );
                    }
                }
                assert!(file.to_bytes().unwrap() == input);
            }
        }
    }
}

#[test]
fn a_repeated_property_refuses_only_the_writes_it_affects() {
    for kind in ["footnote", "endnote"] {
        let path = format!("/{kind}[7]");
        let content =
            r#"<w:r><w:rPr><w:sz w:val="38"/><w:sz w:val="18"/></w:rPr><w:t>Text</w:t></w:r>"#;
        let input = package(kind, &notes(kind, content), false);
        for eager in [false, true] {
            let file = open(eager, input.clone());
            let error = file
                .set(path.as_str(), props(&[("size", "19pt")]))
                .unwrap_err();
            assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
            let edit = file.set(path.as_str(), props(&[("bold", "true")])).unwrap();
            assert_eq!(property(&edit, &path, "bold").as_deref(), Some("true"));
        }
    }
}

#[test]
fn a_color_change_is_refused_where_a_text_effect_paints_the_glyphs() {
    const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
    let fill = |prefix: &str| {
        format!(
            "<{prefix}:textFill><{prefix}:solidFill><{prefix}:srgbClr {prefix}:val=\"00AA00\"/></{prefix}:solidFill></{prefix}:textFill>"
        )
    };
    for kind in ["footnote", "endnote"] {
        let painted = [
            format!("<w:color w:val=\"EE0000\"/>{}", fill("w14")),
            fill("w14"),
            fill("q"),
            "<w14:textOutline w14:w=\"9525\"><w14:solidFill><w14:srgbClr w14:val=\"00AA00\"/></w14:solidFill></w14:textOutline>".to_owned(),
        ];
        for properties in &painted {
            let content = format!(
                "<w:r><w:rPr>{properties}</w:rPr><w:t>First</w:t></w:r><w:r><w:t>Last</w:t></w:r>"
            );
            let xml = notes(kind, &content).replace(
                "xmlns:mc=",
                &format!("xmlns:w14=\"{W14}\" xmlns:q=\"{W14}\" xmlns:mc="),
            );
            let input = package(kind, &xml, false);
            for path in [format!("/{kind}s/{kind}[1]"), format!("/{kind}[7]")] {
                for eager in [false, true] {
                    let file = open(eager, input.clone());
                    for change in [
                        &[("color", "#13579B")][..],
                        &[("bold", "true"), ("size", "19pt"), ("color", "#13579B")][..],
                    ] {
                        let error = file.set(path.as_str(), props(change)).unwrap_err();
                        assert_eq!(
                            error.code(),
                            litchi_ops::Code::UnsupportedCapability,
                            "{kind} {path} {properties}"
                        );
                    }
                    // Other properties do not compete with the effect.
                    let edited = file
                        .set(path.as_str(), props(&[("size", "19pt"), ("bold", "true")]))
                        .unwrap();
                    let bytes = edited.to_bytes().unwrap();
                    let part = part(&bytes, &format!("word/{kind}s.xml"));
                    assert!(part.contains("Fill") || part.contains("Outline"));
                    assert_eq!(property(&edited, &path, "size").as_deref(), Some("19pt"));
                }
            }
        }
        // An effect that does not paint the glyphs leaves color writable.
        let content =
            "<w:r><w:rPr><w14:ligatures w14:val=\"standard\"/></w:rPr><w:t>First</w:t></w:r>";
        let xml =
            notes(kind, content).replace("xmlns:mc=", &format!("xmlns:w14=\"{W14}\" xmlns:mc="));
        let file = open(false, package(kind, &xml, false));
        let path = format!("/{kind}[7]");
        let edited = file
            .set(path.as_str(), props(&[("color", "#13579B")]))
            .unwrap();
        assert_eq!(
            property(&edited, &path, "color").as_deref(),
            Some("#13579B")
        );
    }
}

#[test]
fn a_color_change_is_refused_where_an_inherited_text_effect_paints_the_glyphs() {
    const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
    let fill = |prefix: &str, namespace: &str| {
        format!(
            "<w:rPr xmlns:{prefix}=\"{namespace}\"><{prefix}:textFill><{prefix}:solidFill><{prefix}:srgbClr {prefix}:val=\"00AA00\"/></{prefix}:solidFill></{prefix}:textFill></w:rPr>"
        )
    };
    let outline = format!(
        "<w:rPr xmlns:w14=\"{W14}\"><w14:textOutline w14:w=\"9525\"><w14:noFill/></w14:textOutline></w:rPr>"
    );
    let painted = fill("w14", W14);
    let style = |kind: &str, id: &str, extra: &str| {
        format!(r#"<w:style w:type="{kind}" w:styleId="{id}">{extra}</w:style>"#)
    };
    let based = |id: &str| format!(r#"<w:basedOn w:val="{id}"/>"#);
    let run = |properties: &str| format!("<w:r>{properties}<w:t>First</w:t></w:r>");
    let char_run = run(r#"<w:rPr><w:rStyle w:val="Char"/></w:rPr>"#);
    let para =
        |content: &str| content.replace("<w:r>", r#"<w:pPr><w:pStyle w:val="Para"/></w:pPr><w:r>"#);
    // (styles, run markup with its paragraph properties, refused)
    let cases: Vec<(String, String, bool)> = vec![
        // The run's character style.
        (style("character", "Char", &painted), char_run.clone(), true),
        (style("character", "Char", &outline), char_run.clone(), true),
        // A style the run's style is based on, two levels up.
        (
            style("character", "Char", &based("Mid"))
                + &style("character", "Mid", &based("Top"))
                + &style("character", "Top", &painted),
            char_run.clone(),
            true,
        ),
        // A basedOn cycle with the effect on the cycle, and without it.
        (
            style("character", "Char", &format!("{}{painted}", based("Loop")))
                + &style("character", "Loop", &based("Char")),
            run(r#"<w:rPr><w:rStyle w:val="Loop"/></w:rPr>"#),
            true,
        ),
        (
            style("character", "Char", &based("Loop")) + &style("character", "Loop", &based("Char")),
            char_run.clone(),
            false,
        ),
        // The paragraph's style and its chain.
        (
            style("paragraph", "Para", &based("Base")) + &style("paragraph", "Base", &painted),
            para(&run("")),
            true,
        ),
        // The document defaults.
        (
            format!("<w:docDefaults><w:rPrDefault>{painted}</w:rPrDefault></w:docDefaults>"),
            run(""),
            true,
        ),
        // The default paragraph and character styles of an unstyled run.
        (
            style("paragraph", "Normal", &painted).replace("w:styleId", r#"w:default="1" w:styleId"#),
            run(""),
            true,
        ),
        (
            style("character", "Plain", &painted).replace("w:styleId", r#"w:default="1" w:styleId"#),
            run(""),
            true,
        ),
        // A run naming its own style does not take the default one.
        (
            style("character", "Plain", &painted).replace("w:styleId", r#"w:default="1" w:styleId"#)
                + &style("character", "Char", ""),
            char_run.clone(),
            false,
        ),
        // Another prefix bound to the Word 2010 namespace counts; the usual
        // prefix bound to another namespace does not.
        (style("character", "Char", &fill("q", W14)), char_run.clone(), true),
        (style("character", "Char", &fill("w14", "urn:other")), char_run.clone(), false),
        // A change snapshot's properties are not the style's.
        (
            style(
                "character",
                "Char",
                &format!("<w:rPr><w:rPrChange w:id=\"1\" w:author=\"A\">{painted}</w:rPrChange></w:rPr>"),
            ),
            char_run.clone(),
            false,
        ),
        // A paragraph style named only by a paragraph change snapshot.
        (
            style("paragraph", "Para", &painted),
            run("").replace(
                "<w:r>",
                r#"<w:pPr><w:pPrChange w:id="1" w:author="A"><w:pPr><w:pStyle w:val="Para"/></w:pPr></w:pPrChange></w:pPr><w:r>"#,
            ),
            false,
        ),
        // The last of several default styles is the default.
        (
            style("paragraph", "First", &painted).replace("w:styleId", r#"w:default="1" w:styleId"#)
                + &style("paragraph", "Last", "").replace("w:styleId", r#"w:default="1" w:styleId"#),
            run(""),
            false,
        ),
        (
            style("paragraph", "First", "").replace("w:styleId", r#"w:default="1" w:styleId"#)
                + &style("paragraph", "Last", &painted)
                    .replace("w:styleId", r#"w:default="1" w:styleId"#),
            run(""),
            true,
        ),
        // A run style naming a paragraph style, and a character style based
        // on one, apply none of its properties.
        (style("paragraph", "Char", &painted), char_run.clone(), false),
        (
            style("character", "Char", &based("Para")) + &style("paragraph", "Para", &painted),
            char_run.clone(),
            false,
        ),
        // Only a run's first rStyle applies, as the run reader reads it.
        (
            style("character", "A", "") + &style("character", "Char", &painted),
            run(r#"<w:rPr><w:rStyle w:val="A"/><w:rStyle w:val="Char"/></w:rPr>"#),
            false,
        ),
        (
            style("character", "A", "") + &style("character", "Char", &painted),
            run(r#"<w:rPr><w:rStyle w:val="Char"/><w:rStyle w:val="A"/></w:rPr>"#),
            true,
        ),
        // Word ignores the children of the DefaultParagraphFont style.
        (
            style("character", "DefaultParagraphFont", &painted)
                .replace("w:styleId", r#"w:default="1" w:styleId"#),
            run(""),
            false,
        ),
        (
            style("character", "Char", &based("DefaultParagraphFont"))
                + &style("character", "DefaultParagraphFont", &painted),
            char_run.clone(),
            false,
        ),
        // A style without w:type is a paragraph style: a paragraph naming a
        // plain one does not take the default, and one in a paragraph
        // style's chain, or naming one, is followed.
        (
            r#"<w:style w:styleId="Para"/>"#.to_owned()
                + &style("paragraph", "Normal", &painted)
                    .replace("w:styleId", r#"w:default="1" w:styleId"#),
            para(&run("")),
            false,
        ),
        (
            format!(r#"<w:style w:styleId="Para">{}</w:style>"#, based("Base"))
                + &style("paragraph", "Base", &painted),
            para(&run("")),
            true,
        ),
        (
            style("paragraph", "Para", &based("Base"))
                + &format!(r#"<w:style w:styleId="Base">{painted}</w:style>"#),
            para(&run("")),
            true,
        ),
        (
            format!(r#"<w:style w:default="1" w:styleId="Normal">{painted}</w:style>"#),
            run(""),
            true,
        ),
        // Styles without text effects.
        (
            style("character", "Char", "<w:rPr><w:b/></w:rPr>")
                + &style("paragraph", "Para", "<w:rPr><w:i/></w:rPr>"),
            para(&char_run),
            false,
        ),
    ];
    for kind in ["footnote", "endnote"] {
        for (styles, content, refused) in &cases {
            let xml = notes(kind, content);
            let input = package_with(kind, &xml, false, None, Some(styles));
            let path = format!("/{kind}[7]");
            for eager in [false, true] {
                let file = open(eager, input.clone());
                let color = file.set(path.as_str(), props(&[("color", "#13579B")]));
                if *refused {
                    let error = color.unwrap_err();
                    assert_eq!(
                        error.code(),
                        litchi_ops::Code::UnsupportedCapability,
                        "{kind} {styles} {content}"
                    );
                    assert!(
                        error.to_string().contains("text fill or outline"),
                        "{error}"
                    );
                    // Other properties do not compete with the effect.
                    let edited = file.set(path.as_str(), props(&[("size", "19pt")])).unwrap();
                    assert_eq!(property(&edited, &path, "size").as_deref(), Some("19pt"));
                } else {
                    let edited = color.unwrap_or_else(|error| panic!("{kind} {styles}: {error}"));
                    assert_eq!(
                        property(&edited, &path, "color").as_deref(),
                        Some("#13579B")
                    );
                    // The notes part reads as it does without a styles part.
                    let bare = open(eager, package(kind, &xml, false))
                        .set(path.as_str(), props(&[("color", "#13579B")]))
                        .unwrap();
                    let part_name = format!("word/{kind}s.xml");
                    assert_eq!(
                        part(&edited.to_bytes().unwrap(), &part_name),
                        part(&bare.to_bytes().unwrap(), &part_name)
                    );
                }
            }
        }
    }
}

#[test]
fn a_color_change_reads_each_style_once_however_many_runs_share_it() {
    // A 4,000-style basedOn chain, below Word's limit on styles, and a note
    // whose 250 runs all start it.
    let styles: String = (0..4000)
        .map(|i| {
            format!(
                r#"<w:style w:type="character" w:styleId="S{i}"><w:basedOn w:val="S{}"/><w:rPr><w:b/></w:rPr></w:style>"#,
                i + 1
            )
        })
        .collect();
    let content = r#"<w:r><w:rPr><w:rStyle w:val="S0"/></w:rPr><w:t>x</w:t></w:r>"#.repeat(250);
    let input = package_with(
        "footnote",
        &notes("footnote", &content),
        false,
        None,
        Some(&styles),
    );
    let file = open(false, input);
    let started = std::time::Instant::now();
    file.set("/footnote[7]", props(&[("color", "#13579B")]))
        .unwrap();
    // Linear work takes milliseconds; a walk per run took seconds in a
    // release build and far longer unoptimised.
    assert!(started.elapsed() < std::time::Duration::from_secs(10));
}

#[test]
fn a_default_namespace_part_is_refused_with_the_note_formatting_reason() {
    for kind in ["footnote", "endnote"] {
        let plain = notes(kind, "<w:r><w:t>First</w:t></w:r>")
            .replace("<w:", "<")
            .replace("</w:", "</")
            .replace(" w:", " ");
        // Word markup in the default namespace, with and without a Word
        // prefix also declared.
        for root in [
            format!("xmlns=\"{W}\""),
            format!("xmlns=\"{W}\" xmlns:w=\"{W}\""),
        ] {
            let xml = plain.replace(&format!("xmlns:w=\"{W}\""), &root);
            let file = open(false, package(kind, &xml, false));
            let path = format!("/{kind}[7]");
            let error = file
                .set(path.as_str(), props(&[("size", "19pt")]))
                .unwrap_err();
            assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
            assert!(error.to_string().contains("note formatting"), "{error}");
        }
    }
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
        ] {
            assert_eq!(property(&reopened, path, key).as_deref(), Some(expected));
        }
        let endnotes = part(&reopened.to_bytes().unwrap(), "word/endnotes.xml");
        assert!(endnotes.contains(r#"<w:u w:val="double"/>"#), "{endnotes}");
    }
}
#[test]
fn script_and_paragraph_slots_reach_each_note_target() {
    let content = r#"<w:r><w:rPr><w:rFonts w:asciiTheme="majorAscii" w:cstheme="minorBidi"/><w:b/></w:rPr><w:t>A</w:t></w:r></w:p><w:p><w:r><w:rPr><w:i/><w:szCs w:val="18"/></w:rPr><w:t>B</w:t></w:r>"#;
    let assignments = [
        ("direction", "rtl"),
        ("align", "center"),
        ("font.latin", "Latin"),
        ("font.ea", "East"),
        ("font.cs", "Arabic"),
        ("bold.cs", "true"),
        ("italic.cs", "true"),
        ("size.cs", "14pt"),
    ];
    for kind in ["footnote", "endnote"] {
        for ns in [W, STRICT] {
            let bytes = package(kind, &notes(kind, content).replace(W, ns), false);
            let path = format!("/{kind}[7]");
            let file = open(false, bytes.clone());
            let edit = file
                .edit(|tx| tx.set(path.as_str(), props(&assignments)))
                .unwrap_or_else(|e| panic!("{kind} {ns}: {e}"));
            let result = edit.file().to_bytes().unwrap();
            let xml = part(&result, &format!("word/{kind}s.xml"));
            for pattern in [
                "<w:bidi",
                "w:val=\"center\"",
                "w:ascii=\"Latin\"",
                "w:hAnsi=\"Latin\"",
                "w:eastAsia=\"East\"",
                "w:cs=\"Arabic\"",
                "<w:bCs",
                "<w:iCs",
                "w:val=\"28\"",
            ] {
                assert_eq!(xml.matches(pattern).count(), 2, "{xml}");
            }
            assert!(!xml.contains("majorAscii") && !xml.contains("minorBidi"));
            assert!(xml.contains("<w:i/>") && xml.contains("<w:b/>"));
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
            assert_eq!(
                open(true, result.clone())
                    .set(path.as_str(), props(&assignments))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                result
            );
            for mut keys in [
                [("font", "A"), ("Font", "B")],
                [("bold.cs", "true"), ("bold.cs", "false")],
                [("size.cs", "12pt"), ("SIZE.CS", "12pt")],
            ] {
                for _ in 0..2 {
                    assert!(file.set(path.as_str(), props(&keys)).is_err());
                    keys.reverse();
                }
            }
        }
    }
}

#[test]
fn note_add_can_format_the_new_part() {
    for kind in ["footnote", "endnote"] {
        let file = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .add("/body", litchi_ops::NewNode::wire("paragraph"))
            .unwrap()
            .file;
        let added = file
            .add(
                "/body/p[1]",
                litchi_ops::NewNode::wire(kind)
                    .with_props(props(&[
                        ("text", "New"),
                        ("align", "center"),
                        ("size.cs", "12pt"),
                    ]))
                    .unwrap(),
            )
            .unwrap();
        let xml = part(
            &added.file.to_bytes().unwrap(),
            &format!("word/{kind}s.xml"),
        );
        assert!(xml.contains("center") && xml.contains("szCs"), "{xml}");
    }
}
