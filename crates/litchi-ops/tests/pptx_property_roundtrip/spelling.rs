//! Generate equivalent spellings from producer decks independently of the
//! readers. Only attributes in the named schema domains are rewritten.
use super::*;
use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

type Format = BTreeMap<String, String>;

fn reference(s: &str) -> String {
    let first = s.chars().next().unwrap();
    format!("&#x{:x};{}", u32::from(first), &s[first.len_utf8()..])
}

fn variant(tag: &[u8], name: &[u8], value: &str) -> Option<String> {
    if value.is_empty() || value.contains('&') {
        return None;
    }
    // Ordinary document readers match namespace declarations lexically.
    // Exercise URI references separately in the edit and read corpus tests.
    if name == b"xmlns" || name.starts_with(b"xmlns:") {
        return None;
    }
    let id = name.rsplit(|&b| b == b':').next()?;
    // The original ID reader accepts references and leading zeros, but
    // rejects padded IDs. Exercise the latter in the frozen error matrix.
    if (matches!(tag, b"sldId" | b"sldMasterId" | b"sldLayoutId" | b"cNvPr") && name == b"id")
        || (tag == b"ph" && name == b"idx")
    {
        return Some(format!("00{}", reference(value)));
    }
    if matches!(tag, b"gridCol" | b"tr") && matches!(name, b"w" | b"h") {
        return Some(format!(" +00{value} "));
    }
    if matches!(tag, b"pt" | b"cxn" | b"ph") && name == b"type" {
        return Some(reference(value));
    }
    if matches!(
        tag,
        b"off" | b"ext" | b"chOff" | b"chExt" | b"sldSz" | b"notesSz"
    ) && matches!(name, b"x" | b"y" | b"cx" | b"cy")
    {
        let n = value.parse::<i64>().ok()?;
        return Some(format!(
            "{}00{}",
            if n < 0 { "-" } else { "" },
            reference(&n.unsigned_abs().to_string())
        ));
    }
    if (tag == b"tcPr" && name.starts_with(b"mar")) || (tag == b"ln" && name == b"w") {
        return Some(format!("+00{value}"));
    }
    if tag == b"bodyPr" && matches!(name, b"wrap" | b"anchor" | b"vert") {
        return Some(reference(value));
    }
    if value.starts_with("rId")
        || matches!(id, b"name" | b"descr" | b"lang" | b"typeface" | b"script")
    {
        return Some(reference(value));
    }
    let chart_percent = matches!(
        tag,
        b"lblOffset" | b"gapWidth" | b"overlap" | b"depthPercent" | b"hPercent" | b"thickness"
    ) && name == b"val";
    let percent = (tag == b"srcRect" && matches!(name, b"l" | b"t" | b"r" | b"b"))
        || matches!(
            name,
            b"baseline" | b"bright" | b"contrast" | b"fontScale" | b"lnSpcReduction"
        )
        || (name == b"val"
            && matches!(
                tag,
                b"spcPct" | b"alpha" | b"tint" | b"shade" | b"lumMod" | b"lumOff" | b"satMod"
            ));
    if chart_percent || (matches!(tag, b"idx" | b"order") && name == b"val") {
        let n = value.parse::<i64>().ok()?;
        return Some(format!(
            "{}00{}",
            if n < 0 { "-" } else { "" },
            reference(&n.unsigned_abs().to_string())
        ));
    }
    if percent {
        let n = value.parse::<i32>().ok()?;
        let pct = f64::from(n) / 1000.0;
        return Some(format!("{pct:.3}&#37;"));
    }
    if matches!(
        name,
        b"flipH"
            | b"flipV"
            | b"b"
            | b"i"
            | b"rtl"
            | b"bandRow"
            | b"bandCol"
            | b"firstRow"
            | b"firstCol"
            | b"lastRow"
            | b"lastCol"
            | b"hMerge"
            | b"vMerge"
    ) {
        return match value {
            "1" => Some("t&#114;ue".into()),
            "0" => Some("f&#97;lse".into()),
            "true" => Some("&#49;".into()),
            "false" => Some("&#48;".into()),
            _ => None,
        };
    }
    if matches!(
        (tag, name),
        (
            b"pt" | b"cxn" | b"ph" | b"buAutoNum" | b"headEnd" | b"tailEnd",
            b"type"
        ) | (b"schemeClr" | b"prstDash" | b"prstClr", b"val")
            | (
                _,
                b"algn" | b"anchor" | b"wrap" | b"vert" | b"cstate" | b"cmpd" | b"strike" | b"u"
            )
    ) {
        return Some(format!("&#9; {} &#13;", reference(value)));
    }
    if matches!(
        name,
        b"cx"
            | b"cy"
            | b"x"
            | b"y"
            | b"w"
            | b"h"
            | b"rot"
            | b"sz"
            | b"lvl"
            | b"numCol"
            | b"kern"
            | b"lIns"
            | b"tIns"
            | b"rIns"
            | b"bIns"
            | b"marL"
            | b"marR"
            | b"indent"
            | b"gridSpan"
            | b"rowSpan"
    ) || matches!(
        (tag, name),
        (b"cNvPr" | b"sldId" | b"sldMasterId" | b"sldLayoutId", b"id")
            | (b"ph", b"idx")
            | (b"spcPts" | b"idx" | b"order", b"val")
    ) {
        let n = value.parse::<i64>().ok()?;
        return Some(format!(
            " {}00{} ",
            if n < 0 { "-" } else { "+" },
            reference(&n.unsigned_abs().to_string())
        ));
    }
    None
}

// Patch values in place so namespace declarations, quote delimiters, extension
// payloads and character data are identical to the control.
fn rewrite(xml: &[u8]) -> Vec<u8> {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut result = Vec::new();
    let mut previous = 0;
    loop {
        match reader.read_event().unwrap() {
            Event::Start(e) | Event::Empty(e) => {
                for attr in e.checked_attributes() {
                    let a = attr.unwrap();
                    let raw = a.value.as_ref();
                    let Some(new) = variant(
                        e.local_name().as_ref(),
                        a.key.as_ref(),
                        std::str::from_utf8(raw).unwrap(),
                    ) else {
                        continue;
                    };
                    let at = raw.as_ptr() as usize - xml.as_ptr() as usize;
                    assert_eq!(&xml[at..at + raw.len()], raw);
                    result.extend_from_slice(&xml[previous..at]);
                    result.extend_from_slice(new.as_bytes());
                    previous = at + raw.len();
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    result.extend_from_slice(&xml[previous..]);
    result
}

fn deck(source: &[u8]) -> Vec<u8> {
    let mut input = zip::ZipArchive::new(Cursor::new(source)).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..input.len() {
        let mut part = input.by_index(i).unwrap();
        let name = part.name().unwrap().into_owned();
        if name.starts_with("ppt/") && (name.ends_with(".xml") || name.ends_with(".rels")) {
            let mut content = Vec::new();
            part.read_to_end(&mut content).unwrap();
            output
                .start_file(
                    name,
                    zip::write::SimpleFileOptions::default()
                        .compression_method(zip::CompressionMethod::Stored),
                )
                .unwrap();
            output.write_all(&rewrite(&content)).unwrap();
        } else {
            output.raw_copy_file(part).unwrap();
        }
    }
    output.finish().unwrap().into_inner()
}

fn format(file: &File, path: &str) -> Format {
    let node = file.get(path).unwrap_or_else(|e| panic!("{path}: {e}"));
    node.view()
        .format()
        .unwrap_or_else(|e| panic!("{path}: {e}"))
        .map(|p| (p.key().to_owned(), p.to_string()))
        .collect()
}

#[test]
fn generated_spellings_preserve_all_reported_writes() {
    let capabilities: serde_json::Value =
        serde_json::from_str(include_str!("../golden/capabilities/pptx.json")).unwrap();
    let mut failures = Vec::new();
    for (src, path, keys) in formatting_cases() {
        let plain = fixture(src);
        let variant = deck(&plain);
        let element = if path == "/" {
            "presentation"
        } else {
            path.rsplit('/').next().unwrap().split('[').next().unwrap()
        };
        let properties = &capabilities["elements"]
            .as_array()
            .unwrap()
            .iter()
            .find(|x| x["element"] == element)
            .unwrap()["properties"];
        for (control, changed) in owners(&plain).zip(owners(&variant)) {
            let expected = format(&control, path);
            let actual = format(&changed, path);
            assert_eq!(actual, expected, "{path} in {src}");
            for (key, wire) in &actual {
                if properties[key]["set"] != true {
                    continue;
                }
                for (file, input) in [(&control, &plain), (&changed, &variant)] {
                    let result = file
                        .set(path, props! {Key::wire(key)=>wire.as_str()})
                        .and_then(|out| out.to_bytes());
                    match result {
                        Ok(raw) if raw == *input => {},
                        Ok(_) => {
                            failures.push(format!("{path}.{key}={wire:?} republished the source"))
                        },
                        Err(e) => failures.push(format!("{path}.{key}={wire:?} failed with {e}")),
                    }
                }
            }
            for key in keys.split_ascii_whitespace() {
                let write = |file: &File| {
                    let bytes = file
                        .set(path, props! {Key::wire(key)=>requested(key)})
                        .unwrap_or_else(|e| panic!("{path}.{key}: {e}"))
                        .to_bytes()
                        .unwrap();
                    let reopened = open_bytes(bytes).unwrap();
                    check_readback(&reopened, path, key);
                    format(&reopened, path)
                };
                assert_eq!(write(&control), write(&changed), "{path}.{key}");
            }
        }
    }
    failures.sort();
    failures.dedup();
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn removals_have_the_same_survivors_with_escaped_identifiers() {
    let plain = shared_image("rId2", "rId2");
    let spelled = deck(&plain);
    for (control, variant) in owners(&plain).zip(owners(&spelled)) {
        for (removed, survivor) in [(PICTURE, PICTURE), (SHAPE, PICTURE)] {
            let delete = |file: &File| {
                let bytes = file.remove(removed).unwrap().to_bytes().unwrap();
                let image = image_bytes(&bytes, "rId2");
                let opened = open_bytes(bytes).unwrap();
                (format(&opened, survivor), image)
            };
            let (left, image) = delete(&control);
            let (right, other) = delete(&variant);
            assert_eq!(left, right);
            assert!(image == other);
        }
    }
}

fn literal_bindings(bytes: &[u8]) -> Vec<u8> {
    edit_part(bytes, SLIDE, |xml| xml.replace("ma&#x69;n", "main"))
}

fn refuses_invisible_owner(bytes: &[u8], path: &str, key: &str, new: &str) {
    for file in owners(bytes) {
        let err = file.set(path, props! {Key::wire(key)=>new}).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty, "{path} {key}");
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn local_and_inherited_bindings_select_the_same_property_and_grid_column() {
    let dml = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    for (prefix, decl) in [("q:", "xmlns:q"), ("", "xmlns")] {
        for inherited in [true, false] {
            let binding = format!(r#" {decl}="{dml}""#);
            let declare = if inherited { "" } else { binding.as_str() };
            let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
                let xml = if inherited {
                    replace(xml, "<p:sld ", &format!("<p:sld{binding} "))
                } else {
                    xml.to_owned()
                };
                let xml = replace(
                    &xml,
                    "<a:tcPr/>",
                    &format!(
                        r#"<{prefix}tcPr{declare} marL="25400"><{prefix}lnL w="25400"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></{prefix}lnL></{prefix}tcPr>"#
                    ),
                );
                let xml = replace(
                    &xml,
                    r#"<a:gridCol w="1574800"/>"#,
                    &format!(r#"<{prefix}gridCol{declare} w="1574800"/>"#),
                );
                let xml = replace(
                    &xml,
                    "<a:spAutoFit/>",
                    &format!(r#"<{prefix}normAutofit{declare} fontScale="80000"/>"#),
                );
                replace(
                    &xml,
                    "<a:noFill/></p:spPr>",
                    &format!(r#"<a:noFill/><{prefix}ln{declare} w="25400"/></p:spPr>"#),
                )
            });
            // The cell's one property block is the margin's owner, whatever
            // its binding: the margin changes in place and the block keeps
            // its declarations and children.
            for file in owners(&bytes) {
                assert_eq!(value(&file, CELL, "padding.left").as_deref(), Some("2pt"));
                let file = file
                    .set(CELL, props! {Key::wire("padding.left")=>"4pt"})
                    .unwrap();
                assert_eq!(value(&file, CELL, "padding.left").as_deref(), Some("4pt"));
                let output = file.to_bytes().unwrap();
                let pkg = litchi_opc::OpcPackage::from_bytes(&output, Default::default()).unwrap();
                let part = pkg
                    .get_part(&litchi_opc::PackURI::new(SLIDE).unwrap())
                    .unwrap();
                let xml = std::str::from_utf8(part.blob()).unwrap();
                assert!(
                    xml.contains(&format!(
                        r#"<{prefix}tcPr{declare} marL="50800"><{prefix}lnL w="25400">"#
                    )),
                    "{xml}"
                );
            }
            for (path, key, new) in [
                (CELL, "border.left", "3pt solid FF0000"),
                (SHAPE, "lineWidth", "4pt"),
                (SHAPE, "fontScale", "55%"),
                (TABLE, "colWidths", "1in,1in,1in"),
            ] {
                refuses_invisible_owner(&bytes, path, key, new);
            }
            for original in owners(&literal_bindings(&bytes)) {
                let mut file = original;
                for (path, key, old, new, expected) in [
                    (CELL, "padding.left", "2pt", "4pt", "4pt"),
                    (
                        CELL,
                        "border.left",
                        "2pt solid #00FF00",
                        "3pt solid FF0000",
                        "3pt solid #FF0000",
                    ),
                    (SHAPE, "lineWidth", "2pt", "4pt", "4pt"),
                    (SHAPE, "fontScale", "80%", "55%", "55%"),
                    (
                        TABLE,
                        "colWidths",
                        "124pt,124pt,124pt",
                        "1in,1in,1in",
                        "2.54cm,2.54cm,2.54cm",
                    ),
                ] {
                    assert_eq!(
                        value(&file, path, key).as_deref(),
                        Some(old),
                        "{key} {decl}"
                    );
                    let before = file.to_bytes().unwrap();
                    if let Some(shown) = value(&file, path, key) {
                        assert!(
                            file.set(path, props! {Key::wire(key)=>shown})
                                .unwrap()
                                .to_bytes()
                                .unwrap()
                                == before
                        );
                    }
                    file = file.set(path, props! {Key::wire(key)=>new}).unwrap();
                    assert_eq!(value(&file, path, key).as_deref(), Some(expected));
                }
                let output = file.to_bytes().unwrap();
                let pkg = litchi_opc::OpcPackage::from_bytes(&output, Default::default()).unwrap();
                let part = pkg
                    .get_part(&litchi_opc::PackURI::new(SLIDE).unwrap())
                    .unwrap();
                let xml = std::str::from_utf8(part.blob()).unwrap();
                let cell = xml
                    .split_once("<a:tc>")
                    .unwrap()
                    .1
                    .split_once("</a:tc>")
                    .unwrap()
                    .0;
                assert_eq!(
                    cell.matches("tcPr").count(),
                    2,
                    "one start and one end: {cell}"
                );
                assert!(xml.contains(r#"cx="2743200""#));
            }
        }
    }
}

#[test]
fn a_grid_with_a_missing_column_cannot_shrink_the_frame() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        replace(s, r#"<a:gridCol w="1574800"/>"#, "")
    });
    for file in owners(&bytes) {
        for (path, key, new) in [
            (TABLE, "colWidths", "1in,2in"),
            ("/slide[1]/table[1]/col[1]", "width", "1in"),
        ] {
            assert!(file.set(path, props! {Key::wire(key)=>new}).is_err());
            assert!(file.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn local_rebindings_and_undeclarations_do_not_select_foreign_namesakes() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        let s = replace(
            s,
            "<p:sld ",
            r#"<p:sld xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n" "#,
        );
        let s = replace(
            &s,
            "<a:noFill/></p:spPr>",
            r#"<a:noFill/><q:ln xmlns:q="urn:other" w="123"/><q:ln w="25400"/></p:spPr>"#,
        );
        let s = replace(
            &s,
            "<a:spAutoFit/>",
            r#"<normAutofit xmlns="" fontScale="45000"/><q:normAutofit fontScale="77000"/>"#,
        );
        replace(
            &s,
            "<a:tcPr/>",
            r#"<q:tcPr xmlns:q="urn:other" marL="123"/><q:tcPr marL="25400"/>"#,
        )
    });
    for source in [&bytes, &literal_bindings(&bytes)] {
        refuses_invisible_owner(source, SHAPE, "lineWidth", "4pt");
        refuses_invisible_owner(source, SHAPE, "fontScale", "80%");
        refuses_invisible_owner(source, CELL, "padding.left", "4pt");
    }
}

#[test]
fn crop_and_run_properties_require_visible_owners() {
    for (prefix, decl) in [("q:", "xmlns:q"), ("", "xmlns")] {
        for inherited in [false, true] {
            let binding =
                format!(r#" {decl}="http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n""#);
            let local = if inherited { "" } else { binding.as_str() };
            let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
                let xml = if inherited {
                    replace(xml, "<p:sld ", &format!("<p:sld{binding} "))
                } else {
                    xml.to_owned()
                };
                let xml = replace(
                    &xml,
                    r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
                    &format!(r#"<{prefix}rPr{local} lang="en-US" b="1"/>"#),
                );
                replace(
                    &xml,
                    "<a:stretch>",
                    &format!(r#"<{prefix}srcRect{local} l="-20000"/><a:stretch>"#),
                )
            });
            refuses_invisible_owner(&bytes, PICTURE, "cropLeft", "11");
            for file in owners(&bytes) {
                let changed = file
                    .set(SHAPE, props! {Key::wire("font.ea")=>"Face"})
                    .unwrap();
                let xml = slide_xml(&changed);
                let run = xml
                    .split_once("<a:r>")
                    .unwrap()
                    .1
                    .split_once("</a:r>")
                    .unwrap()
                    .0;
                // The property block is DrawingML through its decoded binding,
                // so the typeface joins it in the same namespace.
                let owner = format!(
                    r#"<{prefix}rPr{local} lang="en-US" b="1"><{prefix}ea typeface="Face"/></{prefix}rPr>"#
                );
                assert_eq!(run, format!("{owner}<a:t>Learning PPTX</a:t>"));
            }
            for file in owners(&literal_bindings(&bytes)) {
                let formatted = file
                    .set(SHAPE, props! {Key::wire("bold")=>"false"})
                    .unwrap();
                let cropped = formatted
                    .set(PICTURE, props! {Key::wire("cropLeft")=>"11"})
                    .unwrap();
                let xml = slide_xml(&cropped);
                let run = xml
                    .split_once("<a:r>")
                    .unwrap()
                    .1
                    .split_once("</a:r>")
                    .unwrap()
                    .0;
                let local = local.replace("&#x69;", "i");
                assert_eq!(run.matches("rPr").count(), 1, "{run}");
                assert!(run.contains(&format!(r#"<{prefix}rPr{local} lang="en-US" b="0"/>"#)));
                assert_eq!(xml.matches("srcRect").count(), 1);
                assert!(xml.contains(&format!(r#"<{prefix}srcRect{local} l="11000"/>"#)));
            }
        }
    }
}
