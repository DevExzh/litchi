//! Source-preserving edits to existing PresentationML properties.
#![cfg(feature = "pptx")]

use std::path::Path;

use litchi_ops::{Code, File, Key, NewNode, open_bytes, props};

const TABLE: &str = "/slide[1]/table[1]";
const SHAPE: &str = "/slide[1]/shape[1]";
const CELL: &str = "/slide[1]/table[1]/tr[1]/tc[1]";
const SLIDE: &str = "/ppt/slides/slide1.xml";
const SHAPES: &str = "ooxml/pptx/shapes.pptx";

fn fixture(relative: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(relative),
    )
    .unwrap()
}

fn edit_part(bytes: &[u8], name: &str, edit: impl FnOnce(&str) -> String) -> Vec<u8> {
    let mut package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let part = package
        .get_part_mut(&litchi_opc::PackURI::new(name).unwrap())
        .unwrap();
    let xml = edit(std::str::from_utf8(part.blob()).unwrap());
    part.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    bytes
}

fn replace(xml: &str, old: &str, new: &str) -> String {
    assert!(xml.contains(old), "fixture has no {old}");
    xml.replacen(old, new, 1)
}

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file
        .get(path)
        .unwrap_or_else(|e| panic!("{path}.{key}: {e}"));
    node.view()
        .format()
        .unwrap_or_else(|e| panic!("{path}.{key}: {e}"))
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

fn format_error(file: &File, path: &str, expected: Code) {
    let read = file.get(path).and_then(|n| n.view().format().map(|_| ()));
    assert_eq!(read.err().map(|e| e.code()), Some(expected), "{path}");
}

fn slide_xml(file: &File) -> String {
    let bytes = file.to_bytes().unwrap();
    let pkg = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let part = pkg
        .get_part(&litchi_opc::PackURI::new(SLIDE).unwrap())
        .unwrap();
    std::str::from_utf8(part.blob()).unwrap().to_owned()
}

fn assert_reapply(bytes: &[u8], path: &str, key: &str) {
    let file = open_bytes(bytes.to_vec()).unwrap();
    let before = value(&file, path, key).unwrap_or_else(|| panic!("missing {path}.{key}"));
    let after = file
        .set(path, props! { Key::wire(key) => before.as_str() })
        .unwrap();
    assert!(
        after.to_bytes().unwrap() == bytes,
        "{path}.{key}={before} republished the package"
    );
    assert_eq!(value(&after, path, key), Some(before));
}

#[test]
fn an_empty_row_cannot_receive_the_fourth_column() {
    for row in [r#"<a:tr h="609600"/>"#, r#"<a:tr h="609600"></a:tr>"#] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
            let from = xml.find("<a:tr ").unwrap();
            let to = from + xml[from..].find("</a:tr>").unwrap() + "</a:tr>".len();
            let mut xml = xml.to_owned();
            xml.replace_range(from..to, row);
            xml
        });
        let file = open_bytes(bytes.clone()).unwrap();
        let added = file.add(
            TABLE,
            NewNode::wire("col")
                .prop(Key::wire("width"), "2in")
                .prop(Key::wire("text"), "Last"),
        );
        assert_eq!(
            added.expect_err("unrepresentable column").code(),
            Code::UnsupportedType
        );
        assert!(file.to_bytes().unwrap() == bytes);
    }
}
#[test]
fn padded_percentages_are_readable() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
        replace(
            xml,
            "<a:spAutoFit/>",
            r#"<a:normAutofit fontScale=" &#x38;0000 "/>"#,
        )
    });
    assert_eq!(
        value(&open_bytes(bytes).unwrap(), SHAPE, "fontScale").as_deref(),
        Some("80%")
    );
}
#[test]
fn a_frame_extent_without_an_offset_can_be_resized() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
        replace(xml, r#"<a:off x="3810000" y="4724400"/>"#, "")
    });
    let file = open_bytes(bytes).unwrap();
    for (key, requested, expected) in [
        ("colWidths", "1in,1in,1in", "2.54cm,2.54cm,2.54cm"),
        ("rowHeight", "21pt", "21pt"),
    ] {
        let after = file
            .set(TABLE, props! { Key::wire(key) => requested })
            .unwrap()
            .to_bytes()
            .unwrap();
        assert_eq!(
            value(&open_bytes(after.clone()).unwrap(), TABLE, key).as_deref(),
            Some(expected)
        );
        assert_reapply(&after, TABLE, key);
    }
}
#[test]
fn modified_cell_colors_report_the_base_and_retain_their_modifiers() {
    for color in [
        r#"<a:srgbClr val="FF0000"><a:shade val="0%"/></a:srgbClr>"#,
        r#"<a:schemeClr val="accent1"><a:alpha val="0"/></a:schemeClr>"#,
    ] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
            replace(
                xml,
                "<a:tcPr/>",
                &format!("<a:tcPr><a:solidFill>{color}</a:solidFill></a:tcPr>"),
            )
        });
        let expected = if color.contains("srgbClr") {
            "#FF0000"
        } else {
            "accent1"
        };
        for file in owners(&bytes) {
            assert_eq!(value(&file, CELL, "fill").as_deref(), Some(expected));
        }
        assert_exact_set_and_batch(&bytes, CELL, "fill");
    }
}
#[test]
fn reapplying_system_theme_colors_keeps_their_bindings() {
    let bytes = fixture(SHAPES);
    for key in ["theme.color.dk1", "theme.color.lt1"] {
        assert_reapply(&bytes, "/", key);
    }
}
#[test]
fn equivalent_line_width_leaves_the_package_intact() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
        replace(
            xml,
            "<a:noFill/></p:spPr>",
            r#"<a:noFill/><a:ln w="0038100"/></p:spPr>"#,
        )
    });
    assert_reapply(&bytes, SHAPE, "lineWidth");
}

/// Re-encode existing attributes using other XML Schema lexical forms.
/// This fixture encoder is independent of the formatting decoder being tested.
fn alternate_value(tag: &[u8], key: &[u8], raw: &[u8]) -> Option<String> {
    let raw = std::str::from_utf8(raw).unwrap();
    if raw.is_empty() || raw.contains('&') {
        return None;
    }
    let reference = |s: &str| {
        let first = s.chars().next().unwrap();
        format!("&#{};{}", u32::from(first), &s[first.len_utf8()..])
    };
    if tag != b"srcRect"
        && matches!(
            key,
            b"flipH" | b"flipV" | b"rtl" | b"b" | b"i" | b"bandRow" | b"firstRow"
        )
    {
        return match raw {
            "0" | "false" => Some("f&#97;lse".into()),
            "1" | "true" => Some("tr&#117;e".into()),
            _ => None,
        };
    }
    if (tag == b"srgbClr" && key == b"val") || key == b"lastClr" {
        return Some(reference(&raw.to_ascii_lowercase()));
    }
    if matches!(
        key,
        b"w" | b"h"
            | b"cx"
            | b"cy"
            | b"x"
            | b"y"
            | b"rot"
            | b"spc"
            | b"kern"
            | b"baseline"
            | b"lIns"
            | b"rIns"
            | b"tIns"
            | b"bIns"
            | b"marL"
            | b"marR"
            | b"marT"
            | b"marB"
            | b"indent"
            | b"lvl"
            | b"fontScale"
            | b"lnSpcReduction"
            | b"numCol"
            | b"lim"
            | b"amt"
            | b"bright"
            | b"contrast"
            | b"sz"
    ) || (tag == b"srcRect" && matches!(key, b"l" | b"t" | b"r" | b"b"))
        || (matches!(tag, b"spcPts" | b"spcPct") && key == b"val")
    {
        let digits = raw.strip_prefix('-').unwrap_or(raw);
        if !digits.is_empty() && digits.bytes().all(|b| b.is_ascii_digit()) {
            let sign = if raw.starts_with('-') { "-" } else { "" };
            // Raw integer-only public row/column reads do not decode
            // references. Crops keep the original whitespace policy.
            if matches!(tag, b"gridCol" | b"tr" | b"tcPr") {
                return Some(format!(" {sign}00{digits} "));
            }
            if matches!(
                tag,
                b"ln" | b"srcRect" | b"off" | b"ext" | b"chOff" | b"chExt"
            ) {
                return Some(format!("{sign}00{}", reference(digits)));
            }
            return Some(format!("&#x9;{sign}00{} ", reference(digits)));
        }
    }
    if matches!(
        key,
        b"name"
            | b"descr"
            | b"lang"
            | b"typeface"
            | b"type"
            | b"val"
            | b"cap"
            | b"anchor"
            | b"wrap"
            | b"vert"
            | b"algn"
            | b"cmpd"
            | b"cstate"
            | b"char"
    ) {
        return Some(reference(raw));
    }
    None
}

fn alternate_lexicals(xml: &str, cell: bool) -> String {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut writer = quick_xml::Writer::new(Vec::new());
    loop {
        let event = reader.read_event().unwrap();
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Eof => break,
            Event::Start(mut tag) | Event::Empty(mut tag) => {
                let local = tag.local_name();
                let attrs: Vec<_> = tag
                    .checked_attributes()
                    .map(|attr| {
                        let attr = attr.unwrap();
                        // Cell anchor and RGB reads use raw lexical values.
                        // Exercise their referenced spellings separately in
                        // the frozen compatibility cases.
                        let v = match (cell, local.as_ref(), attr.key.as_ref()) {
                            (true, b"tcPr", b"anchor") => attr.value.into_owned(),
                            (true, b"srgbClr", b"val") => attr.value.to_ascii_lowercase(),
                            _ => alternate_value(local.as_ref(), attr.key.as_ref(), &attr.value)
                                .map_or_else(|| attr.value.into_owned(), String::into_bytes),
                        };
                        (attr.key.as_ref().to_vec(), v)
                    })
                    .collect();
                tag.clear_attributes();
                for (name, value) in &attrs {
                    tag.push_attribute((name.as_slice(), value.as_slice()));
                }
                writer
                    .write_event(if empty {
                        Event::Empty(tag)
                    } else {
                        Event::Start(tag)
                    })
                    .unwrap();
            },
            other => writer.write_event(other).unwrap(),
        }
    }
    String::from_utf8(writer.into_inner()).unwrap()
}

fn requested(key: &str) -> &'static str {
    match key {
        "align" => "center",
        "alt" => "Reviewed",
        "autoFit" => "normal",
        "baseline" => "25%",
        "brightness" => "12",
        "cap" => "all",
        "cmpd" => "dbl",
        "colWidths" => "1in;2in;1in",
        "color" => "AA3388",
        "columns" => "2",
        "compressionState" => "screen",
        "contrast" => "-14",
        "crop" => "11,0,0,0",
        "cropBottom" => "11",
        "cropLeft" => "11",
        "cropRight" => "11",
        "cropTop" => "11",
        "direction" => "rtl",
        "fill" => "AA33BB",
        "flipH" => "true",
        "flipV" => "true",
        "font.cs" => "Test Sans",
        "font.ea" | "font.latin" => "Test\tSans",
        "fontScale" => "80%",
        "headEnd" => "oval",
        "height" => "2in",
        "highlight" => "FFCC00",
        "indent" => "2pt",
        "kern" => "1500",
        "lang" => "en-GB",
        "level" => "2",
        "line" => "AA3388",
        "lineAlign" => "in",
        "lineCap" => "round",
        "lineDash" => "dash",
        "lineJoin" => "miter",
        "lineSpacing" => "1.25x",
        "lineWidth" => "3pt",
        "list" => "numbered",
        "lnSpcReduction" => "10%",
        "margin" => "2pt",
        "marginLeft" => "3pt",
        "marginRight" => "4pt",
        "miterLimit" => "200000",
        "name" => "Reviewed",
        "opacity" => "0.5",
        "padding" => "3pt",
        "padding.bottom" => "3pt",
        "padding.left" => "3pt",
        "padding.right" => "3pt",
        "padding.top" => "3pt",
        "rotation" => "15",
        "rowHeight" => "1in",
        "spaceAfter" => "5pt",
        "spaceBefore" => "4pt",
        "spacing" => "2.5",
        "style" => "medium2-accent2",
        "tailEnd" => "diamond",
        "textDirection" => "vertical90",
        "valign" => "bottom",
        "width" => "2in",
        "wrap" => "false",
        "x" => "1in",
        "y" => "1in",
        "firstRow" | "lastRow" | "firstCol" | "lastCol" | "bandedRows" | "bandedCols" => "true",
        "dk1" | "lt1" | "dk2" | "lt2" | "accent1" | "accent2" | "accent3" | "accent4"
        | "accent5" | "accent6" | "hyperlink" | "followedhyperlink" => "2288AA",
        "headingFont" | "bodyFont" | "headingFont.ea" | "bodyFont.ea" | "headingFont.cs"
        | "bodyFont.cs" => "Test Sans",
        k if k.starts_with("theme.color.") => "2288AA",
        k if k.starts_with("theme.font.") => "Test Sans",
        k if k.starts_with("border.") => "3pt solid 00FF00",
        _ => panic!("missing fixture value for {key}"),
    }
}

// The expected wire spelling comes from the requested literal and its units,
// independently of the writer and the getter under test.
fn expected_wire(key: &str) -> &'static str {
    match key {
        "x" | "y" | "rowHeight" => "2.54cm",
        "width" | "height" => "5.08cm",
        "colWidths" => "2.54cm,5.08cm,2.54cm",
        "color" | "line" => "#AA3388",
        "fill" => "#AA33BB",
        "highlight" => "#FFCC00",
        "dk1" | "lt1" | "dk2" | "lt2" | "accent1" | "accent2" | "accent3" | "accent4"
        | "accent5" | "accent6" | "hyperlink" | "followedhyperlink" => "#2288AA",
        k if k.starts_with("theme.color.") => "#2288AA",
        k if k.starts_with("border.") => "3pt solid #00FF00",
        _ => requested(key),
    }
}

fn check_readback(file: &File, path: &str, key: &str) {
    if key == "style" {
        assert_eq!(value(file, path, key), None);
        assert!(slide_xml(file).contains("{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}"));
        return;
    }
    let expected = expected_wire(key);
    let check = |name: &str, wire: &str| {
        assert_eq!(
            value(file, path, name).as_deref(),
            Some(wire),
            "{path}.{key} via {name}"
        );
    };
    if key != "padding" {
        check(key, expected);
    }
    match key {
        "padding" => {
            for k in [
                "padding.left",
                "padding.right",
                "padding.top",
                "padding.bottom",
            ] {
                check(k, expected);
            }
        },
        "border.all" => {
            for k in ["border.left", "border.right", "border.top", "border.bottom"] {
                check(k, expected);
            }
        },
        "crop" => {
            for (k, v) in [
                ("cropLeft", "11"),
                ("cropTop", "0"),
                ("cropRight", "0"),
                ("cropBottom", "0"),
            ] {
                check(k, v);
            }
        },
        "colWidths" => {
            for (i, width) in ["2.54cm", "5.08cm", "2.54cm"].iter().enumerate() {
                let column = format!("{path}/col[{}]", i + 1);
                assert_eq!(value(file, &column, "width").as_deref(), Some(*width));
            }
        },
        "rowHeight" => {
            for i in 1..=2 {
                assert_eq!(
                    value(file, &format!("{path}/tr[{i}]"), "height").as_deref(),
                    Some(expected)
                );
            }
        },
        _ => {},
    }
}

#[path = "pptx_property_roundtrip/spelling.rs"]
mod spelling;

fn formatting_cases() -> impl Iterator<Item = (&'static str, &'static str, &'static str)> {
    // Each row is a fixture, its addressed node and the local properties it can set.
    let cases = [
        (
            "microsoft-office/powerpoint/powerpoint-media-objects.pptx",
            "/slide[3]/audio[1]",
            "name alt x y width height",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-visual-objects.pptx",
            "/slide[4]/chart[1]",
            "name alt",
        ),
        (
            "ooxml/pptx/connectorConnection.pptx",
            "/slide[1]/connector[1]",
            "name alt x y width height rotation flipH flipV color lineWidth lineDash lineJoin miterLimit headEnd tailEnd",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-visual-objects.pptx",
            "/slide[5]/group[1]",
            "name alt x y width height rotation flipH flipV",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-media-objects.pptx",
            "/slide[2]/media[1]",
            "name alt x y width height",
        ),
        (
            "poi/test-data/slideshow/45545_Comment.pptx",
            "/slide[1]/ole[1]",
            "name alt x y width height",
        ),
        (
            "ooxml/pptx/shapes.pptx",
            "/slide[1]/shape[1]/paragraph[1]",
            "align",
        ),
        (
            "ooxml/pptx/shapes.pptx",
            "/slide[1]/picture[1]",
            "rotation flipH flipV crop cropLeft cropTop cropRight cropBottom opacity brightness contrast compressionState",
        ),
        (
            "poi/test-data/slideshow/45545_Comment.pptx",
            "/slide[1]/placeholder[1]",
            "name alt font.ea font.cs cap highlight spacing flipH flipV rotation lineSpacing spaceBefore spaceAfter indent marginLeft marginRight direction list line lineWidth lang kern valign textDirection wrap columns margin autoFit fontScale lnSpcReduction lineDash lineCap lineJoin miterLimit cmpd lineAlign headEnd tailEnd",
        ),
        (
            "ooxml/pptx/shapes.pptx",
            "/",
            "theme.color.dk1 theme.color.lt1 theme.color.dk2 theme.color.lt2 theme.color.accent1 theme.color.accent2 theme.color.accent3 theme.color.accent4 theme.color.accent5 theme.color.accent6 theme.color.hlink theme.color.folHlink theme.font.major.latin theme.font.minor.latin theme.font.major.eastAsia theme.font.minor.eastAsia",
        ),
        (
            "ooxml/pptx/shapes.pptx",
            "/slide[1]/shape[1]/paragraph[1]/run[1]",
            "font.ea font.cs spacing baseline highlight cap kern lang",
        ),
        (
            "ooxml/pptx/shapes.pptx",
            "/slide[1]/shape[1]",
            "name alt font.ea font.cs cap highlight spacing flipH flipV rotation lineSpacing spaceBefore spaceAfter indent marginLeft marginRight direction list line lineWidth lang kern valign textDirection wrap columns margin autoFit fontScale lnSpcReduction lineDash lineCap lineJoin miterLimit cmpd lineAlign headEnd tailEnd",
        ),
        (
            "ooxml/pptx/SmartArt.pptx",
            "/slide[1]/smartart[1]",
            "name x y",
        ),
        (
            "ooxml/pptx/shapes.pptx",
            "/slide[1]/table[1]",
            "style x y alt colWidths rowHeight border.horizontal border.vertical name firstRow lastRow firstCol lastCol bandedRows bandedCols",
        ),
        (
            "ooxml/pptx/shapes.pptx",
            "/slide[1]/table[1]/tr[2]/tc[1]",
            "direction lineSpacing spaceBefore spaceAfter border.all border.left border.right border.top border.bottom textDirection baseline fill padding.left padding.right padding.top padding.bottom padding valign",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-media-objects.pptx",
            "/slide[2]/video[1]",
            "name alt x y width height",
        ),
        (
            SHAPES,
            "/theme",
            "name dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hyperlink followedhyperlink headingFont bodyFont headingFont.ea bodyFont.ea headingFont.cs bodyFont.cs",
        ),
        (SHAPES, "/slide[1]/table[1]/tr[1]", "height"),
        (SHAPES, "/slide[1]/table[1]/col[1]", "width"),
    ];
    cases.into_iter()
}

#[test]
fn writable_formatting_keys_preserve_equivalent_source_spellings() {
    let mut failures = Vec::new();
    for mode in [litchi_ops::SourceMode::Auto, litchi_ops::SourceMode::Eager] {
        let options = litchi_ops::OpenOptions::new().source_mode(mode);
        for (src, path, keys) in formatting_cases() {
            let original = litchi_ops::open_bytes_with(fixture(src), &options).unwrap();
            let part = path
                .strip_prefix("/slide[")
                .and_then(|s| s.split_once(']'))
                .map_or_else(
                    || "/ppt/theme/theme1.xml".to_owned(),
                    |(slide, _)| format!("/ppt/slides/slide{slide}.xml"),
                );
            for key in keys.split_ascii_whitespace() {
                // Exercise sparse producer properties before also testing the freshly authored value.
                if let Some(current) = value(&original, path, key) {
                    match original.set(path, props! { Key::wire(key) => current.as_str() }) {
                        Ok(after) if after.to_bytes().unwrap() == original.to_bytes().unwrap() => {
                        },
                        Ok(_) => failures.push(format!("original {path}.{key}={current} changed")),
                        Err(error) => {
                            failures.push(format!("original {path}.{key}={current}: {error}"))
                        },
                    }
                }
                let authored = original
                    .set(path, props! { Key::wire(key) => requested(key) })
                    .unwrap();
                check_readback(&authored, path, key);
                let bytes = edit_part(&authored.to_bytes().unwrap(), &part, |xml| {
                    let variant = alternate_lexicals(xml, path.ends_with("/tc[1]"));
                    if part == "/ppt/theme/theme1.xml" {
                        variant.replacen(r#"<a:srgbClr val=""#, r#"<a:srgbClr val=" "#, 1)
                    } else {
                        variant
                    }
                });
                let file = litchi_ops::open_bytes_with(bytes.clone(), &options).unwrap();
                if part == "/ppt/theme/theme1.xml" {
                    // Public theme validation rejects padded RGB tokens.
                    // The edit model must still identify a matching value.
                    assert_eq!(file.get("/theme").err().unwrap().code(), Code::InvalidValue);
                } else {
                    check_readback(&file, path, key);
                }
                let expected = expected_wire(key);
                let after = file.set(path, props! {Key::wire(key) => expected}).unwrap();
                if part == "/ppt/theme/theme1.xml" {
                    assert_eq!(
                        after.get("/theme").err().unwrap().code(),
                        Code::InvalidValue
                    );
                } else {
                    check_readback(&after, path, key);
                }
                if after.to_bytes().unwrap() != bytes {
                    failures.push(format!("{path}.{key}={expected} replaced the source"));
                }
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn sparse_and_aliased_properties_round_trip() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        let s = replace(
            s,
            "<p:sld ",
            r#"<p:sld xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
        );
        let s = replace(&s, r#"wrap="square""#, r#"lIns="40001" wrap="square""#);
        let s = replace(
            &s,
            r#"</a:blip><a:stretch>"#,
            r#"</a:blip><a:srcRect l=" 0011000 "/><a:stretch>"#,
        );
        let s = replace(
            &s,
            "<a:p><a:r>",
            r#"<a:p><a:pPr><q:spcBef><q:spcPts val="&#52;00"/></q:spcBef></a:pPr><a:r>"#,
        );
        replace(
            &s,
            r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
            r#"<a:rPr lang="en-US" dirty="0" smtClean="0"><q:highlight><q:srgbClr val="cc00ff"/></q:highlight></a:rPr>"#,
        )
    });
    for (path, key) in [
        (SHAPE, "margin"),
        (SHAPE, "spaceBefore"),
        ("/slide[1]/shape[1]/paragraph[1]/run[1]", "highlight"),
    ] {
        assert_reapply(&bytes, path, key);
    }
    // The aggregate is absent for padded crop values. The native edit
    // comparison can still recognize and retain the stored percentage.
    for file in owners(&bytes) {
        assert_eq!(value(&file, PICTURE, "crop"), None);
        let same = file
            .set(PICTURE, props! {Key::wire("crop")=>"11,0,0,0"})
            .unwrap();
        assert!(same.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn a_reported_transformed_highlight_keeps_its_paint() {
    let run = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        replace(
            s,
            r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
            r#"<a:rPr lang="en-US"><a:highlight><a:srgbClr val="cc00ff"><a:shade val="0%"/></a:srgbClr></a:highlight></a:rPr>"#,
        )
    });
    assert_reapply(&bytes, run, "highlight");
    let file = open_bytes(bytes).unwrap();
    let color = value(&file, run, "highlight").unwrap();
    let altered = file
        .set(
            run,
            props! {Key::wire("highlight") => color.as_str(), Key::wire("lang") => "en-GB"},
        )
        .unwrap();
    assert_eq!(value(&altered, run, "highlight"), Some(color));
    assert_eq!(value(&altered, run, "lang").as_deref(), Some("en-GB"));
    let flat = altered
        .set(run, props! {Key::wire("highlight") => "CC00FF"})
        .unwrap();
    assert_eq!(value(&flat, run, "highlight").as_deref(), Some("#CC00FF"));
}

#[test]
fn alternate_color_models_survive_readback_for_shapes_and_cell_runs() {
    let run = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    let cell_run = "/slide[1]/table[1]/tr[1]/tc[1]/paragraph[1]/run[1]";
    for color in [
        r#"<a:prstClr val="red"/>"#,
        r#"<a:schemeClr val="accent1"><a:tint val="30000"/></a:schemeClr>"#,
        r#"<a:srgbClr val="123456"><a:alpha val="100%"/></a:srgbClr>"#,
    ] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
            replace(
                xml,
                "<a:noFill/></p:spPr>",
                &format!("<a:noFill/><a:ln><a:solidFill>{color}</a:solidFill></a:ln></p:spPr>"),
            )
            .replace(
                r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
                &format!("<a:rPr lang=\"en-US\"><a:highlight>{color}</a:highlight></a:rPr>"),
            )
            .replace(
                r#"<a:rPr lang="en-US" dirty="0"/>"#,
                &format!("<a:rPr lang=\"en-US\"><a:highlight>{color}</a:highlight></a:rPr>"),
            )
        });
        for (path, key) in [(SHAPE, "line"), (run, "highlight"), (cell_run, "highlight")] {
            assert_reapply(&bytes, path, key);
        }
    }
}

#[test]
fn a_mixed_paragraph_property_is_absent_from_the_broadcast_target() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        let first = s.find("<a:tc>").unwrap();
        let after = s[first..].find("</a:p>").unwrap() + first;
        let mut xml = s.to_owned();
        xml.insert_str(
            after + 6,
            r#"<a:p><a:pPr rtl="0"/><a:r><a:t>Second</a:t></a:r></a:p>"#,
        );
        let para = xml[first..].find("<a:p>").unwrap() + first;
        xml.insert_str(para + 5, r#"<a:pPr rtl="true"/>"#);
        xml
    });
    let file = open_bytes(bytes).unwrap();
    assert_eq!(value(&file, CELL, "direction"), None);
    let after = file
        .set(CELL, props! {Key::wire("direction") => "rtl"})
        .unwrap();
    assert_eq!(value(&after, CELL, "direction").as_deref(), Some("rtl"));
}

#[test]
fn broadcast_values_cover_fields_breaks_and_empty_marks() {
    let first = r#"<a:r><a:rPr lang="da-DK" b="1"><a:highlight><a:srgbClr val="FFFF00"/></a:highlight></a:rPr><a:t>Visible</a:t></a:r>"#;
    let other =
        r#"<a:rPr lang="en-US" b="0"><a:highlight><a:srgbClr val="00FFFF"/></a:highlight></a:rPr>"#;
    let original =
        r#"<a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t></a:r>"#;
    for sibling in [
        format!(
            r#"<a:fld id="{{A8D683EA-9965-4711-B251-DBF2B0291397}}" type="slidenum">{other}<a:t>1</a:t></a:fld>"#
        ),
        format!("<a:br>{other}</a:br>"),
        r#"</a:p><a:p><a:endParaRPr lang="en-US"/></a:p><a:p>"#.to_owned(),
        "</a:p><a:p/><a:p>".to_owned(),
    ] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
            replace(s, original, &format!("{first}{sibling}"))
        });
        for mode in [litchi_ops::SourceMode::Auto, litchi_ops::SourceMode::Eager] {
            let file = litchi_ops::open_bytes_with(
                bytes.clone(),
                &litchi_ops::OpenOptions::new().source_mode(mode),
            )
            .unwrap();
            assert_eq!(value(&file, SHAPE, "lang"), None, "lang with {sibling}");
            // Established shape fields display the first text run. A
            // matching assignment must not overwrite the other targets.
            for key in ["bold", "highlight"] {
                assert_exact_set_and_batch(&bytes, SHAPE, key);
            }
            if !sibling.starts_with("</a:p>") {
                assert_eq!(
                    value(&file, "/slide[1]/shape[1]/paragraph[1]", "lang"),
                    None
                );
            }
            let changed = file
                .set(SHAPE, props! {Key::wire("lang") => "en-GB"})
                .unwrap();
            assert_eq!(value(&changed, SHAPE, "lang").as_deref(), Some("en-GB"));
            assert_reapply(&changed.to_bytes().unwrap(), SHAPE, "lang");
        }
    }
    let sample = open_bytes(fixture("ooxml/pptx/sample.pptx")).unwrap();
    assert_eq!(value(&sample, "/slide[2]/shape[2]", "lang"), None);
}

#[test]
fn signed_zero_preserves_unsigned_read_errors_and_reapplies_on_borders() {
    for zero in ["-0", "+000", " &#45;0 "] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
            let xml = replace(
                xml,
                "<a:p><a:r>",
                &format!(
                    r#"<a:p><a:pPr lvl="{zero}"><a:spcBef><a:spcPts val="{zero}"/></a:spcBef></a:pPr><a:r>"#
                ),
            );
            replace(
                &xml,
                "<a:tcPr/>",
                &format!(
                    r#"<a:tcPr><a:lnL w="{zero}"><a:solidFill><a:srgbClr val="aa4411"/></a:solidFill></a:lnL></a:tcPr>"#
                ),
            )
        });
        let file = open_bytes(bytes.clone()).unwrap();
        for (path, key, expected) in [
            ("/slide[1]/shape[1]/paragraph[1]", "level", "0"),
            (SHAPE, "spaceBefore", "0pt"),
            (CELL, "border.left", "0pt solid #AA4411"),
        ] {
            if zero != "+000" && path != CELL {
                format_error(&file, path, Code::InvalidValue);
                continue;
            }
            assert_eq!(
                value(&file, path, key).as_deref(),
                Some(expected),
                "{key} on {zero}"
            );
            if key != "level" {
                assert_reapply(&bytes, path, key);
            }
        }
    }
}

#[test]
fn document_percentage_precision_is_independent_of_requested_values() {
    let run = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    for (line, pct) in [
        ("125.0000%", "80.000000%"),
        ("125000", "+00080000"),
        ("&#49;25.0&#37;", "80%"),
    ] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
            let xml = replace(
                xml,
                "<a:p><a:r>",
                &format!(r#"<a:p><a:pPr><a:lnSpc><a:spcPct val="{line}"/></a:lnSpc></a:pPr><a:r>"#),
            );
            replace(
                &xml,
                r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
                &format!(
                    r#"<a:rPr baseline="{pct}"><a:highlight><a:schemeClr val="accent1"><a:lumMod val="{pct}"/></a:schemeClr></a:highlight></a:rPr>"#
                ),
            )
        });
        let file = open_bytes(bytes.clone()).unwrap();
        if line == "125.0000%" {
            format_error(&file, SHAPE, Code::InvalidValue);
            format_error(&file, run, Code::InvalidValue);
            // The write grammar accepts redundant fractional zeros.
            // That does not make this input readable by the native codec.
            assert_eq!(litchi_drawingml::lexical::percentage(line).unwrap(), 125000);
            assert_eq!(litchi_drawingml::lexical::percentage(pct).unwrap(), 80000);
            let fresh = open_bytes(fixture(SHAPES))
                .unwrap()
                .set(run, props! {Key::wire("baseline")=>pct})
                .unwrap();
            assert_eq!(value(&fresh, run, "baseline").as_deref(), Some("80%"));
            continue;
        }
        for (path, key, expected) in [
            (SHAPE, "lineSpacing", "1.25x"),
            (run, "baseline", "80%"),
            (run, "highlight", "accent1+lumMod80"),
        ] {
            assert_eq!(value(&file, path, key).as_deref(), Some(expected));
            assert_reapply(&bytes, path, key);
        }
    }
}

#[test]
fn retained_attribute_quotes_accept_both_quote_characters() {
    for (name, desc) in [
        (r#"name='TextBox 3'"#, "descr='Previous'"),
        (r#"name="TextBox 3""#, r#"descr="Previous""#),
    ] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
            replace(xml, r#"name="TextBox 3""#, &format!("{name} {desc}"))
        });
        for mode in [litchi_ops::SourceMode::Auto, litchi_ops::SourceMode::Eager] {
            let file = litchi_ops::open_bytes_with(
                bytes.clone(),
                &litchi_ops::OpenOptions::new().source_mode(mode),
            )
            .unwrap();
            let requested = r#"Owner's "slide" & notes"#;
            for key in ["name", "alt"] {
                let changed = file
                    .set(SHAPE, props! {Key::wire(key)=>requested})
                    .unwrap()
                    .to_bytes()
                    .unwrap();
                assert_eq!(
                    value(&open_bytes(changed.clone()).unwrap(), SHAPE, key).as_deref(),
                    Some(requested)
                );
                assert_reapply(&changed, SHAPE, key);
            }
        }
    }
}

#[test]
fn string_attributes_keep_spaces_and_referenced_whitespace() {
    let run = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
        replace(xml, r#"lang="en-US""#, r#"lang=" en-US ""#)
    });
    let file = open_bytes(bytes.clone()).unwrap();
    assert_eq!(value(&file, run, "lang").as_deref(), Some(" en-US "));
    assert_reapply(&bytes, run, "lang");
    for requested in ["A\tB", "A\nB", "A\rB", " A  B ", "A & B's"] {
        for key in ["font.ea", "font.cs", "lang"] {
            let after = file
                .set(run, props! {Key::wire(key)=>requested})
                .unwrap()
                .to_bytes()
                .unwrap();
            assert_eq!(
                value(&open_bytes(after.clone()).unwrap(), run, key).as_deref(),
                Some(requested),
                "{key}"
            );
            assert_reapply(&after, run, key);
        }
    }
}

const PICTURE: &str = "/slide[1]/picture[1]";

fn owners(bytes: &[u8]) -> impl Iterator<Item = File> + '_ {
    [litchi_ops::SourceMode::Auto, litchi_ops::SourceMode::Eager]
        .into_iter()
        .map(|mode| {
            litchi_ops::open_bytes_with(
                bytes.to_vec(),
                &litchi_ops::OpenOptions::new().source_mode(mode),
            )
            .unwrap()
        })
}

fn shared_image(first: &str, second: &str) -> Vec<u8> {
    edit_part(&fixture(SHAPES), SLIDE, |s| {
        let start = s.find("<p:pic>").unwrap();
        let pic = &s[start..start + s[start..].find("</p:pic>").unwrap() + "</p:pic>".len()];
        let other = pic
            .replace("Picture 1", "Picture 2")
            .replace("rId2", second);
        let first = pic
            .replace("id=\"2\"", "id=\"54\"")
            .replace("rId2", first)
            .replace("5105400", "250000");
        replace(s, pic, &format!("{first}{other}"))
    })
}

fn image_bytes(bytes: &[u8], id: &str) -> Vec<u8> {
    let package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let slide = package
        .get_part(&litchi_opc::PackURI::new(SLIDE).unwrap())
        .unwrap();
    let target = slide
        .rels()
        .get(id)
        .expect("surviving picture needs its relationship")
        .target_partname()
        .unwrap();
    package.get_part(&target).unwrap().blob().to_vec()
}

#[test]
fn removing_a_shared_picture_preserves_the_decoded_relationship() {
    let jpeg = image_bytes(&fixture(SHAPES), "rId2");
    for spelling in ["rId2", "rId&#50;", "&#x72;Id2"] {
        let bytes = shared_image("rId2", spelling);
        for file in owners(&bytes) {
            let after = file.remove(PICTURE).unwrap().to_bytes().unwrap();
            assert!(image_bytes(&after, "rId2") == jpeg);
            let reopened = open_bytes(after).unwrap();
            assert_eq!(
                value(&reopened, PICTURE, "name").as_deref(),
                Some("Picture 2")
            );
        }
    }
}

#[test]
fn replacing_an_encoded_picture_uses_the_decoded_id_and_only_splices_its_span() {
    use base64::Engine as _;
    const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
    let expected = base64::engine::general_purpose::STANDARD
        .decode(PNG.split_once(',').unwrap().1)
        .unwrap();
    let jpeg = image_bytes(&fixture(SHAPES), "rId2");
    for spelling in ["rId2", "rId&#50;", "&#114;Id2"] {
        let bytes = shared_image(spelling, "rId&#50;");
        for file in owners(&bytes) {
            let after = file
                .set(PICTURE, props! {Key::wire("src") => PNG})
                .unwrap()
                .to_bytes()
                .unwrap();
            assert!(image_bytes(&after, "rId2") == jpeg);
            let package = litchi_opc::OpcPackage::from_bytes(&after, Default::default()).unwrap();
            let part = package
                .get_part(&litchi_opc::PackURI::new(SLIDE).unwrap())
                .unwrap();
            // Changed slides compact XML references on publication. Verify
            // the two independent bindings in the reopened package.
            let mut reader = quick_xml::Reader::from_reader(part.blob());
            let mut ids = Vec::new();
            loop {
                use quick_xml::events::Event;
                match reader.read_event().unwrap() {
                    Event::Start(tag) | Event::Empty(tag)
                        if tag.local_name().as_ref() == b"blip" =>
                    {
                        let embed = tag.try_get_attribute("r:embed").unwrap().unwrap();
                        ids.push(
                            embed
                                .normalized_value(quick_xml::XmlVersion::Explicit1_0)
                                .unwrap()
                                .into_owned(),
                        );
                    },
                    Event::Eof => break,
                    _ => {},
                }
            }
            assert_eq!(ids.len(), 2);
            assert_eq!(ids[1], "rId2");
            assert!(image_bytes(&after, &ids[0]) == expected);
            let reopened = open_bytes(after.clone()).unwrap();
            assert!(
                reopened
                    .set(PICTURE, props! {Key::wire("src") => PNG})
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == after
            );
        }
    }
}

fn assert_read_edit(bytes: &[u8], path: &str, key: &str, desired: &str) {
    for file in owners(bytes) {
        let original = value(&file, path, key).unwrap_or_else(|| panic!("missing {path}.{key}"));
        let same = file
            .set(path, props! {Key::wire(key)=>original.as_str()})
            .unwrap();
        assert!(
            same.to_bytes().unwrap() == bytes,
            "{path}.{key} should be unchanged"
        );
        let changed = file.set(path, props! {Key::wire(key)=>desired}).unwrap();
        let opened = open_bytes(changed.to_bytes().unwrap()).unwrap();
        assert_eq!(value(&opened, path, key).as_deref(), Some(desired));
    }
}

#[test]
fn chart_read_errors_preserve_percentage_spellings_during_frame_edits() {
    let source = fixture("microsoft-office/powerpoint/powerpoint-visual-objects.pptx");
    for token in ["100", "100%", "&#x31;00&#37;", " +00100.0000% "] {
        for (name, parent) in [
            ("lblOffset", ""),
            ("hPercent", "view3D"),
            ("depthPercent", "view3D"),
            ("thickness", "floor"),
        ] {
            let bytes = edit_part(&source, "/ppt/charts/chart1.xml", |s| {
                let element = format!(r#"<c:{name} val="{token}"/>"#);
                if parent.is_empty() {
                    replace(s, r#"<c:lblOffset val="100"/>"#, &element)
                } else {
                    replace(
                        s,
                        "<c:plotArea>",
                        &format!("<c:{parent}>{element}</c:{parent}><c:plotArea>"),
                    )
                }
            });
            let path = "/slide[4]/chart[1]";
            if token == "100" {
                assert_read_edit(&bytes, path, "name", "Updated chart");
            } else {
                for file in owners(&bytes) {
                    format_error(&file, path, Code::CorruptFile);
                    let edited = file
                        .set(path, props! {Key::wire("name")=>"Updated chart"})
                        .unwrap();
                    let raw = edited.to_bytes().unwrap();
                    let package =
                        litchi_opc::OpcPackage::from_bytes(&raw, Default::default()).unwrap();
                    let slide = package
                        .get_part(&litchi_opc::PackURI::new("/ppt/slides/slide4.xml").unwrap())
                        .unwrap();
                    assert!(
                        std::str::from_utf8(slide.blob())
                            .unwrap()
                            .contains("Updated chart")
                    );
                }
            }
        }
    }
}

#[test]
fn diagram_rebuild_cannot_reinterpret_a_missing_document_point() {
    let source = fixture("ooxml/pptx/SmartArt.pptx");
    for token in ["doc", " doc ", " &#x64;oc&#9;"] {
        let bytes = edit_part(&source, "/ppt/diagrams/data1.xml", |s| {
            replace(s, r#"type="doc""#, &format!(r#"type="{token}""#))
                .replace(r#"type="parOf""#, r#"type=" p&#97;rOf ""#)
        });
        let path = "/slide[1]/smartart[1]";
        if token == "doc" {
            assert_read_edit(&bytes, path, "name", "Updated diagram");
        } else {
            for file in owners(&bytes) {
                let read = file.get(path).and_then(|n| n.view().format().map(|_| ()));
                assert_eq!(read.err().map(|e| e.code()), Some(Code::CorruptFile));
                let err = file
                    .set(path, props! {Key::wire("layout")=>"process"})
                    .unwrap_err();
                assert_eq!(err.code(), Code::CorruptFile);
                assert!(file.to_bytes().unwrap() == bytes);
            }
        }
    }
}

#[test]
fn gradient_positions_distinguish_legacy_numbers_from_absent_tokens() {
    use litchi_pptx::backgrounds::{BackgroundColorError, SlideBackground};
    let gradient = |position: &str| {
        let xml = format!(
            r#"<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="{position}"><a:srgbClr val="123456"/></a:gs><a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst></a:gradFill></p:bgPr></p:bg>"#
        );
        SlideBackground::from_xml(xml.as_bytes())
    };
    for bad in [
        "-1",
        "100001",
        "2147483648",
        "4294967295",
        "-2147483649",
        "NaN",
        "INF",
        "-INF",
    ] {
        assert!(
            matches!(
                gradient(bad),
                Err(litchi_pptx::Error::BackgroundColor(
                    BackgroundColorError::InvalidGradientDomain
                ))
            ),
            "{bad}"
        );
    }
    for (pos, expected) in [
        ("garbage", 0.0),
        ("50000.0", 0.5),
        ("1e4", 0.1),
        // The public background decoder only accepts raw floating-point
        // numbers. Attribute escapes and percent tokens retain its fallback.
        ("50%", 0.0),
        ("&#53;0000", 0.0),
        ("100.000000000000000000000001%", 0.0),
    ] {
        let Some(SlideBackground::Gradient { stops, .. }) = gradient(pos).unwrap() else {
            panic!("missing gradient")
        };
        assert_eq!(stops[0].position(), expected, "{pos}");
    }
}

#[test]
fn malformed_autofit_scalars_do_not_hide_the_shape_or_their_siblings() {
    for (bad, sibling) in [
        ("fontScale", "lnSpcReduction"),
        ("lnSpcReduction", "fontScale"),
    ] {
        for value_text in ["garbage", "2147483648", "-2147483649", "NaN", ""] {
            let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
                replace(
                    s,
                    "<a:spAutoFit/>",
                    &format!(r#"<a:normAutofit {bad}="{value_text}" {sibling}="80000"/>"#),
                )
            });
            for file in owners(&bytes) {
                let after = file.set(SHAPE, props! {Key::wire("bold")=>"true"}).unwrap();
                for f in [&file, &after] {
                    assert_eq!(value(f, SHAPE, "name").as_deref(), Some("TextBox 3"));
                    assert_eq!(value(f, SHAPE, "autoFit").as_deref(), Some("normal"));
                    assert_eq!(value(f, SHAPE, bad), None);
                    assert_eq!(value(f, SHAPE, sibling).as_deref(), Some("80%"));
                }
            }
        }
    }
}

#[test]
fn signed_picture_crop_and_full_line_reduction_domain_round_trip() {
    for crop in [
        "-20000",
        "-20%",
        "-20.0000%",
        "-00020000",
        "100000",
        "125000",
    ] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
            replace(
                s,
                "<a:stretch>",
                &format!(r#"<a:srcRect l="{crop}"/><a:stretch>"#),
            )
        });
        for key in ["crop", "cropLeft", "cropTop", "cropRight", "cropBottom"] {
            assert_reapply(&bytes, PICTURE, key);
        }
        assert_read_edit(&bytes, PICTURE, "cropLeft", "-10");
    }
    for reduction in ["125000", "125.0000%", "13200000"] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
            replace(
                s,
                "<a:spAutoFit/>",
                &format!(r#"<a:normAutofit lnSpcReduction="{reduction}"/>"#),
            )
        });
        if reduction == "125.0000%" {
            for file in owners(&bytes) {
                assert_eq!(value(&file, SHAPE, "lnSpcReduction"), None);
                let changed = file
                    .set(SHAPE, props! {Key::wire("lnSpcReduction")=>reduction})
                    .unwrap();
                let saved = open_bytes(changed.to_bytes().unwrap()).unwrap();
                assert_eq!(
                    value(&saved, SHAPE, "lnSpcReduction").as_deref(),
                    Some("125%")
                );
            }
        } else {
            assert_read_edit(&bytes, SHAPE, "lnSpcReduction", "150%");
        }
    }
    let file = open_bytes(fixture(SHAPES)).unwrap();
    assert_eq!(
        file.set(PICTURE, props! {Key::wire("crop")=>"60,0,40,0"})
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
    assert_eq!(
        file.set(SHAPE, props! {Key::wire("lnSpcReduction")=>"13200.001%"})
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
}

#[test]
fn unrecognized_supplemental_font_scripts_survive_unrelated_edits() {
    let theme = "/ppt/theme/theme1.xml";
    assert!(
        litchi_drawingml::theme::Face::new("Example")
            .script(" Jpan ", "Other")
            .is_err()
    );
    for script in [" Jpan ", "&#32;Jp&#97;n ", "uncatalogued-script"] {
        let bytes = edit_part(&fixture(SHAPES), theme, |s| {
            replace(s, r#"script="Jpan""#, &format!(r#"script="{script}""#))
        });
        for file in owners(&bytes) {
            let color = file
                .set("/", props! {Key::wire("theme.color.accent1")=>"112233"})
                .unwrap();
            let after = color
                .set("/theme", props! {Key::wire("headingFont")=>"Example"})
                .unwrap()
                .to_bytes()
                .unwrap();
            let reopened = open_bytes(after.clone()).unwrap();
            assert_eq!(
                reopened.get("/theme").err().unwrap().code(),
                Code::InvalidValue
            );
            let pkg = litchi_opc::OpcPackage::from_bytes(&after, Default::default()).unwrap();
            let part = pkg
                .get_part(&litchi_opc::PackURI::new(theme).unwrap())
                .unwrap();
            let xml = std::str::from_utf8(part.blob()).unwrap();
            let retained =
                litchi_drawingml::theme::codec::read_for_edit(part.blob(), Default::default())
                    .unwrap();
            assert_eq!(retained.fonts.major().latin, "Example");
            assert!(xml.contains(r#"val="112233""#));
            let expected = if script.starts_with('&') {
                " Jpan "
            } else {
                script
            };
            assert!(xml.contains(&format!(r#"script="{expected}""#)));
        }
    }
}

#[test]
fn malformed_grid_dimensions_are_local_to_the_affected_descriptor() {
    for (attr, old, missing, sibling) in [
        ("w", "1574800", "colWidths", "rowHeight"),
        ("h", "609600", "rowHeight", "colWidths"),
    ] {
        for invalid in [
            "garbage",
            "",
            "9999999999999999999999999999999",
            "27273042316901",
        ] {
            let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
                replace(
                    s,
                    &format!(r#"{attr}="{old}""#),
                    &format!(r#"{attr}="{invalid}""#),
                )
            });
            for file in owners(&bytes) {
                assert_eq!(value(&file, TABLE, "name").as_deref(), Some("Table 2"));
                assert_eq!(value(&file, TABLE, "cols").as_deref(), Some("3"));
                assert_eq!(value(&file, TABLE, "rows").as_deref(), Some("2"));
                assert_eq!(value(&file, TABLE, missing), None);
                assert!(value(&file, TABLE, sibling).is_some());
                let after = file
                    .set(TABLE, props! {Key::wire("name")=>"Edited table"})
                    .unwrap()
                    .to_bytes()
                    .unwrap();
                assert_eq!(
                    value(&open_bytes(after).unwrap(), TABLE, "name").as_deref(),
                    Some("Edited table")
                );
            }
        }
    }
}

#[test]
fn invalid_table_scalars_keep_their_read_error_during_independent_edits() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        let s = replace(s, r#"bandRow="1""#, r#"bandRow="broken""#);
        let s = replace(&s, "<a:tc>", r#"<a:tc gridSpan="bad">"#);
        replace(&s, "<a:tcPr/>", r#"<a:tcPr marL="bad" marR="25400"/>"#)
    });
    for file in owners(&bytes) {
        format_error(&file, TABLE, Code::CorruptFile);
        format_error(&file, CELL, Code::CorruptFile);
        let edited = file
            .set(CELL, props! {Key::wire("text")=>"Retained"})
            .unwrap();
        let xml = slide_xml(&edited);
        assert!(xml.contains("Retained"));
        for attr in [r#"marL="bad""#, r#"marR="25400""#, r#"bandRow="broken""#] {
            assert!(xml.contains(attr));
        }
        format_error(&edited, CELL, Code::CorruptFile);
    }
}

#[test]
fn reapplying_a_producer_chart_or_diagram_does_not_require_rebuilding_it() {
    for (source, path, keys) in [
        (
            "microsoft-office/powerpoint/powerpoint-visual-objects.pptx",
            "/slide[4]/chart[1]",
            "chartType gapWidth overlap legend categories",
        ),
        (
            "ooxml/pptx/SmartArt.pptx",
            "/slide[1]/smartart[1]",
            "layout",
        ),
    ] {
        let bytes = fixture(source);
        for key in keys.split_whitespace() {
            assert_reapply(&bytes, path, key);
        }
    }
}

#[test]
fn source_only_dimensions_accept_exact_reapplication_without_allowing_new_invalid_sizes() {
    for n in ["0", "-1"] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
            let s = s.replace(r#"h="609600""#, &format!(r#"h="{n}""#));
            let s = s.replace(r#"cx="2286000""#, r#"cx="0""#);
            replace(&s, r#"w="1574800""#, &format!(r#"w="{n}""#))
        });
        for (path, key) in [
            (SHAPE, "width"),
            (TABLE, "rowHeight"),
            (TABLE, "colWidths"),
            ("/slide[1]/table[1]/tr[1]", "height"),
            ("/slide[1]/table[1]/col[1]", "width"),
        ] {
            if n == "-1" && path != TABLE && path != SHAPE {
                for file in owners(&bytes) {
                    let read = file.get(path).and_then(|n| n.view().format().map(|_| ()));
                    assert_eq!(read.err().map(|e| e.code()), Some(Code::CorruptFile));
                }
            } else {
                assert_reapply(&bytes, path, key);
            }
        }
    }
    let good = open_bytes(fixture(SHAPES)).unwrap();
    assert_eq!(
        good.set(TABLE, props! {Key::wire("colWidths")=>"-1emu,1in,1in"})
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
}

#[test]
fn unusable_optional_line_and_picture_values_are_omitted_individually() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        let s = replace(
            s,
            "<a:noFill/></p:spPr>",
            r#"<a:noFill/><a:ln cap="invented" cmpd="dbl"><a:prstDash val="bad"/></a:ln></p:spPr>"#,
        );
        replace(
            &s,
            r#"<a:blip r:embed="rId2">"#,
            r#"<a:blip r:embed="rId2" cstate="invalid"><a:lum bright="100001" contrast="-15%"/>"#,
        )
    });
    for file in owners(&bytes) {
        for (path, key) in [
            (SHAPE, "lineCap"),
            (SHAPE, "lineDash"),
            (PICTURE, "brightness"),
            (PICTURE, "compressionState"),
        ] {
            assert_eq!(value(&file, path, key), None);
        }
        assert_eq!(value(&file, SHAPE, "cmpd").as_deref(), Some("dbl"));
        assert_eq!(value(&file, PICTURE, "contrast").as_deref(), Some("-15"));
        assert_reapply(&bytes, PICTURE, "contrast");
    }
}

#[test]
fn invalid_shape_scalars_keep_their_public_error_and_preserve_the_source() {
    for (old, new) in [
        (
            "<p:spPr><a:xfrm>",
            r#"<p:spPr><a:xfrm rot="bad" flipH="1">"#,
        ),
        (r#"id="4" name"#, r#"hidden="bad" id="4" name"#),
        (r#"wrap="square""#, r#"wrap="square" lIns="invalid""#),
        (r#"lang="en-US""#, r#"lang="en-US" b="bad""#),
        ("<a:p><a:r>", r#"<a:p><a:pPr lvl="bad"/><a:r>"#),
    ] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| replace(s, old, new));
        for file in owners(&bytes) {
            format_error(
                &file,
                SHAPE,
                if new.contains("hidden=") {
                    Code::CorruptFile
                } else {
                    Code::InvalidValue
                },
            );
            assert!(file.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn legacy_percent_whitespace_and_large_coordinates_keep_unrelated_edits_available() {
    let source = fixture(SHAPES);
    let bytes = edit_part(&source, SLIDE, |s| {
        replace(s, r#"lang="en-US""#, r#"lang="en-US" baseline="80 %""#)
    });
    assert_reapply(&bytes, "/slide[1]/shape[1]/paragraph[1]/run[1]", "baseline");
    for old in [r#"x="914400""#, r#"cx="2286000""#] {
        let bytes = edit_part(&source, SLIDE, |s| {
            replace(
                s,
                old,
                &format!(r#"{}="27273042316901""#, old.split_once('=').unwrap().0),
            )
        });
        for file in owners(&bytes) {
            let error = file
                .get(SHAPE)
                .and_then(|node| Ok(node.view().format()?.count()))
                .unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            file.set(SHAPE, props! {Key::wire("bold")=>"true"}).unwrap();
        }
    }
}

#[test]
fn an_empty_decimal_percentage_does_not_zero_or_hide_text_formatting() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        let s = replace(
            s,
            "<a:p><a:r>",
            r#"<a:p><a:pPr lvl="2"><a:spcBef><a:spcPct val=".%"/></a:spcBef></a:pPr><a:r>"#,
        );
        replace(&s, r#"lang="en-US""#, r#"lang="en-US" baseline="&#46;%""#)
    });
    let paragraph = "/slide[1]/shape[1]/paragraph[1]";
    let run = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    for file in owners(&bytes) {
        assert_eq!(value(&file, paragraph, "level").as_deref(), Some("2"));
        assert_eq!(value(&file, paragraph, "spaceBefore"), None);
        assert_eq!(value(&file, run, "baseline"), None);
        for path in [paragraph, run] {
            let after = file
                .set(path, props! {Key::wire("bold")=>"true"})
                .unwrap()
                .to_bytes()
                .unwrap();
            let reopened = open_bytes(after).unwrap();
            assert_eq!(value(&reopened, run, "bold").as_deref(), Some("true"));
            assert_eq!(value(&reopened, run, "lang").as_deref(), Some("en-US"));
        }
    }
}

#[test]
fn existing_signed_cell_insets_are_retained_without_narrowing() {
    for spelling in ["-1", "-1pt", "2147483648", "-2147483649"] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
            replace(
                s,
                "<a:tcPr/>",
                &format!(r#"<a:tcPr marL="{spelling}" marT="12700"/>"#),
            )
        });
        for file in owners(&bytes) {
            if spelling.ends_with("pt") {
                format_error(&file, CELL, Code::CorruptFile);
                let edited = file
                    .set(CELL, props! {Key::wire("padding.top")=>"3pt"})
                    .unwrap();
                let xml = slide_xml(&edited);
                assert!(xml.contains(r#"marL="-1pt""#) && xml.contains(r#"marT="38100""#));
                continue;
            }
            let inset = value(&file, CELL, "padding.left").unwrap();
            assert!(
                file.set(CELL, props! {Key::wire("padding.left")=>inset.as_str()})
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            let edited = file
                .set(CELL, props! {Key::wire("padding.top")=>"3pt"})
                .unwrap();
            assert_eq!(value(&edited, CELL, "padding.left"), Some(inset));
        }
    }
}

fn smartart_source(document: &str, source: &str) -> Vec<u8> {
    const ROOT: &str = "{A7EA3B7F-5B3F-4C63-9F69-E81A4AD882F8}";
    edit_part(
        &fixture("ooxml/pptx/SmartArt.pptx"),
        "/ppt/diagrams/data1.xml",
        |xml| {
            let mut xml = xml.replace(ROOT, "0");
            xml = replace(&xml, r#"modelId="0""#, &format!(r#"modelId="{document}""#));
            xml = xml.replace(r#"srcId="0""#, &format!(r#"srcId="{source}""#));
            let mut start = 0;
            for i in 1..=5 {
                let pos = start + xml[start..].find(r#"phldr="1""#).unwrap();
                let end = pos + xml[pos..].find("<a:endParaRPr").unwrap();
                let label = format!("<a:r><a:t>Revenue {i}</a:t></a:r>");
                xml.insert_str(end, &label);
                start = end + label.len();
            }
            xml.replace(r#"phldr="1""#, r#"phldr="0""#)
        },
    )
}

#[test]
fn smartart_layout_keeps_all_content_after_identity_normalization() {
    let guid = "{A7EA3B7F-5B3F-4C63-9F69-E81A4AD882F8}";
    for (root, source) in [
        ("-0", "0"),
        ("+000", "0"),
        (" 0 ", "&#48;"),
        ("0", " +000 "),
        (&format!("&#9;{guid} "), guid),
        (guid, &format!(" {guid} ")),
    ] {
        let bytes = smartart_source(root, source);
        for file in owners(&bytes) {
            let path = "/slide[1]/smartart[1]";
            let edited = file
                .set(path, props! {Key::wire("layout")=>"process"})
                .unwrap();
            let after = open_bytes(edited.to_bytes().unwrap()).unwrap();
            {
                let f = &after;
                assert_eq!(value(f, path, "nodeCount").as_deref(), Some("5"));
                let text = f
                    .get(path)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .unwrap()
                    .into_owned();
                for i in 1..=5 {
                    assert!(text.contains(&format!("Revenue {i}")), "{text}");
                }
            }
        }
    }
}

#[test]
fn smartart_disconnected_content_cannot_be_discarded_by_a_layout_edit() {
    let bytes = smartart_source("0", "999");
    for file in owners(&bytes) {
        let err = file
            .set(
                "/slide[1]/smartart[1]",
                props! {Key::wire("layout")=>"process"},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn cell_format_keeps_the_original_error_on_a_malformed_run_path() {
    const CELL4: &str = "/slide[4]/table[1]/tr[1]/tc[1]";
    for (old, new) in [
        (
            r#"<a:endParaRPr lang="en-US" b="1""#,
            r#"<a:endParaRPr lang="en-US" b="garbage""#,
        ),
        (
            r#"<a:rPr lang="en-US" b="1""#,
            r#"<a:rPr lang="en-US" b="garbage" sz="bad""#,
        ),
        (
            "<a:p>",
            r#"<a:p><a:pPr rtl="bad" lvl="bad"><a:lnSpc><a:spcPct val="bad"/></a:lnSpc></a:pPr>"#,
        ),
        (
            "<a:bodyPr/>",
            r#"<a:bodyPr wrap="bad" anchor="bad" lIns="bad"/>"#,
        ),
    ] {
        let bytes = edit_part(&fixture(SHAPES), "/ppt/slides/slide4.xml", |s| {
            replace(s, old, new)
        });
        for file in owners(&bytes) {
            let run = format!("{CELL4}/paragraph[1]/run[1]");
            format_error(&file, &run, Code::InvalidValue);
            assert_eq!(value(&file, CELL4, "fill").as_deref(), Some("accent1"));
            let after = file
                .set(CELL4, props! {Key::wire("text")=>"Updated"})
                .unwrap();
            let reopened = open_bytes(after.to_bytes().unwrap()).unwrap();
            for (f, text) in [(&file, "header1"), (&reopened, "Updated")] {
                let cell = f.get(CELL4).unwrap();
                assert_eq!(cell.view().text().unwrap().as_deref(), Some(text));
                let _ = cell.view().format().unwrap().count();
            }
        }
    }
}

#[test]
fn display_text_keeps_structural_and_resource_errors() {
    use litchi_drawingml::text::body::reader::{Limits, paragraphs_for_display};
    use quick_xml::name::NamespaceResolver;
    let xml=br#"<a:txBody xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:p><a:r><a:rPr b="bad"/><a:t>abc</a:t></a:r></a:p></a:txBody>"#;
    assert!(paragraphs_for_display(xml, NamespaceResolver::default(), Limits::DEFAULT).is_ok());
    assert!(
        paragraphs_for_display(
            &xml[..xml.len() - 10],
            NamespaceResolver::default(),
            Limits::DEFAULT
        )
        .is_err()
    );
    assert!(matches!(
        paragraphs_for_display(
            xml,
            NamespaceResolver::default(),
            Limits::new(1, 1, 1, 1).unwrap()
        ),
        Err(litchi_drawingml::Error::Limit { .. })
    ));
}

fn assert_exact_set_and_batch(bytes: &[u8], path: &str, key: &str) {
    use litchi_ops::{BatchItem, BatchMode, ItemResult};
    for file in owners(bytes) {
        let reported = value(&file, path, key).unwrap_or_else(|| panic!("missing {path}.{key}"));
        let props = litchi_ops::Props::new().with(Key::wire(key), reported.as_str());
        let direct = file
            .set(path, props.clone())
            .unwrap_or_else(|e| panic!("{path}.{key}={reported:?}: {e}"));
        assert!(
            direct.to_bytes().unwrap() == bytes,
            "{path}.{key} republished bytes"
        );
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        let result = file.batch([item], BatchMode::Atomic).unwrap();
        assert!(
            matches!(&result.value()[0],ItemResult::Applied(a) if !a.changed),
            "{path}.{key}"
        );
        assert!(result.file().to_bytes().unwrap() == bytes);
    }
}

#[test]
fn exact_reapplication_precedes_authoring_and_preserves_ambiguous_bullet_strings() {
    let original = fixture(SHAPES);
    let bytes = edit_part(&original, SLIDE, |s| {
        replace(s, r#"name="TextBox 3""#, r#"name="""#)
    });
    assert_exact_set_and_batch(&bytes, SHAPE, "name");
    let bytes = edit_part(&original, SLIDE, |s| {
        replace(
            s,
            r#"lang="en-US" dirty="0" smtClean="0"/>"#,
            r#"lang="en-US"><a:latin typeface=""/><a:ea typeface=""/><a:cs typeface=""/></a:rPr>"#,
        )
    });
    for key in ["font.latin", "font.ea", "font.cs"] {
        assert_exact_set_and_batch(&bytes, "/slide[1]/shape[1]/paragraph[1]/run[1]", key);
    }
    for glyph in ["none", "◼️"] {
        let bytes = edit_part(&original, SLIDE, |s| {
            replace(
                s,
                "<a:p><a:r>",
                &format!(r#"<a:p><a:pPr><a:buChar char="{glyph}"/></a:pPr><a:r>"#),
            )
        });
        assert_exact_set_and_batch(&bytes, SHAPE, "list");
    }
}

#[test]
fn existing_source_geometry_series_references_and_transition_speed_are_preserved() {
    let comment = fixture("poi/test-data/slideshow/45545_Comment.pptx");
    for k in ["x", "y", "width", "height"] {
        assert_exact_set_and_batch(&comment, "/slide[8]/shape[1]", k);
    }
    assert_exact_set_and_batch(&comment, "/slide[1]", "transition");
    assert_exact_set_and_batch(&fixture(SHAPES), "/slide[1]/shape[2]", "geometry");
    assert_exact_set_and_batch(
        &fixture("microsoft-office/powerpoint/powerpoint-visual-objects.pptx"),
        "/slide[4]/chart[1]/series[1]",
        "name",
    );
}

#[test]
fn only_reported_grid_properties_are_reapplied_on_malformed_owners() {
    for (from, to, path, keys) in [
        (
            r#"bandRow="1""#,
            r#"bandRow="garbage""#,
            TABLE,
            "firstRow style",
        ),
        (
            "<p:spPr><a:xfrm>",
            r#"<p:spPr><a:xfrm rot="garbage">"#,
            SHAPE,
            "x y width height",
        ),
        (r#"w="1574800""#, r#"w="garbage""#, TABLE, "rowHeight"),
    ] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| replace(s, from, to));
        if to.contains("garbage") && !to.starts_with("w=") {
            for file in owners(&bytes) {
                format_error(
                    &file,
                    path,
                    if path == TABLE {
                        Code::CorruptFile
                    } else {
                        Code::InvalidValue
                    },
                );
                assert!(file.to_bytes().unwrap() == bytes);
            }
        } else {
            for key in keys.split_whitespace() {
                assert_exact_set_and_batch(&bytes, path, key);
            }
        }
    }
}

#[test]
fn rounded_crop_and_precise_edge_both_preserve_the_source() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        replace(s, "<a:stretch>", r#"<a:srcRect l="1.2345%"/><a:stretch>"#)
    });
    let file = open_bytes(bytes.clone()).unwrap();
    assert_eq!(
        value(&file, PICTURE, "crop").as_deref(),
        Some("1.234,0,0,0")
    );
    for key in ["crop", "cropLeft"] {
        assert_exact_set_and_batch(&bytes, PICTURE, key);
    }
}

#[test]
fn changing_a_valid_switch_or_row_height_preserves_malformed_siblings() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        let s = replace(s, r#"bandRow="1""#, r#"bandRow="garbage""#);
        replace(&s, r#"w="1574800""#, r#"w="garbage""#)
    });
    for file in owners(&bytes) {
        let edited = file
            .set(
                TABLE,
                props! {Key::wire("firstRow")=>"false",Key::wire("rowHeight")=>"1in"},
            )
            .unwrap();
        let output = open_bytes(edited.to_bytes().unwrap()).unwrap();
        format_error(&output, TABLE, Code::CorruptFile);
        let xml = slide_xml(&output);
        assert!(xml.contains(r#"bandRow="garbage""#) && xml.contains(r#"w="garbage""#));
        assert!(!xml.contains(r#"firstRow="1""#));
        assert_eq!(xml.matches(r#"h="914400""#).count(), 2);
    }
}

#[test]
fn unchanged_table_property_after_a_shape_edit_keeps_the_published_revision() {
    for file in owners(&fixture(SHAPES)) {
        let flag = value(&file, TABLE, "firstRow").unwrap();
        let edit = || props! {Key::wire("text") => "Updated title"};
        let expected = file.set(SHAPE, edit()).unwrap().to_bytes().unwrap();
        assert!(expected != file.to_bytes().unwrap());
        let result = file
            .edit(|tx| {
                tx.set(SHAPE, edit())?;
                tx.set(TABLE, props! {Key::wire("firstRow") => flag.as_str()})?;
                Ok(())
            })
            .unwrap();
        assert!(result.file().to_bytes().unwrap() == expected);
    }
}

#[test]
fn paragraph_script_fonts_are_read_only_or_unavailable() {
    let bytes = fixture(SHAPES);
    let path = "/slide[1]/shape[1]/paragraph[1]";
    for file in owners(&bytes) {
        for key in [
            "font.latin",
            "font.ea",
            "lang",
            "level",
            "list",
            "direction",
            "marginLeft",
            "marginRight",
            "indent",
            "spaceBefore",
            "spaceAfter",
            "lineSpacing",
        ] {
            for text in ["", "Replacement"] {
                let err = file
                    .set(
                        path,
                        props! {Key::wire("text")=>text,Key::wire(key)=>"Test"},
                    )
                    .unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedProperty, "{key}: {err}");
                let add = NewNode::wire("paragraph")
                    .prop(Key::wire("text"), text)
                    .prop(Key::wire(key), "Test");
                assert_eq!(
                    file.add(SHAPE, add).err().unwrap().code(),
                    Code::UnsupportedProperty
                );
                assert!(file.to_bytes().unwrap() == bytes);
            }
        }
    }
}

#[test]
fn presentation_attributes_survive_unreadable_print_and_show_settings() {
    let radar = fixture("ooxml/pptx/radar-chart.pptx");
    for file in owners(&radar) {
        assert_eq!(value(&file, "/", "firstSlideNum"), None);
        assert_eq!(value(&file, "/", "defaultFont").as_deref(), Some("Calibri"));
    }
    for kind in ["B4JIS", "B5JIS", "hagakiCard"] {
        let bytes = edit_part(&radar, "/ppt/presentation.xml", |xml| {
            replace(xml, r#"type="screen4x3""#, &format!(r#"type="{kind}""#))
                .replace("saveSubsetFonts=", r#"firstSlideNum='0' rtl='true' compatMode="1" removePersonalInfoOnSave='1' saveSubsetFonts="#)
        });
        let bad = edit_part(&bytes, "/ppt/presProps.xml", |_| {
            r#"<p:presentationPr xmlns:p="urn:wrong"/>"#.into()
        });
        for file in owners(&bad) {
            for (key, expected) in [
                ("firstSlideNum", "0"),
                ("direction", "rtl"),
                ("compatMode", "true"),
                ("removePersonalInfo", "true"),
                ("slideSize", "custom"),
            ] {
                assert_eq!(value(&file, "/", key).as_deref(), Some(expected), "{key}");
            }
            assert_eq!(value(&file, "/", "show.loop"), None);
        }
    }
}

#[test]
fn default_font_uses_the_master_even_with_a_distinct_presentation_theme() {
    use litchi_opc::{BlobPart, OpcPackage, PackURI, constants::relationship_type as rt};
    let radar = fixture("ooxml/pptx/radar-chart.pptx");
    let mut package = OpcPackage::from_bytes(&radar, Default::default()).unwrap();
    let theme = package
        .get_part(&PackURI::new("/ppt/theme/theme1.xml").unwrap())
        .unwrap();
    let xml = replace(
        std::str::from_utf8(theme.blob()).unwrap(),
        r#"<a:minorFont><a:latin typeface="Calibri""#,
        r#"<a:minorFont><a:latin typeface="Cambria""#,
    );
    package
        .try_add_part(Box::new(BlobPart::new(
            PackURI::new("/ppt/theme/other.xml").unwrap(),
            theme.content_type().into(),
            xml.into_bytes(),
        )))
        .unwrap();
    let root = package
        .get_part_mut(&PackURI::new("/ppt/presentation.xml").unwrap())
        .unwrap();
    root.rels_mut().remove("rId5").unwrap();
    root.relate_to("theme/other.xml", rt::THEME);
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    for file in owners(&bytes) {
        assert_eq!(
            value(&file, "/", "theme.font.minor.latin").as_deref(),
            Some("Cambria")
        );
        assert_eq!(value(&file, "/", "defaultFont").as_deref(), Some("Calibri"));
    }
    let invalid = edit_part(&bytes, "/ppt/theme/other.xml", |xml| {
        replace(
            xml,
            r#"<a:clrScheme name="Office""#,
            r#"<a:clrScheme name="""#,
        )
    });
    for file in owners(&invalid) {
        assert_eq!(value(&file, "/", "theme.font.minor.latin"), None);
        assert_eq!(value(&file, "/", "defaultFont").as_deref(), Some("Calibri"));
        assert_eq!(file.get("/theme").unwrap_err().code(), Code::InvalidValue);
    }
}

#[test]
fn connector_presets_keep_existing_connections() {
    let bytes = fixture("ooxml/pptx/connectorConnection.pptx");
    let path = "/slide[1]/connector[1]";
    assert_reapply(&bytes, path, "shape");
    let file = open_bytes(bytes).unwrap();
    assert_eq!(
        value(&file, path, "shape").as_deref(),
        Some("bentConnector5")
    );
    let changed = file
        .set(
            path,
            props! {Key::wire("shape") => "curve", Key::wire("tailEnd") => "arrow"},
        )
        .unwrap();
    let saved = open_bytes(changed.to_bytes().unwrap()).unwrap();
    for (key, expected) in [
        ("shape", "curvedConnector3"),
        ("tailEnd", "arrow"),
        ("startShape", "8"),
        ("startIdx", "0"),
        ("endShape", "9"),
        ("endIdx", "2"),
    ] {
        assert_eq!(value(&saved, path, key).as_deref(), Some(expected), "{key}");
    }
}

#[test]
fn add_and_style_a_connector_beside_a_named_shape() {
    let file = open_bytes(fixture("ooxml/pptx/connectorConnection.pptx")).unwrap();
    let named = file
        .add(
            "/slide[1]",
            NewNode::wire("shape")
                .prop(Key::wire("width"), "1in")
                .prop(Key::wire("height"), "1in")
                .prop(Key::wire("name"), "A & B"),
        )
        .unwrap();
    assert_eq!(
        value(&named.file, &named.path.to_string(), "name").as_deref(),
        Some("A & B")
    );
    let path = "/slide[1]/connector[2]";
    let added = named
        .file
        .add(
            "/slide[1]",
            NewNode::wire("connector")
                .prop(Key::wire("shape"), "bentConnector2")
                .prop(Key::wire("x"), "-1cm")
                .prop(Key::wire("y"), "1cm")
                .prop(Key::wire("width"), "3cm")
                .prop(Key::wire("height"), 0)
                .prop(Key::wire("name"), "Path & arrow")
                .prop(Key::wire("color"), "112233")
                .prop(Key::wire("lineWidth"), "2pt")
                .prop(Key::wire("lineDash"), "longdash")
                .prop(Key::wire("lineJoin"), "miter")
                .prop(Key::wire("miterLimit"), 800000)
                .prop(Key::wire("headEnd"), "oval")
                .prop(Key::wire("tailEnd"), "arrow"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), path);
    let saved = open_bytes(added.file.to_bytes().unwrap()).unwrap();
    for (key, expected) in [
        ("shape", "bentConnector3"),
        ("name", "Path & arrow"),
        ("color", "#112233"),
        ("lineDash", "lgDash"),
        ("lineJoin", "miter"),
        ("miterLimit", "800000"),
        ("headEnd", "oval"),
        ("tailEnd", "arrow"),
    ] {
        assert_eq!(value(&saved, path, key).as_deref(), Some(expected), "{key}");
    }
    assert_eq!(value(&saved, path, "startShape"), None);
    let before = saved.to_bytes().unwrap();
    for (key, bad) in [
        ("shape", "rect"),
        ("height", "-1cm"),
        ("startIdx", "2"),
        ("name", ""),
    ] {
        assert!(
            saved
                .add(
                    "/slide[1]",
                    NewNode::wire("connector").prop(Key::wire(key), bad)
                )
                .is_err()
        );
    }
    assert_eq!(before, saved.to_bytes().unwrap());
    saved.remove(path).unwrap();

    let line = saved
        .add(
            "/slide[1]",
            NewNode::wire("connector").prop(Key::wire("shape"), "line"),
        )
        .unwrap();
    let reopened = open_bytes(line.file.to_bytes().unwrap()).unwrap();
    assert_eq!(
        value(&reopened, &line.path.to_string(), "shape").as_deref(),
        Some("line")
    );
    let straight = reopened
        .set(path, props! {Key::wire("shape") => "line"})
        .unwrap();
    assert_eq!(value(&straight, path, "shape").as_deref(), Some("line"));
}

#[test]
fn preset_adjustments_reopen_and_can_be_replaced_without_changing_the_preset() {
    let file = open_bytes(fixture(SHAPES)).unwrap();
    let guides = "adj1:val 6000,adj2:val 12000";
    let added = file
        .add(
            "/slide[1]",
            NewNode::wire("shape")
                .prop(Key::wire("geometry"), "leftArrow")
                .prop(Key::wire("adj"), guides)
                .prop(Key::wire("width"), "1in")
                .prop(Key::wire("height"), "1in"),
        )
        .unwrap();
    let path = added.path.to_string();
    let bytes = added.file.to_bytes().unwrap();
    assert_reapply(&bytes, &path, "adj");
    let saved = open_bytes(bytes).unwrap();
    assert_eq!(value(&saved, &path, "adj").as_deref(), Some(guides));
    assert!(slide_xml(&saved).contains(r#"<a:prstGeom prst="leftArrow"><a:avLst>"#));
    let changed = saved
        .set(path.as_str(), props! {Key::wire("adj") => "adj1:val 80000"})
        .unwrap();
    assert_eq!(
        value(&changed, &path, "adj").as_deref(),
        Some("adj1:val 80000")
    );
    assert_eq!(
        value(&changed, &path, "geometry").as_deref(),
        Some("leftArrow")
    );
    let changed = changed
        .set(
            path.as_str(),
            props! {Key::wire("geometry") => "roundRect", Key::wire("adj") => "adj:val 16667"},
        )
        .unwrap();
    assert_eq!(
        value(&changed, &path, "adj").as_deref(),
        Some("adj:val 16667")
    );
    let reshaped = changed
        .set(
            path.as_str(),
            props! { Key::wire("adj") => "adj:val 16667", Key::wire("geometry") => "triangle" },
        )
        .unwrap();
    assert_eq!(
        value(&reshaped, &path, "adj").as_deref(),
        Some("adj:val 16667")
    );
    let cleared = reshaped
        .set(
            path.as_str(),
            props! {Key::wire("adj") => litchi_ops::PropValue::Null},
        )
        .unwrap();
    let reopened = open_bytes(cleared.to_bytes().unwrap()).unwrap();
    assert_eq!(value(&reopened, &path, "adj"), None);
    assert_eq!(
        value(&reopened, &path, "geometry").as_deref(),
        Some("triangle")
    );
    assert!(slide_xml(&reopened).contains(r#"<a:prstGeom prst="triangle"><a:avLst/>"#));
    for (preset, invalid) in [
        ("leftArrow", "g0"),
        ("leftArrow", "adj3"),
        ("rect", "adj1"),
        ("roundRect", "adj1"),
    ] {
        let failure = saved.set(path.as_str(), props!{Key::wire("geometry") => preset, Key::wire("adj") => format!("{invalid}:val 1")}).unwrap_err();
        assert_eq!(failure.code(), Code::InvalidValue, "{preset}.{invalid}");
    }
    for bad in [
        "adj",
        "adj:val",
        "adj:val 2,adj:val 3",
        "adj:bogus 1",
        "bad name:val 5",
        "adj1:val 99999999999999",
        "adj:val 1e9",
        "adj:val w",
        "adj:*/ w 1 2",
    ] {
        let failure = changed
            .set(path.as_str(), props! {Key::wire("adj") => bad})
            .unwrap_err();
        assert_eq!(failure.code(), Code::InvalidValue, "{bad}");
        assert_eq!(failure.property_wire(), Some("adj"), "{bad}");
    }
}

#[test]
fn unnamed_shapes_replay_with_a_generated_name() {
    use litchi_core::FileFormat;
    use litchi_ops::{BatchMode, create};

    let blank = create(FileFormat::Pptx).unwrap();
    let slide = blank
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file;
    let plain = edit_part(&slide.to_bytes().unwrap(), SLIDE, |xml| {
        replace(
            xml,
            "</p:spTree>",
            concat!(
                r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name=""/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>"#,
                r#"<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>"#,
                r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>"#,
                "<p:txBody><a:bodyPr/><a:p><a:r><a:t>Hi</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>"
            ),
        )
    });
    for (bytes, index, text) in [
        (plain, 1, "Hi"),
        (fixture("ooxml/pptx/shape-soft-edges.pptx"), 2, "Soft edge"),
    ] {
        let file = open_bytes(bytes).unwrap();
        let path = format!("/slide[1]/shape[{index}]");
        assert_eq!(value(&file, &path, "name").as_deref(), Some(""));
        let dump = file.dump().unwrap();
        let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        assert!(value(replay.file(), &path, "name").is_some_and(|s| !s.is_empty()));
        assert_eq!(
            replay
                .file()
                .get(path.as_str())
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(text)
        );
    }
}

#[test]
fn connector_sites_resolve_within_the_slide_and_preserve_the_other_end() {
    let bytes = edit_part(
        &fixture("ooxml/pptx/connectorConnection.pptx"),
        SLIDE,
        |xml| {
            replace(
                xml,
                "</p:spTree>",
                r#"<p:sp><p:nvSpPr><p:cNvPr id="10" name="Extra"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree>"#,
            )
        },
    );
    for file in owners(&bytes) {
        let first = "/slide[1]/connector[1]";
        let retargeted = file
            .set(
                first,
                props! { Key::wire("from") => "4", Key::wire("fromIdx") => 1 },
            )
            .unwrap();
        // Compare the complete slide element, excluding the XML declaration.
        let root = |xml: String| xml[xml.find("<p:sld ").unwrap()..].to_owned();
        assert_eq!(
            root(slide_xml(&retargeted)),
            replace(
                &root(slide_xml(&file)),
                r#"<a:stCxn id="8" idx="0"/>"#,
                r#"<a:stCxn id="10" idx="1"/>"#
            )
        );
        let added = file
            .add(
                "/slide[1]",
                NewNode::wire("connector")
                    .prop(Key::wire("from"), SHAPE)
                    .prop(Key::wire("to"), "/slide[1]/shape[@id=9]")
                    .prop(Key::wire("fromIdx"), 3)
                    .prop(Key::wire("toIdx"), 1)
                    .prop(Key::wire("shape"), "elbow")
                    .prop(Key::wire("tailEnd"), "triangle"),
            )
            .unwrap();
        let path = "/slide[1]/connector[2]";
        let saved = open_bytes(added.file.to_bytes().unwrap()).unwrap();
        for (key, expected) in [
            ("startShape", "8"),
            ("startIdx", "3"),
            ("endShape", "9"),
            ("endIdx", "1"),
        ] {
            assert_eq!(value(&saved, path, key).as_deref(), Some(expected), "{key}");
        }
        let changed = saved
            .set(
                path,
                props! { Key::wire("toIdx") => 2, Key::wire("shape") => "curved" },
            )
            .unwrap();
        let after = open_bytes(changed.to_bytes().unwrap()).unwrap();
        for (key, expected) in [
            ("startShape", "8"),
            ("startIdx", "3"),
            ("endShape", "9"),
            ("endIdx", "2"),
            ("shape", "curvedConnector3"),
            ("tailEnd", "triangle"),
        ] {
            assert_eq!(value(&after, path, key).as_deref(), Some(expected), "{key}");
        }
        for bad in [path, "/slide[1]", "/slide[2]/shape[1]", "0"] {
            assert!(after.set(path, props! {Key::wire("from") => bad}).is_err());
        }
        assert!(
            after
                .set(path, props! {Key::wire("fromIdx") => -1})
                .is_err()
        );
    }
}

fn connector_with_group() -> Vec<u8> {
    edit_part(
        &fixture("ooxml/pptx/connectorConnection.pptx"),
        SLIDE,
        |xml| {
            // Position four names the group, while ID four names its first child.
            let group = concat!(
                r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="15" name="Boxes"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"#,
                r#"<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="200" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="200" cy="100"/></a:xfrm></p:grpSpPr>"#,
                r#"<p:sp><p:nvSpPr><p:cNvPr id="4" name="Left"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>"#,
                r#"<p:sp><p:nvSpPr><p:cNvPr id="50" name="Right"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>"#,
                "</p:grpSp></p:spTree>"
            );
            replace(xml, "</p:spTree>", group)
        },
    )
}

#[test]
fn a_grouped_id_never_falls_back_to_a_top_level_position() {
    let path = "/slide[1]/connector[1]";
    for file in owners(&connector_with_group()) {
        for target in ["4", "/slide[1]/group[1]/shape[1]"] {
            let set = file
                .set(path, props! {Key::wire("from") => target})
                .unwrap_err();
            let add = file
                .add(
                    "/slide[1]",
                    NewNode::wire("connector")
                        .prop(Key::wire("from"), target)
                        .prop(Key::wire("to"), 9),
                )
                .unwrap_err();
            for err in [set, add] {
                assert_eq!(err.code(), Code::InvalidValue);
                assert_eq!(err.property_wire(), Some("from"));
                assert!(err.message().contains("top-level"));
            }
        }
    }
}

#[test]
fn existing_grouped_and_dangling_connector_ids_round_trip_verbatim() {
    let path = "/slide[1]/connector[1]";
    for start in [4, 2] {
        // No drawing has ID two, but position two exists.
        let bytes = edit_part(&connector_with_group(), SLIDE, |xml| {
            xml.replace(
                r#"stCxn id="8" idx="0""#,
                &format!(r#"stCxn id="{start}" idx="1""#),
            )
            .replace(r#"endCxn id="9""#, r#"endCxn id="50""#)
        });
        for file in owners(&bytes) {
            let from = value(&file, path, "startShape").unwrap();
            let to = value(&file, path, "endShape").unwrap();
            assert_eq!(from, start.to_string());
            assert_eq!(to, "50");
            let before = file.to_bytes().unwrap();
            if start == 2 {
                for err in [
                    file.set(path, props! {Key::wire("to") => 2}).unwrap_err(),
                    file.set(path, props! {Key::wire("from") => 8, Key::wire("to") => 2})
                        .unwrap_err(),
                ] {
                    assert_eq!(err.code(), Code::InvalidValue);
                    assert_eq!(err.property_wire(), Some("to"));
                }
                for err in [
                    file.set(path, props! {Key::wire("fromIdx") => 2})
                        .unwrap_err(),
                    file.set(
                        path,
                        props! {Key::wire("from") => 2, Key::wire("fromIdx") => 2},
                    )
                    .unwrap_err(),
                ] {
                    assert_eq!(err.code(), Code::InvalidValue);
                    assert_eq!(err.property_wire(), Some("fromIdx"));
                    assert!(err.message().contains("missing"), "{err}");
                }
            }
            let same = file
                .set(
                    path,
                    props! {Key::wire("from") => from.as_str(), Key::wire("to") => to.as_str()},
                )
                .unwrap();
            assert!(same.to_bytes().unwrap() == before);
            let changed = file.set(path, props!{Key::wire("from") => from.as_str(), Key::wire("fromIdx") => 1, Key::wire("to") => to.as_str(), Key::wire("toIdx") => 3}).unwrap();
            assert_eq!(value(&changed, path, "startShape"), Some(from));
            assert_eq!(value(&changed, path, "startIdx").as_deref(), Some("1"));
            assert_eq!(value(&changed, path, "endShape"), Some(to));
            assert_eq!(value(&changed, path, "endIdx").as_deref(), Some("3"));
        }
    }
}

#[test]
fn connector_ids_take_priority_over_positions_and_reapply_exactly() {
    let bytes = edit_part(
        &fixture("ooxml/pptx/connectorConnection.pptx"),
        SLIDE,
        |xml| {
            // The connector comes first, then IDs 3 and 2 in positions 2 and 3.
            xml.replace(r#"id="8""#, r#"id="3""#)
                .replace(r#"id="9""#, r#"id="2""#)
        },
    );
    let path = "/slide[1]/connector[1]";
    for file in owners(&bytes) {
        let start = value(&file, path, "startShape").unwrap();
        let end = value(&file, path, "endShape").unwrap();
        assert_eq!((&*start, &*end), ("3", "2"));
        let before = file.to_bytes().unwrap();
        let again = file
            .set(
                path,
                props! {Key::wire("from") => start.as_str(), Key::wire("to") => end.as_str()},
            )
            .unwrap();
        assert!(again.to_bytes().unwrap() == before);
        let changed = file
            .set(path, props! {Key::wire("from") => 2, Key::wire("to") => 3})
            .unwrap();
        assert_eq!(value(&changed, path, "startShape").as_deref(), Some("2"));
        assert_eq!(value(&changed, path, "endShape").as_deref(), Some("3"));
        let err = file
            .set(path, props! { Key::wire("from") => 2 })
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("from"));
        assert!(err.message().contains("same drawing"));
        let err = file
            .add(
                "/slide[1]",
                NewNode::wire("connector")
                    .prop(Key::wire("from"), 3)
                    .prop(Key::wire("to"), SHAPE),
            )
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("to"));
        assert!(err.message().contains("same drawing"));
        let added = file.add("/slide[1]", NewNode::wire("connector")).unwrap();
        for key in ["fromIdx", "toIdx"] {
            let err = added
                .file
                .set("/slide[1]/connector[2]", props! {Key::wire(key) => 0})
                .unwrap_err();
            assert_eq!(err.property_wire(), Some(key));
            assert!(err.message().contains("not attached"));
        }
    }
}

#[test]
fn connector_add_draws_between_sites_or_facing_edges() {
    let bytes = edit_part(
        &fixture("ooxml/pptx/connectorConnection.pptx"),
        SLIDE,
        |xml| {
            xml.replace(
                r#"<a:off x="3391270" y="2095130"/>"#,
                r#"<a:off x="100" y="100"/>"#,
            )
            .replace(
                r#"<a:off x="7176119" y="3289176"/>"#,
                r#"<a:off x="900" y="300"/>"#,
            )
            .replace(
                r#"<a:ext cx="1189608" cy="985421"/>"#,
                r#"<a:ext cx="200" cy="100"/>"#,
            )
        },
    );
    let path = "/slide[1]/connector[2]";
    let add = |file: &File, node| {
        let added = file.add("/slide[1]", node).unwrap();
        open_bytes(added.file.to_bytes().unwrap()).unwrap()
    };
    let connector = || NewNode::wire("connector");
    for file in owners(&bytes) {
        // From the bottom of the second rectangle to the top of the first.
        let reverse = add(
            &file,
            connector()
                .prop(Key::wire("from"), 9)
                .prop(Key::wire("to"), 8)
                .prop(Key::wire("fromIdx"), 2)
                .prop(Key::wire("toIdx"), 0),
        );
        assert!(
            slide_xml(&reverse).contains(r#"<a:off x="200" y="100"/><a:ext cx="800" cy="300"/>"#)
        );
        for key in ["flipH", "flipV"] {
            assert_eq!(value(&reverse, path, key).as_deref(), Some("true"));
        }
        // Unknown site indices use the same facing-edge fallback as omitted ones.
        let forward = add(
            &file,
            connector()
                .prop(Key::wire("from"), 8)
                .prop(Key::wire("to"), 9)
                .prop(Key::wire("toIdx"), 99),
        );
        assert!(
            slide_xml(&forward).contains(r#"<a:off x="300" y="150"/><a:ext cx="600" cy="200"/>"#)
        );
        assert_eq!(value(&forward, path, "startIdx").as_deref(), Some("3"));
        assert_eq!(value(&forward, path, "endIdx").as_deref(), Some("99"));
        let partial = add(
            &file,
            connector()
                .prop(Key::wire("from"), 9)
                .prop(Key::wire("to"), 8)
                .prop(Key::wire("x"), "7emu"),
        );
        assert!(
            slide_xml(&partial).contains(r#"<a:off x="7" y="150"/><a:ext cx="600" cy="200"/>"#)
        );
        for (key, expected) in [
            ("startIdx", "1"),
            ("endIdx", "3"),
            ("flipH", "true"),
            ("flipV", "true"),
        ] {
            assert_eq!(
                value(&partial, path, key).as_deref(),
                Some(expected),
                "{key}"
            );
        }
        // Rotating the first rectangle makes its top site face right.
        // The flipped second rectangle presents its right site on the left.
        let transformed = file
            .set(SHAPE, props! {Key::wire("rotation") => 90})
            .unwrap()
            .set("/slide[1]/shape[2]", props! {Key::wire("flipH") => true})
            .unwrap();
        let automatic = add(
            &transformed,
            connector()
                .prop(Key::wire("from"), 8)
                .prop(Key::wire("to"), 9),
        );
        assert!(
            slide_xml(&automatic).contains(r#"<a:off x="250" y="150"/><a:ext cx="650" cy="200"/>"#)
        );
        assert_eq!(value(&automatic, path, "startIdx").as_deref(), Some("0"));
        assert_eq!(value(&automatic, path, "endIdx").as_deref(), Some("3"));
        let err = file
            .add(
                "/slide[1]",
                connector()
                    .prop(Key::wire("to"), 8)
                    .prop(Key::wire("x"), "7emu"),
            )
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("to"));
        assert!(err.message().contains("explicit bounds"));
        for key in ["from", "to"] {
            let err = file
                .add("/slide[1]", connector().prop(Key::wire(key), 8))
                .unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
            assert_eq!(err.property_wire(), Some(key));
            assert!(err.message().contains("explicit bounds"));
        }
        let fixed = add(
            &file,
            connector()
                .prop(Key::wire("from"), 8)
                .prop(Key::wire("x"), "10emu")
                .prop(Key::wire("y"), "20emu")
                .prop(Key::wire("width"), "80emu")
                .prop(Key::wire("height"), "0emu"),
        );
        assert!(slide_xml(&fixed).contains(r#"<a:off x="10" y="20"/><a:ext cx="80" cy="0"/>"#));
    }
}

#[test]
fn shape_paints_and_effects_round_trip_and_undo() {
    use litchi_ops::PropValue::Null;
    let properties = [
        ("gradient", "linear;FF0000;0000FF;45"),
        ("opacity", "0.625"),
        ("lineGradient", "FF0000@0,00FF00@30,0000FF@100,angle=90deg"),
        ("lineOpacity", "0.25"),
        ("innerShadow", "#FF0000-4-45-3-60"),
        ("shadow", "#000000-4-45-3-40"),
        ("glow", "#4472C4BF-8-75"),
        ("reflection", "half"),
        ("softEdge", "2pt"),
    ];
    for file in owners(&fixture(SHAPES)) {
        let mut node = NewNode::wire("shape")
            .prop(Key::wire("width"), "2in")
            .prop(Key::wire("height"), "1in")
            .prop(Key::wire("geometry"), "rect")
            .prop(Key::wire("lineDash"), "dash");
        for (key, v) in properties.into_iter().rev() {
            node = node.prop(Key::wire(key), v);
        }
        let added = file.add("/slide[1]", node).unwrap();
        let path = added.path.to_string();
        let before = added.file.to_bytes().unwrap();
        let saved = open_bytes(before.clone()).unwrap();
        for (key, v) in properties {
            assert_eq!(value(&saved, &path, key).as_deref(), Some(v), "{key}");
            assert_reapply(&before, &path, key);
        }
        let edit = saved
            .edit(|e| {
                e.set(
                    path.as_str(),
                    props! {
                        Key::wire("pattern")=>"diagBrick:FF0000:FFFFFF",
                        Key::wire("glow")=>Null, Key::wire("lineGradient")=>Null,
                    },
                )
            })
            .unwrap();
        let after = edit.file();
        assert_eq!(
            value(after, &path, "pattern").as_deref(),
            Some("diagBrick:#FF0000:#FFFFFF")
        );
        for key in ["gradient", "glow", "lineGradient", "lineOpacity"] {
            assert_eq!(value(after, &path, key), None);
        }
        assert_eq!(value(after, &path, "lineDash").as_deref(), Some("dash"));
        assert_eq!(value(after, &path, "reflection").as_deref(), Some("half"));
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn shape_effect_edits_preserve_siblings_and_direct_colors() {
    use litchi_ops::PropValue::Null;
    let before = r#"<a:solidFill><a:schemeClr val="accent1"><a:tint val="12000"/></a:schemeClr></a:solidFill><a:effectLst><a:blur rad='47'/><!--retain--><a:softEdge rad="25400"/></a:effectLst><a:scene3d/><a:extLst><a:ext uri='u'><x:glow xmlns:x="urn:other"/></a:ext></a:extLst>"#;
    let input = edit_part(&fixture(SHAPES), SLIDE, |s| {
        replace(s, "<a:noFill/>", before)
    });
    for file in owners(&input) {
        assert_eq!(value(&file, SHAPE, "glow"), None);
        let line_only = file
            .set(SHAPE, props! {Key::wire("line")=>"FF0000:2pt:solid"})
            .unwrap();
        let edited = file
            .set(
                SHAPE,
                props! {
                    Key::wire("glow") => "true",
                    Key::wire("opacity") => 0.5,
                    Key::wire("line") => "FF0000:2pt:solid",
                    Key::wire("lineOpacity") => 0.25
                },
            )
            .unwrap();
        assert_eq!(value(&edited, SHAPE, "opacity").as_deref(), Some("0.5"));
        assert_eq!(
            value(&edited, SHAPE, "lineOpacity").as_deref(),
            Some("0.25")
        );
        let cleared = edited
            .set(
                SHAPE,
                props! {
                    Key::wire("glow") => Null,
                    Key::wire("opacity") => Null,
                    Key::wire("lineOpacity") => Null,
                    Key::wire("gradient") => Null
                },
            )
            .unwrap();
        let xml = slide_xml(&cleared);
        assert!(xml.contains(before.split("<a:effectLst>").next().unwrap()));
        assert_eq!(xml, slide_xml(&line_only));
        if matches!(file, File::Pptx(ref pptx) if pptx.is_source_backed()) {
            assert!(xml.contains(&before[before.find("<a:effectLst>").unwrap()..]));
        }
        assert_eq!(value(&cleared, SHAPE, "line").as_deref(), Some("#FF0000"));
        assert_eq!(value(&cleared, SHAPE, "opacity"), None);
    }
    let dag = edit_part(&fixture(SHAPES), SLIDE, |s| {
        replace(s, "<a:noFill/>", "<a:effectDag/>")
    });
    for file in owners(&dag) {
        for v in [Null, "true".into()] {
            assert_eq!(
                file.set(SHAPE, props! {Key::wire("shadow")=>v})
                    .unwrap_err()
                    .code(),
                Code::UnsupportedProperty
            );
        }
        assert_eq!(file.to_bytes().unwrap(), dag);
    }
}

fn painted_shape(paint: &str) -> File {
    use litchi_core::FileFormat;
    let file = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file;
    let bytes = edit_part(&file.to_bytes().unwrap(), SLIDE, |xml| {
        replace(
            xml,
            "</p:spTree>",
            &format!(
                concat!(
                    r#"<p:sp><p:nvSpPr><p:cNvPr id="901" name="Sample"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>"#,
                    r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm>"#,
                    r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{}</p:spPr></p:sp></p:spTree>"#
                ),
                paint
            ),
        )
    });
    open_bytes(bytes).unwrap()
}

#[test]
fn shape_warnings_skip_only_the_refused_key() {
    use litchi_ops::{
        BatchItem, Props,
        batch::{Options, Unsupported},
    };
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (xml, key, other) in [
        ("", "opacity", "line"),
        ("<a:noFill/>", "opacity", "line"),
        ("<a:grpFill/>", "opacity", "line"),
        ("", "lineOpacity", "fill"),
        ("<a:effectDag/>", "shadow", "fill"),
        ("<a:effectDag/>", "glow", "fill"),
    ] {
        let file = painted_shape(xml);
        let mut item = BatchItem::new("set");
        item.path = Some(SHAPE.into());
        item.props = Some(Props::from_wire([
            (
                key,
                if key.ends_with("pacity") {
                    "0.5"
                } else {
                    "true"
                },
            ),
            (other, "FF0000"),
        ]));
        let err = file.apply(&item).unwrap_err();
        assert_eq!(err.property_wire(), Some(key));
        let saved = file.apply_with(&item, &warn).unwrap();
        assert_eq!(saved.value().warnings.len(), 1);
        assert_eq!(saved.value().warnings[0].property_wire(), Some(key));
        assert_eq!(
            value(saved.file(), SHAPE, other).as_deref(),
            Some("#FF0000")
        );
    }
}

fn replay_paint(source: &File, lossy: bool) -> File {
    let dump = source.dump().unwrap();
    let count = dump
        .warnings()
        .iter()
        .filter(|w| w.message().contains("shape paint"))
        .count();
    assert_eq!(count, usize::from(lossy), "{:?}", dump.warnings());
    let new = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    new.batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .unwrap()
        .file()
        .clone()
}

#[test]
fn direct_shape_values_replay_even_at_unusual_positions_and_radii() {
    for (xml, key, expected) in [
        (
            r#"<a:gradFill><a:gsLst><a:gs pos="100000"><a:prstClr val="red"/></a:gs><a:gs pos="0"><a:srgbClr val="00FF00"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>"#,
            "gradient",
            "FF0000@100,00FF00@0,angle=90deg",
        ),
        (
            r#"<a:effectLst><a:outerShdw blurRad="25400000" dir="21599999" dist="5" rotWithShape="0"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>"#,
            "shadow",
            "#FF0000-2000-359.99998-0.00039-100",
        ),
        (
            r#"<a:effectLst><a:softEdge rad="99999999"/></a:effectLst>"#,
            "softEdge",
            "7874.01567pt",
        ),
        (
            r#"<a:effectLst><a:outerShdw rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw></a:effectLst>"#,
            "shadow",
            "#000000-0-0-0-40",
        ),
        (
            r#"<a:effectLst><a:glow rad="12700"><a:sysClr val="windowText" lastClr="112233"/></a:glow></a:effectLst>"#,
            "glow",
            "#112233FF-1-100",
        ),
    ] {
        let file = painted_shape(xml);
        assert_eq!(value(&file, SHAPE, key).as_deref(), Some(expected), "{xml}");
        assert_reapply(&file.to_bytes().unwrap(), SHAPE, key);
        let after = replay_paint(&file, false);
        assert_eq!(value(&after, SHAPE, key).as_deref(), Some(expected));
    }
}

#[test]
fn dump_omits_opacity_without_a_replayable_paint() {
    for base in [
        r#"scrgbClr r="0" g="0" b="0""#,
        r#"hslClr hue="0" sat="0" lum="0""#,
    ] {
        let name = base.split_whitespace().next().unwrap();
        let fill =
            format!(r#"<a:solidFill><a:{base}><a:alpha val="40000"/></a:{name}></a:solidFill>"#);
        for (xml, key) in [
            (fill.clone(), "opacity"),
            (format!("<a:ln>{fill}</a:ln>"), "lineOpacity"),
        ] {
            let file = painted_shape(&xml);
            assert_eq!(value(&file, SHAPE, key), None);
            assert_eq!(value(&replay_paint(&file, true), SHAPE, key), None);
        }
    }
}

#[test]
fn a_partial_shape_projection_never_proves_an_edit_is_done() {
    let stops = r#"<a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"/></a:gs><a:gs pos="100000"><a:schemeClr val="accent2"/></a:gs></a:gsLst>"#;
    let gradient = format!(r#"<a:gradFill>{stops}<a:lin ang="2700000" scaled="1"/></a:gradFill>"#);
    for xml in [
        gradient.replace(
            r#"val="accent1"/>"#,
            r#"val="accent1"><a:lumMod val="50000"/></a:schemeClr>"#,
        ),
        gradient.replace(
            r#"val="accent1"/>"#,
            r#"val="accent1"><a:alpha val="20000"/></a:schemeClr>"#,
        ),
        gradient.replace("2700000", "2730000"),
        gradient.replace(r#"scaled="1""#, r#"scaled="0""#),
        format!(r#"<a:gradFill>{stops}<a:path path="circle"/></a:gradFill>"#),
    ] {
        let file = painted_shape(&xml);
        assert_eq!(value(&file, SHAPE, "gradient"), None);
        assert_eq!(value(&replay_paint(&file, true), SHAPE, "gradient"), None);
        let saved=file.set(SHAPE,props!{Key::wire("gradient")=>"linear;accent1;accent2;45",Key::wire("opacity")=>0.5}).unwrap();
        assert_eq!(
            value(&saved, SHAPE, "gradient").as_deref(),
            Some("linear;accent1;accent2;45")
        );
        assert_eq!(value(&saved, SHAPE, "opacity").as_deref(), Some("0.5"));
    }
    let file = painted_shape(
        r#"<a:effectLst><a:outerShdw sx="50000"><a:srgbClr val="000000"/></a:outerShdw><a:reflection endPos="35000"/></a:effectLst>"#,
    );
    let replay = replay_paint(&file, true);
    for key in ["shadow", "reflection"] {
        assert_eq!(value(&replay, SHAPE, key), None);
    }
    let saved = file
        .set(
            SHAPE,
            props! {Key::wire("shadow")=>"000000-0-0-0-100",Key::wire("reflection")=>"tight"},
        )
        .unwrap();
    assert!(!slide_xml(&saved).contains("sx=\"50000\""));
    assert_eq!(value(&saved, SHAPE, "reflection").as_deref(), Some("tight"));
}

#[test]
fn changing_the_paint_keeps_a_requested_opacity_even_when_it_was_already_set() {
    let file = painted_shape("")
        .set(
            SHAPE,
            props! {Key::wire("gradient")=>"FFF;000;111",Key::wire("opacity")=>0.5},
        )
        .unwrap();
    assert_eq!(
        value(&file, SHAPE, "gradient").as_deref(),
        Some("linear;FFFFFF;000000;111111;0")
    );
    let saved=file.set(SHAPE,props!{Key::wire("fill")=>"FF0000",Key::wire("gradient")=>"none",Key::wire("opacity")=>0.5}).unwrap();
    assert_eq!(value(&saved, SHAPE, "opacity").as_deref(), Some("0.5"));
    assert_eq!(value(&saved, SHAPE, "gradient"), None);
}

#[test]
fn warning_mode_preserves_other_assignments_for_unsupported_shape_styles() {
    use litchi_ops::{
        BatchItem, Props,
        batch::{Options, Unsupported},
    };
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, raw) in [
        ("opacity", "50"),
        ("shadow", "bogus"),
        ("line.gradient", "radial:FF0000-0000FF"),
        ("gradient", "red-blue"),
        ("pattern", "pct10"),
    ] {
        for add in [true, false] {
            let file = painted_shape("");
            let mut item = BatchItem::new(if add { "add" } else { "set" });
            if add {
                item.kind = Some("shape".into());
                item.parent = Some("/slide[1]".into());
            } else {
                item.path = Some(SHAPE.into());
            }
            item.props = Some(Props::from_wire([
                ("fill", "FF0000"),
                ("width", "1in"),
                ("height", "1in"),
                (key, raw),
            ]));
            assert!(file.apply(&item).is_err());
            let result = file
                .apply_with(&item, &warn)
                .unwrap_or_else(|err| panic!("add {add} {key} {err}"));
            assert_eq!(result.value().warnings[0].property_wire(), Some(key));
            let path = if add { "/slide[1]/shape[2]" } else { SHAPE };
            assert_eq!(
                value(result.file(), path, "fill").as_deref(),
                Some("#FF0000")
            );
            file.batch_with([item], &warn).unwrap();
        }
    }
}
