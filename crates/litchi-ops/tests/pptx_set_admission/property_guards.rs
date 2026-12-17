//! An assignment must have one visible owner and preserve opaque markup.
use super::*;
use litchi_ops::PropValue;

const RPR: &str = r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#;
const MARKER: &str = r#"<v:keep xmlns:v="urn:vendor">KEEP</v:keep>"#;

fn variant(needle: &str, replacement: &str) -> Vec<u8> {
    rewrite(&fixture("ooxml/pptx/shapes.pptx"), |name, xml| {
        (name == "ppt/slides/slide1.xml").then(|| {
            assert!(xml.contains(needle));
            xml.replacen(needle, replacement, 1)
        })
    })
}

pub(super) fn refused(bytes: &[u8], path: &str, fields: Props<'_>, code: Code) {
    for file in owners(bytes) {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(fields.clone());
        for error in [
            file.set(path, fields.clone()).err(),
            file.batch([item], BatchMode::Atomic).err(),
            file.edit(|edit| edit.set(path, fields.clone())).err(),
        ] {
            assert_eq!(
                error.as_ref().map(|e| e.code()),
                Some(code),
                "{path} {fields:?}: {:?}",
                error.as_ref().map(|e| e.to_string())
            );
        }
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn singleton_property_blocks_cannot_shadow_one_another() {
    for uri in [
        "http://schemas.openxmlformats.org/drawingml/2006/ma&#105;n",
        "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n",
        "urn:vendor",
        "http://schemas.openxmlformats.org/drawingml/2006/main",
    ] {
        for first in [false, true] {
            let pair = |decoy: String, visible: &str| {
                if first {
                    format!("{decoy}{visible}")
                } else {
                    format!("{visible}{decoy}")
                }
            };
            let run = variant(
                RPR,
                &pair(
                    format!(
                        r#"<f:rPr xmlns:f="{uri}" lang="fr-CA"><f:ea typeface="Decoy"/></f:rPr>"#
                    ),
                    r#"<a:rPr lang="en-US"><a:ea typeface="R0"/></a:rPr>"#,
                ),
            );
            for (key, value) in [("font.ea", "NewFace"), ("lang", "de-DE")] {
                refused(
                    &run,
                    RUN,
                    Props::from_wire([(key, value)]),
                    Code::UnsupportedProperty,
                );
            }
            let blocks = pair(
                format!(r#"<f:pPr xmlns:f="{uri}"><f:buNone/></f:pPr>"#),
                r#"<a:pPr><a:buChar char="@"/></a:pPr>"#,
            );
            let para = variant("<a:p><a:r>", &format!("<a:p>{blocks}<a:r>"));
            refused(
                &para,
                SHAPE,
                Props::from_wire([("list", "numbered")]),
                Code::UnsupportedProperty,
            );
        }
    }
}

#[test]
fn replacing_a_picture_fill_in_a_mixed_cell_assignment_is_atomic() {
    let cell = variant(
        "<a:tcPr/>",
        &format!(
            r#"<a:tcPr><a:blipFill><a:blip r:embed="rId2"><a:extLst><a:ext uri="urn:custom">{MARKER}</a:ext></a:extLst></a:blip><a:stretch/></a:blipFill></a:tcPr>"#
        ),
    );
    for (key, value) in [
        ("border.left", "2pt solid 11AACC"),
        ("border.all", "2pt solid 11AACC"),
        ("textDirection", "vertical90"),
    ] {
        for fill in [PropValue::Null, "ABCDEF".into()] {
            for reverse in [false, true] {
                let mut fields = Props::new();
                if reverse {
                    fields.push(Key::wire("fill"), fill.clone());
                }
                fields.push(Key::wire(key), value);
                if !reverse {
                    fields.push(Key::wire("fill"), fill.clone());
                }
                refused(&cell, CELL, fields, Code::UnsupportedCapability);
            }
        }
    }
}

#[test]
fn replacements_guard_all_property_families() {
    let props =
        format!("<a:p><a:pPr><a:spcBef><a:spcPts val=\"100\"/>{MARKER}</a:spcBef></a:pPr><a:r>");
    let line = format!(
        "<a:ln><a:round>{MARKER}</a:round><a:solidFill>{MARKER}</a:solidFill></a:ln></p:spPr>"
    );
    let run =
        format!(r#"<a:rPr><a:highlight><a:srgbClr val="ABCDEF"/>{MARKER}</a:highlight></a:rPr>"#);
    let body = format!("<a:spAutoFit>{MARKER}</a:spAutoFit>");
    for (needle, replacement, path, key, value) in [
        ("<a:spAutoFit/>", &body, SHAPE, "autoFit", "normal"),
        ("<a:spAutoFit/>", &body, SHAPE, "fontScale", "84%"),
        ("<a:p><a:r>", &props, SHAPE, "spaceBefore", "12pt"),
        ("</p:spPr>", &line, SHAPE, "lineJoin", "bevel"),
        ("</p:spPr>", &line, SHAPE, "line", "112233"),
        (RPR, &run, RUN, "highlight", "FF3366"),
    ] {
        refused(
            &variant(needle, replacement),
            path,
            Props::from_wire([(key, value)]),
            Code::UnsupportedCapability,
        );
    }
}

#[test]
fn recognized_children_cannot_hide_opaque_attributes_or_data() {
    let bullet = variant(
        "<a:p><a:r>",
        r#"<a:p><a:pPr><a:buFont xmlns:v="urn:vendor" typeface="A" v:save="KEEP"/></a:pPr><a:r>"#,
    );
    refused(
        &bullet,
        SHAPE,
        Props::from_wire([("list", "numbered")]),
        Code::UnsupportedCapability,
    );
    for shade in [
        r#"<a:shade val="80000" xmlns:v="urn:vendor" v:save="KEEP"/>"#,
        r#"<a:shade val="80000" extra="KEEP"/>"#,
        r#"<a:shade val="80000">KEEP</a:shade>"#,
        r#"<a:shade val="80000">&#75;EEP</a:shade>"#,
        r#"<a:shade val="80000" xmlns:q="urn:retained"/>"#,
    ] {
        let cell = variant(
            "<a:tcPr/>",
            &format!(
                r#"<a:tcPr><a:lnL w="12700"><a:solidFill><a:srgbClr val="445566">{shade}</a:srgbClr></a:solidFill></a:lnL></a:tcPr>"#
            ),
        );
        for key in ["border.left", "border.all"] {
            refused(
                &cell,
                CELL,
                Props::from_wire([(key, "2pt solid 112233")]),
                Code::UnsupportedCapability,
            );
            refused(
                &cell,
                CELL,
                Props::new().with(Key::wire(key), PropValue::Null),
                Code::UnsupportedCapability,
            );
        }
    }
}

#[test]
fn insertions_inherit_the_selected_property_block_namespace() {
    for (prefix, declaration) in [("q:", "xmlns:q"), ("", "xmlns")] {
        let binding = format!(
            r#"{declaration}="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a="urn:vendor""#
        );
        for mark in [false, true] {
            let tag = if mark { "endParaRPr" } else { "rPr" };
            let element = format!("<{prefix}{tag} {binding}/>");
            let bytes = if mark {
                let text = format!(r#"<a:r>{RPR}<a:t>Learning PPTX</a:t></a:r>"#);
                rewrite(&fixture("ooxml/pptx/shapes.pptx"), |name, xml| {
                    (name == "ppt/slides/slide1.xml").then(|| {
                        let start = xml.find(&text).unwrap();
                        let end = start + xml[start..].find("</a:p>").unwrap();
                        format!("{}{element}{}", &xml[..start], &xml[end..])
                    })
                })
            } else {
                variant(RPR, &element)
            };
            for file in owners(&bytes) {
                let changed = file
                    .set(
                        if mark { SHAPE } else { RUN },
                        props! {Key::wire("font.ea")=>"Face", Key::wire("highlight")=>"AA00FF"},
                    )
                    .unwrap();
                let mut zip =
                    zip::ZipArchive::new(Cursor::new(changed.to_bytes().unwrap())).unwrap();
                let mut xml = String::new();
                zip.by_name("ppt/slides/slide1.xml")
                    .unwrap()
                    .read_to_string(&mut xml)
                    .unwrap();
                assert!(xml.contains(&format!(r#"<{prefix}ea typeface="Face""#)));
                assert!(xml.contains(&format!(
                    r#"<{prefix}highlight><{prefix}srgbClr val="AA00FF""#
                )));
            }
        }
    }
}

#[test]
fn matching_a_shadow_property_does_not_skip_admission() {
    let bytes = variant(
        r#"<a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr>"#,
        r#"<a:bodyPr wrap="none"/><a:bodyPr wrap="square"/>"#,
    );
    refused(
        &bytes,
        SHAPE,
        Props::from_wire([("wrap", "false")]),
        Code::UnsupportedProperty,
    );
}

#[test]
fn competing_owners_are_rejected_before_decoding_the_selected_value() {
    let duplicate = r#"<f:srgbClr xmlns:f="http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n" val="112233"/>"#;
    let color = format!(r#"<a:srgbClr val="ABCDEF"/>{duplicate}"#);
    let run = variant(
        RPR,
        &format!("<a:rPr><a:highlight>{color}</a:highlight></a:rPr>"),
    );
    refused(
        &run,
        RUN,
        Props::from_wire([("highlight", "FE4455")]),
        Code::UnsupportedProperty,
    );
    let theme = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |part, xml| {
        (part == "ppt/theme/theme1.xml")
            .then(|| xml.replacen("<a:accent1>", &format!("<a:accent1>{duplicate}"), 1))
    });
    refused(
        &theme,
        "/",
        Props::from_wire([("theme.color.accent1", "FE4455")]),
        Code::UnsupportedProperty,
    );

    let group = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |part, xml| {
        (part=="ppt/slides/slide3.xml").then(||xml.replacen(
            r#"<a:off x="1524000""#,
            r#"<f:off xmlns:f="http://schemas.openxmlformats.org/drawingml/2006/ma&#105;n" x="1" y="2"/><a:off x="1524000""#,
            1))
    });
    refused(
        &group,
        "/slide[3]/group[1]",
        Props::from_wire([("x", "2in")]),
        Code::UnsupportedCapability,
    );
}

#[test]
fn a_second_nonvisual_record_cannot_redirect_a_frame_assignment() {
    let bytes = variant(
        "<p:nvSpPr>",
        r#"<p:nvSpPr><p:cNvPr id="888" name="Decoy"/>"#,
    );
    for key in ["name", "alt"] {
        refused(
            &bytes,
            SHAPE,
            Props::from_wire([(key, "Changed")]),
            Code::UnsupportedProperty,
        );
    }
}

pub(super) fn slide_xml(bytes: &[u8]) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new();
    zip.by_name("ppt/slides/slide1.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

/// Every route either refuses or leaves the decoy byte for byte unchanged.
fn decoy_survives(bytes: &[u8], path: &str, fields: Props<'_>, decoy: &str) {
    for file in owners(bytes) {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(fields.clone());
        for edited in [
            file.set(path, fields.clone()),
            file.batch([item.clone()], BatchMode::Atomic)
                .map(|commit| commit.into_file()),
            file.edit(|edit| edit.set(path, fields.clone()))
                .map(|commit| commit.into_file()),
        ]
        .into_iter()
        .flatten()
        {
            let xml = slide_xml(&edited.to_bytes().unwrap());
            assert!(xml.contains(decoy), "{path} {fields:?}: {xml}");
        }
    }
}

/// Every route either refuses or formats the run `decoy` bold: a reader
/// that decodes its binding sees one of the paragraph's runs.
fn decoy_formatted(bytes: &[u8], path: &str, fields: Props<'_>, decoy: &str) {
    let open = &decoy[..decoy.find('>').unwrap() + 1];
    for file in owners(bytes) {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(fields.clone());
        for edited in [
            file.set(path, fields.clone()),
            file.batch([item.clone()], BatchMode::Atomic)
                .map(|commit| commit.into_file()),
            file.edit(|edit| edit.set(path, fields.clone()))
                .map(|commit| commit.into_file()),
        ]
        .into_iter()
        .flatten()
        {
            let xml = slide_xml(&edited.to_bytes().unwrap());
            let run = &xml[xml.find(open).unwrap()..];
            let run = &run[..run.find("OPAQUE").unwrap()];
            assert!(run.contains(r#" b="1""#), "{path} {fields:?}: {xml}");
        }
    }
}

#[test]
fn legacy_companions_resolve_paragraph_children_in_navigation_scope() {
    let cell_paragraph = |fragment: &str| {
        rewrite(&fixture("ooxml/pptx/shapes.pptx"), |name, xml| {
            (name == "ppt/slides/slide1.xml").then(|| {
                let at = xml.find("<a:tc>").unwrap();
                let at = at + xml[at..].find("<a:p>").unwrap() + "<a:p>".len();
                let mut xml = xml.to_owned();
                xml.insert_str(at, fragment);
                xml
            })
        })
    };
    for uri in [
        "urn:vendor",
        "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n",
    ] {
        for fragment in [
            format!(r#"<v:pPr xmlns:v="{uri}" marker="OPAQUE"/>"#),
            format!(r#"<v:r xmlns:v="{uri}"><a:rPr/><a:t>OPAQUE</a:t></v:r>"#),
            format!(r#"<v:r xmlns:v="{uri}"><a:t>OPAQUE</a:t></v:r>"#),
        ] {
            let shape = variant("<a:p><a:r>", &format!("<a:p>{fragment}<a:r>"));
            // A run whose binding decodes to DrawingML is formatted with the
            // others; any other decoy stays as it is.
            let check = if uri != "urn:vendor" && fragment.contains("OPAQUE</a:t></v:r>") {
                decoy_formatted
            } else {
                decoy_survives
            };
            for (legacy, value) in [("align", "center"), ("bold", "true")] {
                let check = if legacy == "bold" {
                    check
                } else {
                    decoy_survives
                };
                for (key, other) in [
                    ("wrap", "false"),
                    ("margin", "3pt"),
                    ("valign", "bottom"),
                    ("autoFit", "normal"),
                    ("textDirection", "vertical90"),
                    ("line", "A1B2C3"),
                ] {
                    check(
                        &shape,
                        SHAPE,
                        Props::from_wire([(legacy, value), (key, other)]),
                        &fragment,
                    );
                }
            }
            let cell = cell_paragraph(&fragment);
            for (legacy, value) in [("align", "center"), ("bold", "true")] {
                let check = if legacy == "bold" {
                    check
                } else {
                    decoy_survives
                };
                for (key, other) in [
                    ("textDirection", "vertical90"),
                    ("border.left", "2pt solid 11AACC"),
                ] {
                    check(
                        &cell,
                        CELL,
                        Props::from_wire([(legacy, value), (key, other)]),
                        &fragment,
                    );
                }
            }
        }
    }
}

#[test]
fn picture_replacement_targets_the_displayed_blip() {
    use std::fmt::Write as _;
    let mut cases = Vec::new();
    for (prefix, attr) in [("v", "r"), ("a", "r"), ("v", "v")] {
        for reference in ["rId2", "rId&#50;", "rId&#x32;"] {
            let mut extension = String::new();
            write!(
                extension,
                r#"<{prefix}:blip xmlns:v="urn:vendor-data" {attr}:embed="{reference}"/>"#
            )
            .unwrap();
            cases.push(variant(
                r#"<p:cNvPr id="2" name="Picture 1"/>"#,
                &format!(
                    r#"<p:cNvPr id="2" name="Picture 1"><a:extLst><a:ext uri="urn:sample">{extension}</a:ext></a:extLst></p:cNvPr>"#
                ),
            ));
        }
    }
    cases.push(variant(r#"r:embed="rId2""#, r#"r:embed="rId&#50;""#));
    for bytes in cases {
        let before = slide_xml(&bytes);
        let extension = before
            .find("<a:extLst>")
            .map(|start| before[start..before.find("</a:extLst>").unwrap()].to_owned());
        for file in owners(&bytes) {
            let edited = file
                .set(PICTURE, Props::from_wire([("src", PICTURE_DATA)]))
                .unwrap();
            let xml = slide_xml(&edited.to_bytes().unwrap());
            let fill = &xml[xml.find("<p:blipFill>").unwrap()..];
            let embed = &fill[fill.find("r:embed=\"").unwrap() + 9..];
            let embed = &embed[..embed.find('"').unwrap()];
            assert!(!["rId2", "rId&#50;"].contains(&embed), "{xml}");
            if let Some(extension) = &extension {
                // The extension keeps its original (equivalent) reference.
                let after = &xml[xml.find("<a:extLst>").unwrap()..];
                let after = &after[..after.find("</a:extLst>").unwrap()];
                assert_eq!(
                    after
                        .replace("rId&#50;", "rId2")
                        .replace("rId&#x32;", "rId2"),
                    extension
                        .replace("rId&#50;", "rId2")
                        .replace("rId&#x32;", "rId2")
                );
            }
        }
    }
}

#[test]
fn search_formatting_refuses_text_without_a_decoded_offset_map() {
    for replacement in [
        "<a:t>Le<!--keep-->arning PPTX</a:t>",
        "<a:t>Le<?keep x?>arning PPTX</a:t>",
        "<a:t>Le\r\narning PPTX</a:t>",
        r#"<f:t xmlns:f="urn:settings">KEEP</f:t><a:t>Learning PPTX</a:t>"#,
        r#"<f:t xmlns:f="http://schemas.openxmlformats.org/drawingml/2006/ma&#105;n">KEEP</f:t><a:t>Learning PPTX</a:t>"#,
    ] {
        let bytes = variant("<a:t>Learning PPTX</a:t>", replacement);
        for target in ["Le", "PPTX", "arn"] {
            for (key, value) in [("font.ea", "NewFace"), ("bold", "true")] {
                for file in owners(&bytes) {
                    let result =
                        file.set(SHAPE, Props::from_wire([("find", target), (key, value)]));
                    assert!(result.is_err(), "{replacement} {target} {key}");
                    assert!(file.to_bytes().unwrap() == bytes);
                }
            }
        }
    }
    // A character data section is decoded text with offsets of its own.
    let bytes = variant(
        "<a:t>Learning PPTX</a:t>",
        "<a:t>Le<![CDATA[arning]]> PPTX</a:t>",
    );
    let [lazy, eager] = <[File; 2]>::try_from(owners(&bytes).collect::<Vec<_>>()).unwrap();
    // The eagerly read slide does not accept character data sections.
    assert_eq!(
        eager
            .set(SHAPE, Props::from_wire([("find", "arn"), ("bold", "true")]))
            .err()
            .map(|error| error.code()),
        Some(Code::CorruptFile)
    );
    {
        let edited = lazy
            .set(SHAPE, Props::from_wire([("find", "arn"), ("bold", "true")]))
            .unwrap();
        let xml = slide_xml(&edited.to_bytes().unwrap());
        assert!(xml.contains(">Le</a:t>"), "{xml}");
        assert!(xml.contains(r#" b="1"/><a:t>arn</a:t>"#), "{xml}");
        assert!(xml.contains(">ing PPTX</a:t>"), "{xml}");
    }
    // Ordinary character references decode to the searched text.
    let bytes = variant("<a:t>Learning PPTX</a:t>", "<a:t>Le&#97;rning PPTX</a:t>");
    for file in owners(&bytes) {
        let edited = file
            .set(
                SHAPE,
                Props::from_wire([("find", "PPTX"), ("font.ea", "NewFace")]),
            )
            .unwrap();
        let xml = slide_xml(&edited.to_bytes().unwrap());
        assert!(
            xml.contains(r#"<a:ea typeface="NewFace"/></a:rPr><a:t>PPTX</a:t>"#),
            "{xml}"
        );
        assert!(xml.contains("<a:t>Learning </a:t>"), "{xml}");
    }
}

#[test]
fn ordinary_gradient_pattern_and_picture_bullet_values_are_replaceable() {
    let shape_line = |line: &str| {
        variant(
            "<a:noFill/></p:spPr>",
            &format!("<a:noFill/>{line}</p:spPr>"),
        )
    };
    for line in [
        r#"<a:ln w="12700"><a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"><a:tint val="66000"/><a:satMod val="160000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:ln>"#,
        r#"<a:ln><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path><a:tileRect/></a:gradFill></a:ln>"#,
        r#"<a:ln><a:pattFill prst="pct80"><a:fgClr><a:srgbClr val="CCECFF"/></a:fgClr><a:bgClr><a:schemeClr val="bg1"/></a:bgClr></a:pattFill></a:ln>"#,
    ] {
        let bytes = shape_line(line);
        for file in owners(&bytes) {
            let edited = file
                .set(SHAPE, Props::from_wire([("line", "A123C4")]))
                .unwrap();
            let xml = slide_xml(&edited.to_bytes().unwrap());
            assert!(xml.contains(r#"<a:solidFill><a:srgbClr val="A123C4"/></a:solidFill>"#));
        }
    }
    // An extension of the gradient remains opaque.
    let bytes = shape_line(
        r#"<a:ln><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs></a:gsLst><a:extLst><a:ext uri="urn:x"><v:keep xmlns:v="urn:vendor">KEEP</v:keep></a:ext></a:extLst></a:gradFill></a:ln>"#,
    );
    refused(
        &bytes,
        SHAPE,
        Props::from_wire([("line", "A123C4")]),
        Code::UnsupportedCapability,
    );
    let bullet = |blip: &str| {
        variant(
            "<a:p><a:r>",
            &format!(
                r#"<a:p><a:pPr xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:buBlip>{blip}</a:buBlip></a:pPr><a:r>"#
            ),
        )
    };
    let compressed = ["email", "screen", "print", "hqprint", "none"]
        .map(|state| format!(r#"<a:blip r:embed="rId2" cstate="{state}"/>"#));
    // A character reference spells the same compression state.
    let encoded = [
        "&#101;mail",
        "scr&#x65;en",
        "&#112;rint",
        "hqprin&#116;",
        "n&#111;ne",
    ]
    .map(|state| format!(r#"<a:blip r:embed="rId2" cstate="{state}"/>"#));
    for blip in [
        r#"<a:blip r:embed="rId2"/>"#,
        r#"<a:blip rel:embed="rId2"/>"#,
    ]
    .into_iter()
    .chain(compressed.iter().map(String::as_str))
    .chain(encoded.iter().map(String::as_str))
    {
        let bytes = bullet(blip);
        for file in owners(&bytes) {
            let edited = file
                .set(SHAPE, Props::from_wire([("list", "numbered")]))
                .unwrap();
            let xml = slide_xml(&edited.to_bytes().unwrap());
            assert!(
                !xml.contains("buBlip") && xml.contains("buAutoNum"),
                "{xml}"
            );
        }
    }
    // A namesake attribute in another namespace is not a relationship, and
    // an undefined compression state is not an ordinary picture value.
    for blip in [
        r#"<a:blip xmlns:v="urn:vendor" v:embed="rId2"/>"#,
        r#"<a:blip r:embed="rId2" cstate="vendor"/>"#,
    ] {
        refused(
            &bullet(blip),
            SHAPE,
            Props::from_wire([("list", "numbered")]),
            Code::UnsupportedCapability,
        );
    }
}

#[test]
fn search_formatting_with_replacement_checks_the_original_text() {
    let bytes = variant(
        "<a:t>Learning PPTX</a:t>",
        "<a:t>Le<!--KEEP-->arning PPTX</a:t>",
    );
    for format in [
        ("font.ea", "NewFace"),
        ("bold", "true"),
        ("highlight", "FFFF00"),
    ] {
        // An empty replacement formats nothing but still replaces the text.
        for replacement in ["ZZ", ""] {
            refused(
                &bytes,
                SHAPE,
                Props::from_wire([("find", "PPTX"), ("replace", replacement), format]),
                Code::UnsupportedCapability,
            );
        }
    }
    // Formatting alone splits nothing it cannot keep, and a plain
    // replacement still rewrites the matching run's text.
    refused(
        &bytes,
        SHAPE,
        Props::from_wire([("find", "PPTX"), ("font.ea", "NewFace")]),
        Code::UnsupportedCapability,
    );
    for file in owners(&bytes) {
        let edited = file
            .set(
                SHAPE,
                Props::from_wire([("find", "PPTX"), ("replace", "ZZ")]),
            )
            .unwrap();
        assert!(slide_xml(&edited.to_bytes().unwrap()).contains("<a:t>Learning ZZ</a:t>"));
    }
    // Without markup the replacement and its formatting both apply.
    let plain = fixture("ooxml/pptx/shapes.pptx");
    for file in owners(&plain) {
        let edited = file
            .set(
                SHAPE,
                Props::from_wire([("find", "PPTX"), ("replace", "ZZ"), ("font.ea", "NewFace")]),
            )
            .unwrap();
        let xml = slide_xml(&edited.to_bytes().unwrap());
        assert!(
            xml.contains(r#"typeface="NewFace""#) && xml.contains(">ZZ<"),
            "{xml}"
        );
    }
}

#[test]
fn search_formatting_never_repeats_run_identities() {
    let extension = r#"<a:rPr lang="en-US" dirty="0" smtClean="0"><a:extLst><a:ext uri="urn:x"><v:keep xmlns:v="urn:vendor" xml:id="UNIQUE">KEEP</v:keep></a:ext></a:extLst></a:rPr><a:t>Learning PPTX</a:t>"#;
    let identity =
        r#"<a:rPr lang="en-US" dirty="0" smtClean="0" xml:id="UNIQUE"/><a:t>Learning PPTX</a:t>"#;
    let foreign = r#"<a:rPr lang="en-US" dirty="0" smtClean="0"><v:keep xmlns:v="urn:vendor"/></a:rPr><a:t>Learning PPTX</a:t>"#;
    for run in [extension, identity, foreign] {
        let bytes = variant(
            r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t>"#,
            run,
        );
        for format in [
            ("font.ea", "NewFace"),
            ("bold", "true"),
            ("highlight", "FFFF00"),
        ] {
            refused(
                &bytes,
                SHAPE,
                Props::from_wire([("find", "PPTX"), format]),
                Code::UnsupportedCapability,
            );
        }
    }
    // Ordinary run properties are repeated in every part of the split.
    let ordinary = variant(
        r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t>"#,
        r#"<a:rPr lang="en-US" dirty="0" smtClean="0"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Learning PPTX</a:t>"#,
    );
    for file in owners(&ordinary) {
        let edited = file
            .set(
                SHAPE,
                Props::from_wire([("find", "PPTX"), ("bold", "true")]),
            )
            .unwrap();
        let xml = slide_xml(&edited.to_bytes().unwrap());
        assert_eq!(
            xml.matches(r#"<a:latin typeface="Arial"/>"#).count(),
            2,
            "{xml}"
        );
    }
}

#[test]
fn attribute_formatting_and_text_write_a_unique_encoded_owner() {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    // An unrelated typeface under an equivalent binding stays as it is.
    for bold in ["", r#" b="1""#] {
        let bytes = variant(
            r#"<a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
            &format!(
                r#"<a:r xmlns:f="{ENCODED}"><a:rPr lang="en-US" dirty="0" smtClean="0"{bold}><f:ea typeface="KEEP"/></a:rPr>"#
            ),
        );
        for file in owners(&bytes) {
            for target in [SHAPE, RUN] {
                let edited = file
                    .set(target, Props::from_wire([("bold", "true")]))
                    .unwrap();
                let xml = slide_xml(&edited.to_bytes().unwrap());
                assert!(
                    xml.contains(r#" b="1"><f:ea typeface="KEEP"/></a:rPr>"#),
                    "{xml}"
                );
            }
        }
        // A typeface edit reads that slot: the one typeface there is
        // replaced, never repeated.
        for file in owners(&bytes) {
            let edited = file
                .set(SHAPE, Props::from_wire([("font.ea", "NewFace")]))
                .unwrap();
            let xml = slide_xml(&edited.to_bytes().unwrap());
            assert!(!xml.contains("KEEP"), "{xml}");
            assert_eq!(xml.matches(r#"ea typeface="NewFace""#).count(), 1, "{xml}");
        }
    }
    // The only text element of a run is its text, whatever its binding.
    let bytes = variant(
        "<a:t>Learning PPTX</a:t>",
        &format!(r#"<f:t xmlns:f="{ENCODED}">Learning PPTX</f:t>"#),
    );
    for file in owners(&bytes) {
        let edited = file
            .set(RUN, Props::from_wire([("text", "Review")]))
            .unwrap();
        let xml = slide_xml(&edited.to_bytes().unwrap());
        assert!(
            xml.contains(&format!(r#"<f:t xmlns:f="{ENCODED}">Review</f:t>"#)),
            "{xml}"
        );
    }
    // A second text element competes with it.
    let bytes = variant(
        "<a:t>Learning PPTX</a:t>",
        &format!(r#"<a:t>Learning PPTX</a:t><f:t xmlns:f="{ENCODED}">X</f:t>"#),
    );
    refused(
        &bytes,
        RUN,
        Props::from_wire([("text", "Review")]),
        Code::UnsupportedProperty,
    );
}

#[test]
fn paragraph_and_run_edits_reach_markup_bound_through_a_reference() {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    const PARAGRAPH: &str = "/slide[1]/shape[1]/paragraph[1]";
    // The first paragraph is bound through the text body's declaration.
    let declared = variant(
        r#"<p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t></a:r><a:endParaRPr lang="en-US" dirty="0"/></a:p>"#,
        &format!(
            r#"<p:txBody xmlns:q="{ENCODED}"><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><q:p><q:pPr algn="ctr"/><q:r><q:rPr lang="fr-FR" b="1"/><q:t>One</q:t></q:r><q:endParaRPr lang="ja-JP"/></q:p><a:p><a:r><a:rPr lang="de-DE"/><a:t>Two</a:t></a:r></a:p>"#
        ),
    );
    for (path, fields, expected) in [
        (
            PARAGRAPH,
            [("text", "A\nB")],
            r#"<q:p><q:pPr algn="ctr"/><q:r><q:rPr lang="fr-FR" b="1"/><q:t>A</q:t></q:r><q:br><q:rPr lang="fr-FR" b="1"/></q:br><q:r><q:rPr lang="fr-FR" b="1"/><q:t>B</q:t></q:r><q:endParaRPr lang="ja-JP"/></q:p>"#,
        ),
        (
            RUN,
            [("italic", "true")],
            r#"<q:r><q:rPr lang="fr-FR" b="1" i="1"/><q:t>One</q:t></q:r>"#,
        ),
    ] {
        for file in owners(&declared) {
            let edited = file.set(path, Props::from_wire(fields)).unwrap();
            let xml = slide_xml(&edited.to_bytes().unwrap());
            assert!(xml.contains(expected), "{path} {xml}");
            assert!(
                xml.contains(&format!(r#"<p:txBody xmlns:q="{ENCODED}">"#)),
                "{xml}"
            );
        }
    }
    // A run bound through its own declaration is the paragraph's first run.
    let own = variant(
        r#"<a:p><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t></a:r>"#,
        &format!(
            r#"<a:p><g:r xmlns:g="{ENCODED}"><g:rPr lang="fr-FR" sz="2200"/><g:t>Deep</g:t></g:r><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t></a:r>"#
        ),
    );
    for (path, fields, expected) in [
        (
            RUN,
            [("text", "Changed")],
            r#"<g:rPr lang="fr-FR" sz="2200"/><g:t>Changed</g:t></g:r><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t>"#,
        ),
        (
            RUN,
            [("bold", "true")],
            r#"<g:rPr lang="fr-FR" sz="2200" b="1"/><g:t>Deep</g:t></g:r><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t>"#,
        ),
        (
            PARAGRAPH,
            [("text", "Replaced")],
            r#"<a:p><a:r><g:rPr xmlns:g="http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n" lang="fr-FR" sz="2200"/><a:t>Replaced</a:t></a:r><a:endParaRPr"#,
        ),
    ] {
        for file in owners(&own) {
            let edited = file.set(path, Props::from_wire(fields)).unwrap();
            let xml = slide_xml(&edited.to_bytes().unwrap());
            assert!(xml.contains(expected), "{path} {xml}");
        }
    }
}

#[test]
fn a_reported_value_does_not_skip_runs_bound_through_a_reference() {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#105;n";
    let visible = r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t></a:r>"#;
    let hidden = |bold: &str| {
        format!(
            r#"<a:rPr lang="en-US" b="1"/><a:t>Learning PPTX</a:t></a:r><g:r xmlns:g="{ENCODED}"><g:rPr lang="fr-FR" b="{bold}"/><g:t>Hidden</g:t></g:r>"#
        )
    };
    // The visible run already has the value; the decoded one does not.
    let bytes = variant(visible, &hidden("0"));
    for file in owners(&bytes) {
        let edited = file
            .set(SHAPE, Props::from_wire([("bold", "true")]))
            .unwrap();
        let xml = slide_xml(&edited.to_bytes().unwrap());
        assert!(xml.contains(r#"<g:rPr lang="fr-FR" b="1"/>"#), "{xml}");
    }
    // When every run has it, the edit changes nothing.
    let bytes = variant(visible, &hidden("1"));
    for file in owners(&bytes) {
        let edited = file
            .set(SHAPE, Props::from_wire([("bold", "true")]))
            .unwrap();
        assert!(slide_xml(&edited.to_bytes().unwrap()) == slide_xml(&bytes));
    }
}

#[test]
fn a_reference_in_an_unrelated_declaration_keeps_reported_values_unchanged() {
    // The declaration decodes to a namespace of no text element, so the
    // reported value covers every run and reapplying it changes nothing.
    let visible =
        r#"<a:rPr xmlns:q="urn:a&amp;b" lang="en-US" b="1"/><a:t>Learning PPTX</a:t></a:r>"#;
    let bytes = variant(
        r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t></a:r>"#,
        visible,
    );
    for file in owners(&bytes) {
        let edited = file
            .set(SHAPE, Props::from_wire([("bold", "true")]))
            .unwrap();
        assert!(edited.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn declarations_outside_the_text_keep_a_reported_list_unchanged() {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    const RUN: &str =
        r#"<a:p><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t>"#;
    let numbered = r#"<a:p><a:pPr><a:buAutoNum type="arabicParenR" startAt="8"/></a:pPr><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t>"#;
    let edits: [(&str, Box<dyn Fn(String) -> String>); 9] = [
        (
            "an unused root declaration",
            Box::new(|xml: String| {
                xml.replacen("<p:sld ", &format!(r#"<p:sld xmlns:g="{ENCODED}" "#), 1)
            }),
        ),
        (
            "a declaration in another shape's cell",
            Box::new(|xml: String| {
                xml.replacen("<a:tcPr/>", &format!(r#"<g:tcPr xmlns:g="{ENCODED}"/>"#), 1)
            }),
        ),
        (
            "text that resembles a declaration",
            Box::new(|xml: String| {
                xml.replacen(
                    "<a:t>Learning PPTX</a:t>",
                    r#"<a:t>Alpha &amp; xmlns="a&amp;b"</a:t>"#,
                    1,
                )
            }),
        ),
        (
            "an unused declaration on the shape",
            Box::new(|xml: String| {
                xml.replacen("<p:sp>", &format!(r#"<p:sp xmlns:g="{ENCODED}">"#), 1)
            }),
        ),
        (
            "an extension of the body properties",
            Box::new(|xml: String| {
                xml.replacen(
                    "<a:spAutoFit/>",
                    &format!(r#"<a:spAutoFit/><g:extLst xmlns:g="{ENCODED}"/>"#),
                    1,
                )
            }),
        ),
        (
            "a list style",
            Box::new(|xml: String| {
                xml.replacen(
                    "<a:lstStyle/>",
                    &format!(
                        r#"<a:lstStyle><g:lvl1pPr xmlns:g="{ENCODED}" algn="l"/></a:lstStyle>"#
                    ),
                    1,
                )
            }),
        ),
        (
            "a run in another paragraph, which owns no list",
            Box::new(|xml: String| {
                xml.replacen(
                    "</a:p></p:txBody>",
                    &format!(
                        r#"</a:p><a:p><g:r xmlns:g="{ENCODED}"><g:t>Two</g:t></g:r></a:p></p:txBody>"#
                    ),
                    1,
                )
            }),
        ),
        (
            "a paragraph bound through a reference that already has the list",
            Box::new(|xml: String| {
                xml.replacen(
                    "</a:p></p:txBody>",
                    &format!(
                        r#"</a:p><g:p xmlns:g="{ENCODED}"><g:pPr><g:buAutoNum type="arabicParenR" startAt="8"/></g:pPr><g:r><g:t>Two</g:t></g:r></g:p></p:txBody>"#
                    ),
                    1,
                )
            }),
        ),
        (
            "a paragraph bound through a reference inside an extension",
            Box::new(|xml: String| {
                xml.replacen(
                    r#"startAt="8"/></a:pPr>"#,
                    &format!(
                        r#"startAt="8"/><a:extLst><a:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor"><g:p xmlns:g="{ENCODED}"><g:r><g:t>Two</g:t></g:r></g:p></v:tag></a:ext></a:extLst></a:pPr>"#
                    ),
                    1,
                )
            }),
        ),
    ];
    for (case, edit) in edits {
        let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |name, xml| {
            (name == "ppt/slides/slide1.xml").then(|| {
                assert!(xml.contains(RUN));
                let xml = edit(xml.replacen(RUN, numbered, 1));
                assert!(xml.contains("ma&#x69;n") || xml.contains("&amp;"), "{case}");
                xml
            })
        });
        for file in owners(&bytes) {
            let shown = reported(&file, SHAPE, "list");
            let edited = file
                .set(SHAPE, Props::from_wire([("list", shown.as_str())]))
                .unwrap();
            assert!(edited.to_bytes().unwrap() == bytes, "{case}: {shown}");
        }
    }
}

#[test]
fn reapplying_a_reported_numbering_kind_keeps_its_punctuation() {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2&#48;06/main";
    const RUN: &str =
        r#"<a:p><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t>"#;
    let numbered = r#"<a:p><a:pPr><a:buAutoNum type="arabicParenR" startAt="7"/></a:pPr><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t>"#;
    // The paragraph bound through a reference reports no list, so the value
    // is written to it; the numbered paragraph keeps its punctuation.
    for later in [
        format!(
            r#"<g:p xmlns:g="{ENCODED}"><a:r><a:rPr lang="en-US"/><a:t>Three</a:t></a:r></g:p>"#
        ),
        format!(r#"<g:p xmlns:g="{ENCODED}"></g:p>"#),
    ] {
        let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |name, xml| {
            (name == "ppt/slides/slide1.xml").then(|| {
                assert!(xml.contains(RUN));
                xml.replacen(RUN, numbered, 1).replacen(
                    "</a:p></p:txBody>",
                    &format!("</a:p>{later}</p:txBody>"),
                    1,
                )
            })
        });
        for file in owners(&bytes) {
            assert_eq!(reported(&file, SHAPE, "list"), "numbered");
            let edited = file
                .set(SHAPE, Props::from_wire([("list", "numbered")]))
                .unwrap();
            let saved = edited.to_bytes().unwrap();
            let mut xml = String::new();
            Read::read_to_string(
                &mut zip::ZipArchive::new(Cursor::new(saved.as_slice()))
                    .unwrap()
                    .by_name("ppt/slides/slide1.xml")
                    .unwrap(),
                &mut xml,
            )
            .unwrap();
            assert!(
                xml.contains(r#"<a:buAutoNum type="arabicParenR" startAt="7"/>"#),
                "{xml}"
            );
            let saved = litchi_ops::open_bytes(saved).unwrap();
            assert_eq!(reported(&saved, SHAPE, "list"), "numbered");
        }
    }
}

#[test]
fn a_run_link_counts_text_runs_past_a_field_bound_through_a_reference() {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#105;n";
    let field = format!(
        r#"<g:fld xmlns:g="{ENCODED}" id="{{AA7764CB-4B8E-4560-8E23-F5A375C4F216}}"><a:rPr lang="en-US"/><a:t>Field</a:t></g:fld><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t></a:r><a:r><a:rPr lang="it-IT"/><a:t>R3</a:t></a:r>"#
    );
    let bytes = variant(
        r#"<a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t></a:r>"#,
        &field,
    );
    // A link's `run[N]` counts the text runs the reader navigates, so a
    // field bound through a reference does not change which run it selects.
    for (path, text) in [
        ("/slide[1]/shape[1]/paragraph[1]/run[1]", "Learning PPTX"),
        ("/slide[1]/shape[1]/paragraph[1]/run[2]", "R3"),
    ] {
        for file in owners(&bytes) {
            let edited = file
                .set(
                    path,
                    Props::from_wire([("link", "https://example.org/test")]),
                )
                .unwrap();
            let saved = litchi_ops::open_bytes(edited.to_bytes().unwrap()).unwrap();
            assert_eq!(
                saved.get(path).unwrap().view().text().unwrap().as_deref(),
                Some(text)
            );
            assert_eq!(reported(&saved, path, "link"), "https://example.org/test");
        }
    }
    // Replacement text counts every run-like child at its physical position,
    // the field bound that way included, as main's writer does: with a link
    // the text reaches the field while the link reaches the text run.
    let path = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    for file in owners(&bytes) {
        let edited = file
            .set(
                path,
                Props::from_wire([("link", "https://example.org/test"), ("text", "New")]),
            )
            .unwrap();
        let xml = slide_xml(&edited.to_bytes().unwrap());
        assert!(
            xml.contains(r#"<a:rPr lang="en-US"/><a:t>New</a:t></g:fld>"#),
            "{xml}"
        );
        assert!(xml.contains("hlinkClick"), "{xml}");
        assert!(
            xml.contains(
                r#"</a:rPr><a:t>Learning PPTX</a:t></a:r><a:r><a:rPr lang="it-IT"/><a:t>R3</a:t>"#
            ),
            "{xml}"
        );
    }
}
