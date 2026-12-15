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
