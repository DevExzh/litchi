//! PPTX group members report their boxes on the slide: each member's
//! `a:xfrm` is mapped from its group's `a:chOff`/`a:chExt` child rectangle
//! onto the group's `a:off`/`a:ext` box, through every enclosing group, and
//! a geometry write maps the requested slide values back.
#![cfg(feature = "pptx")]

use std::io::{Cursor, Read as _, Write as _};

use litchi_ops::node::Value;
use litchi_ops::{Code, File, Key, OpenOptions, SourceMode, props};

/// Slide 5 holds `Group 6` at (1.5in, 3in), 10in x 2.5in, with three
/// members; its child rectangle equals its box.
const FIXTURE: &str = "test-data/microsoft-office/powerpoint/powerpoint-visual-objects.pptx";
const SLIDE: &str = "ppt/slides/slide5.xml";
const CHILD_RECT: &str =
    r#"<a:chOff x="1371600" y="2743200"/><a:chExt cx="9144000" cy="2286000"/>"#;
const MEMBER: &str = "/slide[5]/group[1]/shape[1]";

/// The fixture with `edit` applied to slide 5's XML.
fn variant(edit: impl Fn(&str) -> String) -> Vec<u8> {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../..")
        .join(FIXTURE);
    let mut archive = zip::ZipArchive::new(Cursor::new(std::fs::read(path).unwrap())).unwrap();
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().unwrap().into_owned();
        let mut contents = Vec::new();
        entry.read_to_end(&mut contents).unwrap();
        if name == SLIDE {
            let xml = String::from_utf8(contents).unwrap();
            assert!(xml.contains(CHILD_RECT), "fixture child rectangle moved");
            contents = edit(&xml).into_bytes();
        }
        writer.start_file(name.as_str(), options).unwrap();
        writer.write_all(&contents).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// The group's child rectangle doubled from the origin, so every member is
/// drawn at half its authored size, offset towards the group's origin.
fn scaled() -> Vec<u8> {
    variant(|xml| {
        xml.replacen(
            CHILD_RECT,
            r#"<a:chOff x="0" y="0"/><a:chExt cx="18288000" cy="4572000"/>"#,
            1,
        )
    })
}

fn open(bytes: &[u8], eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}

fn emu(file: &File, path: &str, key: &str) -> i64 {
    let node = file.get(path).unwrap();
    let property = node
        .view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .unwrap_or_else(|| panic!("{path} has no {key}"));
    let Value::Length(value) = property.value() else {
        panic!("{path} {key} is not a length");
    };
    value.emu()
}

fn geometry(file: &File, path: &str) -> [i64; 4] {
    ["x", "y", "width", "height"].map(|key| emu(file, path, key))
}

fn slide_xml(file: &File) -> String {
    let saved = file.to_bytes().unwrap();
    let mut archive = zip::ZipArchive::new(Cursor::new(saved)).unwrap();
    let mut xml = String::new();
    archive
        .by_name(SLIDE)
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

#[test]
fn identity_child_space_leaves_member_boxes_as_authored() {
    let file = open(&variant(str::to_owned), false);
    assert_eq!(
        geometry(&file, MEMBER),
        [1_371_600, 2_743_200, 2_743_200, 914_400]
    );
}

#[test]
fn scaled_group_members_report_slide_coordinates() {
    // LibreOffice places these members at 5.715cm x 11.43cm and 14.605cm x
    // 13.335cm, 3.81cm x 1.27cm each.
    let bytes = scaled();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        assert_eq!(
            geometry(&file, "/slide[5]/group[1]"),
            [1_371_600, 2_743_200, 9_144_000, 2_286_000]
        );
        assert_eq!(
            geometry(&file, MEMBER),
            [2_057_400, 4_114_800, 1_371_600, 457_200]
        );
        assert_eq!(
            geometry(&file, "/slide[5]/group[1]/shape[2]"),
            [5_257_800, 4_800_600, 1_371_600, 457_200]
        );
        assert_eq!(
            geometry(&file, "/slide[5]/group[1]/connector[1]"),
            [3_429_000, 4_343_400, 1_828_800, 685_800]
        );
    }
}

#[test]
fn nested_group_maps_compose_from_the_innermost_group_out() {
    // Wrap the first member in an inner group at the member's own box whose
    // child rectangle is twice as large, inside the scaled outer group.
    let bytes = variant(|xml| {
        let xml = xml.replacen(
            CHILD_RECT,
            r#"<a:chOff x="0" y="0"/><a:chExt cx="18288000" cy="4572000"/>"#,
            1,
        );
        let start = xml.find("<p:sp><p:nvSpPr><p:cNvPr id=\"4\"").unwrap();
        let end = start + xml[start..].find("</p:sp>").unwrap() + "</p:sp>".len();
        format!(
            "{}<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"99\" name=\"Inner\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\
             <p:grpSpPr><a:xfrm><a:off x=\"1371600\" y=\"2743200\"/><a:ext cx=\"2743200\" cy=\"914400\"/>\
             <a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"5486400\" cy=\"1828800\"/></a:xfrm></p:grpSpPr>{}</p:grpSp>{}",
            &xml[..start],
            &xml[start..end],
            &xml[end..]
        )
    });
    let file = open(&bytes, false);
    // Inner group: (1.5in, 3in) 3in x 1in in the outer child space, which
    // the outer group halves from the origin onto (1.5in, 3in).
    assert_eq!(
        geometry(&file, "/slide[5]/group[1]/group[1]"),
        [2_057_400, 4_114_800, 1_371_600, 457_200]
    );
    // Member: (1.5in, 3in) 3in x 1in in the inner child space; the inner
    // group halves it to (2.25in, 4.5in) 1.5in x 0.5in in the outer child
    // space, and the outer group halves that again.
    assert_eq!(
        geometry(&file, "/slide[5]/group[1]/group[1]/shape[1]"),
        [2_400_300, 4_800_600, 685_800, 228_600]
    );
    let selection = litchi_core::selector::Query::parse("group")
        .unwrap()
        .with_scope(litchi_core::selector::Scope::Path(Box::new(
            litchi_core::selector::Path::parse("/slide[5]").unwrap(),
        )));
    assert_eq!(
        file.set(selection, props! {Key::wire("x")=>"1in"})
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
}

#[test]
fn member_geometry_writes_map_slide_values_back_into_the_group() {
    let bytes = scaled();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let updated = file
            .set(
                MEMBER,
                props! { Key::wire("x") => "2in", Key::wire("width") => "3cm" },
            )
            .unwrap();
        assert_eq!(
            geometry(&updated, MEMBER),
            [1_828_800, 4_114_800, 1_080_000, 457_200]
        );
        // The member's own transform is in the group's child space, where
        // the group halves every length.
        let xml = slide_xml(&updated);
        assert!(
            xml.contains(r#"<a:off x="914400" y="2743200"/><a:ext cx="2160000" cy="914400"/>"#),
            "member transform not mapped back: {xml}"
        );
    }
}

#[test]
fn writing_back_a_member_value_just_read_keeps_its_transform() {
    let bytes = scaled();
    let file = open(&bytes, false);
    let updated = file
        .set(MEMBER, props! { Key::wire("x") => "2057400emu" })
        .unwrap();
    let xml = slide_xml(&updated);
    assert!(
        xml.contains(r#"<a:off x="1371600" y="2743200"/><a:ext cx="2743200" cy="914400"/>"#),
        "member transform changed: {xml}"
    );
}

#[test]
fn member_position_in_a_zero_width_group_is_refused() {
    let bytes = variant(|xml| {
        xml.replacen(
            r#"<a:off x="1371600" y="2743200"/><a:ext cx="9144000" cy="2286000"/><a:chOff"#,
            r#"<a:off x="1371600" y="2743200"/><a:ext cx="0" cy="2286000"/><a:chOff"#,
            1,
        )
    });
    let file = open(&bytes, false);
    // Every member collapses onto the group's left edge.
    assert_eq!(emu(&file, MEMBER, "x"), 1_371_600);
    assert_eq!(emu(&file, MEMBER, "width"), 0);
    let error = file
        .set(MEMBER, props! { Key::wire("x") => "2in" })
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    // The vertical axis still maps.
    let updated = file
        .set(MEMBER, props! { Key::wire("y") => "4in" })
        .unwrap();
    assert_eq!(emu(&updated, MEMBER, "y"), 3_657_600);
}

#[test]
fn group_and_connector_edits_preserve_the_child_coordinate_system() {
    use litchi_ops::props::wire_entries;
    let bytes = scaled();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let group = "/slide[5]/group[1]";
        let connector = "/slide[5]/group[1]/connector[1]";
        let changed = file
            .set(
                group,
                wire_entries(
                    &[
                        "name=Grouped diagram",
                        "width=6in",
                        "rotation=10",
                        "flipV=true",
                    ][..],
                ),
            )
            .unwrap();
        let changed = changed
            .set(
                connector,
                wire_entries(
                    &[
                        "name=Leader",
                        "alt=Points to title",
                        "color=336699",
                        "lineDash=dash",
                        "lineWidth=2pt",
                        "lineJoin=miter:700000",
                        "headEnd=oval",
                        "tailEnd=arrow",
                    ][..],
                ),
            )
            .unwrap();
        let reopened = open(&changed.to_bytes().unwrap(), eager);
        assert_eq!(emu(&reopened, group, "width"), 5_486_400);
        for (path, key, wanted) in [
            (group, "rotation", "10"),
            (group, "flipV", "true"),
            (group, "name", "Grouped diagram"),
            (connector, "alt", "Points to title"),
            (connector, "color", "#336699"),
            (connector, "headEnd", "oval"),
            (connector, "tailEnd", "arrow"),
            (connector, "lineDash", "dash"),
            (connector, "lineJoin", "miter"),
            (connector, "miterLimit", "700000"),
        ] {
            let value = reopened
                .get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .map(|p| p.value().to_string());
            assert_eq!(value.as_deref(), Some(wanted), "{key}");
        }
        assert!(slide_xml(&reopened).contains("chExt"));
        assert_eq!(
            changed
                .set(
                    connector,
                    wire_entries(&["name=Other", "lineJoin=bevel", "miterLimit=100000"][..])
                )
                .err()
                .unwrap()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn a_scoped_frame_edit_reads_back_every_selected_name() {
    use litchi_core::selector::{Query, Scope};
    use litchi_ops::props::wire_entries;
    let file = open(&scaled(), false);
    let query = Query::parse("shape")
        .unwrap()
        .with_scope(Scope::Path(Box::new(
            litchi_core::selector::Path::parse("/slide[5]/group[1]")
                .unwrap()
                .into_owned(),
        )));
    let revised = file.set(query, wire_entries(&["name=Member"][..])).unwrap();
    for i in [1, 2] {
        let node = revised
            .get(format!("/slide[5]/group[1]/shape[{i}]").as_str())
            .unwrap();
        assert_eq!(
            node.view()
                .format()
                .unwrap()
                .find(|p| p.key() == "name")
                .map(|p| p.value().to_string())
                .as_deref(),
            Some("Member")
        );
    }
}

#[test]
fn keep_aspect_scales_one_axis_only_and_explicit_dimensions_win() {
    let bytes = variant(|xml| xml.to_owned());
    let path = "/slide[5]/group[1]";
    for eager in [false, true] {
        let file = open(&bytes, eager);
        for fields in [
            [("width", "5in"), ("keepAspect", "true")],
            [("keepAspect", "true"), ("height", "1.25in")],
        ] {
            let resized = file
                .set(path, litchi_ops::Props::from_wire(fields))
                .unwrap();
            assert_eq!(&geometry(&resized, path)[2..], &[4572000, 1143000]);
            let same = resized
                .set(path, litchi_ops::Props::from_wire(fields))
                .unwrap();
            assert!(same.to_bytes().unwrap() == resized.to_bytes().unwrap());
        }
        for fields in [
            [
                ("width", "5in"),
                ("height", "2.5in"),
                ("keepAspect", "true"),
            ],
            [
                ("keepAspect", "true"),
                ("height", "2.5in"),
                ("width", "5in"),
            ],
        ] {
            let resized = file
                .set(path, litchi_ops::Props::from_wire(fields))
                .unwrap();
            assert_eq!(&geometry(&resized, path)[2..], &[4572000, 2286000]);
        }
    }
}
