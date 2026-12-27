//! Rebuilding drawings in a new PowerPoint presentation.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode, props};

const SLIDE: &str = "/slide[1]";
const GROUP: &str = "/slide[1]/group[1]";
const IMAGE: &str = "data:image/png;base64,iVBORw0KGgo=";

fn add(file: File, kind: &'static str, props: &[(&str, &str)]) -> File {
    let mut node = NewNode::wire(kind);
    for &(k, v) in props {
        node = node.prop(Key::wire(k), v);
    }
    file.add(if kind == "slide" { "/" } else { SLIDE }, node)
        .unwrap()
        .file
}

fn deck(layout: &str) -> File {
    add(
        litchi_ops::create(FileFormat::Pptx).unwrap(),
        "slide",
        &[("layout", layout)],
    )
}

fn replay(file: &File) -> File {
    let output = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(file.dump().unwrap().into_items(), BatchMode::Atomic)
        .unwrap_or_else(|e| panic!("{e}"));
    litchi_ops::open_bytes(output.file().to_bytes().unwrap()).unwrap()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

fn shape(file: File, name: &str, x: &str) -> File {
    add(
        file,
        "shape",
        &[
            ("width", "1in"),
            ("height", "1in"),
            ("x", x),
            ("name", name),
            ("text", name),
        ],
    )
}

fn pair() -> File {
    shape(shape(deck("Blank"), "First", "1in"), "Second", "2in")
}

fn group(file: File) -> File {
    add(file, "group", &[("name", "Pair"), ("shapes", "1,2")])
}

fn edit_xml(file: &File, edit: impl FnOnce(&str) -> String) -> File {
    let mut opc =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = opc
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    let new = edit(xml);
    assert_ne!(new, xml);
    part.set_blob(new.into_bytes());
    let mut bytes = Vec::new();
    opc.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

#[test]
fn malformed_group_geometry_is_omitted() {
    let file = edit_xml(&group(pair()), |xml| {
        xml.replacen(r#"prst="rect""#, r#"prst="0.00000000001""#, 1)
    });
    assert!(replay(&file).get(GROUP).is_ok());
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.property_wire() == Some("geometry"))
    );
}

#[test]
fn boxes_and_pictures_stay_below_placeholders() {
    let file = add(
        shape(deck("Title Only"), "Box", "1in"),
        "picture",
        &[("src", IMAGE), ("name", "Photo")],
    )
    .set("/slide[1]/shape[2]", props! {Key::wire("zorder")=>"back"})
    .unwrap()
    .set("/slide[1]/picture[1]", props! {Key::wire("zorder")=>2})
    .unwrap();
    let output = replay(&file);
    for path in [
        "/slide[1]/shape[1]",
        "/slide[1]/picture[1]",
        "/slide[1]/shape[2]",
    ] {
        for key in ["name", "zorder"] {
            assert_eq!(
                prop(&output, path, key),
                prop(&file, path, key),
                "{path} {key}"
            );
        }
    }
}

#[test]
fn connector_ends_follow_the_reordered_shapes() {
    let file = shape(deck("Title Only"), "Box", "1in")
        .set("/slide[1]/shape[2]", props! {Key::wire("text")=>"a\nb"})
        .unwrap();
    let file = add(
        file,
        "connector",
        &[
            ("from", "/slide[1]/shape[1]"),
            ("to", "/slide[1]/shape[2]"),
            ("x", "1in"),
            ("y", "1in"),
            ("width", "1in"),
            ("height", "1in"),
        ],
    )
    .set("/slide[1]/shape[2]", props! {Key::wire("zorder")=>"back"})
    .unwrap();
    let output = replay(&file);
    for (key, path) in [
        ("startShape", "/slide[1]/shape[2]"),
        ("endShape", "/slide[1]/shape[1]"),
    ] {
        assert_eq!(
            prop(&output, "/slide[1]/connector[1]", key),
            prop(&output, path, "id")
        );
    }
    assert_eq!(
        output
            .get("/slide[1]/shape[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("a\nb")
    );
}

#[test]
fn unsupported_groups_are_counted_across_slides() {
    let mut file = deck("Blank");
    for i in 1..=2 {
        if i == 2 {
            file = add(file, "slide", &[("layout", "Blank")]);
        }
        let path = format!("/slide[{i}]");
        for _ in 0..2 {
            file = file
                .add(
                    &path,
                    NewNode::wire("picture").prop(Key::wire("src"), IMAGE),
                )
                .unwrap()
                .file;
        }
        file = file
            .add(
                &path,
                NewNode::wire("group").prop(Key::wire("shapes"), "1,2"),
            )
            .unwrap()
            .file;
    }
    let dump = file.dump().unwrap();
    let messages: Vec<_> = dump
        .warnings()
        .iter()
        .filter(|w| w.message().contains("group"))
        .collect();
    assert_eq!(messages.len(), 1);
    assert!(messages[0].message().contains(GROUP) && messages[0].message().contains("and 1 more"));
}

#[test]
fn forward_links_use_the_final_group_paths() {
    let nested = group(shape(group(pair()), "Third", "3in"));
    let mut file = add(nested, "slide", &[("layout", "Blank")]);
    let paths = [
        GROUP,
        "/slide[1]/group[1]/group[1]",
        "/slide[1]/group[1]/group[1]/shape[1]",
        "/slide[1]/group[1]/shape[1]",
    ];
    for (i, path) in paths.iter().enumerate() {
        file=file.set(*path,props!{Key::wire("link")=>if i%2==0{"https://example.com"}else{"slide[2]"},Key::wire("tooltip")=>format!("jump {i}")}).unwrap();
    }
    let output = replay(&file);
    for path in paths {
        for key in ["link", "tooltip"] {
            assert_eq!(
                prop(&output, path, key),
                Some(prop(&file, path, key).unwrap()),
                "{path} {key}"
            );
        }
    }
}

#[test]
fn escaped_frame_attributes_do_not_discard_the_drawing() {
    let big = "'".repeat(11_000);
    let mut file = group(pair());
    file = add(file, "connector", &[("name", "Arrow")]);
    file = add(
        file,
        "picture",
        &[
            ("src", IMAGE),
            ("link", "https://example.com"),
            ("tooltip", "Click"),
        ],
    );
    let file = edit_xml(&file, |x| {
        x.replace("name=\"Pair\"", &format!("name=\"{big}\""))
            .replace("name=\"Arrow\"", &format!("name=\"{big}\""))
            .replace("tooltip=\"Click\"", &format!("tooltip=\"{big}\""))
    });
    let out = replay(&file);
    for path in [GROUP, "/slide[1]/connector[1]", "/slide[1]/picture[1]"] {
        assert!(out.get(path).is_ok(), "{path}");
    }
    assert_eq!(
        prop(&out, "/slide[1]/picture[1]", "link").as_deref(),
        Some("https://example.com")
    );
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.message().contains("attribute"))
    );
}

#[test]
fn shared_picture_history_charges_the_escaped_description() {
    let file = add(
        deck("Blank"),
        "picture",
        &[("src", IMAGE), ("alt", "short")],
    );
    let file = edit_xml(&file, |xml| {
        let start = xml.find("<p:pic").unwrap();
        let end = xml.find("</p:pic>").unwrap() + 8;
        let photo = xml[start..end].replace("short", &"'".repeat(1400));
        let photos = (2..217)
            .map(|n| photo.replace("id=\"2\"", &format!("id=\"{n}\"")))
            .collect::<String>();
        xml.replace(&xml[start..end], &photos)
    });
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("215 pictures")
                && w.message().contains("/slide[1]/picture[1]"))
    );
    assert!(replay(&file).get(SLIDE).is_ok());
}

#[test]
fn scaled_groups_do_not_scale_rotated_members_twice() {
    let file = pair()
        .set("/slide[1]/shape[1]", props! {Key::wire("rotation")=>45})
        .unwrap()
        .set("/slide[1]/shape[2]", props! {Key::wire("rotation")=>-20})
        .unwrap();
    let file=group(file).set(GROUP,props!{Key::wire("width")=>"4in",Key::wire("height")=>"2in",Key::wire("flipH")=>true,Key::wire("rotation")=>30}).unwrap();
    let out = replay(&file);
    for path in [
        GROUP,
        "/slide[1]/group[1]/shape[1]",
        "/slide[1]/group[1]/shape[2]",
    ] {
        let bounds = |file: &File| {
            file.get(path)
                .unwrap()
                .as_pptx()
                .unwrap()
                .shape()
                .unwrap()
                .view()
                .bounds()
                .unwrap()
        };
        assert_eq!(bounds(&file), bounds(&out), "{path}");
    }
}

#[test]
fn padded_child_space_keeps_the_slide_coordinates() {
    let file = edit_xml(&group(pair()), |x| {
        x.replace(r#"<a:chOff x="914400""#, r#"<a:chOff x="0""#)
            .replace(r#"<a:chExt cx="1828800""#, r#"<a:chExt cx="3657600""#)
    });
    let out = replay(&file);
    for i in 1..=2 {
        let path = format!("{GROUP}/shape[{i}]");
        for key in ["x", "y", "width", "height"] {
            assert_eq!(
                prop(&out, &path, key),
                prop(&file, &path, key),
                "{path} {key}"
            );
        }
    }
}

#[test]
fn hidden_and_alternate_pictures_are_not_silently_published() {
    let file = litchi_ops::open_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/sd/qa/unit/data/pptx/tdf169496_hidden_graphic.pptx"
        )
        .to_vec(),
    )
    .unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("picture"))
            .count(),
        1
    );
    for reason in ["hidden", "SVG"] {
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains(reason))
                .count(),
            1
        );
    }
    for bytes in [
        include_bytes!("../../../test-data/poi/test-data/slideshow/EmbeddedAudio.pptx").as_slice(),
        include_bytes!("../../../test-data/poi/test-data/slideshow/EmbeddedVideo.pptx").as_slice(),
    ] {
        let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        assert!(
            file.dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|e| e.message().contains("media"))
        );
    }
}

#[test]
fn unsupported_picture_effects_are_counted() {
    let mut file = deck("Blank");
    for _ in 0..2 {
        file = add(file, "picture", &[("src", IMAGE)])
    }
    let file = edit_xml(&file, |x| {
        x.replace("/><a:stretch>", "><a:grayscl/></a:blip><a:stretch>")
    });
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|e| e.message().contains("effects")
                && e.message().contains("2 pictures")
                && e.message().contains("/picture[1]"))
            .count(),
        1
    );
    assert!(replay(&file).get("/slide[1]/picture[2]").is_ok());
}

#[test]
fn crowded_boxes_can_yield_their_order_without_losing_text() {
    let source = shape(deck("Title Only"), "Box", "1in")
        .set("/slide[1]/shape[2]", props! {Key::wire("zorder")=>"back"})
        .unwrap();
    let file = edit_xml(&source, |xml| {
        let start = xml.find("<p:sp ").unwrap();
        let first = &xml[start..xml.find("</p:sp>").unwrap() + "</p:sp>".len()];
        let copies = (3..763)
            .map(|id| first.replace(r#"id="3""#, &format!("id=\"{id}\"")))
            .collect::<String>();
        xml.replacen(first, &copies, 1)
    });
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.message().contains("drawing order"))
    );
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("shape"))
            .count(),
        760
    );
    assert!(dump.items().iter().all(|i| {
        i.props
            .as_ref()
            .is_none_or(|p| p.get(Key::wire("zorder")).is_none())
    }));
}

#[test]
fn escaped_slide_names_are_checked_before_setting_them() {
    let source = deck("Blank")
        .set(SLIDE, props! {Key::wire("name")=>"Slide name"})
        .unwrap();
    let file = edit_xml(&source, |xml| {
        xml.replace("Slide name", &"'".repeat(11_000))
    });
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.message().contains("oversized XML attributes"))
    );
    assert!(replay(&file).get(SLIDE).is_ok());
}

#[test]
fn a_repeated_tooltip_yields_to_the_group_and_the_link() {
    let path = "/slide[1]/group[1]/shape[1]";
    let group = group(pair())
        .set(
            path,
            props! {
                Key::wire("link") => "https://example.org/",
                Key::wire("tooltip") => "Click"
            },
        )
        .unwrap();
    let file = edit_xml(&group, |xml| {
        let start = xml.find("<a:p>").unwrap();
        let end = xml.find("</a:p>").unwrap() + 6;
        xml.replacen(
            &xml[start..end],
            &"<a:p><a:r><a:t>a</a:t></a:r></a:p>".repeat(2800),
            1,
        )
        .replace(
            "tooltip=\"Click\"",
            &format!("tooltip=\"{}\"", "'".repeat(8500)),
        )
    });
    let output = file.dump().unwrap();
    assert!(
        output
            .warnings()
            .iter()
            .any(|e| e.message().contains("tooltip"))
    );
    let link = output
        .items()
        .iter()
        .find(|i| i.path.as_deref() == Some(path))
        .unwrap()
        .props
        .as_ref()
        .unwrap();
    assert!(link.get(Key::wire("link")).is_some());
    assert!(link.get(Key::wire("tooltip")).is_none());
}

#[test]
fn a_long_typeface_does_not_invalidate_a_group() {
    let file = edit_xml(&group(pair()), |xml| {
        xml.replace(
            "<a:r><a:t>",
            &format!(
                r#"<a:r><a:rPr><a:latin typeface="{}"/></a:rPr><a:t>"#,
                "f".repeat(1025)
            ),
        )
    });
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.message().contains("attributes"))
    );
    assert!(replay(&file).get(GROUP).is_ok());
}

#[test]
fn malformed_geometry_reports_the_count_and_first_member() {
    let file = edit_xml(&group(pair()), |xml| {
        xml.replace(r#"prst="rect""#, r#"prst="bad""#)
    });
    let dump = file.dump().unwrap();
    let warning = dump
        .warnings()
        .iter()
        .find(|w| w.property_wire() == Some("geometry"))
        .unwrap();
    assert!(
        warning.message().contains("2 shapes")
            && warning.message().contains("/slide[1]/group[1]/shape[1]"),
        "{warning}"
    );
}

#[test]
fn picture_masks_and_outlines_are_counted() {
    let file = add(
        add(deck("Blank"), "picture", &[("src", IMAGE)]),
        "picture",
        &[("src", IMAGE)],
    );
    let file = edit_xml(&file, |xml| {
        xml.replace(r#"prst="rect""#, r#"prst="ellipse""#)
        .replace("</p:spPr>",r#"<a:ln w="101600"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr>"#)
    });
    let dump = file.dump().unwrap();
    for what in ["geometry", "outline"] {
        assert!(
            dump.warnings().iter().any(|e| e.message().contains(what)
                && e.message().contains("2 pictures")
                && e.message().contains("/slide[1]/picture[1]")),
            "{what}"
        );
    }
    assert!(replay(&file).get("/slide[1]/picture[2]").is_ok());
}

#[test]
fn connector_clicks_are_counted_also_in_groups() {
    let file = add(
        shape(deck("Blank"), "Box", "2in"),
        "connector",
        &[("name", "Arrow")],
    );
    let file = add(group(file), "connector", &[("name", "Arrow2")]);
    let file = edit_xml(&file, |xml| {
        let click = r#"><a:hlinkClick action="ppaction://hlinkshowjump?jump=lastslide" tooltip="Last"/></p:cNvPr>"#;
        xml.replace(r#"name="Arrow"/>"#, &format!("name=\"Arrow\"{click}"))
            .replace(r#"name="Arrow2"/>"#, &format!("name=\"Arrow2\"{click}"))
    });
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.message().contains("2 connectors")
                && e.message().contains("click")
                && e.message().contains("/slide[1]/group[1]/connector[1]"))
    );
    assert!(replay(&file).get("/slide[1]/connector[1]").is_ok());
}

#[test]
fn refitting_a_padded_subgroup_preserves_the_sibling() {
    let outer = group(shape(group(pair()), "Third", "3in"))
        .set(GROUP,props!{Key::wire("width")=>"6in",Key::wire("height")=>"1in",Key::wire("flipH")=>true,Key::wire("rotation")=>30}).unwrap();
    let file = edit_xml(&outer, |x| {
        x.replace(r#"<a:chExt cx="1828800""#, r#"<a:chExt cx="3657600""#)
            .replace(
                r#"<a:chOff x="914400" y="0"/><a:chExt cx="3657600""#,
                r#"<a:chOff x="0" y="0"/><a:chExt cx="3657600""#,
            )
    });
    let output = replay(&file);
    let path = "/slide[1]/group[1]/shape[1]";
    for key in ["x", "y", "width", "height"] {
        assert_eq!(prop(&output, path, key), prop(&file, path, key), "{key}");
    }
}

#[test]
fn hidden_drawings_and_members_stay_out_of_the_replay() {
    let file = shape(pair(), "Third", "3in");
    let file = add(file, "group", &[("name", "Visible"), ("shapes", "1,2,3")]);
    let file = add(file, "connector", &[("name", "Arrow")]);
    let file = shape(file, "Outside", "4in");
    let hidden = |file: &File, name: &str| {
        edit_xml(file, |xml| {
            xml.replace(
                &format!("name=\"{name}\""),
                &format!("name=\"{name}\" hidden=\"1\""),
            )
        })
    };
    let file = hidden(&hidden(&hidden(&file, "Arrow"), "Outside"), "First");
    let output = replay(&file);
    assert!(output.get("/slide[1]/connector[1]").is_err());
    assert!(output.get("/slide[1]/shape[1]").is_err());
    assert_eq!(
        prop(&output, "/slide[1]/group[1]/shape[1]", "name").as_deref(),
        Some("Second")
    );
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.message().contains("/group[1]/shape[1]") && e.message().contains("hidden"))
    );
    assert!(replay(&hidden(&file, "Visible")).get(GROUP).is_err());
}

#[test]
fn an_identity_group_can_keep_its_only_visible_child() {
    let file = group(shape(group(pair()), "Third", "3in"));
    let file = edit_xml(&file, |xml| {
        xml.replace(r#"name="First""#, r#"name="First" hidden="1""#)
    });
    let output = replay(&file);
    for (i, name) in [(1, "Second"), (2, "Third")] {
        let path = format!("{GROUP}/shape[{i}]");
        assert_eq!(prop(&output, &path, "name").as_deref(), Some(name));
    }
}

#[test]
fn grouped_runs_keep_independent_formatting_and_slide_jumps() {
    let file = add(
        add(group(pair()), "slide", &[("layout", "Blank")]),
        "slide",
        &[("layout", "Blank")],
    );
    let shape = "/slide[1]/group[1]/shape[1]";
    let para = format!("{shape}/paragraph[1]");
    let first = format!("{para}/run[1]");
    let second = format!("{para}/run[2]");
    let file = file
        .set(
            &first,
            props! {Key::wire("size")=>"14pt",Key::wire("bold")=>true},
        )
        .unwrap();
    let file = file
        .add(
            &para,
            NewNode::wire("run")
                .prop(Key::wire("text"), "next")
                .prop(Key::wire("size"), "24pt")
                .prop(Key::wire("bold"), false),
        )
        .unwrap()
        .file;
    let file = file
        .set(
            &second,
            props! {Key::wire("link")=>"slide[3]",Key::wire("tooltip")=>"B"},
        )
        .unwrap();
    for file in [
        file.clone(),
        file.set(
            &first,
            props! {Key::wire("link")=>"slide[2]",Key::wire("tooltip")=>"A"},
        )
        .unwrap(),
    ] {
        let dump = file.dump().unwrap();
        assert!(!dump.items().iter().any(|i| {
            i.path.as_deref() == Some(shape)
                && i.props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("link")).is_some())
        }));
        let output = replay(&file);
        for path in [&first, &second] {
            for key in ["link", "tooltip", "size", "bold"] {
                assert_eq!(
                    prop(&output, path, key),
                    prop(&file, path, key),
                    "{path} {key}"
                );
            }
        }
    }
}

#[test]
fn a_run_override_follows_the_authored_shape_click() {
    let shape = "/slide[1]/group[1]/shape[1]";
    let run = format!("{shape}/paragraph[1]/run[1]");
    let file = group(pair())
        .set(
            shape,
            props! {Key::wire("link")=>"https://example.org/base"},
        )
        .unwrap()
        .set(
            &run,
            props! {Key::wire("link")=>"https://example.org/local"},
        )
        .unwrap();
    let output = replay(&file);
    for path in [shape, run.as_str()] {
        assert_eq!(prop(&output, path, "link"), prop(&file, path, "link"));
    }
}

#[test]
fn identical_run_links_do_not_become_a_shape_click() {
    let shape = "/slide[1]/group[1]/shape[1]";
    let para = format!("{shape}/paragraph[1]");
    let mut file = group(pair())
        .add(&para, NewNode::wire("run").prop(Key::wire("text"), "more"))
        .unwrap()
        .file;
    for n in 1..=2 {
        file = file
            .set(
                &format!("{para}/run[{n}]"),
                props! {Key::wire("link")=>"https://example.org/"},
            )
            .unwrap();
    }
    let output = replay(&file);
    for n in 1..=2 {
        assert_eq!(
            prop(&output, &format!("{para}/run[{n}]"), "link").as_deref(),
            Some("https://example.org/")
        );
    }
    assert!(
        litchi_pptx::hyperlinks::Click::of_shape(
            output
                .get(shape)
                .unwrap()
                .as_pptx()
                .unwrap()
                .shape()
                .unwrap()
                .view()
        )
        .unwrap()
        .is_none()
    );
}

#[test]
fn a_blank_line_before_a_link_counts_its_empty_shape_run() {
    let source = group(pair());
    let file = edit_xml(&source, |xml| {
        xml.replacen("<a:r><a:t>First</a:t></a:r>",r#"<a:r><a:t>first</a:t></a:r><a:br/><a:br/><a:r><a:rPr sz="2400"><a:hlinkClick action="ppaction://hlinkshowjump?jump=lastslide"/></a:rPr><a:t>last</a:t></a:r>"#,1)
    });
    let out = replay(&file);
    let path = "/slide[1]/group[1]/shape[1]/paragraph[1]";
    assert_eq!(
        prop(&out, &format!("{path}/run[3]"), "size").as_deref(),
        Some("24pt")
    );
    assert_eq!(
        prop(&out, &format!("{path}/run[3]"), "link").as_deref(),
        Some("lastslide")
    );
    assert_eq!(prop(&out, &format!("{path}/run[2]"), "link"), None);
}

#[test]
fn omitted_accessibility_titles_have_their_own_count() {
    let file = edit_xml(&group(pair()), |xml| {
        xml.replace("name=\"First\"", "name=\"First\" title=\"A\"")
            .replace("name=\"Second\"", "name=\"Second\" title=\"B\"")
    });
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.message().contains("2 shapes")
                && e.message().contains("title")
                && e.message().contains("/group[1]/shape[1]"))
    );
    assert!(replay(&file).get(GROUP).is_ok());
}

#[test]
fn grouped_paragraph_alignment_is_not_broadcast_to_the_next_paragraph() {
    let file = edit_xml(&group(pair()), |xml| {
        xml.replace("<a:p><a:r><a:t>First</a:t></a:r></a:p>", r#"<a:p><a:pPr algn="ctr"/><a:r><a:t>First</a:t></a:r></a:p><a:p><a:r><a:t>plain</a:t></a:r></a:p>"#)
    });
    let path = "/slide[1]/group[1]/shape[1]";
    let output = replay(&file);
    assert_eq!(
        prop(&output, &format!("{path}/paragraph[2]"), "align"),
        None
    );
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.message().contains("paragraph formatting") && e.message().contains(path))
    );
}
