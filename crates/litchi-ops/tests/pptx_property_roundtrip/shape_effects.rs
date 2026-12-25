//! Direct PPTX paints, effects, warning mode and replay.
use super::*;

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

pub(super) fn painted_shape(paint: &str) -> File {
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

pub(super) fn replay_paint(source: &File, lossy: bool) -> File {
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
        gradient.replace(r#"scaled="1""#, r#"scaled="invalid""#),
        format!(r#"<a:gradFill>{stops}<a:path path="circle"/></a:gradFill>"#),
    ] {
        let file = painted_shape(&xml);
        assert_eq!(value(&file, SHAPE, "gradient"), None);
        assert_eq!(value(&replay_paint(&file, true), SHAPE, "gradient"), None);
        let saved = file
            .set(
                SHAPE,
                props! {
                    Key::wire("gradient") => "linear;accent1;accent2;45",
                    Key::wire("opacity") => 0.5
                },
            )
            .unwrap();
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
    let saved = file
        .set(
            SHAPE,
            props! {
                Key::wire("fill") => "FF0000",
                Key::wire("gradient") => "none",
                Key::wire("opacity") => 0.5
            },
        )
        .unwrap();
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

#[test]
fn shape_transforms_are_warned_once_and_explicit_replacements_take_effect() {
    let file = painted_shape(concat!(
        r#"<a:pattFill prst="pct20"><a:fgClr><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:fgClr>"#,
        r#"<a:bgClr><a:schemeClr val="bg1"/></a:bgClr></a:pattFill>"#,
        r#"<a:ln><a:solidFill><a:schemeClr val="accent1"><a:alpha val="40000"/></a:schemeClr></a:solidFill></a:ln>"#,
        r#"<a:effectLst><a:glow rad="12700"><a:schemeClr val="accent1"><a:satMod val="75000"/></a:schemeClr></a:glow>"#,
        r#"<a:innerShdw><a:srgbClr val="000000"><a:tint val="60000"/></a:srgbClr></a:innerShdw>"#,
        r#"<a:outerShdw rotWithShape="0"><a:schemeClr val="accent2"><a:shade val="50000"/></a:schemeClr></a:outerShdw></a:effectLst>"#,
    ));
    let replay = replay_paint(&file, true);
    assert_eq!(value(&file, SHAPE, "lineOpacity").as_deref(), Some("0.4"));
    assert_eq!(value(&replay, SHAPE, "lineOpacity"), None);
    for key in ["pattern", "glow", "innerShadow", "shadow"] {
        assert_eq!(value(&file, SHAPE, key), None, "{key}");
        assert_eq!(value(&replay, SHAPE, key), None, "{key}");
    }
    let saved = file
        .set(
            SHAPE,
            props! {
                Key::wire("pattern") => "pct20:accent1:bg1",
                Key::wire("glow") => "accent1-1-100",
                Key::wire("innerShadow") => "#000000-0-0-0-100",
                Key::wire("shadow") => "accent2-0-0-0-100",
            },
        )
        .unwrap();
    let xml = slide_xml(&saved);
    for name in ["lumMod", "satMod", "tint", "shade"] {
        assert!(!xml.contains(&format!("<a:{name} ")), "{name}");
    }
    assert_eq!(value(&saved, SHAPE, "lineOpacity").as_deref(), Some("0.4"));
}

#[test]
fn shape_opacity_survives_dump_without_rounding_to_an_alpha_byte() {
    let file = painted_shape("")
        .set(
            SHAPE,
            props! {
                Key::wire("fill") => "FF0000",
                Key::wire("opacity") => 0.32123,
                Key::wire("line") => "3366AA",
                Key::wire("lineOpacity") => 0.54321,
            },
        )
        .unwrap();
    let replay = replay_paint(&file, false);
    for key in ["fill", "line", "opacity", "lineOpacity"] {
        let expected = value(&file, SHAPE, key).unwrap();
        assert_eq!(value(&replay, SHAPE, key), Some(expected), "{key}");
    }
}

#[test]
fn power_point_paint_mapping_survives_an_edit_and_warns_on_replay() {
    let gradient = r#"<a:gradFill rotWithShape="0"><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"/></a:gs><a:gs pos="100000"><a:schemeClr val="accent2"/></a:gs></a:gsLst><a:lin ang="2700000" scaled="0"/></a:gradFill>"#;
    let shadow = r#"<a:effectLst><a:outerShdw algn="bl" rotWithShape="0"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>"#;
    let file = painted_shape(&format!("{gradient}<a:ln>{gradient}</a:ln>{shadow}"));
    let replay = replay_paint(&file, true);
    for (key, expected) in [
        ("gradient", "linear;accent1;accent2;45"),
        ("lineGradient", "accent1@0,accent2@100,angle=45deg"),
        ("shadow", "#000000-0-0-0-100"),
    ] {
        assert_eq!(value(&file, SHAPE, key).as_deref(), Some(expected));
        assert_eq!(value(&replay, SHAPE, key).as_deref(), Some(expected));
        let same = file
            .set(SHAPE, props! {Key::wire(key) => expected})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
    let edited = file
        .set(
            SHAPE,
            props! {
                Key::wire("gradient") => "linear;FF0000;0000FF;30",
                Key::wire("lineGradient") => "linear;000000;FFFFFF;60",
                Key::wire("shadow") => "#112233-4-45-3-40"
            },
        )
        .unwrap();
    let xml = slide_xml(&edited);
    assert_eq!(xml.matches(r#"scaled="0""#).count(), 2);
    assert_eq!(xml.matches(r#"rotWithShape="0""#).count(), 3);
    assert!(xml.contains(r#"algn="bl""#));
    for attr in [r#"sx="50000""#, r#"ky="123""#, r#"algn="bad""#] {
        let file = painted_shape(&shadow.replace(r#"algn="bl""#, attr));
        assert_eq!(value(&file, SHAPE, "shadow"), None);
    }
}

#[test]
fn paint_warning_names_the_source_slide_even_if_replay_skips_an_earlier_layout() {
    let bytes = edit_part(&fixture("ooxml/pptx/sample.pptx"), SLIDE, |xml| {
        replace(xml, "<p:spPr/>", "<p:spPr><a:grpFill/></p:spPr>")
    });
    let file = open_bytes(bytes)
        .unwrap()
        .swap("/slide[1]", "/slide[2]")
        .unwrap();
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("paint or effects on /slide[2]")),
        "{:?}",
        dump.warnings()
    );
}
