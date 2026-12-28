//! DrawingML effects on worksheet shapes and pictures.
use super::{File, NewNode, PNG, prop, props, reopen, workbook};
use litchi_ops::{Key, PropValue::Null};

const SHAPE: &str = "/Sheet1/shape[1]";
const PICTURE: &str = "/Sheet1/picture[1]";
const LINK: &str = "https://example.org/a?x=1&y=2";
const GRADIENT: &str = "FF0000@0,accent1@15,0000FF@100,angle=45deg";

fn drawing(file: &File, change: impl FnOnce(&str) -> String) -> File {
    use litchi_opc::{OpcPackage, PackURI};
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = package
        .get_part_mut(&PackURI::new("/xl/drawings/drawing1.xml").unwrap())
        .unwrap();
    let xml = change(std::str::from_utf8(part.blob()).unwrap());
    part.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

#[test]
fn direct_values_are_replayable_and_local() {
    let values = [
        ("softEdge", "2pt"),
        ("reflection", "half"),
        ("shadow", "#000000-4-45-3-40"),
        ("glow", "#4472C4BF-8-75"),
        ("hyperlink", LINK),
    ];
    let mut file = workbook();
    for mut node in [
        NewNode::wire("shape").prop(Key::wire("gradientFill"), GRADIENT),
        NewNode::wire("picture").prop(Key::wire("src"), PNG),
    ] {
        for (key, v) in values {
            node = node.prop(Key::wire(key), v);
        }
        file = file.add("/Sheet1", node).unwrap().file;
    }
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let before = file.to_bytes().unwrap();
        for path in [PICTURE, SHAPE] {
            for (key, expected) in values
                .into_iter()
                .chain((path == SHAPE).then_some(("gradientFill", GRADIENT)))
            {
                let got = prop(&file, path, key).unwrap();
                assert_eq!(got, expected, "{path} {key}");
                let same = file.set(path, props! {Key::wire(key)=>got}).unwrap();
                assert_eq!(same.to_bytes().unwrap(), before, "{key}");
            }
            let edit = file
                .edit(|e| {
                    e.set(
                        path,
                        props! {
                            Key::wire("shadow")=>Null,Key::wire("glow")=>"accent1-4-50",
                            Key::wire("hyperlink")=>"none", Key::wire("reflection")=>"full"
                        },
                    )
                })
                .unwrap();
            let after = reopen(edit.file(), eager);
            assert_eq!(prop(&after, path, "glow").as_deref(), Some("accent1-4-50"));
            assert_eq!(prop(&after, path, "reflection").as_deref(), Some("full"));
            assert_eq!(prop(&after, path, "shadow"), None);
            assert_eq!(prop(&after, path, "hyperlink"), None);
            let other = if path == SHAPE { PICTURE } else { SHAPE };
            assert_eq!(prop(&after, other, "hyperlink").as_deref(), Some(LINK));
            assert_eq!(prop(&after, other, "shadow").as_deref(), Some(values[2].1));
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
        }
        for args in [
            props! {Key::wire("fill")=>"112233",Key::wire("gradientFill")=>GRADIENT},
            props! {Key::wire("gradientFill")=>GRADIENT,Key::wire("fill")=>"112233"},
            props! {Key::wire("glow")=>"true",Key::wire("Glow")=>"none"},
            props! {Key::wire("shadow")=>"not-a-shadow",Key::wire("softEdge")=>"5pt"},
        ] {
            assert!(file.set(SHAPE, args).is_err());
        }
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

#[test]
fn direct_children_keep_their_order_and_unknown_bytes() {
    let base = workbook()
        .add("/Sheet1", NewNode::wire("shape"))
        .unwrap()
        .file;
    let dump = base.dump().unwrap();
    if base.format() == Some(litchi_core::FileFormat::Xlsx) {
        assert!(dump.warnings().is_empty());
        let replay = workbook()
            .batch(dump.items(), litchi_ops::BatchMode::Atomic)
            .unwrap();
        assert!(replay.file().get(SHAPE).is_ok());
    } else {
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("drawing"))
                .count(),
            1
        );
    }
    let prefix = "<a:blur rad='25'/><!--keep-->";
    let suffix = "<a:scene3d/><a:extLst><a:ext uri='other'><a:glow xmlns:a='urn:unknown'/></a:ext></a:extLst>";
    let f = drawing(&base, |s| {
        s.replace(
            "</xdr:spPr>",
            &format!(
                "<a:effectLst>{prefix}<a:softEdge rad='12700'/></a:effectLst>{suffix}</xdr:spPr>"
            ),
        )
    });
    assert_eq!(prop(&f, SHAPE, "glow"), None);
    let out=f.set(SHAPE,props!{Key::wire("softEdge")=>"1pt",Key::wire("shadow")=>"true",Key::wire("glow")=>"true"}).unwrap();
    drawing(&out, |s| {
        assert!(s.contains(prefix) && s.contains(suffix));
        assert!(s.find("<a:glow").unwrap() < s.find("<a:outerShdw").unwrap());
        assert!(s.find("<a:outerShdw").unwrap() < s.find("<a:softEdge rad='12700'").unwrap());
        s.to_owned()
    });
}

#[test]
fn effect_graph_refusal_identifies_only_the_unsupported_key() {
    use litchi_ops::{
        BatchItem, Code, Props,
        batch::{Options, Unsupported},
    };
    let base = workbook()
        .add("/Sheet1", NewNode::wire("shape"))
        .unwrap()
        .file;
    let f = drawing(&base, |s| {
        s.replace("</xdr:spPr>", "<a:effectDag/></xdr:spPr>")
    });
    let mut item = BatchItem::new("set");
    item.path = Some(SHAPE.into());
    item.props = Some(Props::from_wire([("shadow", "true"), ("alt", "ok")]));
    let err = f.apply(&item).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("shadow"));
    let out = f
        .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(out.value().warnings.len(), 1);
    assert_eq!(prop(out.file(), SHAPE, "alt").as_deref(), Some("ok"));
}

#[test]
fn mixed_appearance_and_effect_keys_apply_together() {
    use litchi_ops::{
        BatchItem, Props,
        batch::{Options, Unsupported},
    };
    for (kind, path, other) in [("picture", PICTURE, "title"), ("shape", SHAPE, "text")] {
        let mut node = NewNode::wire(kind);
        if kind == "picture" {
            node = node.prop(Key::wire("src"), PNG);
        }
        let file = workbook().add("/Sheet1", node).unwrap().file;
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([
            ("glow", "true"),
            ("unavailable", "test"),
            (other, "ok"),
        ]));
        let out = file
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(out.value().warnings[0].property_wire(), Some("unavailable"));
        assert_eq!(prop(out.file(), path, other).as_deref(), Some("ok"));
        assert_eq!(
            prop(out.file(), path, "glow").as_deref(),
            Some("#4472C4BF-8-75")
        );
    }
}

#[test]
fn foreign_markup_and_alternate_effects_cannot_be_partially_replaced() {
    let base = workbook()
        .add("/Sheet1", NewNode::wire("shape"))
        .unwrap()
        .file;
    for xml in [
        r#"<a:effectLst><a:softEdge xmlns:x="urn:other" x:data="preserve" rad="12700"/></a:effectLst>"#,
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:other"><mc:Choice Requires="v"><a:effectLst><a:softEdge rad="12700"/></a:effectLst></mc:Choice><mc:Fallback><a:effectLst><a:softEdge rad="25400"/></a:effectLst></mc:Fallback></mc:AlternateContent>"#,
    ] {
        let f = drawing(&base, |s| {
            s.replace("</xdr:spPr>", &format!("{xml}</xdr:spPr>"))
        });
        let before = f.to_bytes().unwrap();
        assert!(
            f.set(
                SHAPE,
                props! {Key::wire("glow")=>"true",Key::wire("softEdge")=>"3pt"}
            )
            .is_err()
        );
        assert_eq!(f.to_bytes().unwrap(), before);
    }
}

#[test]
fn excel_gradient_angle_is_not_a_color_stop() {
    let added = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("shape").prop(Key::wire("gradientFill"), "FF6B6B-4ECDC4:45"),
        )
        .unwrap();
    let file = reopen(&added.file, false);
    let gradient = prop(&file, SHAPE, "gradientFill").unwrap();
    assert_eq!(gradient, "linear;FF6B6B;4ECDC4;45");
    let same = file
        .set(SHAPE, props! {Key::wire("gradientFill")=>gradient})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn office_mapping_survives_equal_and_changed_values() {
    let book = workbook()
        .add("/Sheet1", NewNode::wire("shape"))
        .unwrap()
        .file;
    let office = r#"<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:prstClr val="red"/></a:gs><a:gs pos="100000"><a:schemeClr val="accent1"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:effectLst><a:outerShdw blurRad="63500" algn="ctr" sx="100000" sy="100000" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw></a:effectLst>"#;
    let f = drawing(&book, |s| {
        s.replace("</xdr:spPr>", &format!("{office}</xdr:spPr>"))
    });
    for eager in [false, true] {
        let f = reopen(&f, eager);
        let before = f.to_bytes().unwrap();
        for (key, expected) in [
            ("shadow", "#000000-5-0-0-40"),
            ("gradientFill", "linear;FF0000;accent1;90"),
        ] {
            assert_eq!(prop(&f, SHAPE, key).as_deref(), Some(expected));
            assert_eq!(
                f.set(SHAPE, props! {Key::wire(key)=>expected})
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
        }
        let edited=f.edit(|e|e.set(SHAPE,props!{Key::wire("shadow")=>"red-4-45-3-40",Key::wire("gradientFill")=>"red-blue"})).unwrap();
        drawing(edited.file(), |s| {
            for attr in [r#"algn="ctr""#, r#"scaled="0""#, r#"rotWithShape="1""#] {
                assert!(s.contains(attr), "{attr}");
            }
            s.to_owned()
        });
        assert_eq!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let solid = f.set(SHAPE, props! {Key::wire("fill")=>"00FF00"}).unwrap();
        assert_eq!(prop(&solid, SHAPE, "gradientFill"), None);
        assert_eq!(prop(&solid, SHAPE, "fill").as_deref(), Some("#00FF00"));
    }
}

#[test]
fn inherited_effects_return_only_when_the_edit_empties_the_list() {
    let file = workbook()
        .add("/Sheet1", NewNode::wire("shape"))
        .unwrap()
        .file;
    let styled = drawing(&file, |s| {
        s.replace("</xdr:spPr>",r#"</xdr:spPr><xdr:style><a:effectRef idx="1"><a:schemeClr val="accent1"/></a:effectRef></xdr:style>"#)
    });
    let changed = styled
        .set(
            SHAPE,
            props! {Key::wire("glow")=>"true",Key::wire("shadow")=>"000000:4:45"},
        )
        .unwrap();
    let cleared = changed
        .set(
            SHAPE,
            props! {Key::wire("shadow")=>"false",Key::wire("glow")=>Null},
        )
        .unwrap();
    drawing(&cleared, |s| {
        assert!(s.contains("effectRef") && !s.contains("effectLst"));
        s.to_owned()
    });
    let empty = drawing(&file, |s| {
        s.replace("</xdr:spPr>", "<a:effectLst/></xdr:spPr>")
    });
    assert_eq!(
        empty
            .set(SHAPE, props! {Key::wire("glow")=>"false"})
            .unwrap()
            .to_bytes()
            .unwrap(),
        empty.to_bytes().unwrap()
    );
    let removed = file.remove(SHAPE).unwrap();
    for eager in [true, false] {
        assert!(
            reopen(&removed, eager)
                .dump()
                .unwrap()
                .warnings()
                .is_empty()
        );
    }
}

#[test]
fn drawing_offsets_and_effect_bindings_follow_the_source_xml() {
    let file = workbook()
        .add("/Sheet1", NewNode::wire("shape"))
        .unwrap()
        .file;
    let edited = drawing(&file, |s| format!("\u{feff}{s}"));
    let text = edited
        .set(SHAPE, props! {Key::wire("text")=>"Named"})
        .unwrap();
    assert_eq!(
        text.get(SHAPE).unwrap().view().text().unwrap().as_deref(),
        Some("Named")
    );
    let added = text.add("/Sheet1", NewNode::wire("shape")).unwrap().file;
    drawing(&added, |s| {
        assert!(s.starts_with('\u{feff}'));
        s.to_owned()
    });
    let local = drawing(&file, |s| {
        s.replace("</xdr:spPr>", r#"<d:effectLst xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/mai&#110;"><d:softEdge rad="12700"/></d:effectLst></xdr:spPr>"#)
    });
    assert_eq!(prop(&local, SHAPE, "softEdge").as_deref(), Some("1pt"));
    let changed = local
        .set(SHAPE, props! {Key::wire("softEdge")=>"2pt"})
        .unwrap();
    drawing(&changed, |s| {
        assert_eq!(s.matches(":effectLst>").count(), 1);
        s.to_owned()
    });
    assert_eq!(prop(&changed, SHAPE, "softEdge").as_deref(), Some("2pt"));
}

#[test]
fn foreign_shadow_does_not_inherit_the_previous_anchors_namespace() {
    let mut file = workbook();
    for _ in 0..2 {
        file = file.add("/Sheet1", NewNode::wire("shape")).unwrap().file;
    }
    let file = drawing(&file, |s| {
        s.replacen(
            "<xdr:spPr>",
            r#"<xdr:spPr xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main">"#,
            1,
        )
        .replace("<xdr:spPr>", r#"<xdr:spPr xmlns:d="urn:foreign">"#)
        .replace(
            "</xdr:spPr>",
            "<d:effectLst><d:softEdge rad='12700'/></d:effectLst></xdr:spPr>",
        )
    });
    assert_eq!(prop(&file, SHAPE, "softEdge").as_deref(), Some("1pt"));
    assert_eq!(prop(&file, "/Sheet1/shape[2]", "softEdge"), None);
}

#[test]
fn state_refusals_identify_the_markup_owner_and_retry_the_other_keys() {
    use litchi_ops::{
        BatchItem, Code, Props,
        batch::{Options, Unsupported},
    };
    let file = workbook()
        .add("/Sheet1", NewNode::wire("shape"))
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("picture").prop(Key::wire("src"), PNG),
        )
        .unwrap()
        .file;
    let foreign = r#"<a:effectLst><a:glow rad="5" xmlns:v="urn:extra" v:data="keep"><a:srgbClr val="000000"/></a:glow></a:effectLst>"#;
    let branches = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:other"><mc:Choice Requires="v"><a:effectLst/></mc:Choice><mc:Fallback><a:effectLst/></mc:Fallback></mc:AlternateContent>"#;
    for (markup, key, value) in [
        (foreign, "gLoW", "true"),
        (foreign, "GlOw", "none"),
        (branches, "GlOw", "true"),
        (branches, "HyperLink", LINK),
        ("<a:effectLst/><a:effectLst/>", "GradientFill", "red-blue"),
    ] {
        let f = drawing(&file, |xml| {
            xml.replace("</xdr:spPr>", &format!("{markup}</xdr:spPr>"))
        });
        for path in [SHAPE, PICTURE] {
            if key == "GradientFill" && path == PICTURE {
                continue;
            }
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire([(key, value), ("alt", "applied")]));
            let err = f.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(key));
            let out = f
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(out.value().warnings[0].property_wire(), Some(key));
            assert_eq!(prop(out.file(), path, "alt").as_deref(), Some("applied"));
            drawing(out.file(), |xml| {
                assert!(xml.contains(markup));
                xml.to_owned()
            });
        }
    }
}

#[test]
fn distinct_shadows_keep_their_own_color_and_distance() {
    let mut file = workbook();
    for _ in 0..4 {
        file = file.add("/Sheet1", NewNode::wire("shape")).unwrap().file;
    }
    let colors = ["112233", "445566", "112233", "778899"];
    let file = drawing(&file, |xml| {
        let mut edited = xml.to_owned();
        for i in (0..4).rev() {
            let start = edited.match_indices("</xdr:spPr>").nth(i).unwrap().0;
            let dist = if i == 3 { 25400 } else { 12700 };
            edited.insert_str(start, &format!(
                r#"<a:effectLst><a:outerShdw dist="{dist}" algn="tl" rotWithShape="0"><a:srgbClr val="{}"/></a:outerShdw></a:effectLst>"#, colors[i]
            ));
        }
        edited
    });
    for eager in [true, false] {
        let opened = reopen(&file, eager);
        for (i, color) in colors.iter().enumerate() {
            let path = format!("/Sheet1/shape[{}]", i + 1);
            let dist = if i == 3 { 2 } else { 1 };
            assert_eq!(
                prop(&opened, &path, "shadow"),
                Some(format!("#{color}-0-0-{dist}-100"))
            );
        }
    }
}

#[test]
fn repeated_effects_apply_once_or_warn_and_leave_the_original() {
    use litchi_ops::{
        BatchItem, Code, Props,
        batch::{Options, Unsupported},
    };
    for (kind, path, key, value, other, expected) in [
        ("shape", SHAPE, "GlOw", "true", "red", "#4472C4BF-8-75"),
        (
            "shape",
            SHAPE,
            "HyperLink",
            LINK,
            "https://different.example/",
            LINK,
        ),
        (
            "picture",
            PICTURE,
            "ShAdOw",
            "true",
            "red",
            "#000000-4-45-3-40",
        ),
    ] {
        for add in [true, false] {
            let mut file = workbook();
            let mut node = NewNode::wire(kind);
            if kind == "picture" {
                node = node.prop(Key::wire("src"), PNG);
            }
            if !add {
                file = file.add("/Sheet1", node).unwrap().file;
            }
            for second in [value, other] {
                let mut props = Props::from_wire([(key, value), ("alt", "ok")]);
                props.push(Key::wire(key.to_ascii_lowercase()), second);
                let mut item = BatchItem::new(if add { "add" } else { "set" });
                if add {
                    item.parent = Some("/Sheet1".into());
                    item.kind = Some(kind.into());
                    if kind == "picture" {
                        props.push(Key::wire("src"), PNG);
                    }
                } else {
                    item.path = Some(path.into());
                }
                item.props = Some(props);
                let conflict = second != value;
                if conflict {
                    let err = file.apply(&item).unwrap_err();
                    assert_eq!(err.code(), Code::UnsupportedProperty);
                    assert_eq!(err.property_wire(), Some(key));
                }
                let edit = file
                    .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                    .unwrap();
                assert_eq!(edit.value().warnings.len(), usize::from(conflict));
                assert_eq!(prop(edit.file(), path, "alt").as_deref(), Some("ok"));
                assert_eq!(
                    prop(edit.file(), path, &key.to_ascii_lowercase()).as_deref(),
                    (!conflict).then_some(expected)
                );
            }
        }
    }
}

#[test]
fn clearing_out_of_order_effects_restores_inheritance() {
    let file = workbook().add("/Sheet1", NewNode::wire("shape")).unwrap();
    let original = drawing(&file, |s| {
        let color = r#"<a:srgbClr val="000000"/>"#;
        s.replace("</xdr:spPr>", &format!(
            r#"<a:effectLst><a:softEdge rad="12700"/><a:outerShdw>{color}</a:outerShdw><a:glow>{color}</a:glow></a:effectLst></xdr:spPr>"#
        ))
    });
    let cleared = original
        .set(
            SHAPE,
            props! {
                Key::wire("glow")=>"none", Key::wire("shadow")=>"none",
                Key::wire("softEdge")=>"none", Key::wire("reflection")=>"none"
            },
        )
        .unwrap();
    drawing(&cleared, |xml| {
        assert!(!xml.contains("effectLst"));
        xml.to_owned()
    });
}
