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
    assert_eq!(
        base.dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|w| w.message().contains("drawing"))
            .count(),
        1
    );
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
