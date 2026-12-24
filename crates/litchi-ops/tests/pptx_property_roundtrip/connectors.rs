//! Inspect the stored line. A renderer can silently reroute it from the IDs.
use super::*;
use litchi_ops::{BatchItem, BatchMode, Props};

const PATH: &str = "/slide[1]/connector[1]";
const SOURCE: &str = "ooxml/pptx/connectorConnection.pptx";
type Point = [f64; 2];

fn ends(file: &File, id: u32) -> [Point; 2] {
    let package = litchi_pptx::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let slides = package.presentation().unwrap();
    let scene = slides.slide(0).unwrap().unwrap().scene().unwrap();
    let shape = scene.views().find(|sh| sh.id() == Some(id)).unwrap();
    let b = shape.bounds().unwrap();
    let t = shape.transform().unwrap().unwrap();
    let (sin, cos) = (f64::from(t.rotation().value()) / 60000.)
        .to_radians()
        .sin_cos();
    let w = b.width() as f64 * 0.5;
    let h = b.height() as f64 * 0.5;
    [-1., 1.].map(|k| {
        let u = if t.flip_horizontal() { -k * w } else { k * w };
        let v = if t.flip_vertical() { -k * h } else { k * h };
        [
            b.x() as f64 + w + cos * u - sin * v,
            b.y() as f64 + h + sin * u + cos * v,
        ]
    })
}

fn near(got: Point, want: Point) {
    assert!(
        got.iter().zip(want).all(|(g, w)| (g - w).abs() <= 2.0),
        "{got:?} versus {want:?}"
    );
}

#[test]
fn retarget_only_one_end_in_each_orientation() {
    for angle in [0, 90, 180, 270, 37] {
        for flips in 0..4 {
            let attr = format!(
                r#"<a:xfrm rot="{}" flipH="{}" flipV="{}">"#,
                angle * 60000,
                flips & 1,
                flips >> 1
            );
            let bytes = edit_part(&fixture(SOURCE), SLIDE, |xml| {
                replace(xml, r#"<a:xfrm rot="16200000" flipH="1">"#, &attr)
            });
            let file = open_bytes(bytes.clone()).unwrap();
            let before = ends(&file, 7);
            let edit = file
                .edit(|e| e.set(PATH, props! {Key::wire("toIdx")=>3}))
                .unwrap();
            let after = ends(edit.file(), 7);
            near(after[0], before[0]);
            near(after[1], [8365727., 3781886.5]);
            assert!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            let same = edit
                .file()
                .set(PATH, props! {Key::wire("toIdx")=>3})
                .unwrap();
            assert!(same.to_bytes().unwrap() == edit.file().to_bytes().unwrap());
            let second = same
                .set(PATH, props! {Key::wire("fromSide")=>"left"})
                .unwrap();
            let last = ends(&second, 7);
            near(last[0], [3391270., 2587840.5]);
            near(last[1], after[1]);
            let repeated = second
                .set(PATH, props! {Key::wire("fromSide")=>"left"})
                .unwrap();
            assert!(repeated.to_bytes().unwrap() == second.to_bytes().unwrap());
        }
    }
}

#[test]
fn powerpoint_sites_survive_a_batch_round_trip() {
    for (file, id, key, next, original) in [
        (SOURCE, 7, "toIdx", "3", "2"),
        ("ooxml/pptx/curvedConnectors.pptx", 7, "from", "2", "4"),
        ("ooxml/pptx/curvedConnectors.pptx", 7, "to", "3", "5"),
        (
            "ooxml/pptx/curvedConnectors.pptx",
            7,
            "fromSide",
            "bottom",
            "top",
        ),
        (
            "ooxml/pptx/curvedConnectors.pptx",
            7,
            "toSide",
            "right",
            "bottom",
        ),
        ("ooxml/pptx/curvedConnectors.pptx", 7, "toIdx", "3", "2"),
        ("ooxml/pptx/curvedConnectors.pptx", 8, "toIdx", "1", "0"),
        ("ooxml/pptx/elbowConnectors.pptx", 7, "toIdx", "3", "2"),
        ("ooxml/pptx/elbowConnectors.pptx", 8, "fromIdx", "2", "5"),
        ("ooxml/pptx/elbowConnectors.pptx", 8, "toIdx", "2", "1"),
    ] {
        let file = open_bytes(fixture(file)).unwrap();
        let path = if id == 7 {
            PATH
        } else {
            "/slide[1]/connector[2]"
        };
        let before = ends(&file, id);
        let items = [next, original].map(|v| {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire([(key, v)]));
            item
        });
        let changed = file.apply(&items[0]).unwrap();
        let untouched = usize::from(key.starts_with("from"));
        near(ends(changed.file(), id)[untouched], before[untouched]);
        let restored = file.batch(&items, BatchMode::Atomic).unwrap();
        let after = ends(restored.file(), id);
        near(after[0], before[0]);
        near(after[1], before[1]);
    }
}

#[test]
fn unknown_sites_keep_the_drawn_end_and_warn_by_side_name() {
    let bytes = edit_part(&fixture(SOURCE), SLIDE, |s| {
        s.replace("prst=\"rect\"", "prst=\"star17\"")
    });
    let file = open_bytes(bytes).unwrap();
    let before = ends(&file, 7);
    let changed = file.set(PATH, props! {Key::wire("toIdx")=>99}).unwrap();
    assert_eq!(ends(&changed, 7), before);
    let mut item = BatchItem::new("set");
    item.path = Some(PATH.into());
    item.props = Some(Props::from_wire([("EndSide", "top"), ("name", "kept")]));
    assert_eq!(
        file.apply(&item).unwrap_err().code(),
        Code::UnsupportedProperty
    );
    let options =
        litchi_ops::batch::Options::new().unsupported(litchi_ops::batch::Unsupported::Warn);
    let result = file.apply_with(&item, &options).unwrap();
    assert_eq!(result.value().warnings[0].property_wire(), Some("EndSide"));
    assert_eq!(value(result.file(), PATH, "name").as_deref(), Some("kept"));
    assert_eq!(ends(result.file(), 7), before);
}

#[test]
fn one_attached_end_can_move_inside_a_scaled_group() {
    let bytes = edit_part(&fixture(SOURCE), SLIDE, |s| {
        let s = replace(s, r#"<a:endCxn id="9" idx="2"/>"#, "");
        let s = replace(
            &s,
            "<p:cxnSp>",
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="18" name="group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="1000" y="2000"/><a:ext cx="2000000" cy="3000000"/><a:chOff x="500" y="800"/><a:chExt cx="1000000" cy="1000000"/></a:xfrm></p:grpSpPr><p:cxnSp>"#,
        );
        replace(&s, "</p:cxnSp>", "</p:cxnSp></p:grpSp>")
    });
    let file = open_bytes(bytes).unwrap();
    let path = "/slide[1]/group[1]/connector[1]";
    let before = ends(&file, 7);
    let changed = file.set(path, props! {Key::wire("from")=>"9"}).unwrap();
    let [a, b] = ends(&changed, 7);
    near(
        a,
        [
            (7770923. - 1000.) / 2. + 500.,
            (3289176. - 2000.) / 3. + 800.,
        ],
    );
    near(b, before[1]);
}

#[test]
fn custom_sites_use_the_declared_coordinates_and_guide_list() {
    let bytes = edit_part(&fixture(SOURCE), SLIDE, |s| {
        s.replace(r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,r#"<a:custGeom><a:avLst/><a:gdLst><a:gd name="third" fmla="*/ h 1 3"/></a:gdLst><a:cxnLst><a:cxn ang="0"><a:pos x="r" y="third"/></a:cxn><a:cxn ang="5400000"><a:pos x="hc" y="b"/></a:cxn></a:cxnLst><a:pathLst/></a:custGeom>"#)
    });
    let file = open_bytes(bytes).unwrap();
    let right = file.set(PATH, props! {Key::wire("toIdx")=>0}).unwrap();
    near(ends(&right, 7)[1], [8365727., 3289176. + 985421. / 3.]);
    let bottom = right
        .set(PATH, props! {Key::wire("toSide")=>"bottom"})
        .unwrap();
    assert_eq!(value(&bottom, PATH, "endIdx").as_deref(), Some("1"));
    near(ends(&bottom, 7)[1], [7770923., 4274597.]);
}

#[test]
fn plain_frames_use_rectangle_site_numbers() {
    for (source, target) in [
        (SHAPES, PICTURE),
        (SHAPES, TABLE),
        ("ooxml/pptx/radar-chart.pptx", "/slide[1]/chart[1]"),
    ] {
        let file = open_bytes(fixture(source)).unwrap();
        let line = file.add("/slide[1]", NewNode::wire("connector")).unwrap();
        let path = line.path.to_string();
        for (index, side) in ["top", "left", "bottom", "right"].iter().enumerate() {
            let connected = line
                .file
                .set(
                    path.as_str(),
                    Props::from_wire([("to", target), ("toSide", *side)]),
                )
                .unwrap();
            assert_eq!(
                value(&connected, &path, "endIdx"),
                Some(index.to_string()),
                "{target} {side}"
            );
        }
    }
}

#[test]
fn a_site_missing_on_the_new_target_becomes_the_facing_one() {
    const CURVED: &str = "ooxml/pptx/curvedConnectors.pptx";
    const ELBOW: &str = "ooxml/pptx/elbowConnectors.pptx";
    let path = "/slide[1]/connector[2]";
    for (source, target, site, start) in [
        (CURVED, "/slide[1]/shape[1]", "3", [2080181., 2240914.5]),
        (CURVED, "/slide[1]/shape[2]", "3", [3013435., 4082625.5]),
        (ELBOW, "/slide[1]/shape[@id=4]", "0", [4457308., 3959256.]),
    ] {
        let file = open_bytes(fixture(source)).unwrap();
        let before = ends(&file, 8);
        let changed = file.set(path, props! {Key::wire("from")=>target}).unwrap();
        assert_eq!(value(&changed, path, "startIdx").as_deref(), Some(site));
        let after = ends(&changed, 8);
        near(after[0], start);
        near(after[1], before[1]);
        // An index the caller names is stored even if the target lacks it.
        let typed = file
            .set(path, Props::from_wire([("from", target), ("fromIdx", "6")]))
            .unwrap();
        assert_eq!(value(&typed, path, "startIdx").as_deref(), Some("6"));
        assert_eq!(ends(&typed, 8), before);
    }
}

#[test]
fn swapped_ends_choose_sites_that_both_targets_have() {
    let path = "/slide[1]/connector[2]";
    let file = open_bytes(fixture("ooxml/pptx/curvedConnectors.pptx")).unwrap();
    let swapped = file
        .set(path, Props::from_wire([("from", "2"), ("to", "3")]))
        .unwrap();
    // The snipped rectangle has no site 6, and the ellipse keeps site 0.
    assert_eq!(value(&swapped, path, "startIdx").as_deref(), Some("3"));
    assert_eq!(value(&swapped, path, "endIdx").as_deref(), Some("0"));
    let [start, end] = ends(&swapped, 8);
    near(start, [8281448., 3432175.]);
    near(end, [8248454., 1461155.]);
}

#[test]
fn an_unknown_target_shape_stores_site_zero_and_keeps_the_line() {
    let path = "/slide[1]/connector[2]";
    let bytes = edit_part(&fixture("ooxml/pptx/curvedConnectors.pptx"), SLIDE, |s| {
        s.replace("prst=\"rect\"", "prst=\"star17\"")
    });
    let file = open_bytes(bytes).unwrap();
    let before = ends(&file, 8);
    let changed = file
        .set(path, props! {Key::wire("from")=>"/slide[1]/shape[1]"})
        .unwrap();
    assert_eq!(value(&changed, path, "startIdx").as_deref(), Some("0"));
    assert_eq!(ends(&changed, 8), before);
}

#[test]
fn a_round_picture_uses_the_sites_of_its_own_shape() {
    let line = open_bytes(fixture(SHAPES))
        .unwrap()
        .add("/slide[1]", NewNode::wire("connector"))
        .unwrap();
    let path = line.path.to_string();
    let bytes = edit_part(&line.file.to_bytes().unwrap(), SLIDE, |s| {
        let at = s.find("<p:pic>").unwrap();
        let (head, tail) = s.split_at(at);
        format!(
            "{head}{}",
            tail.replacen("prst=\"rect\"", "prst=\"ellipse\"", 1)
        )
    });
    let file = open_bytes(bytes).unwrap();
    for (side, index) in [("top", "0"), ("left", "2"), ("bottom", "4"), ("right", "6")] {
        let connected = file
            .set(
                path.as_str(),
                Props::from_wire([("to", PICTURE), ("toSide", side)]),
            )
            .unwrap();
        assert_eq!(
            value(&connected, &path, "endIdx").as_deref(),
            Some(index),
            "{side}"
        );
    }
}
