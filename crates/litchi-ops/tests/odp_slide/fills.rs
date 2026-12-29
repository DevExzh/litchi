//! Shared drawing resources in packaged and flat presentations.
use super::{FIRST, FLAT, check, pictures::PNG, presentations, xml};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, Key, NewNode, Props,
    batch::{Options, Unsupported},
    props,
};

const A: &str = "/slide[1]/shape[1]";
const B: &str = "/slide[1]/shape[2]";
const LINEAR: &str = "linear;FF0000;0000FF;0";
const HATCH: &str = "diagCross:#FF0000:#0000FF";

fn source() -> String {
    FLAT.replace("<office:automatic-styles>",r##"<office:styles><d:gradient d:name="Shared" d:style="linear" d:angle="90deg" d:start-color="#ff0000" d:end-color="#0000ff"/></office:styles>
    <office:automatic-styles><style:style style:name="Paint" style:family="graphic"><style:graphic-properties d:fill="gradient" d:fill-gradient-name="Shared" d:opacity="60%" d:shadow="hidden"/></style:style>"##)
    .replace(r#"<d:frame p:class="title">"#,r#"<d:rect d:style-name="Paint"/><d:frame d:style-name="Paint">"#)
}

fn styles(file: &File) -> String {
    let bytes = file.to_bytes().unwrap();
    if bytes.starts_with(b"PK") {
        litchi_odp::Package::from_bytes(&bytes)
            .unwrap()
            .presentation()
            .unwrap()
            .styles_xml()
            .unwrap()
            .to_owned()
    } else {
        xml(file)
    }
}

#[test]
fn replace_only_the_last_reference_and_undo() {
    for file in presentations(&source()) {
        check(&file, A, "gradient", LINEAR);
        let same = file.set(A, props! {Key::wire("gradient")=>LINEAR}).unwrap();
        assert_eq!(file.to_bytes().unwrap(), same.to_bytes().unwrap());
        let first = file
            .set(
                A,
                props! {Key::wire("pattern")=>HATCH,Key::wire("opacity")=>0.6},
            )
            .unwrap();
        check(&first, A, "pattern", HATCH);
        check(&first, B, "gradient", LINEAR);
        check(&first, A, "opacity", "0.6");
        assert_eq!(styles(&first).matches(":hatch ").count(), 1);
        let changed = first
            .edit(|tx| {
                tx.set(
                    B,
                    props! {Key::wire("opacity")=>0.6,Key::wire("pattern")=>HATCH},
                )?;
                Ok(())
            })
            .unwrap();
        let after = changed.file();
        check(after, B, "pattern", HATCH);
        // The packaged fixture has a second automatic style in
        // styles.xml. Flat documents have just one style.
        assert_eq!(
            styles(after).contains(":gradient "),
            after.to_bytes().unwrap().starts_with(b"PK")
        );
        assert_eq!(styles(after).matches(":hatch ").count(), 1);
        assert_eq!(xml(after).matches("d:shadow=\"hidden\"").count(), 2);
        assert_eq!(
            changed
                .patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            first.to_bytes().unwrap()
        );
    }
}

const OLD_IMPRESS: &str = "LibreOffice/6.4.7.2$Linux_X86_64 LibreOffice_project/40";

fn angled_source(producer: &str, version: &str, raw: &str) -> String {
    let version = if version.is_empty() {
        String::new()
    } else {
        format!(
            r#"d:version="1.3" xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:version="{version}""#
        )
    };
    let meta = if producer.is_empty() {
        String::new()
    } else {
        format!(
            r#"<office:meta><generator xmlns="urn:oasis:names:tc:opendocument:xmlns:meta:1.0">{producer}</generator></office:meta>"#
        )
    };
    source()
        .replace("90deg", raw)
        .replace(r#"office:version="1.3""#, &version)
        .replace("<office:styles>", &format!("{meta}<office:styles>"))
}

#[test]
fn gradient_angles_follow_the_generator_in_both_containers() {
    let open = "OpenOffice/4.1.6$Win32 OpenOffice.org_project/416m1$Build-9790";
    let star = "StarOffice/9$Win32 StarOffice_project/320m18$Build-9502";
    let early = "OpenOffice.org/3.0$Linux OpenOffice.org_project/300m15$Build-9379";
    let later = "OpenOffice.org/3.0$Linux OpenOffice.org_project/300m15$Build-9380";
    let lo4 = "LibreOffice/4.2.0.1$Linux  LibreOffice_project/5";
    let lo5 = "LibreOffice/5.1.6.2$Linux LibreOffice_project/10";
    let ooo = "OpenOffice.org/3.2$Win32 OpenOffice.org_project/320m18$Build-9502";
    let lo7 = "LibreOffice/7.0.0.0$Linux LibreOffice_project/40";
    let recent = "LibreOffice/26.2$Linux LibreOffice_project/40";
    let malformed = "LibreOffice/é.4$Linux LibreOffice_project/40";
    let short_lo = "LibreOffice/6.4.7.2$Linux_X86_64";
    let powerpoint = "MicrosoftOffice/14.0 MicrosoftPowerPoint";
    for (producer, version, raw, angle, expected) in [
        (OLD_IMPRESS, "1.2", "900", "0", "900"),
        (lo4, "1.2", "600", "30", "900"),
        (lo5, "1.2", "300", "60", "900"),
        (
            "\n  LibreOffice/5.1.6.2$Linux LibreOffice_project/10 ",
            "1.2",
            "300",
            "60",
            "900",
        ),
        ("litchi", "1.10", "300", "60", "900"),
        (OLD_IMPRESS, "1.2", "45deg", "45", "900"),
        (open, "1.2", "600", "30", "900"),
        (ooo, "1.2", "300", "60", "900"),
        (early, "1.2", "600", "30", "900"),
        (later, "1.2", "600", "210", "90deg"),
        (star, "1.2", "450", "45", "900"),
        (star, "1.1", "450", "45", "900"),
        ("litchi", "1.1", "600", "30", "900"),
        ("litchi", "1.0", "600", "30", "900"),
        ("", "", "600", "30", "900"),
        ("", "1.2", "600", "210", "90deg"),
        ("litchi", "1.2", "600", "210", "90deg"),
        (lo7, "1.2", "600", "210", "90deg"),
        (recent, "1.2", "600", "210", "90deg"),
        (malformed, "1.2", "600", "210", "90deg"),
        (short_lo, "1.2", "600", "210", "90deg"),
        ("OpenOffice/4.1.6$Win32", "1.2", "600", "210", "90deg"),
        (OLD_IMPRESS, "1.3", "600", "210", "90deg"),
        (open, "1.3", "600", "210", "90deg"),
        ("", "1.3", "45", "45", "90deg"),
        ("LibreOffice/26", "1.3", "450", "0", "90deg"),
        ("Other", "1.3", "30deg", "60", "90deg"),
        ("OpenOffice", "1.3", "30", "60", "90deg"),
        (powerpoint, "1.3", "450", "45", "900"),
        ("MicrosoftPowerPoint", "1.3", "45deg", "45", "900"),
    ] {
        let input = angled_source(producer, version, raw);
        for file in presentations(&input) {
            let value = format!("linear;FF0000;0000FF;{angle}");
            check(&file, A, "gradient", &value);
            let same = file
                .set(A, props! {Key::wire("gradient")=>value.as_str()})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
            let changed = file
                .set(A, props! {Key::wire("gradient")=>"linear;11AABB;332211;0"})
                .unwrap();
            assert!(
                styles(&changed).contains(&format!(r#"draw:angle="{expected}""#)),
                "{producer}"
            );
            check(&changed, A, "gradient", "linear;11AABB;332211;0");
            check(&changed, B, "gradient", &value);
            let cleared = changed
                .set(A, props! {Key::wire("gradient")=>"none"})
                .unwrap();
            check(&cleared, A, "fill", "none");
            check(&cleared, B, "gradient", &value);
        }
    }
}

#[test]
fn legacy_gradient_angles_survive_dump_into_a_modern_presentation() {
    let input = angled_source(OLD_IMPRESS, "1.2", "600").replace(
        r#"<d:rect d:style-name="Paint"/>"#,
        r#"<d:rect d:style-name="Paint" svg:width="4cm" svg:height="1cm"/>"#,
    );
    for file in presentations(&input) {
        let dump = file.dump().unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        check(replay.file(), A, "gradient", "linear;FF0000;0000FF;30");
        assert!(styles(replay.file()).contains(r#"draw:angle="60deg""#));
    }
}

#[test]
fn gradient_geometries_and_reversals() {
    for file in presentations(&source()) {
        for kind in [
            "linear",
            "axial",
            "radial",
            "ellipsoid",
            "square",
            "rectangular",
        ] {
            let a = if kind == "radial" { 0 } else { 45 };
            let center = if matches!(kind, "linear" | "axial") {
                ""
            } else {
                ";cx=25;cy=75"
            };
            let text = format!("{kind};AABBCC;334455;{a};border=20{center}");
            let changed = file
                .set(A, props! {Key::wire("gradient")=>text.as_str()})
                .unwrap();
            check(&changed, A, "gradient", &text);
            let commands = [LINEAR, &text].map(|value| {
                let mut item = BatchItem::new("set");
                item.path = Some(A.into());
                item.props = Some(Props::from_wire([("gradient", value)]));
                item
            });
            let applied = changed.batch(&commands, BatchMode::Atomic).unwrap();
            check(applied.file(), A, "gradient", &text);
            let again = changed
                .set(A, props! {Key::wire("gradient")=>text.as_str()})
                .unwrap();
            assert_eq!(again.to_bytes().unwrap(), changed.to_bytes().unwrap());
        }
    }
}

#[test]
fn pictures_reuse_the_package_member_and_have_no_payload_in_reads() {
    let [file, _] = presentations(&source());
    let file = file
        .add(
            FIRST,
            NewNode::wire("shape")
                .prop(Key::wire("width"), "1cm")
                .prop(Key::wire("height"), "1cm")
                .prop(Key::wire("imageFill"), PNG),
        )
        .unwrap()
        .file;
    let file = file
        .set(
            A,
            props! {Key::wire("fillRect")=>"10000,0,10000,30000",Key::wire("image")=>PNG},
        )
        .unwrap();
    check(&file, A, "image", "true");
    check(&file, A, "fillRect", "10000,0,10000,30000");
    assert_eq!(styles(&file).matches(":fill-image ").count(), 1);
    let last = file
        .set(A, props! {Key::wire("fill")=>"none"})
        .unwrap()
        .set("/slide[1]/shape[3]", props! {Key::wire("fill")=>"red"})
        .unwrap();
    assert!(!styles(&last).contains(":fill-image "));
    for image in ["true", PNG] {
        let same = file.set(A, props! {Key::wire("image")=>image}).unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}

#[test]
fn solid_replaces_nested_gradients_and_conflicts_in_both_orders() {
    let input=source().replace(r##"d:end-color="#0000ff"/>"##,r##"d:end-color="#0000ff" xmlns:e="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0">
    <e:gradient-stop svg:offset="0" e:color-type="rgb" e:color-value="#ff0000"/>
    <e:gradient-stop svg:offset="1" e:color-type="rgb" e:color-value="#0000ff"/></d:gradient>"##);
    for file in presentations(&input) {
        let solid = ("fill", "#123456");
        let a = file.set(A, Props::from_wire([solid])).unwrap();
        check(&a, B, "gradient", LINEAR);
        let b = a.set(B, props! {Key::wire("fill")=>"none"}).unwrap();
        assert_eq!(
            styles(&b).contains(":gradient "),
            b.to_bytes().unwrap().starts_with(b"PK")
        );
        for pair in [[solid, ("Gradient", LINEAR)], [("Gradient", LINEAR), solid]] {
            let mut item = BatchItem::new("set");
            item.path = Some(A.into());
            item.props = Some(Props::from_wire(pair));
            let error = file.apply(&item).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(pair[1].0));
            let changed = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            check(
                changed.file(),
                A,
                if pair[0] == solid { "fill" } else { "gradient" },
                pair[0].1,
            );
        }
        for fill in ["#11223380", "80112233"] {
            let changed = file.set(A, props! {Key::wire("fill")=>fill}).unwrap();
            check(&changed, A, "fill", "#112233");
            assert!(xml(&changed).contains("50.1961%"));
        }
    }
}

#[test]
fn dump_adds_paint_in_one_operation_per_shape() {
    let new = || litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    let mut file = new();
    let paints = [
        ("fill", "#112233"),
        ("gradient", LINEAR),
        ("pattern", HATCH),
        ("gradient", LINEAR),
    ];
    for (key, value) in paints {
        file = file
            .add(
                FIRST,
                NewNode::wire("shape")
                    .prop(Key::wire("width"), "4cm")
                    .prop(Key::wire("height"), "1cm")
                    .prop(Key::wire(key), value)
                    .prop(Key::wire("opacity"), "70%"),
            )
            .unwrap()
            .file;
    }
    let dump = file.dump().unwrap();
    let replay = new().batch(dump.items(), BatchMode::Atomic).unwrap();
    for (i, (key, value)) in paints.into_iter().enumerate() {
        let path = format!("/slide[1]/shape[{}]", i + 1);
        check(replay.file(), &path, key, value);
        check(replay.file(), &path, "opacity", "0.7");
    }
    assert_eq!(styles(replay.file()).matches(":gradient ").count(), 1);
    assert_eq!(dump.items(), replay.file().dump().unwrap().items());
}

#[test]
fn ambiguous_style_refuses_only_the_paint_key() {
    let input = source().replace(
        r#"<d:rect d:style-name="Paint"/>"#,
        r#"<d:rect d:style-name="Paint" p:style-name="title"/>"#,
    );
    for file in presentations(&input) {
        for (key, value) in [
            ("FiLl", "#ABCDEF"),
            ("GrAdient", LINEAR),
            ("Pattern", HATCH),
        ] {
            let mut item = BatchItem::new("set");
            item.path = Some(A.into());
            item.props = Some(Props::from_wire([(key, value), ("name", "updated")]));
            let err = file.apply(&item).unwrap_err();
            assert_eq!(
                (err.code(), err.property_wire()),
                (Code::UnsupportedProperty, Some(key))
            );
            let warn = Options::new().unsupported(Unsupported::Warn);
            let commit = file.apply_with(&item, &warn).unwrap();
            check(commit.file(), A, "name", "updated");
            assert_eq!(commit.value().warnings[0].property_wire(), Some(key));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file.batch_with([item.clone()], &warn.mode(mode)).unwrap();
                check(commit.file(), A, "name", "updated");
            }
        }
    }
}

#[test]
fn occupied_resource_names_survive_and_the_alternative_is_reused() {
    for (key, value, kind) in [
        ("gradient", "linear;112233;445566;30", "gradient"),
        ("pattern", "horz:#112233:#FFFFFF", "hatch"),
    ] {
        let source = source();
        let [_, flat] = presentations(&source);
        let edited = flat.set(A, Props::from_wire([(key, value)])).unwrap();
        let text = xml(&edited);
        let name = text
            .split("draw:name=\"")
            .find_map(|s| {
                s.starts_with("LitchiFill")
                    .then(|| s.split('"').next().unwrap())
            })
            .unwrap();
        let occupied = if kind == "gradient" {
            format!(
                r##"<d:gradient d:name="{name}" d:style="linear" d:start-color="#123456" d:end-color="#445566"/><svg:linearGradient d:name="{name}_1"/>"##
            )
        } else {
            format!(
                r##"<d:hatch d:name="{name}" d:style="single" d:color="#abcdef" d:distance="1mm"/>"##
            )
        };
        let input = source.replace("</office:styles>", &format!("{occupied}</office:styles>"));
        for file in presentations(&input) {
            let first = file.set(A, Props::from_wire([(key, value)])).unwrap();
            check(&first, A, key, value);
            check(&first, B, "gradient", LINEAR);
            let both = first.set(B, Props::from_wire([(key, value)])).unwrap();
            check(&both, B, key, value);
            assert!(styles(&both).contains(&occupied));
            let suffix = if kind == "gradient" { "_2" } else { "_1" };
            assert_eq!(
                styles(&both)
                    .matches(&format!(r#"draw:name="{name}{suffix}""#))
                    .count(),
                1
            );
            assert_eq!(
                xml(&both)
                    .matches(&format!(r#"-name="{name}{suffix}""#))
                    .count(),
                2
            );
        }
    }
}

#[test]
fn focused_gradients_start_at_the_first_color() {
    for file in presentations(&source()) {
        for (prefix, style) in [("radial", "radial"), ("path", "rectangular")] {
            for (focus, coords) in [
                ("", ""),
                ("-center", ""),
                ("-tl", ";cx=0;cy=0"),
                ("-br", ";cx=100;cy=100"),
            ] {
                let wire = format!("{prefix}:FF0000-0000FF{focus}");
                let expected = format!("{style};0000FF;FF0000;0{coords}");
                for key in ["gradient", "fill"] {
                    let next = file
                        .set(A, Props::from_wire([(key, wire.as_str())]))
                        .unwrap();
                    check(&next, A, "gradient", &expected);
                    assert!(
                        styles(&next)
                            .contains(r##"draw:start-color="#0000ff" draw:end-color="#ff0000""##)
                    );
                    let same = next
                        .set(A, Props::from_wire([("gradient", expected.as_str())]))
                        .unwrap();
                    assert_eq!(same.to_bytes().unwrap(), next.to_bytes().unwrap());
                }
            }
        }
    }
}

#[test]
fn unsupported_gradient_geometry_names_the_wrong_parameter() {
    let [file, _] = presentations(&source());
    for (v, word) in [
        ("radial;FF0000;0000FF;30", "angle"),
        ("linear;FF0000;0000FF;0;cx=20", "center"),
        ("axial;FF0000;0000FF;30;cy=20", "center"),
    ] {
        let err = file.set(A, props! {Key::wire("GrAdient")=>v}).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("GrAdient"));
        assert!(err.to_string().contains(word), "{err}");
    }
}

#[test]
fn clearing_inherited_paint_overrides_only_the_matching_mode() {
    for (key, mode) in [
        ("gradient", "gradient"),
        ("pattern", "hatch"),
        ("image", "bitmap"),
    ] {
        let parent=format!(r#"<style:style style:family="graphic" style:name="Parent"><style:graphic-properties d:fill="{mode}" d:fill-{key}-name="Shared"/></style:style>"#).replace("fill-pattern","fill-hatch");
        let input=source().replace("</office:styles>",&format!("{parent}</office:styles>"))
            .replace(r##"style:family="graphic"><style:graphic-properties d:fill="gradient" d:fill-gradient-name="Shared" d:opacity="60%" d:shadow="hidden"/></style:style>"##,r#"style:family="graphic" style:parent-style-name="Parent"/>"#);
        for file in presentations(&input) {
            let other = if key == "image" { "pattern" } else { "image" };
            let same = file.set(A, Props::from_wire([(other, "none")])).unwrap();
            assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
            let next = file.set(A, Props::from_wire([(key, "none")])).unwrap();
            check(&next, A, "fill", "none");
            assert!(xml(&next).contains(r#"<d:frame d:style-name="Paint">"#));
            assert!(styles(&next).contains(&parent));
            let again = next.set(A, Props::from_wire([(key, "none")])).unwrap();
            assert_eq!(again.to_bytes().unwrap(), next.to_bytes().unwrap());
        }
    }
}

#[test]
fn fully_replayed_paints_do_not_warn_about_omitted_shape_styles() {
    let mut file = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for (key, value) in [
        ("fill", "#334455"),
        ("gradient", LINEAR),
        ("pattern", HATCH),
    ] {
        file = file
            .add(
                FIRST,
                NewNode::wire("shape")
                    .prop(Key::wire("width"), "3cm")
                    .prop(Key::wire("height"), "1cm")
                    .prop(Key::wire(key), value)
                    .prop(Key::wire("opacity"), "65%"),
            )
            .unwrap()
            .file;
    }
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.to_string().contains("shape styles") || w.to_string().contains("fills"))
    );
    let mixed = file.set(B, props! {Key::wire("shadow")=>"112233"}).unwrap();
    assert!(
        mixed
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.to_string().contains("shape styles") && !w.to_string().contains("fills"))
    );
}

#[test]
fn precise_angles_survive_dump_and_stepped_gradients_warn() {
    for (attr, loss) in [(" d:step-count=\"7\"", true), ("", false)] {
        let input = source()
            .replace("90deg\"", &format!("33.37deg\"{attr}"))
            .replace(
                "<d:frame d:style-name=\"Paint\">",
                "<d:frame d:style-name=\"Paint\" svg:width=\"4cm\" svg:height=\"1cm\">",
            )
            .replace("<d:rect d:style-name=\"Paint\"/>", "")
            .replace("<d:g><d:rect><text:p>Body</text:p></d:rect></d:g>", "");
        for file in presentations(&input) {
            let wire = "linear;FF0000;0000FF;56.63";
            let dump = file.dump().unwrap();
            assert_eq!(
                dump.warnings()
                    .iter()
                    .any(|w| w.to_string().contains("fills")),
                loss
            );
            check(&file, A, "gradient", wire);
            let same = file.set(A, Props::from_wire([("gradient", wire)])).unwrap();
            assert_eq!(file.to_bytes().unwrap(), same.to_bytes().unwrap());
            let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap();
            check(replay.file(), A, "gradient", wire);
        }
    }
}

#[test]
fn new_slide_content_and_styled_group_replay_together() {
    use litchi_core::FileFormat;
    use litchi_ops::ItemResult;

    let deck = litchi_ops::create(FileFormat::Odp).unwrap();
    let added = deck
        .add(
            "/",
            NewNode::wire("slide")
                .prop(Key::wire("title"), "Route")
                .prop(Key::wire("text"), "North & south")
                .prop(Key::wire("notes"), "Pause here"),
        )
        .unwrap();
    let slide = added.path.to_string();
    let mut file = added.file;
    for label in ["Start", "Finish"] {
        let mut shape = NewNode::wire("shape")
            .prop(Key::wire("width"), "3cm")
            .prop(Key::wire("height"), "1cm")
            .prop(Key::wire("text"), label);
        if label == "Start" {
            shape = shape
                .prop(Key::wire("gradient"), LINEAR)
                .prop(Key::wire("line"), "#13579B:2pt:dash");
        }
        file = file.add(slide.as_str(), shape).unwrap().file;
    }
    let grouped = file
        .add(
            slide.as_str(),
            NewNode::wire("group")
                .prop(Key::wire("shapes"), "3,4")
                .prop(Key::wire("name"), "Stops"),
        )
        .unwrap();
    let saved = litchi_ops::open_bytes(grouped.file.to_bytes().unwrap()).unwrap();
    check(&saved, &slide, "title", "Route");
    check(&saved, &slide, "notes", "Pause here");
    let verify = |deck: &File| {
        check(deck, &slide, "title", "Route");
        check(deck, &slide, "notes", "Pause here");
        check(deck, &slide, "text", "Route\nNorth & south\nStart\nFinish");
        check(deck, &format!("{slide}/group[1]"), "name", "Stops");
        let member = format!("{slide}/group[1]/shape[1]");
        check(deck, &member, "gradient", LINEAR);
        check(deck, &member, "line", "#13579B");
        check(deck, &member, "lineDash", "dash");
    };
    verify(&saved);
    let dump = saved.dump().unwrap();
    for omitted in ["speaker notes", "placeholder roles"] {
        assert!(!dump.warnings().iter().any(
            |warning| warning.message().contains(omitted) && warning.message().contains(&slide)
        ));
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = deck.batch(dump.items(), mode).unwrap();
        assert!(
            commit
                .value()
                .iter()
                .all(|item| matches!(item, ItemResult::Applied(_)))
        );
        verify(&litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap());
    }
}
