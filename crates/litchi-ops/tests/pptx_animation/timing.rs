//! Inspect the physical timing part as well as the public projection.
use super::*;
use std::io::Cursor;

fn xml(file: &File) -> String {
    slide_xml(file, 1)
}

fn slide_xml(file: &File, slide: usize) -> String {
    use std::io::Read;
    let mut z = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut xml = String::new();
    z.by_name(&format!("ppt/slides/slide{slide}.xml"))
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

fn rewrite(file: &File, change: impl FnOnce(String) -> String) -> File {
    let bytes = file.to_bytes().unwrap();
    let mut pkg = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let part = pkg
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    part.set_blob(change(String::from_utf8(part.blob().to_vec()).unwrap()).into_bytes());
    let mut out = Vec::new();
    pkg.write_to(Cursor::new(&mut out)).unwrap();
    litchi_ops::open_bytes(out).unwrap()
}

#[test]
fn fade_keeps_foreign_attributes_and_untouched_siblings() {
    let d = add(&deck(), SHAPE, &["effect=fade"]);
    let s = xml(&d);
    assert!(s.contains(r#"filter="fade"><p:cBhvr><p:cTn id="7" dur="500"/>"#));
    assert!(s.contains(r#"<p:bldP spid="2" grpId="0" animBg="1"/>"#));
    let d = rewrite(&d, |s| {
        s.replace(
            r#"nodeType="clickEffect""#,
            r#"nodeType="clickEffect" xmlns:x="urn:producer" x:hint="keep""#,
        )
        .replace(
            "</p:timing>",
            r#"<p:extLst><p:ext uri="custom"/></p:extLst></p:timing>"#,
        )
        .replace(r#"id="7" dur"#, r#"id="500" dur"#)
        .replace("?><p:sld", "?>\r\n<p:sld")
        .replace(r#"delay="indefinite"/>"#, r#"delay="indefinite" />"#)
    });
    let original = xml(&d);
    let changed = d
        .set(FIRST, wire_entries(["duration=800", "delay=173"]))
        .unwrap();
    assert_eq!(
        xml(&changed),
        original
            .replacen(r#"dur="500""#, r#"dur="800""#, 1)
            .replace(
                r#"x:hint="keep"><p:stCondLst><p:cond delay="0""#,
                r#"x:hint="keep"><p:stCondLst><p:cond delay="173""#
            )
    );
    let added = add(&changed, SHAPE, &["effect=appear"]);
    let s = xml(&added);
    assert!(s.contains(r#"id="501""#));
    assert!(s.contains(r#"<p:bldP spid="2" grpId="1""#));
    assert_eq!(
        xml(&added.remove("/slide[1]/animation[2]").unwrap()),
        xml(&changed)
    );
    assert!(xml(&added.remove(SHAPE).unwrap()).contains(r#"<p:ext uri="custom"/>"#));
}

#[test]
fn all_exits_hide_last_and_fly_keeps_its_direction() {
    for name in [
        "appear", "fade", "fly", "zoom", "float", "wipe", "split", "wheel", "bounce",
    ] {
        let f = add(
            &deck(),
            SHAPE,
            &[&format!("effect={name}"), "class=exit", "duration=500"],
        );
        let s = xml(&f);
        let (_, last) = s.rsplit_once("<p:set>").unwrap();
        assert!(
            last.contains(r#"dur="1" fill="hold"><p:stCondLst><p:cond delay="499"/>"#),
            "{name}"
        );
        assert!(last.contains(r#"val="hidden""#));
    }
    let f = add(&deck(), SHAPE, &["effect=fly", "direction=left"]);
    let exit = f.set(FIRST, wire_entries(["class=exit"])).unwrap();
    assert_eq!(get(&exit, FIRST, "direction"), "left");
    assert!(xml(&exit).contains(r#"presetSubtype="8""#));
}

#[test]
fn paragraph_builds_and_ranges_are_not_coerced_to_the_wrong_target() {
    let file = deck()
        .set(SHAPE, wire_entries(["text=one\ntwo\nthree"]))
        .unwrap();
    let f = add(
        &file,
        "/slide[1]/shape[1]/paragraph[3]",
        &["effect=appear", "duration=400"],
    );
    let s = xml(&f);
    assert!(s.contains(r#"build="p""#));
    assert!(s.contains(r#"<p:set><p:cBhvr><p:cTn id="6" dur="1""#));
    let range = rewrite(&f, |s| s.replace(r#"st="2" end="2""#, r#"st="0" end="2""#));
    let replaced = f.set(SHAPE, wire_entries(["text=one"])).unwrap();
    for f in [range, replaced] {
        let d = f.dump().unwrap();
        assert_eq!(
            d.warnings()
                .iter()
                .filter(|e| e.property_wire() == Some("animation"))
                .count(),
            1
        );
        assert!(
            !d.items()
                .iter()
                .any(|i| i.kind.as_deref() == Some("animation"))
        );
        litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(d.into_items(), BatchMode::Atomic)
            .unwrap();
    }
}

#[test]
fn removing_click_effects_releases_only_their_own_trigger() {
    let bytes = include_bytes!("../../../../test-data/ooxml/pptx/trigger.pptx");
    let original = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let next = original.remove(FIRST).unwrap();
    assert_eq!(get(&next, FIRST, "shapeId"), "4");
    assert!(!xml(&next).contains(r#"<p:cond delay="indefinite"/>"#));
    let custom = rewrite(&next, |s| {
        s.replacen(
            "</p:seq>",
            r#"<p:extLst><p:ext uri="keep"/></p:extLst></p:seq>"#,
            1,
        )
    });
    assert_eq!(
        custom.remove(FIRST).unwrap_err().code(),
        Code::UnsupportedCapability
    );
    let trigger = "/slide[1]/shape[4]";
    assert!(custom.remove(trigger).is_err());
    let detached = next.remove(trigger).unwrap();
    assert_eq!(get(&detached, FIRST, "shapeId"), "7");
    assert_eq!(xml(&detached).matches("interactiveSeq").count(), 1);
    let single = next.remove(FIRST).unwrap();
    assert_eq!(get(&single, FIRST, "shapeId"), "7");
    assert_eq!(xml(&single).matches("interactiveSeq").count(), 1);
    assert!(single.remove(trigger).is_ok());
    assert!(!xml(&single.remove(FIRST).unwrap()).contains("<p:timing"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut remove = BatchItem::new("remove");
        remove.path = Some(FIRST.into());
        let batch = original.batch([remove.clone(), remove], mode).unwrap();
        assert_eq!(xml(batch.file()), xml(&single));
        let undo = batch.patch().inverse().apply(batch.file()).unwrap();
        assert!(undo.to_bytes().unwrap() == bytes.as_slice());
    }
}

#[test]
fn add_a_main_sequence_beside_interactive_effects() {
    let bytes = include_bytes!("../../../../test-data/ooxml/pptx/trigger.pptx");
    let original = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let d = add(&original, SHAPE, &["effect=fade"]);
    let before = xml(&original);
    let before = &before[before.find("<p:seq ").unwrap()..before.rfind("</p:seq>").unwrap() + 8];
    assert!(xml(&d).contains(before));
    assert_eq!(get(&d, "/slide[1]/animation[4]", "effect"), "fade");
}

#[test]
fn a_trigger_edit_preserves_foreign_effect_metadata_but_cannot_discard_group_metadata() {
    let d = add(&deck(), SHAPE, &["effect=fade"]);
    let hint = r#"xmlns:z="urn:producer" z:hint="preserve""#;
    let d = rewrite(&d, |s| s.replace(r#"id="5""#, &format!(r#"id="5" {hint}"#)));
    let changed = d.set(FIRST, wire_entries(["trigger=with"])).unwrap();
    assert!(xml(&changed).contains(hint));
    assert!(xml(&changed).contains(r#"<p:tn val="2"/>"#));
    let custom = rewrite(&d, |s| s.replace(r#"id="3""#, &format!(r#"id="3" {hint}"#)));
    let err = custom
        .set(FIRST, wire_entries(["trigger=with"]))
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert!(xml(&custom.set(FIRST, wire_entries(["delay=200"])).unwrap()).contains(hint));
}

#[test]
fn removing_the_last_main_effect_restores_the_slide() {
    for (bytes, slide) in [
        // Interactive effects only.
        (
            include_bytes!("../../../../test-data/ooxml/pptx/trigger.pptx").as_slice(),
            1,
        ),
        // Media playback only.
        (
            include_bytes!(
                "../../../../test-data/microsoft-office/powerpoint/powerpoint-media-objects.pptx"
            )
            .as_slice(),
            2,
        ),
    ] {
        let original = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let before = slide_xml(&original, slide);
        assert!(before.contains("<p:timing"));
        let shape = format!("/slide[{slide}]/shape[1]");
        let changed = original
            .add(
                &shape,
                NewNode::wire("animation").prop(Key::wire("effect"), "fade"),
            )
            .unwrap();
        assert!(slide_xml(&changed.file, slide).contains("mainSeq"));
        let removed = changed.file.remove(&changed.path).unwrap();
        assert_eq!(slide_xml(&removed, slide), before);
    }

    let plain = deck();
    let added = add(&plain, SHAPE, &["effect=fade"]);
    assert_eq!(xml(&added.remove(FIRST).unwrap()), xml(&plain));
}

#[test]
fn an_emptied_timing_tree_keeps_only_foreign_siblings() {
    let d = add(&deck(), SHAPE, &["effect=fade"]);
    let root = rewrite(&d, |s| {
        s.replace(
            r#"nodeType="tmRoot""#,
            r#"nodeType="tmRoot" xmlns:x="urn:producer" x:hint="keep""#,
        )
    });
    assert!(!xml(&root.remove(FIRST).unwrap()).contains("p:timing"));
    let ext = r#"<p:extLst><p:ext uri="custom"/></p:extLst>"#;
    let sibling = rewrite(&d, |s| {
        s.replace("</p:timing>", &format!("{ext}</p:timing>"))
    });
    assert!(xml(&sibling.remove(FIRST).unwrap()).contains(&format!("<p:timing>{ext}</p:timing>")));
    // A group that has more than its effects stays, without an empty list.
    let end = r#"</p:childTnLst><p:endCondLst><p:cond delay="indefinite"/></p:endCondLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prev"#;
    let custom = rewrite(&add(&d, SHAPE, &["effect=wipe"]), |s| {
        s.replace(
            "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prev",
            end,
        )
    });
    let s = xml(&custom.remove("/slide[1]/animation[2]").unwrap());
    assert!(s.contains("<p:endCondLst>"));
    assert!(!s.contains("<p:childTnLst></p:childTnLst>"));
}

/// The click groups, steps and effects of the timing tree, without the
/// identifiers, which a replay assigns anew.
fn tree(file: &File) -> Vec<String> {
    let s = xml(file);
    s.split("<p:par>")
        .skip(1)
        .map(|part| {
            let node = part.find("nodeType=").map_or("", |i| &part[i..i + 20]);
            let conditions: String = part
                .split("<p:cond ")
                .skip(1)
                .take(2)
                .map(|c| c.split_once('>').unwrap().0)
                .collect();
            format!("{node} {conditions}")
        })
        .collect()
}

#[test]
fn a_group_without_its_first_effect_joins_the_previous_one() {
    let triggers = ["click", "with", "after", "with", "after", "click", "with"];
    let mut file = deck();
    for (i, trigger) in triggers.iter().enumerate() {
        file = add(
            &file,
            SHAPE,
            &[
                "effect=fade",
                &format!("duration={}", 100 * (i + 1)),
                &format!("trigger={trigger}"),
            ],
        );
    }
    for removed in 1..=triggers.len() {
        let next = file
            .remove(format!("/slide[1]/animation[{removed}]").as_str())
            .unwrap();
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(next.dump().unwrap().into_items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(tree(&next), tree(replay.file()), "without {removed}");
        let s = xml(&next);
        let clicks = s.matches(r#"delay="indefinite""#).count();
        assert_eq!(
            clicks,
            if removed == 6 { 1 } else { 2 },
            "without {removed}"
        );
        assert_eq!(s.matches("onBegin").count(), usize::from(removed == 1));
        // Every remaining effect keeps its bytes.
        for part in s.split("<p:par><p:cTn ").filter(|p| p.contains("presetID")) {
            let effect = part
                .split_once("</p:cTn></p:par></p:childTnLst>")
                .map_or(part, |p| p.0);
            assert!(xml(&file).contains(effect), "without {removed}");
        }
    }
}

#[test]
fn replacing_the_effect_of_a_click_regroups_the_rest() {
    let file = deck()
        .add(
            "/slide[1]",
            NewNode::wire("shape")
                .with_props(wire_entries(["text=two", "width=2cm", "height=1cm"]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let file = add(&file, SHAPE, &["effect=fade"]);
    let file = add(
        &file,
        "/slide[1]/shape[2]",
        &["effect=wipe", "trigger=after"],
    );
    let next = file
        .set(SHAPE, wire_entries(["animation=fly-entrance-300-with"]))
        .unwrap();
    assert_eq!(get(&next, FIRST, "effect"), "wipe");
    assert_eq!(get(&next, "/slide[1]/animation[2]", "effect"), "fly");
    let s = xml(&next);
    assert_eq!(s.matches(r#"delay="indefinite""#).count(), 1);
    assert_eq!(s.matches("onBegin").count(), 1);
    // Older versions of PowerPoint label the groups.
    let labelled = rewrite(&file, |s| {
        s.replacen(r#"fill="hold">"#, r#"fill="hold" nodeType="clickPar">"#, 1)
    });
    assert!(xml(&labelled).contains("clickPar"));
    let rest = labelled.remove(FIRST).unwrap();
    assert_eq!(tree(&rest), tree(&file.remove(FIRST).unwrap()));

    let ids: Vec<_> = s
        .split("<p:cTn id=\"")
        .skip(1)
        .map(|p| p.split_once('"').unwrap().0)
        .collect();
    let unique: std::collections::HashSet<_> = ids.iter().collect();
    assert_eq!(unique.len(), ids.len());
}

#[test]
fn paragraphs_of_a_shape_share_a_build() {
    fn builds(file: &File) -> Vec<String> {
        xml(file)
            .split("<p:bldP ")
            .skip(1)
            .map(|b| b.split_once("/>").unwrap().0.to_owned())
            .collect()
    }
    let paragraph = |n: u32| format!("/slide[1]/shape[1]/paragraph[{n}]");
    let shared = [r#"spid="2" grpId="0" build="p""#];
    let file = deck()
        .set(SHAPE, wire_entries(["text=one\ntwo\nthree"]))
        .unwrap();
    // One edit for each effect.
    let mut single = file.clone();
    for n in 1..=3 {
        single = add(&single, &paragraph(n), &["effect=fade"]);
        assert_eq!(builds(&single), shared);
    }
    // The same effects in one edit.
    let items = (1..=3).map(|n| {
        let mut item = BatchItem::new("add");
        item.parent = Some(paragraph(n).into());
        item.kind = Some("animation".into());
        item.props = Some(Props::new().with(Key::wire("effect"), "fade"));
        item
    });
    let batch = file.batch(items, BatchMode::Atomic).unwrap();
    assert_eq!(xml(batch.file()), xml(&single));
    assert_eq!(xml(&single).matches(r#"grpId="0" nodeType"#).count(), 3);

    // The build stays until its last effect goes.
    let mut rest = single.clone();
    for _ in 0..2 {
        rest = rest.remove(FIRST).unwrap();
        assert_eq!(builds(&rest), shared);
    }
    assert_eq!(xml(&rest.remove(FIRST).unwrap()), xml(&file));

    // A second effect, another class and the whole shape have their own.
    let mut more = add(&single, &paragraph(2), &["effect=wipe"]);
    more = add(&more, &paragraph(1), &["effect=wipe"]);
    more = add(&more, &paragraph(1), &["effect=fade", "class=exit"]);
    more = add(&more, SHAPE, &["effect=fade"]);
    assert_eq!(
        builds(&more),
        [
            r#"spid="2" grpId="0" build="p""#,
            r#"spid="2" grpId="1" build="p""#,
            r#"spid="2" grpId="2" build="p""#,
            r#"spid="2" grpId="3" animBg="1""#,
        ]
    );
    let replay = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(more.dump().unwrap().into_items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(builds(replay.file()), builds(&more));
}

#[test]
fn an_effect_can_follow_the_empty_root_of_removed_effects() {
    let root = r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"/></p:par></p:tnLst></p:timing>"#;
    let plain = deck();
    let empty = rewrite(&plain, |s| {
        s.replace("</p:sld>", &format!("{root}</p:sld>"))
    });
    let added = add(&empty, SHAPE, &["effect=fade"]);
    assert_eq!(tree(&added), tree(&add(&plain, SHAPE, &["effect=fade"])));
    assert_eq!(xml(&added.remove(FIRST).unwrap()), xml(&plain));
}

/// The start delays of the steps, in tree order.
fn steps(file: &File) -> Vec<String> {
    xml(file)
        .split("<p:par><p:cTn ")
        .skip(1)
        .filter_map(|s| s.split_once(r#" fill="hold"><p:stCondLst><p:cond delay=""#))
        .filter(|(id, _)| !id.contains(['<', ' ']))
        .map(|(_, s)| s.split_once('"').unwrap().0.to_owned())
        .filter(|delay| delay != "indefinite")
        .collect()
}

const WITH: &str = "withPrevious";
const AFTER: &str = "afterPrevious";
const CLICK: &str = "onClick";

/// Add effects with these triggers and durations one by one, and check that
/// one batch gives the same tree.
fn check(file: &File, added: &[(&str, &str)]) -> File {
    let mut single = file.clone();
    for (trigger, duration) in added {
        let props = [
            "effect=wipe",
            &format!("trigger={trigger}"),
            &format!("duration={duration}"),
        ];
        single = add(&single, SHAPE, &props);
    }
    let items = added.iter().map(|&(trigger, duration)| {
        let mut item = BatchItem::new("add");
        item.parent = Some(SHAPE.into());
        item.kind = Some("animation".into());
        item.props = Some(
            Props::new()
                .with(Key::wire("effect"), "wipe")
                .with(Key::wire("trigger"), trigger)
                .with(Key::wire("duration"), duration),
        );
        item
    });
    let batch = file.batch(items, BatchMode::Atomic).unwrap();
    assert_eq!(steps(batch.file()), steps(&single), "{added:?}");
    assert_eq!(tree(batch.file()), tree(&single), "{added:?}");
    single
}

#[test]
fn effects_added_to_a_late_step_in_one_batch_start_as_if_added_alone() {
    // The last step begins at 500 and ends at 1100.
    let first = add(&deck(), SHAPE, &["effect=fade", "duration=500"]);
    let late = add(
        &first,
        SHAPE,
        &["effect=fade", "trigger=afterPrevious", "duration=600"],
    );
    let file = check(&late, &[(WITH, "900"), (AFTER, "100")]);
    assert_eq!(steps(&file), ["0", "500", "1400"]);
    let file = check(&late, &[(WITH, "200"), (AFTER, "100")]);
    assert_eq!(steps(&file), ["0", "500", "1100"]);
    let file = check(
        &late,
        &[(WITH, "700"), (WITH, "900"), (AFTER, "100"), (AFTER, "50")],
    );
    assert_eq!(steps(&file), ["0", "500", "1400", "1500"]);
    let file = check(&late, &[(AFTER, "300"), (WITH, "800"), (AFTER, "100")]);
    assert_eq!(steps(&file), ["0", "500", "1100", "1900"]);
    let chain = [
        (WITH, "900"),
        (CLICK, "400"),
        (WITH, "700"),
        (AFTER, "100"),
        (WITH, "300"),
        (AFTER, "100"),
    ];
    let file = check(&late, &chain);
    assert_eq!(steps(&file), ["0", "500", "0", "700", "1000"]);

    // The same behind a later click, and in a group that starts by itself.
    let click = add(&late, SHAPE, &["effect=fade", "duration=200"]);
    let later = add(
        &click,
        SHAPE,
        &["effect=fade", "trigger=afterPrevious", "duration=100"],
    );
    let file = check(&later, &[(WITH, "900"), (AFTER, "100")]);
    assert_eq!(steps(&file), ["0", "500", "0", "200", "1100"]);
    let own = late.set(FIRST, wire_entries(["trigger=afterPrevious"]));
    let file = check(&own.unwrap(), &[(WITH, "900"), (AFTER, "100")]);
    assert_eq!(steps(&file), ["0", "500", "1400"]);
}

#[test]
fn effects_added_beside_interactive_ones_follow_the_late_step() {
    let bytes = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/pptx/trigger.pptx"
    ))
    .unwrap();
    let file = litchi_ops::open_bytes_with(bytes, &OpenOptions::new()).unwrap();
    let late = add(&file, SHAPE, &["effect=fade", "duration=500"]);
    let late = add(
        &late,
        SHAPE,
        &["effect=fade", "trigger=afterPrevious", "duration=600"],
    );
    let file = check(&late, &[(WITH, "900"), (AFTER, "100")]);
    assert!(steps(&file).contains(&"1400".to_owned()));
}

#[test]
fn assigning_the_reported_custom_path_preserves_its_spelling() {
    let d = add(
        &deck(),
        SHAPE,
        &["class=motion", "path=custom", "d=M 0 0 L 0.3 0.4 E"],
    );
    let source = " M 0 0 L 0.3 0.4 e ";
    let d = rewrite(&d, |s| s.replace("M 0 0 L 0.3 0.4 E", source));
    assert_eq!(get(&d, FIRST, "d"), source);
    for props in [
        Props::new().with(Key::wire("class"), "motion"),
        Props::new().with(Key::wire("presetId"), 0),
        Props::new().with(Key::wire("path"), "custom"),
        Props::new().with(Key::wire("d"), source),
        Props::new()
            .with(Key::wire("d"), source)
            .with(Key::wire("path"), "custom"),
        Props::new()
            .with(Key::wire("path"), "custom")
            .with(Key::wire("d"), source),
    ] {
        assert_eq!(
            d.set(FIRST, props).unwrap().to_bytes().unwrap(),
            d.to_bytes().unwrap()
        );
    }
}

#[test]
fn click_steps_follow_the_longest_remaining_effect() {
    let first = add(&deck(), SHAPE, &["effect=fade", "duration=2000"]);
    let with = add(
        &first,
        SHAPE,
        &[
            "effect=fade",
            "trigger=withPrevious",
            "delay=500",
            "duration=1000",
        ],
    );
    let after = add(&with, SHAPE, &["effect=fade", "trigger=afterPrevious"]);
    let clicked = rewrite(&after, |s| {
        let cond =
            r#"<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cond>"#;
        let mut xml = s.replace(r#"dur="indefinite" nodeType="mainSeq">"#, &format!(r#"restart="whenNotActive" fill="hold" nodeType="interactiveSeq"><p:stCondLst>{cond}</p:stCondLst>"#))
            .replace(r#"delay="indefinite""#, r#"delay="0""#);
        let start = xml.find("<p:prevCondLst>").unwrap();
        let end = xml.find("</p:seq>").unwrap();
        xml.replace_range(
            start..end,
            &format!("<p:nextCondLst>{cond}</p:nextCondLst>"),
        );
        xml
    });
    assert_eq!(steps(&clicked), ["0", "0", "2000"]);
    let next = clicked.remove(FIRST).unwrap();
    assert_eq!(steps(&next), ["0", "0", "1500"]);
    assert_eq!(steps(&next.remove(FIRST).unwrap()), ["0", "0"]);
}
