//! An automatic attachment keeps its target and SVG endpoint but has no fixed site.
use super::{FLAT, PATH, check, presentations, set, xml};
use litchi_ops::{BatchMode, File, Props};

fn deck(lines: &str) -> String {
    let (start, rest) = FLAT.split_once("<d:frame").unwrap();
    let (_, end) = rest.split_once("</d:page>").unwrap();
    format!(
        r#"{start}<d:rect xml:id="a" svg:x="2cm" svg:y="2cm" svg:width="4cm" svg:height="2cm"/>
        <d:rect xml:id="b" svg:x="14cm" svg:y="8cm" svg:width="4cm" svg:height="2cm"/>
        {lines}</d:page>{end}"#
    )
}

fn check_sites(file: &File, path: &str, start: bool, end: bool) {
    for (key, expected) in [
        ("fromIdx", start.then_some("3")),
        ("startIdx", start.then_some("3")),
        ("toIdx", end.then_some("1")),
        ("endIdx", end.then_some("1")),
    ] {
        let actual = file
            .get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == key)
            .map(|p| p.to_string());
        assert_eq!(actual.as_deref(), expected, "{path} {key}");
    }
}

#[test]
fn automatic_ends_survive_ordinary_and_grouped_replay() {
    let mut lines = String::new();
    let mut sites = Vec::new();
    for kind in ["line", "standard", "curve"] {
        for (start, end) in [(false, false), (true, false), (false, true), (true, true)] {
            let a = if start {
                r#"d:start-glue-point="1""#
            } else {
                ""
            };
            let b = if end { r#"d:end-glue-point="3""# } else { "" };
            lines.push_str(&format!(r#"<d:connector d:type="{kind}" d:start-shape="a" {a} d:end-shape="b" {b} svg:x1="6cm" svg:y1="3cm" svg:x2="14cm" svg:y2="9cm"/>"#));
            sites.push((start, end));
        }
        lines.push_str(&format!(r#"<d:connector d:type="{kind}" d:start-shape="a" svg:x1="6cm" svg:y1="2cm" svg:x2="1cm" svg:y2="1cm"/>"#));
        sites.push((false, false));
    }

    for file in presentations(&deck(&lines)) {
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap()
                .into_file();
            for (i, &(start, end)) in sites.iter().enumerate() {
                let path = format!("/slide[1]/connector[{}]", i + 1);
                check_sites(&file, &path, start, end);
                check_sites(&replay, &path, start, end);
            }
            let raw = xml(&replay);
            let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
            for (i, line) in scene.pages()[0].objects()[2..].iter().enumerate() {
                let expected = if i % 5 == 4 {
                    // (6, 2) is not a glue point. The left site is closest to (1, 1).
                    ["2cm", "3cm", "1cm", "1cm"]
                } else {
                    ["6cm", "3cm", "14cm", "9cm"]
                };
                assert_eq!(scene.connector_points(&raw, line).unwrap(), expected);
            }
            assert_eq!(dump.items(), replay.dump().unwrap().items());
        }
    }
}

#[test]
fn zero_pins_an_automatic_end_once_and_undo_restores_absence() {
    let line = r#"<d:connector d:start-shape="a" d:end-shape="b" svg:x1="6cm" svg:y1="3cm" svg:x2="14cm" svg:y2="9cm"/>"#;
    for file in presentations(&deck(line)) {
        for (key, side, other) in [("fromIdx", "start", "end"), ("toIdx", "end", "start")] {
            for props in [
                Props::from_wire([(key, "0"), ("text", "pinned")]),
                Props::from_wire([("text", "pinned"), (key, "0")]),
            ] {
                let edit = file.edit(|tx| tx.set(PATH, props)).unwrap();
                let raw = xml(edit.file());
                assert!(raw.contains(&format!(r#"{side}-glue-point="0""#)));
                assert!(!raw.contains(&format!("{other}-glue-point=")));
                check(edit.file(), PATH, key, "0");
                let same = edit.file().apply(set(key, "0")).unwrap();
                assert!(!same.value().changed);
                assert_eq!(
                    same.file().to_bytes().unwrap(),
                    edit.file().to_bytes().unwrap()
                );
                assert_eq!(
                    edit.patch()
                        .inverse()
                        .apply(edit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
            }
            let batch = file
                .batch(
                    [set(key, "0"), set(key, "2"), set(key, "0")],
                    BatchMode::Atomic,
                )
                .unwrap();
            check(batch.file(), PATH, key, "0");
        }
    }
}

#[test]
fn mixed_attachment_uses_the_stored_corner_opposite_the_fixed_end() {
    // Both stored endpoints are on the bottom. The second target's center
    // lies above the first endpoint, so facing sides would reverse the slope.
    let lines = r#"<d:connector d:start-shape="a" d:start-glue-point="2" d:end-shape="b"
        svg:x1="4cm" svg:y1="4cm" svg:x2="16cm" svg:y2="5cm"/>
        <d:connector d:start-shape="b" d:end-shape="a" d:end-glue-point="2"
        svg:x1="16cm" svg:y1="5cm" svg:x2="4cm" svg:y2="4cm"/>"#;
    let input = deck(lines).replace(
        r#"svg:y="8cm" svg:width="4cm" svg:height="2cm""#,
        r#"svg:y="2cm" svg:width="4cm" svg:height="3cm""#,
    );
    for file in presentations(&input) {
        let dump = file.dump().unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap()
            .into_file();
        assert_eq!(dump.items(), replay.dump().unwrap().items());
        let raw = xml(&replay);
        let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
        for (i, expected) in [["4cm", "4cm", "16cm", "5cm"], ["16cm", "5cm", "4cm", "4cm"]]
            .iter()
            .enumerate()
        {
            assert_eq!(
                scene
                    .connector_points(&raw, &scene.pages()[0].objects()[2 + i])
                    .unwrap(),
                *expected
            );
        }
    }
}
