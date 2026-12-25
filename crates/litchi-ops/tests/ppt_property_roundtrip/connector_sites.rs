//! Connector ends with a site number that the target's preset does not
//! resolve, and with `last()` in the path of the target.
use super::rotated_connectors::{LINK, UNIT, add, ends, frame};
use super::{props, set};
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File};

fn text(value: &str) -> String {
    value.to_owned()
}

fn deck(format: FileFormat, target: &[(&'static str, &str)]) -> File {
    let mut second = frame(200., 60., 40., 40.);
    second.extend(target.iter().map(|(key, value)| (*key, text(value))));
    let shapes = [
        add("/", "slide", &[("layout", text("blank"))]),
        add("/slide[1]", "shape", &frame(20., 90., 40., 40.)),
        add("/slide[1]", "shape", &second),
    ];
    let file = litchi_ops::create(format).unwrap();
    file.batch(shapes, BatchMode::Atomic).unwrap().into_file()
}

/// Adds one connector by itself, and in a group with another.
fn join(file: &File, link: &[(&'static str, &str)]) -> File {
    let link: Vec<_> = link
        .iter()
        .map(|(key, value)| (*key, text(value)))
        .collect();
    let one = add("/slide[1]", "connector", &link);
    let alone = file.apply(&one).unwrap().into_file();
    let free = add("/slide[1]", "connector", &frame(0., 0., 9., 9.));
    let two = [one, free];
    let grouped = file.batch(two, BatchMode::Atomic).unwrap().into_file();
    assert_eq!(props(&alone, LINK), props(&grouped, LINK), "{link:?}");
    alone
}

fn assert_near(actual: [[f64; 2]; 2], expected: [[f64; 2]; 2], context: &str) {
    for (a, b) in actual.into_iter().zip(expected) {
        let distance = (a[0] - b[0]).hypot(a[1] - b[1]);
        assert!(
            distance <= UNIT + 0.002,
            "{context}: {actual:?} {expected:?}"
        );
    }
}

const FROM: (&str, &str) = ("from", "/slide[1]/shape[1]");
const TO: (&str, &str) = ("to", "/slide[1]/shape[2]");
const BACK: [(&str, &str); 2] = [("from", TO.1), ("to", FROM.1)];

#[cfg(feature = "pptx")]
#[test]
fn a_new_end_with_an_unknown_site_uses_the_facing_edge_as_in_pptx() {
    for geometry in ["hexagon", "star5", "plus", "trapezoid", "octagon", "rect"] {
        for turn in [
            &[][..],
            &[("rotation", "90")],
            &[("rotation", "180")],
            &[("rotation", "270")],
            &[("flipH", "true")],
            &[("flipV", "true")],
        ] {
            let mut target = vec![("geometry", geometry)];
            target.extend(turn);
            let decks = [FileFormat::Ppt, FileFormat::Pptx].map(|format| deck(format, &target));
            for (link, key) in [
                (vec![FROM, TO, ("toIdx", "5")], "endIdx"),
                (vec![BACK[0], BACK[1], ("fromIdx", "5")], "startIdx"),
                (vec![FROM, TO, ("toIdx", "9"), ("shape", "elbow")], "endIdx"),
            ] {
                let context = format!("{target:?} {link:?}");
                let [ppt, pptx] = decks.each_ref().map(|file| join(file, &link));
                assert_near(ends(&ppt), ends(&pptx), &context);
                let index = link[2].1;
                assert_eq!(props(&ppt, LINK)[key], index, "{context}");
                assert_eq!(props(&pptx, LINK)[key], index, "{context}");
            }
        }
    }
}

#[test]
fn an_unknown_site_of_a_turned_shape_uses_the_middle_of_a_drawn_edge() {
    let file = deck(
        FileFormat::Ppt,
        &[("geometry", "hexagon"), ("rotation", "30")],
    );
    let line = join(&file, &[FROM, TO, ("toIdx", "5")]);
    let (sin, cos) = 30f64.to_radians().sin_cos();
    let left = [220. - 20. * cos, 80. - 20. * sin];
    assert_near(ends(&line), [[60., 110.], left], "30");
}

#[cfg(feature = "pptx")]
#[test]
fn an_unknown_site_leaves_a_drawn_end_in_place_as_in_pptx() {
    for format in [FileFormat::Ppt, FileFormat::Pptx] {
        let target = [("geometry", "hexagon"), ("rotation", "90")];
        let file = join(&deck(format, &target), &[FROM, TO]);
        let drawn = ends(&file);
        for (request, key) in [("toIdx=5", "endIdx"), ("fromIdx=9", "startIdx")] {
            let changed = set(&file, LINK, &[request]);
            assert_near(ends(&changed), drawn, request);
            assert!(request.ends_with(&props(&changed, LINK)[key]), "{request}");
        }
    }
}

/// `join` compares the single command with the group.
#[test]
fn mirrored_connectors_are_the_same_in_a_group() {
    let file = deck(FileFormat::Ppt, &[("geometry", "star5")]);
    let bounds = [
        ("x", "10pt"),
        ("y", "20pt"),
        ("width", "30pt"),
        ("height", "40pt"),
    ];
    for flips in [
        &[("flipH", "true")][..],
        &[("flipV", "true")],
        &[("flipH", "true"), ("flipV", "true")],
        &[("flipH", "false"), ("rotation", "90")],
    ] {
        for link in [&[FROM, TO][..], &[FROM, TO, ("toIdx", "5")], &BACK, &[FROM]] {
            let mut link = link.to_vec();
            link.extend(flips);
            if link[1].0 == "to" {
                join(&file, &link);
            }
            link.extend(bounds);
            join(&file, &link);
        }
    }
}

#[test]
fn many_connectors_can_name_the_last_shape_in_one_edit() {
    let file = deck(FileFormat::Ppt, &[]);
    let link = |to: &str| {
        let ends = [("from", text(FROM.1)), ("to", text(to))];
        add("/slide[1]", "connector", &ends)
    };
    let shape = add("/slide[1]", "shape", &frame(300., 200., 40., 40.));
    let group = |last: &str| -> Vec<BatchItem<'static>> {
        let mut items = vec![link(TO.1), shape.clone()];
        items.extend((0..300).map(|_| link(last)));
        items
    };
    let [last, third] = ["/slide[1]/shape[last()]", "/slide[1]/shape[3]"].map(|path| {
        let done = file.batch(group(path), BatchMode::Atomic).unwrap();
        done.into_file()
    });
    for at in [1, 2, 301] {
        let path = format!("/slide[1]/connector[{at}]");
        assert_eq!(props(&last, &path), props(&third, &path));
    }
    let id = &props(&last, "/slide[1]/shape[3]")["id"];
    assert_eq!(&props(&last, "/slide[1]/connector[301]")["endShape"], id);
}

/// A dump tries drawings of one look only once. Places that `add` refuses
/// are tried by themselves and left out, so that a replay accepts every item.
#[test]
fn a_dump_does_not_hide_a_place_that_cannot_be_added() {
    let file = deck(FileFormat::Ppt, &[]);
    let file = set(&file, "/slide[1]/shape[2]", &["x=4200pt"]);
    let shapes = (0..3).map(|n| add("/slide[1]", "shape", &frame(f64::from(n), 0., 40., 40.)));
    let file = file.batch(shapes, BatchMode::Atomic).unwrap().into_file();
    let dump = file.dump().unwrap();
    assert!(!dump.warnings().is_empty());
    let empty = litchi_ops::create(FileFormat::Ppt).unwrap();
    let copy = empty.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(copy.file().query("shape").unwrap().count(), 4);
    assert_eq!(props(copy.file(), "/slide[1]/shape[4]")["x"], "2pt");
}
