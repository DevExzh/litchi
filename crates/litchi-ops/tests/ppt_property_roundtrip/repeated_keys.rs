//! A repeated key applies once when its values agree. Values that differ
//! name the key, so that warning mode keeps the rest of the command.
use super::{SHAPES, open, props};
use litchi_ops::{
    BatchItem, Code, File, Props,
    batch::{Options, Unsupported},
    props::wire_entries,
};

const DECK: &str = "poi/test-data/slideshow/slide_master.ppt";
const PARAGRAPH: &str = "/slide[1]/shape[3]/paragraph[1]";

fn item<'a>(path: &'a str, fields: &[&'a str]) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire(
        fields.iter().map(|f| f.split_once('=').unwrap()),
    ));
    item
}

fn check(file: &File, path: &str, same: &[&str], different: &[&str], other: &str) {
    let warn = Options::new().unsupported(Unsupported::Warn);
    let (other_key, other_value) = other.split_once('=').unwrap();
    let key = same[0].split_once('=').unwrap().0;

    let once = file.set(path, wire_entries([same[0], other])).unwrap();
    for fields in [
        [same[0], same[1], other],
        [other, same[1], same[0]],
        [same[0], other, same[1]],
    ] {
        let twice = file.set(path, wire_entries(&fields[..])).unwrap();
        assert!(twice.to_bytes().unwrap() == once.to_bytes().unwrap());
        let changed = file.apply_with(item(path, &fields), &warn).unwrap();
        assert!(changed.value().warnings.is_empty(), "{fields:?}");
    }

    let before = props(file, path).get(key).cloned();
    for fields in [
        [different[0], different[1], other],
        [other, different[1], different[0]],
    ] {
        let error = file.set(path, wire_entries(&fields[..])).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{fields:?}");
        assert!(error.property_wire().unwrap().eq_ignore_ascii_case(key));
        let single = file.apply_with(item(path, &fields), &warn).unwrap();
        let warnings = &single.value().warnings;
        assert_eq!(warnings.len(), 1, "{fields:?}");
        assert!(
            fields
                .iter()
                .any(|f| f.split_once('=').unwrap().0 == warnings[0].property_wire().unwrap())
        );
        let batch = file.batch_with(&[item(path, &fields)], &warn).unwrap();
        for result in [single.file(), batch.file()] {
            let values = props(result, path);
            assert_eq!(values[other_key], other_value);
            assert_eq!(values.get(key), before.as_ref());
        }
    }
}

#[test]
fn translucent_paint_names_the_authored_property() {
    for (source, path, field) in [
        (SHAPES, super::RECT, "FiLL=#11223380"),
        (SHAPES, super::RECT, "Line=80112233"),
        (
            super::TEXT,
            "/slide[3]/table[1]/tr[1]/tc[1]",
            "Border.Left=2pt solid #11223380",
        ),
    ] {
        let file = open(source);
        let error = file.set(path, wire_entries([field])).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), field.split('=').next());
        let invalid = format!("{}=garbage", field.split('=').next().unwrap());
        assert_eq!(
            file.set(path, wire_entries([invalid.as_str()]))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn background_keys_and_master_names() {
    let deck = open(DECK);
    for path in ["/slide[1]", "/slideMaster[1]", "/slideMaster[3]"] {
        check(
            &deck,
            path,
            &["background.alpha=40", "Background.Alpha=40"],
            &["background.alpha=40", "Background.Alpha=60"],
            "name=Updated",
        );
    }
    check(
        &deck,
        "/slideMaster[1]",
        &["name=Updated", "NAME=Updated"],
        &["name=Updated", "NAME=Changed"],
        "background=#336699",
    );
    // The projected value of the master does not decide which one wins.
    let error = deck
        .set(
            "/slideMaster[1]",
            wire_entries(["background.alpha=100", "background.alpha=101"]),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);

    let picture = open("microsoft-office/powerpoint/powerpoint-master-motion.ppt");
    check(
        &picture,
        "/slideMaster[1]",
        &["background.mode=tile", "background.MODE=Tile"],
        &["background.mode=tile", "background.MODE=stretch"],
        "name=Updated",
    );
}

#[test]
fn tab_stops() {
    let file = open(SHAPES);
    let equal = ["tabs=720:center,1in:r", "Tabs=1440:right,0.5in:ctr"];
    check(
        &file,
        PARAGRAPH,
        &equal,
        &["tabs=720:center", "Tabs=720:right"],
        "bold=true",
    );
    // A value that equals the current one still conflicts with another.
    let current = file.set(PARAGRAPH, wire_entries([equal[0]])).unwrap();
    check(
        &current,
        PARAGRAPH,
        &equal,
        &[equal[0], "Tabs=900"],
        "bold=true",
    );
    let error = file
        .set(PARAGRAPH, wire_entries([equal[0], "Tabs=garbage"]))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}
