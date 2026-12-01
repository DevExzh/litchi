//! Legacy PowerPoint group members report their boxes on the slide: each
//! child anchor is mapped from the group's `OfficeArtFSPGR` child space onto
//! the group's own anchor.
#![cfg(feature = "ppt")]

use litchi_ops::node::Value;
use litchi_ops::{File, OpenOptions, SourceMode};

/// Slide 5 holds `Group 6` at (3.81cm, 7.62cm), 25.4cm x 6.35cm, whose
/// members are anchored in an EMU-scaled child space. LibreOffice places
/// them at the positions asserted below.
const FIXTURE: &str = "test-data/microsoft-office/powerpoint/powerpoint-visual-objects.ppt";

fn open(eager: bool) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../..")
        .join(FIXTURE);
    litchi_ops::open_with(
        &path,
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}

fn property(file: &File, path: &str, key: &str) -> Value<'static> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .unwrap_or_else(|| panic!("{path} has no {key}"))
        .value()
        .clone()
        .into_owned()
}

fn emu(file: &File, path: &str, key: &str) -> i64 {
    match property(file, path, key) {
        Value::Length(length) => length.emu(),
        other => panic!("{path} {key} is not a length: {other:?}"),
    }
}

fn geometry(file: &File, path: &str) -> [i64; 4] {
    ["x", "y", "width", "height"].map(|key| emu(file, path, key))
}

#[test]
fn group_members_report_slide_coordinates() {
    for eager in [false, true] {
        let file = open(eager);
        assert_eq!(
            geometry(&file, "/slide[5]/group[1]"),
            [1_371_600, 2_743_200, 9_144_000, 2_286_000]
        );
        assert_eq!(
            geometry(&file, "/slide[5]/group[1]/shape[1]"),
            [1_371_600, 2_743_200, 2_743_200, 914_400]
        );
        assert_eq!(
            geometry(&file, "/slide[5]/group[1]/shape[2]"),
            [7_772_400, 4_114_800, 2_743_200, 914_400]
        );
    }
}

#[test]
fn group_connector_length_is_measured_on_the_slide() {
    let file = open(false);
    let Value::Number(length) = property(&file, "/slide[5]/group[1]/connector[1]", "length") else {
        panic!("connector length is not a number");
    };
    // The elbow connector spans 4in x 1.5in on the slide; the length is in
    // master units (576 per inch).
    let expected = 4.0_f64.hypot(1.5) * 576.0;
    assert!(
        (length - expected).abs() < 1.0,
        "length {length}, expected {expected}"
    );
}

#[test]
fn group_member_geometry_writes_stay_refused() {
    let file = open(false);
    let error = file
        .set(
            "/slide[5]/group[1]/shape[1]",
            litchi_ops::props! { litchi_ops::Key::wire("x") => "1in" },
        )
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
}
