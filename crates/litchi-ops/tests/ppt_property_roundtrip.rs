//! Native PPT property round trips on producer-authored files.
#![cfg(feature = "ppt")]

use litchi_core::FileFormat;
use litchi_ops::{Code, File, props::wire_entries};
use std::collections::BTreeMap;

const RECT: &str = "/slide[1]/shape[3]";
const RUN: &str = "/slide[1]/shape[3]/paragraph[1]/run[1]";
const SHAPES: &str = "ole/ppt/text_shapes.ppt";
const VISUAL: &str = "microsoft-office/powerpoint/powerpoint-visual-objects.ppt";
const TEXT: &str = "microsoft-office/powerpoint/powerpoint-text-table.ppt";
const ELEMENTS: &str = "unified-ops/acceptance-fixtures/elements.ppt";
const AUDIO: &str = "poi/test-data/slideshow/sound.ppt";
const VIDEO: &str = "unified-ops/acceptance-fixtures/video.ppt";
const PREFS: &str = "poi/test-data/slideshow/41246-1.ppt";
const BASIC: &str = "poi/test-data/slideshow/basic_test_ppt_file.ppt";
const LINKS: &str = "poi/test-data/slideshow/WithLinks.ppt";
const PNG: &str = "ole/ppt/ppt_with_png.ppt";
const CONNECTORS: &str = "unified-ops/acceptance-fixtures/connectors.ppt";

fn open(name: &str) -> File {
    let p = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(name);
    litchi_ops::open_bytes(std::fs::read(p).unwrap()).unwrap()
}
fn props(file: &File, path: &str) -> BTreeMap<String, String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .map(|p| (p.key().to_owned(), p.value().to_string()))
        .collect()
}
fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}
fn set(file: &File, path: &str, values: &[&str]) -> File {
    let next = file.set(path, wire_entries(values)).unwrap();
    litchi_ops::open_bytes(next.to_bytes().unwrap()).unwrap()
}
fn same(file: &File, path: &str, fields: &[&str]) {
    let next = file.set(path, wire_entries(fields)).unwrap();
    assert!(
        next.to_bytes().unwrap() == file.to_bytes().unwrap(),
        "{path} {fields:?}"
    );
}
#[test]
fn ansi_run_replacement_and_baseline_cover_the_added_characters() {
    let change = ["text=RectanglePlus", "baseline=10%"];
    let file = set(&open(SHAPES), RUN, &change);
    assert_eq!(text(&file, RUN), "RectanglePlus");
    assert_eq!(props(&file, RUN)["baseline"], "10%");
    same(&file, RUN, &change);
    assert_eq!(text(&file, RECT), "RectanglePlus");
}
#[test]
fn unicode_run_replacement_keeps_the_next_runs_font() {
    let node = "/slide[1]/shape[2]/paragraph[2]/run[2]";
    let next = "/slide[1]/shape[2]/paragraph[2]/run[3]";
    let source = open(TEXT);
    let before = props(&source, next);
    let change = ["text=中文 日本語 📊", "bold=true"];
    let file = set(&source, node, &change);
    assert_eq!(text(&file, node), "中文 日本語 📊");
    assert_eq!(props(&file, node)["font.ea"], "游ゴシック");
    assert_eq!(props(&file, node)["bold"], "true");
    assert_eq!(text(&file, next), text(&source, next));
    assert_eq!(props(&file, next), before);
    same(&file, node, &change);
}

#[test]
fn invalid_character_style_does_not_publish_a_run_replacement() {
    use litchi_core::Position;
    use litchi_ppt::text_edit::{Target, TextStyle};
    let original = open(SHAPES).to_bytes().unwrap();
    let package = litchi_ppt::Package::from_bytes(&original).unwrap();
    let mut edit = package.edit().unwrap();
    let target = Target::new(Position::new(0), Position::new(2));
    let invalid = TextStyle {
        baseline: Some(101),
        ..TextStyle::default()
    };
    assert!(matches!(
        edit.replace_run(target, 0..9, "RectanglePlus", &invalid),
        Err(litchi_ppt::package::edit::Error::Native(
            litchi_ppt::slide_order::Error::Refused(_)
        ))
    ));
    let commit = edit.commit().unwrap();
    assert!(commit.patch().is_noop());
    assert_eq!(commit.package().to_bytes().unwrap(), original);
}

fn anchor(file: &File) -> [i32; 4] {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
    let presentation = package.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    let drawing = slide.officeart_drawing().unwrap().unwrap();
    let id = slide.shapes().unwrap()[2].id();
    let shape = drawing.shapes().iter().find(|s| s.id() == id).unwrap();
    let p = litchi_ppt::odraw::anchor(shape).unwrap().unwrap();
    [p.left(), p.top(), p.width(), p.height()]
}
#[test]
fn rotation_swaps_the_wire_anchor_only_on_quadrant_changes() {
    let mut file = open(SHAPES);
    let original = props(&file, RECT);
    let [x, y, w, h] = anchor(&file);
    assert_ne!(w, h);
    for (degrees, swap) in [
        (44, false),
        (45, true),
        (90, true),
        (120, true),
        (135, false),
        (225, true),
        (315, false),
        (-90, true),
        (0, false),
    ] {
        let command = format!("rotation={degrees}");
        file = set(&file, RECT, &[&command]);
        let actual = anchor(&file);
        let expected = if swap {
            [x + (w - h) / 2, y + (h - w) / 2, h, w]
        } else {
            [x, y, w, h]
        };
        assert_eq!(actual, expected, "rotation {degrees}");
        let current = props(&file, RECT);
        for key in ["x", "y", "width", "height"] {
            assert_eq!(current[key], original[key], "{key} at {degrees}");
        }
        same(&file, RECT, &[&command]);
    }
}
#[test]
fn rotated_frames_preserve_dimensions_and_refuse_inexact_centres() {
    for (name, path) in [
        (PNG, "/slide[1]/picture[1]"),
        (CONNECTORS, "/slide[1]/connector[1]"),
        (VISUAL, "/slide[5]/group[1]"),
    ] {
        let file = open(name);
        let old = props(&file, path);
        let rotated = set(&file, path, &["rotation=90"]);
        let new = props(&rotated, path);
        for key in ["x", "y", "width", "height"] {
            assert_eq!(new[key], old[key]);
        }
        same(&rotated, path, &["rotation=90"]);
    }

    let file = open(SHAPES);
    let resized = set(&file, RECT, &["rotation=90", "width=90pt", "height=30pt"]);
    assert_eq!(&anchor(&resized)[2..], &[240, 720]);
    same(
        &resized,
        RECT,
        &["width=90pt", "height=30pt", "rotation=90"],
    );
    let original = file.to_bytes().unwrap();
    let request = [
        "name=Changed",
        "width=90.125pt",
        "height=30pt",
        "rotation=90",
    ];
    assert_eq!(
        file.set(RECT, wire_entries(&request[..]))
            .unwrap_err()
            .code(),
        Code::UnsupportedCapability
    );
    assert_eq!(file.to_bytes().unwrap(), original);
}

#[test]
fn outline_click_publication_keeps_text_and_slide_order() {
    let identities = |file: &File| {
        let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let reader = package.presentation().unwrap();
        (0..reader.slide_count())
            .map(|n| {
                let slide = reader.slide_at(n).unwrap().unwrap();
                (slide.slide_id(), slide.persist_id())
            })
            .collect::<Vec<_>>()
    };
    let path = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    let change = ["link=https://example.org/start"];
    for name in [BASIC, PREFS, LINKS] {
        let source = open(name);
        let file = set(&source, path, &change);
        assert_eq!(file.text().unwrap(), source.text().unwrap());
        assert_eq!(identities(&file), identities(&source));
        assert_eq!(props(&file, path)["link"], "https://example.org/start");
        same(&file, path, &change);
        let cleared = set(&file, path, &["link=none"]);
        assert!(!props(&cleared, path).contains_key("link"));
        assert_eq!(cleared.text().unwrap(), source.text().unwrap());
        assert_eq!(identities(&cleared), identities(&source));
    }
}
#[test]
fn microsoft_complex_labels_keep_their_bid_flags() {
    for (path, key, want, id) in [
        ("/slide[2]/picture[1]", "alt", "Fresh", 0xc381_u16),
        ("/slide[5]/group[1]", "name", "Parts", 0xc380_u16),
    ] {
        let value = format!("{key}={want}");
        let file = set(&open(VISUAL), path, &[&value]);
        assert_eq!(props(&file, path)[key], want);
        let descriptor = [id.to_le_bytes().as_slice(), &12u32.to_le_bytes()].concat();
        assert!(file.to_bytes().unwrap().windows(6).any(|w| w == descriptor));
        same(&file, path, &[&value]);
    }
}
#[test]
fn unrelated_tertiary_boolean_flags_do_not_block_a_rename() {
    let path = "/slide[1]/shape[2]";
    let source = open(SHAPES);
    let file = set(&source, path, &["name=Fresh"]);
    assert_eq!(props(&file, path)["name"], "Fresh");
    assert_eq!(props(&source, path)["fill"], props(&file, path)["fill"]);
    same(&file, path, &["name=Fresh"]);
}
#[test]
fn baseline_switches_only_change_the_requested_sign() {
    for (base, positive, negative) in [
        ("baseline=15%", "superscript", "subscript"),
        ("baseline=-40%", "subscript", "superscript"),
    ] {
        let f = set(&open(SHAPES), RUN, &[base]);
        same(&f, RUN, &[&format!("{negative}=false")]);
        same(&f, RUN, &[&format!("{positive}=true")]);
        let cleared = set(&f, RUN, &[&format!("{positive}=false")]);
        assert_eq!(props(&cleared, RUN)["baseline"], "0%");
    }
}
fn fill_reference(file: &File) -> u32 {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
    let presentation = package.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    let drawing = slide.officeart_drawing().unwrap().unwrap();
    let id = slide.shapes().unwrap()[2].id();
    drawing
        .shapes()
        .iter()
        .find(|s| s.id() == id)
        .unwrap()
        .props()
        .get_color(litchi_ppt::odraw::prop::Id::FillColor)
        .unwrap()
        .raw()
}

#[test]
fn inherited_title_format_and_implicit_scalars_are_noops() {
    let file = open(BASIC);
    let path = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    assert_eq!(props(&file, path)["size"], "44pt");
    for value in ["bold=false", "size=44pt", "baseline=0%", "italic=false"] {
        same(&file, path, &[value]);
    }
    let new = set(&file, path, &["size=44pt", "italic=true"]);
    assert_eq!(props(&new, path)["italic"], "true");
    assert_eq!(props(&new, path)["size"], "44pt");
    let package = litchi_ppt::Package::from_bytes(&new.to_bytes().unwrap()).unwrap();
    let presentation = package.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    let runs = slide
        .shape_text_runs(slide.shapes().unwrap()[0].id())
        .unwrap()
        .unwrap();
    assert_eq!(runs.runs()[0].format.font_size(), None);
    let paragraph = "/slide[1]/shape[1]/paragraph[1]";
    let aligned = set(&file, paragraph, &["align=center", "spaceAfter=6pt"]);
    assert_eq!(props(&aligned, paragraph)["align"], "center");
    assert_eq!(props(&aligned, paragraph)["spaceAfter"], "6pt");
    same(&aligned, paragraph, &["align=center", "spaceAfter=6pt"]);
    let changed = set(&file, path, &["size=37pt"]);
    assert_eq!(props(&changed, path)["size"], "37pt");
    same(
        &open(PNG),
        "/slide[1]/picture[1]",
        &["cropTop=0", "cropRight=0"],
    );
}
#[test]
fn defaults_and_scheme_colors_stay_implicit() {
    let file = open(SHAPES);
    for field in ["hidden=false", "rotation=0", "fill=#BBE0E3", "line=#000000"] {
        same(&file, RECT, &[field]);
    }
    let changed = set(&file, RECT, &["fill=#BBE0E3", "name=New"]);
    assert_eq!(props(&changed, RECT)["name"], "New");
    assert_eq!(props(&changed, RECT)["fill"], "#BBE0E3");
    assert_eq!(fill_reference(&changed), 0x0800_0004);
    let direct = set(&changed, RECT, &["fill=#6699CC"]);
    assert_eq!(fill_reference(&direct), 0x00CC_9966);
    same(
        &direct,
        RECT,
        &["fill=6699CC", "rotation=0", "hidden=false"],
    );
}
#[test]
fn picture_adjustments_preserve_the_other_axis_and_the_image() {
    let path = "/slide[1]/picture[1]";
    let original = open(PNG);
    let before = original.to_bytes().unwrap();
    for key in ["brightness", "contrast"] {
        same(&original, path, &[&format!("{key}=0")]);
        for percent in [-100, -50, 25, 50, 100] {
            let value = format!("{key}={percent}");
            let file = set(&original, path, &[&value]);
            assert_eq!(props(&file, path)[key], percent.to_string());
            same(&file, path, &[&value]);
        }
        let fields = ["alt=Bad", &format!("{key}=101")];
        assert_eq!(
            original
                .set(path, wire_entries(&fields[..]))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
    let file = set(&original, path, &["brightness=25", "contrast=-50"]);
    let changed = set(&file, path, &["contrast=50"]);
    assert_eq!(props(&changed, path)["brightness"], "25");
    assert_eq!(props(&changed, path)["contrast"], "50");
    assert_eq!(original.to_bytes().unwrap(), before);
    let pictures = |f: &File| {
        let bytes = f.to_bytes().unwrap();
        let pkg = litchi_ppt::Package::from_bytes(&bytes).unwrap();
        pkg.presentation().unwrap().images().unwrap()[0]
            .data()
            .unwrap()
            .to_vec()
    };
    assert_eq!(pictures(&file), pictures(&original));
}

#[test]
fn ordinary_shapes_and_groups_keep_their_name_encoding_and_character_set() {
    use litchi_ops::{Key, props};
    use litchi_ppt::odraw::prop::Id;

    for (file, path, index) in [
        (SHAPES, RECT, 2),
        ("poi/test-data/slideshow/42485.ppt", "/slide[1]/group[1]", 0),
    ] {
        let source = open(file);
        for name in ["X\tY", "X\rY", "\u{85}"] {
            let edited = source.set(path, props! {Key::wire("name")=>name}).unwrap();
            let bytes = edited.to_bytes().unwrap();
            let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
            let reader = package.presentation().unwrap();
            let slide = reader.slide_at(0).unwrap().unwrap();
            assert_eq!(slide.shapes().unwrap()[index].name(), Some(name));
            let drawing = slide.officeart_drawing().unwrap().unwrap();
            let property = drawing.shapes()[index]
                .props()
                .iter()
                .find(|p| p.id() == Id::GroupName)
                .unwrap();
            assert_eq!(property.raw_opid(), 0x8380);
        }
    }
}

#[test]
fn table_and_media_frame_names_use_the_same_drawing_property() {
    for (name, path) in [
        (ELEMENTS, "/slide[1]/table[1]"),
        (AUDIO, "/slide[1]/audio[1]"),
        (AUDIO, "/slide[1]/media[1]"),
        (VIDEO, "/slide[1]/video[1]"),
    ] {
        let source = open(name);
        let invalid = litchi_ops::props! {litchi_ops::Key::wire("name")=>"A\tB"};
        assert_eq!(
            source.set(path, invalid).unwrap_err().code(),
            Code::InvalidValue
        );
        let mut expected = props(&source, path);
        expected.insert("name".into(), "Entries".into());
        let file = set(&source, path, &["name=Entries"]);
        assert_eq!(props(&file, path), expected);
        let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let reader = package.presentation().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        let renamed = slide
            .shapes()
            .unwrap()
            .iter()
            .find(|s| s.name() == Some("Entries"))
            .unwrap();
        if name == ELEMENTS {
            assert!(renamed.as_table().is_some());
        } else {
            assert!(renamed.as_media_frame().is_some());
        }
        same(&file, path, &["name=Entries"]);
    }
    let file = open(ELEMENTS);
    let bytes = file.to_bytes().unwrap();
    assert_eq!(
        file.set(
            "/slide[1]/table[1]",
            wire_entries(&["name=Entries", "alt=Discard"][..])
        )
        .unwrap_err()
        .code(),
        Code::UnsupportedProperty
    );
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn root_refusals_are_described_in_capabilities() {
    let report =
        serde_json::to_value(litchi_ops::capabilities::Capabilities::of(FileFormat::Ppt)).unwrap();
    let gaps = report["gaps"].as_array().unwrap();
    for context in ["print-options-creation", "metadata-and-preferences"] {
        assert!(
            gaps.iter()
                .any(|g| g["element"] == "presentation" && g["context"] == context),
            "{context}"
        );
    }
    let file = open(PREFS);
    for values in [
        &["print.what=notes"][..],
        &["title=Test", "firstSlideNum=7"][..],
    ] {
        assert_eq!(
            file.set("/", wire_entries(values)).unwrap_err().code(),
            Code::UnsupportedCapability
        );
    }
}

/// Generate assignments from the actual PPT schema and from the values displayed
/// by the reader. Include mixed text, nested groups, aliases and scheme colors.
#[test]
fn every_displayed_writable_property_round_trips_without_an_edit() {
    let schema = litchi_ops::schema(FileFormat::Ppt);
    let mut failures = Vec::new();
    let mut checked = 0usize;
    for name in [
        SHAPES,
        BASIC,
        TEXT,
        PREFS,
        LINKS,
        ELEMENTS,
        PNG,
        AUDIO,
        VIDEO,
        CONNECTORS,
        VISUAL,
        "poi/test-data/slideshow/54880_chinese.ppt",
        "poi/test-data/slideshow/WithComments.ppt",
        "poi/test-data/slideshow/testPPT_oleWorkbook.ppt",
    ] {
        let source = open(name);
        let original = source.to_bytes().unwrap();
        for element in schema.elements().filter(|e| e.operations().set) {
            let kind = element.name();
            let paths = if kind == "presentation" {
                vec!["/".to_string()]
            } else {
                source
                    .query(kind)
                    .unwrap()
                    .map(|n| n.unwrap().path().to_string())
                    .collect()
            };
            for path in paths {
                let values = props(&source, &path);
                let owner = if kind == "shape" && values.contains_key("placeholderType") {
                    schema.element_named("placeholder").unwrap()
                } else {
                    schema.element_named(kind).unwrap()
                };
                for property in owner.properties().filter(|p| p.set()) {
                    let k = property.name();
                    let value = if let Some(v) = values.get(k) {
                        v.clone()
                    } else if k == "text" {
                        let Some(v) = source
                            .get(path.as_str())
                            .unwrap()
                            .view()
                            .text()
                            .unwrap()
                            .map(|v| v.into_owned())
                        else {
                            continue;
                        };
                        v
                    } else {
                        continue;
                    };
                    checked += 1;
                    let result = source.set(
                        path.as_str(),
                        litchi_ops::props! {litchi_ops::Key::wire(k)=>value.as_str()},
                    );
                    // These producers store titles inline. Reapplying a
                    // displayed inline title retains the unknown-key error.
                    if kind == "slide"
                        && k == "title"
                        && matches!(
                            name,
                            TEXT | VISUAL | "poi/test-data/slideshow/testPPT_oleWorkbook.ppt"
                        )
                    {
                        let error = result.unwrap_err();
                        assert_eq!(error.code(), Code::UnsupportedProperty);
                        assert_eq!(error.property_wire(), Some("title"));
                        assert!(source.to_bytes().unwrap() == original);
                        continue;
                    }
                    let why = match result {
                        Ok(file) => {
                            let bytes = file.to_bytes().unwrap();
                            if bytes != original {
                                Some("rewritten".into())
                            } else if k == "text" && !values.contains_key(k) {
                                (text(&file, &path) != value).then(|| "text changed".to_owned())
                            } else {
                                (props(&file, &path).get(k) != Some(&value))
                                    .then(|| "reported value changed".to_owned())
                            }
                        },
                        Err(err) => Some(err.to_string()),
                    };
                    if let Some(reason) = why {
                        failures.push(format!("{name} {path} {k}={value:?} {reason}"));
                    }
                }
            }
        }
    }
    assert!(checked >= 7500);
    assert!(
        failures.is_empty(),
        "{} of {checked} displayed properties failed:\n{}",
        failures.len(),
        failures.join("\n")
    );
}

#[test]
fn outline_hyperlinks_extend_the_existing_office_link_cache() {
    use litchi_ole_common::property_set::{
        Binding, PropertySetReader, USER_DEFINED_PROPERTIES_FMTID,
        user_defined::{Limits, Properties},
    };
    let cached = |file: &File| {
        let bytes = file.to_bytes().unwrap();
        let mut ole = litchi_cfb::OleFile::open(
            std::io::Cursor::new(bytes),
            litchi_cfb::OleFileLimits::default(),
        )
        .unwrap();
        let summary = ole
            .property_set(Binding::DocumentSummaryInformation)
            .unwrap();
        let section = summary.section(USER_DEFINED_PROPERTIES_FMTID).unwrap();
        Properties::new(section, Limits::default())
            .unwrap()
            .hyperlinks()
            .unwrap()
            .unwrap()
    };
    for name in [PREFS, LINKS] {
        let file = open(name);
        let before = cached(&file);
        let path = "/slide[1]/shape[1]/paragraph[1]/run[1]";
        let request = ["link=https://example.org/start"];
        let edited = set(&file, path, &request);
        let after = cached(&edited);
        assert_eq!(after.len(), before.len() + 1);
        assert_eq!(&after.links()[..before.len()], before.links());
        assert_eq!(
            after.links().last().unwrap().target(),
            "https://example.org/start"
        );
        same(&edited, path, &request);
        assert_eq!(cached(&file), before);
    }
}

#[test]
fn whole_body_and_paragraph_edits_check_each_run_independently() {
    let shape = "/slide[1]/shape[2]";
    let para = "/slide[1]/shape[2]/paragraph[2]";
    let run = "/slide[1]/shape[2]/paragraph[2]/run[2]";
    let source = set(&open(TEXT), shape, &["bold=true"]);
    let mixed = set(&source, run, &["bold=false"]);
    for target in [shape, para] {
        assert!(!props(&mixed, target).contains_key("bold"));
        let one = set(&mixed, target, &["bold=true"]);
        let both = set(&mixed, target, &["bold=true", "align=right"]);
        let align = set(&mixed, target, &["align=right"]);
        assert_eq!(props(&one, run)["bold"], "true");
        assert_eq!(props(&both, run)["bold"], "true");
        assert_eq!(props(&align, run)["bold"], "false");
        assert_eq!(
            set(&source, target, &["align=right"]).to_bytes().unwrap(),
            set(&source, target, &["bold=true", "align=right"])
                .to_bytes()
                .unwrap()
        );
        same(&both, target, &["align=right", "bold=true"]);
    }
}

#[test]
fn new_and_replaced_text_clicks_keep_neighbor_destinations() {
    let first = "/slide[1]/shape[2]/paragraph[1]/run[1]";
    let second = "/slide[1]/shape[2]/paragraph[2]/run[1]/hyperlink";
    let third = "/slide[1]/shape[2]/paragraph[4]/run[1]/hyperlink";
    let f = open(LINKS);
    let old = props(&f, third)["link"].clone();
    let next = set(&f, first, &["link=https://example.org/second"]);
    assert_eq!(props(&next, second)["link"], props(&f, second)["link"]);
    let next = set(&next, second, &["link=https://example.org/replacement"]);
    assert_eq!(props(&next, first)["link"], "https://example.org/second");
    assert_eq!(
        props(&next, second)["link"],
        "https://example.org/replacement"
    );
    assert_eq!(props(&next, third)["link"], old);
    same(&next, first, &["link=https://example.org/second"]);
    let cleared = set(&next, first, &["link=none"]);
    assert_eq!(props(&cleared, third)["link"], old);
}

fn shape_field(file: &File, shape: usize, id: litchi_ppt::odraw::prop::Id) -> i32 {
    let pkg = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let p = pkg.presentation().unwrap();
    let slide = p.slide_at(0).unwrap().unwrap();
    let sid = slide.shapes().unwrap()[shape].id();
    slide
        .officeart_drawing()
        .unwrap()
        .unwrap()
        .shapes()
        .iter()
        .find(|s| s.id() == sid)
        .unwrap()
        .props()
        .get_int(id)
        .unwrap()
}

#[test]
fn changed_scheme_colors_stay_bound_when_the_matching_slot_is_unique() {
    use litchi_ppt::odraw::prop::Id;
    let f = set(&open(SHAPES), RECT, &["fill=#333399", "line=#BBE0E3"]);
    assert_eq!(shape_field(&f, 2, Id::FillColor), 0x0800_0005);
    assert_eq!(shape_field(&f, 2, Id::LineColor), 0x0800_0004);
    assert_eq!(props(&f, RECT)["line"], "#BBE0E3");
    let f = set(&f, RUN, &["color=#333399"]);
    let pkg = litchi_ppt::Package::from_bytes(&f.to_bytes().unwrap()).unwrap();
    let p = pkg.presentation().unwrap();
    let slide = p.slide_at(0).unwrap().unwrap();
    let body = slide
        .shape_text_runs(slide.shapes().unwrap()[2].id())
        .unwrap()
        .unwrap();
    assert_eq!(body.runs()[0].format.color().unwrap().kind as u8, 5);
    assert_eq!(props(&f, RUN)["color"], "#333399");
}

#[test]
fn picture_endpoints_and_rounded_values_survive_mixed_edits() {
    use litchi_ppt::{
        odraw::prop::Id,
        package::edit::{Position, Target},
        slide_order::DrawingChange,
    };
    let path = "/slide[1]/picture[1]";
    let f = open(PNG);
    for (percent, brightness, contrast) in [(100, 32768, i32::MAX), (-100, -32768, 0)] {
        let edited = set(
            &f,
            path,
            &[
                &format!("brightness={percent}"),
                &format!("contrast={percent}"),
            ],
        );
        assert_eq!(shape_field(&edited, 0, Id::PictureBrightness), brightness);
        assert_eq!(shape_field(&edited, 0, Id::PictureContrast), contrast);
        assert_eq!(props(&edited, path)["brightness"], percent.to_string());
    }
    let pkg = litchi_ppt::Package::from_bytes(&f.to_bytes().unwrap()).unwrap();
    let mut e = pkg.edit().unwrap();
    e.set_drawing(
        Target::new(Position::new(0), Position::new(0)),
        None,
        &[
            DrawingChange::Scalar(Id::PictureBrightness, 0x1fef),
            DrawingChange::Scalar(Id::PictureContrast, 0x8001),
        ],
    )
    .unwrap();
    let orig = litchi_ops::open_bytes(e.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    let edit = set(&orig, path, &["brightness=25", "contrast=-50", "alt=Fresh"]);
    assert_eq!(shape_field(&edit, 0, Id::PictureBrightness), 0x1fef);
    assert_eq!(shape_field(&edit, 0, Id::PictureContrast), 0x8001);
    assert_eq!(
        edit.to_bytes().unwrap(),
        set(&orig, path, &["alt=Fresh"]).to_bytes().unwrap()
    );
}

#[test]
fn unchanged_review_history_metadata_and_shape_do_not_need_a_structural_edit() {
    let f = set(&open("govdocs1/ppt/123307.ppt"), "/", &["author=Reporter"]);
    same(&f, "/", &["author=Reporter"]);
    let shape = "/slide[1]/shape[1]";
    let x = props(&f, shape)["x"].clone();
    same(&f, shape, &[&format!("x={x}")]);
    let pkg = litchi_ppt::Package::from_bytes(&f.to_bytes().unwrap()).unwrap();
    assert!(pkg.edit().unwrap().commit().unwrap().patch().is_noop());
}

#[test]
fn ordinary_line_reports_its_updated_bounds() {
    let shape = "/slide[1]/shape[1]";
    let change = ["x=38pt", "y=62pt", "width=200pt", "height=40pt"];
    let f = set(&open(CONNECTORS), shape, &change);
    let values = props(&f, shape);
    for a in change {
        let (k, v) = a.split_once('=').unwrap();
        assert_eq!(values[k], v);
    }
    same(&f, shape, &change);
}

#[test]
fn a_run_rejects_embedded_line_feeds_atomically() {
    for (name, path) in [
        (SHAPES, RUN),
        (TEXT, "/slide[1]/shape[2]/paragraph[2]/run[2]"),
    ] {
        let f = open(name);
        let before = f.to_bytes().unwrap();
        for t in ["Hi\nThere", "Hi\rThere", "Hi\u{b}There"] {
            let err=f.set(path,litchi_ops::props!{litchi_ops::Key::wire("text")=>t,litchi_ops::Key::wire("baseline")=>"12%"}).unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
            assert_eq!(f.to_bytes().unwrap(), before);
        }
    }
}

fn read_only(name: &str, path: &str, kind: &str, key: &str, value: &str) {
    let file = open(name);
    let before = file.to_bytes().unwrap();
    let error = file
        .set(path, litchi_ops::props! {litchi_ops::Key::wire(key)=>value})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    let schema = litchi_ops::schema(FileFormat::Ppt);
    let property = schema
        .element_named(kind)
        .unwrap()
        .properties()
        .find(|p| p.name() == key)
        .unwrap();
    assert!(!property.set());
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn group_links_and_tooltips_are_read_only() {
    for (key, value) in [("link", "https://example.org/abc"), ("tooltip", "Help")] {
        read_only(VISUAL, "/slide[5]/group[1]", "group", key, value);
    }
}
#[test]
fn table_cell_direction_is_read_only() {
    for value in ["vertical90", "vertical270"] {
        read_only(
            TEXT,
            "/slide[3]/table[1]/tr[2]/tc[1]",
            "tc",
            "textDirection",
            value,
        );
    }
}

#[test]
fn changing_slide_show_settings_retains_ignored_producer_bits() {
    let flags = |f: &File| {
        let pkg = litchi_ppt::Package::from_bytes(&f.to_bytes().unwrap()).unwrap();
        let p = pkg.presentation().unwrap();
        let rec = p
            .live_document_ref()
            .unwrap()
            .find_child(litchi_ppt::RecordType::SlideShowDocInfoAtom)
            .unwrap();
        u16::from_le_bytes([rec.data[76], rec.data[77]])
    };
    let f = open("poi/test-data/slideshow/testPPT_oleWorkbook.ppt");
    assert_eq!(flags(&f), 0x401);
    for (command, bit) in [
        ("show.loop=true", 128),
        ("show.useTimings=false", 1),
        ("show.animation=false", 2),
        ("show.narration=false", 64),
    ] {
        let changed = set(&f, "/", &[command]);
        assert_eq!(flags(&changed), 0x401 ^ bit);
        same(&changed, "/", &[command]);
    }
}

#[test]
fn text_ruler_keeps_relative_indent_and_refuses_unselected_paragraphs() {
    let para = "/slide[1]/shape[3]/paragraph[1]";
    let changed = set(&open(SHAPES), para, &["marginLeft=18pt", "indent=-6pt"]);
    for p in [para, RECT] {
        assert_eq!(props(&changed, p)["marginLeft"], "18pt");
        assert_eq!(props(&changed, p)["indent"], "-6pt");
        same(&changed, p, &["indent=-6pt", "marginLeft=18pt"]);
    }
    let moved = set(&changed, RECT, &["marginLeft=36pt"]);
    assert_eq!(props(&moved, para)["indent"], "-6pt");
    assert_eq!(props(&moved, para)["marginLeft"], "1.27cm");
    let many = set(&open(SHAPES), RECT, &["text=First\rSecond"]);
    let original = many.to_bytes().unwrap();
    let failure = many
        .set(para, wire_entries(&["marginLeft=24pt"][..]))
        .unwrap_err();
    assert_eq!(failure.code(), Code::UnsupportedCapability);
    assert_eq!(many.to_bytes().unwrap(), original);
    let both = set(&many, RECT, &["marginLeft=24pt", "indent=3pt"]);
    assert_eq!(props(&both, para)["indent"], "3pt");
    assert_eq!(
        props(&both, "/slide[1]/shape[3]/paragraph[2]")["marginLeft"],
        "24pt"
    );
    assert!(
        many.set(RECT, wire_entries(&["marginLeft=-1pt"][..]))
            .is_err()
    );
}

#[test]
fn outline_ruler_is_owned_by_the_shape() {
    let f = open(BASIC);
    let path = "/slide[1]/shape[1]";
    let values = ["indent=6pt", "marginLeft=12pt"];
    let changed = set(&f, path, &values);
    assert_eq!(props(&changed, path)["marginLeft"], "12pt");
    assert_eq!(props(&changed, path)["indent"], "6pt");
    assert_eq!(f.text().unwrap(), changed.text().unwrap());
    same(&changed, path, &values);
}

#[test]
fn scoped_formatting_filters_each_selected_range_separately() {
    use litchi_core::selector::{Path, Query, Scope};
    let query = || {
        Query::parse("paragraph")
            .unwrap()
            .into_owned()
            .with_scope(Scope::Path(Box::new(
                Path::parse("/slide[1]/shape[2]").unwrap(),
            )))
    };
    let a = "/slide[1]/shape[2]/paragraph[1]";
    let b = "/slide[1]/shape[2]/paragraph[2]";
    let f = set(&open(TEXT), a, &["bold=true", "align=left"]);
    let f = set(&f, b, &["bold=false", "align=right"]);
    let values = ["bold=true", "align=right"];
    let edited = f.set(query(), wire_entries(&values[..])).unwrap();
    for path in [a, b] {
        let current = props(&edited, path);
        assert_eq!(current["align"], "right");
        assert_eq!(current["bold"], "true");
    }
    assert_eq!(
        edited
            .set(query(), wire_entries(&values[..]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        edited.to_bytes().unwrap()
    );
}

#[test]
fn review_history_identity_still_applies_the_snapshot_budget() {
    use litchi_ops::transaction::SemanticLimits;
    let original = set(&open("govdocs1/ppt/123307.ppt"), "/", &["author=Reporter"]);
    let before = original.to_bytes().unwrap();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(1)
        .unwrap()
        .build()
        .unwrap();
    let error = original
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| {
                edit.set("/", wire_entries(&["author=Reporter"][..]))?;
                Ok(())
            },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);
    assert_eq!(original.to_bytes().unwrap(), before);
}

#[test]
fn an_empty_title_cannot_publish_invisible_ruler_changes() {
    let file = open("poi/test-data/slideshow/testPPT_oleWorkbook.ppt");
    let bytes = file.to_bytes().unwrap();
    for path in ["/slide[1]/shape[1]", "/slide[1]/shape[1]/paragraph[1]"] {
        assert_eq!(text(&file, path), "");
        same(&file, path, &["indent=0pt"]);
        assert_eq!(
            file.set(path, wire_entries(&["marginLeft=18pt"][..]))
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability
        );
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn level_change_keeps_explicit_destination_values_on_the_first_edit() {
    let source = open(BASIC);
    let path = "/slide[2]/shape[2]/paragraph[1]";
    for change in [
        [
            "level=1",
            "marginLeft=27pt",
            "indent=-27pt",
            "size=32pt",
            "list=bullet",
        ],
        [
            "size=32pt",
            "list=bullet",
            "marginLeft=27pt",
            "indent=-27pt",
            "level=1",
        ],
    ] {
        let file = set(&source, path, &change);
        let actual = props(&file, path);
        for assignment in change {
            let (key, value) = assignment.split_once('=').unwrap();
            assert_eq!(actual[key], value, "{key}");
        }
        same(&file, path, &change);
    }
    let body = set(&open(SHAPES), RECT, &["text=First\rSecond"]);
    let body = set(&body, RECT, &["marginLeft=18pt", "indent=7pt"]);
    let path = "/slide[1]/shape[3]/paragraph[1]";
    let next = "/slide[1]/shape[3]/paragraph[2]";
    let change = ["level=1", "marginLeft=19pt", "indent=7pt"];
    let file = set(&body, path, &change);
    assert_eq!(props(&file, path)["indent"], "7pt");
    assert_eq!(props(&file, next), props(&body, next));
    same(&file, path, &change);
}

#[test]
fn link_removal_cannot_keep_a_nonempty_tooltip_even_when_unchanged() {
    for (name, path) in [
        (SHAPES, RECT),
        (SHAPES, RUN),
        (PNG, "/slide[1]/picture[1]"),
        (BASIC, "/slide[1]/shape[1]"),
    ] {
        let file = set(
            &open(name),
            path,
            &["link=https://example.org/one", "tooltip=Note"],
        );
        let before = file.to_bytes().unwrap();
        for cmd in [
            ["link=none", "tooltip=Note"],
            ["tooltip=Note", "link=none"],
            ["link=none", "tooltip=Other"],
        ] {
            assert_eq!(
                file.set(path, wire_entries(&cmd[..])).unwrap_err().code(),
                Code::InvalidValue
            );
            assert_eq!(file.to_bytes().unwrap(), before);
        }
        let changed = set(
            &file,
            path,
            &["link=https://example.org/two", "tooltip=Note"],
        );
        assert_eq!(props(&changed, path)["tooltip"], "Note");
        same(
            &changed,
            path,
            &["link=https://example.org/two", "tooltip=Note"],
        );
    }
}

#[test]
fn a_text_link_cannot_replace_a_dynamic_date_field() {
    let file = open("poi/test-data/slideshow/datetime.ppt");
    let original = file.to_bytes().unwrap();
    for n in 1..=13 {
        let shape = format!("/slide[1]/shape[{n}]");
        let run = format!("{shape}/paragraph[1]/run[1]");
        let assignment = ["link=https://example.org/link", "tooltip=Fields"];
        let err = file
            .set(run.as_str(), wire_entries(&assignment[..]))
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability, "{run}");
        assert_eq!(file.to_bytes().unwrap(), original);
        let control = set(&file, &shape, &assignment);
        assert_eq!(props(&control, &shape)["link"], "https://example.org/link");
    }
}

#[test]
fn an_unknown_paragraph_level_cannot_select_a_ruler_slot() {
    let source = open(SHAPES).to_bytes().unwrap();
    // The rectangle covers nine characters plus the final paragraph mark.
    let style = [10, 0, 0, 0, 0, 0, 0, 8, 0, 0, 1, 0, 10, 0, 0, 0, 0, 0, 0, 0];
    let matches = source
        .windows(style.len())
        .enumerate()
        .filter_map(|(i, w)| (w == style).then_some(i))
        .collect::<Vec<_>>();
    assert_eq!(matches.len(), 1);
    let offset = matches[0] + 4;
    for level in [5u16, 6, 255, 32768, 65535] {
        let mut bytes = source.clone();
        bytes[offset..offset + 2].copy_from_slice(&level.to_le_bytes());
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let change = ["marginLeft=23pt", "indent=3pt"];
        let error = file.set(RECT, wire_entries(&change[..])).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn equal_fields_do_not_remove_conflicts_from_a_compound_edit() {
    let deck = set(&open(SHAPES), RUN, &["baseline=12%"]);
    let before = deck.to_bytes().unwrap();
    for (path, fields) in [
        (RUN, ["text=", "baseline=12%"]),
        (RUN, ["baseline=12%", "subscript=true"]),
        (RUN, ["subscript=false", "superscript=true"]),
        (RECT, ["text=Rectangle", "align=right"]),
    ] {
        let result = deck.set(path, wire_entries(&fields[..]));
        assert!(result.is_err(), "{path} {fields:?}");
        assert_eq!(deck.to_bytes().unwrap(), before);
    }
    let pic = open(PNG);
    let before = pic.to_bytes().unwrap();
    let result = pic.set(
        "/slide[1]/picture[1]",
        wire_entries(&["cropLeft=0", "crop=0,0,1,2"][..]),
    );
    assert!(result.is_err());
    assert_eq!(pic.to_bytes().unwrap(), before);
}

#[test]
fn paragraph_ordinals_include_leading_blanks_and_preserve_native_neighbors() {
    let original = set(&open(SHAPES), RECT, &["text=\rFirst\rSecond"]);
    let first = format!("{RECT}/paragraph[2]");
    let second = format!("{RECT}/paragraph[3]");
    assert_eq!(text(&original, &format!("{RECT}/paragraph[1]")), "");
    assert_eq!(text(&original, &first), "First");
    assert_eq!(text(&original, &second), "Second");
    let request = ["bold=true", "size=36pt", "align=right"];
    let changed = set(&original, &first, &request);
    let run = format!("{first}/run[1]");
    assert_eq!(text(&changed, &run), text(&changed, &first));
    assert_eq!(props(&changed, &run)["bold"], "true");
    assert_eq!(props(&changed, &run)["size"], "1.27cm");
    assert_eq!(props(&changed, &first)["align"], "right");
    assert_eq!(props(&changed, &second), props(&original, &second));
    same(&changed, &first, &request);
    let edited = set(&original, &first, &["text=Edit"]);
    assert_eq!(text(&edited, &first), "Edit");
    assert_eq!(text(&edited, &second), "Second");
    assert_eq!(text(&edited, &format!("{RECT}/paragraph[1]")), "");
}

#[test]
fn attached_connector_refuses_layout_changes_but_keeps_line_formatting() {
    // Keep the slide extent fixed. Trade the background shape's optional
    // property table for a solver binding the first line to the other two.
    let mut bytes = open(CONNECTORS).to_bytes().unwrap();
    let bg = [
        15, 0, 4, 240, 72, 0, 0, 0, 18, 0, 10, 240, 8, 0, 0, 0, 1, 8, 0, 0,
    ];
    let i = bytes.windows(bg.len()).position(|w| w == bg).unwrap();
    bytes[i + 4] = 16;
    let solver: [u32; 14] = [
        0xf005002f, 48, 0xf0120001, 24, 1, 2051, 2052, 2050, 0, 1, 0xf0140000, 8, 2, 2051,
    ];
    for (word, field) in solver.iter().zip(bytes[i + 24..i + 80].chunks_exact_mut(4)) {
        field.copy_from_slice(&word.to_le_bytes());
    }
    let f = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let p = "/slide[1]/connector[1]";
    let before = props(&f, p);
    for (key, value) in [
        ("id", "2050"),
        ("startShape", "2051"),
        ("endShape", "2052"),
        ("startIdx", "0"),
        ("endIdx", "1"),
    ] {
        assert_eq!(before[key], value);
    }
    for request in [
        &[
            "x=22pt",
            "y=66pt",
            "width=120pt",
            "height=40pt",
            "rotation=0",
        ][..],
        &["rotation=30"],
        &["flipV=true"],
        &["flipH=true"],
        &["color=#DE1012", "x=100pt"],
    ] {
        let err = f.set(p, wire_entries(request)).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability, "{request:?} {err}");
        assert_eq!(f.to_bytes().unwrap(), bytes);
    }
    same(&f, p, &[&format!("x={}", before["x"])]);
    let changed = set(&f, p, &["color=#DE1012", "lineWidth=5pt"]);
    assert_eq!(props(&changed, p)["color"], "#DE1012");
    assert_eq!(props(&changed, p)["x"], before["x"]);
    let free = set(&open(CONNECTORS), p, &["x=22pt"]);
    assert_eq!(props(&free, p)["x"], "22pt");

    // A solver entry can outlive one or both connections. Shape ID zero
    // leaves the corresponding endpoint free, regardless of its site ID.
    for (start, end) in [(0u32, 2052u32), (2051, 0), (0, 0)] {
        bytes[i + 44..i + 48].copy_from_slice(&start.to_le_bytes());
        bytes[i + 48..i + 52].copy_from_slice(&end.to_le_bytes());
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let attached = props(&file, p);
        assert_eq!(attached.contains_key("startIdx"), start != 0);
        assert_eq!(attached.contains_key("endShape"), end != 0);
        if start == 0 && end == 0 {
            let changed = set(
                &file,
                p,
                &["x=22pt", "y=66pt", "width=120pt", "height=40pt"],
            );
            assert_eq!(props(&changed, p)["x"], "22pt");
        } else {
            let err = file.set(p, wire_entries(&["x=22pt"][..])).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedCapability);
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn complete_assignments_charge_every_target_and_each_action_before_elision() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::{EditOptions, query::Query, transaction::SemanticLimits};
    let original = open(SHAPES);
    let bytes = original.to_bytes().unwrap();
    let attempt = |f: &File, query: &str, fields: &[&str], limit| {
        let limits = SemanticLimits::builder()
            .max_staged_bytes(limit)
            .unwrap()
            .build()
            .unwrap();
        f.edit_with_options(EditOptions::new().semantic_limits(limits), |ed| {
            ed.set(
                Query::parse(query)
                    .unwrap()
                    .with_scope(Scope::Path(Box::new(Path::parse("/slide[1]").unwrap()))),
                wire_entries(fields),
            )
        })
        .map(|t| t.into_file())
    };
    let boundary = |query: &str, fields: &[&str]| {
        let (mut low, mut high) = (0, 8192);
        while high - low > 1 {
            let mid = (high + low) / 2;
            match attempt(&original, query, fields, mid) {
                Ok(_) => high = mid,
                Err(e) => {
                    assert_eq!(e.code(), Code::LimitExceeded, "{query} {fields:?} {e}");
                    low = mid;
                },
            }
        }
        assert_eq!(original.to_bytes().unwrap(), bytes);
        let changed = attempt(&original, query, fields, high).unwrap();
        assert_eq!(
            attempt(&changed, query, fields, low).unwrap_err().code(),
            Code::LimitExceeded
        );
        assert_eq!(
            attempt(&changed, query, fields, high)
                .unwrap()
                .to_bytes()
                .unwrap(),
            changed.to_bytes().unwrap()
        );
        high
    };
    let links = ["link=https://example.org/four", "tooltip=Review"];
    assert_eq!(
        attempt(&original, "shape", &links, 30).unwrap_err().code(),
        Code::LimitExceeded
    );
    let one = boundary("shape[3]", &links);
    assert!(one >= 30);
    assert_eq!(boundary("shape", &links), 4 * one);
    let style = ["bold=true"];
    let drawing = ["name=RectangleName", "alt=Description", "fill=#123456"];
    let ruler = ["marginLeft=15pt", "indent=10pt"];
    let charge = |fields: &[&str]| boundary("shape[3]", fields);
    let combined = [style.as_slice(), &drawing, &ruler].concat();
    assert_eq!(
        charge(&combined),
        charge(&style) + charge(&drawing) + charge(&ruler)
    );
}

fn check_paragraph_neighbors(
    source: &File,
    raw: &[u8],
    name: &std::path::Path,
    only: Option<&str>,
) -> (usize, usize) {
    let mut groups = BTreeMap::<String, Vec<String>>::new();
    let paragraphs = match source.query("paragraph") {
        Err(error) if error.code() == Code::DocumentProtected => return (0, 0),
        result => result.unwrap(),
    };
    for node in paragraphs {
        let path = node.unwrap().path().to_string();
        let (parent, _) = path.rsplit_once('/').unwrap();
        groups.entry(parent.to_owned()).or_default().push(path);
    }
    if groups.is_empty() {
        return (0, 0);
    }
    let package = match litchi_ppt::Package::from_bytes(raw) {
        Ok(package) => package,
        Err(litchi_ppt::Error::UnsupportedVersion { .. }) => {
            // The older files expose paragraphs and runs through a
            // separate, read-only native reader.
            let deck = litchi_ppt::powerpoint95::Presentation::from_bytes(raw).unwrap();
            let mut checked = 0;
            for slide in deck.slides() {
                for (index, shape) in slide.texts().iter().enumerate() {
                    let parent = format!("/slide[{}]/shape[{}]", slide.number(), index + 1);
                    let paths = groups.remove(&parent).unwrap();
                    assert_eq!(paths.len(), shape.paragraphs().count(), "{name:?} {parent}");
                    for (path, part) in paths.iter().zip(shape.paragraphs()) {
                        assert_eq!(text(source, path), part, "{name:?} {path}");
                        let mut runs = String::new();
                        for n in 1.. {
                            let Ok(run) = source.get(format!("{path}/run[{n}]").as_str()) else {
                                break;
                            };
                            runs.push_str(&run.view().text().unwrap().unwrap());
                        }
                        assert_eq!(runs, part.replace('\u{b}', ""), "{name:?} {path}");
                        checked += 1;
                    }
                }
            }
            assert!(groups.is_empty());
            assert_eq!(source.to_bytes().unwrap(), raw);
            return (checked, 0);
        },
        Err(error) => panic!("{name:?}: {error}"),
    };
    let presentation = package.presentation().unwrap();
    let (mut checked, mut edited) = (0, 0);
    for (shape, paths) in groups {
        if only.is_some_and(|filter| filter != shape) {
            continue;
        }
        let node = source.get(&shape).unwrap();
        let node = node.as_ppt().unwrap();
        let slide = presentation
            .slide_at(node.slide().unwrap().get())
            .unwrap()
            .unwrap();
        let id = node.shape().unwrap().id();
        let native = slide.shape_text_runs(id).unwrap();
        let shared = presentation
            .shared_shape_text_runs(node.slide().unwrap().get(), id)
            .unwrap();
        assert_eq!(shared.as_deref(), native.as_ref(), "{name:?} {shape}");
        let Some(body) = native else {
            continue;
        };
        let parts = body.text().split('\r').collect::<Vec<_>>();
        let raw_text = body.text();
        let visible = node.shape().unwrap().text().unwrap();
        let displayed = if raw_text[..raw_text.len() - raw_text.trim_start().len()].contains('\r') {
            raw_text
        } else {
            visible.as_str()
        };
        let displayed = displayed.split('\r').collect::<Vec<_>>();
        assert_eq!(paths.len(), displayed.len(), "{name:?} {shape}");
        for (i, path) in paths.iter().enumerate() {
            let part = parts[i];
            assert_eq!(text(source, path), displayed[i], "{name:?} {path}");
            let mut runs = String::new();
            for n in 1.. {
                let Ok(run) = source.get(format!("{path}/run[{n}]").as_str()) else {
                    break;
                };
                runs.push_str(&run.view().text().unwrap().unwrap());
            }
            assert_eq!(runs, part.replace('\u{b}', ""), "{name:?} {path}");
            checked += 1;
            let old = props(source, path);
            let align = if old.get("align").is_some_and(|v| v == "right") {
                "left"
            } else {
                "right"
            };
            let request = format!("align={align}");
            let result = source.set(path.as_str(), wire_entries(&[request.as_str()][..]));
            let changed = match result {
                Ok(f) => litchi_ops::open_bytes(f.to_bytes().unwrap()).unwrap(),
                Err(e) => {
                    assert!(
                        matches!(
                            e.code(),
                            Code::UnsupportedCapability
                                | Code::UnsupportedType
                                | Code::UnsupportedProperty
                        ),
                        "{name:?} {path} {e}"
                    );
                    assert!(source.to_bytes().unwrap() == raw);
                    continue;
                },
            };
            edited += 1;
            assert_eq!(props(&changed, path)["align"], align, "{name:?} {path}");
            assert_eq!(text(&changed, path), displayed[i], "{name:?} {path}");
            for neighbor in [i.checked_sub(1), i.checked_add(1)]
                .into_iter()
                .flatten()
                .filter_map(|j| paths.get(j))
            {
                assert_eq!(
                    text(&changed, neighbor),
                    text(source, neighbor),
                    "{name:?} {path} {neighbor}"
                );
                assert_eq!(
                    props(&changed, neighbor),
                    props(source, neighbor),
                    "{name:?} {path} {neighbor}"
                );
            }
        }
    }
    (checked, edited)
}

#[test]
fn every_fixture_paragraph_and_its_neighbors_agree_with_the_native_body() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let mut pending = vec![root.join("test-data")];
    for name in ["litchi", "litchi-cfb", "litchi-ppt"] {
        pending.push(root.join("crates").join(name).join("fuzz/corpus"));
    }
    let (mut files, mut checked, mut edited) = (0, 0, 0);
    while let Some(path) = pending.pop() {
        if path.is_dir() {
            for entry in std::fs::read_dir(path).unwrap() {
                let entry = entry.unwrap();
                if !entry.file_type().unwrap().is_symlink() || entry.path().is_file() {
                    pending.push(entry.path());
                }
            }
        } else if path
            .extension()
            .is_some_and(|e| e.eq_ignore_ascii_case("ppt"))
        {
            files += 1;
            let raw = std::fs::read(&path).unwrap();
            let Ok(source) = litchi_ops::open_bytes(raw.clone()) else {
                continue;
            };
            let (total, success) = check_paragraph_neighbors(&source, &raw, &path, None);
            checked += total;
            edited += success;
        }
    }
    assert!(files >= 64 && edited > 0 && edited <= checked);
    eprintln!("{files} presentations, {checked} paragraphs, {edited} edits");
}

#[test]
fn paragraph_replacements_keep_unselected_marks_and_utf16_positions() {
    let file = open(SHAPES);
    for value in [
        "\rFirst\rSecond",
        "\r   \rFirst\rSecond",
        "First\rSecond",
        "   \rFirst\rSecond",
        "First\rSecond\r",
        "   Leading space\rLast",
        "📊\r\r字\r\r",
        "\r\rA\u{b}B\rC\r",
    ] {
        let original = set(&file, RECT, &[&format!("text={value}")]);
        let bytes = original.to_bytes().unwrap();
        let (total, edits) =
            check_paragraph_neighbors(&original, &bytes, std::path::Path::new(SHAPES), Some(RECT));
        assert_eq!(edits, total);
        let id = original
            .get(RECT)
            .unwrap()
            .as_ppt()
            .unwrap()
            .shape()
            .unwrap()
            .id();
        for i in 0..total {
            let path = format!("{RECT}/paragraph[{}]", i + 1);
            let edited = set(&original, &path, &["text=Edit"]);
            let mut expected = value.split('\r').collect::<Vec<_>>();
            expected[i] = "Edit";
            let pkg = litchi_ppt::Package::from_bytes(&edited.to_bytes().unwrap()).unwrap();
            let presentation = pkg.presentation().unwrap();
            let slide = presentation.slide_at(0).unwrap().unwrap();
            assert_eq!(
                slide.shape_text_runs(id).unwrap().unwrap().text(),
                expected.join("\r")
            );
            same(&edited, &path, &["text=Edit"]);
        }
    }
}

#[test]
fn empty_first_paragraph_can_create_a_missing_textbox() {
    for name in [
        "poi/test-data/slideshow/42520.ppt",
        "libreoffice-core/sd/qa/unit/data/ppt/tdf143315-WordartWithoutBullet.ppt",
    ] {
        let shape = "/slide[1]/shape[1]";
        let first = format!("{shape}/paragraph[1]");
        let source = open(name);
        assert_eq!(text(&source, &first), "");
        let change = ["text=New Review"];
        let file = set(&source, &first, &change);
        assert_eq!(text(&file, shape), "New Review");
        assert_eq!(text(&file, &first), "New Review");
        assert_eq!(text(&file, &format!("{first}/run[1]")), "New Review");
        same(&file, &first, &change);
    }
}

#[test]
fn invalid_character_size_preserves_addresses_and_allows_drawing_edits() {
    let mut bytes = set(&open(SHAPES), RUN, &["size=33pt"]).to_bytes().unwrap();
    // Nine characters with only fontSize, then the implicit last mark.
    let run = [9, 0, 0, 0, 0, 0, 2, 0, 33, 0, 1, 0, 0, 0, 0, 0, 0, 0];
    let mut matches = bytes
        .windows(run.len())
        .enumerate()
        .filter(|(_, v)| *v == run);
    let (start, _) = matches.next().unwrap();
    assert!(matches.next().is_none());
    bytes[start + 8..start + 10].copy_from_slice(&i16::MAX.to_le_bytes());
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let para = format!("{RECT}/paragraph[1]");
    let listed = file
        .query("paragraph")
        .unwrap()
        .map(Result::unwrap)
        .find(|n| n.path().to_string() == para)
        .unwrap();
    assert_eq!(listed.view().text().unwrap().unwrap(), "Rectangle");
    assert_eq!(text(&file, &para), "Rectangle");
    assert!(
        file.query("run")
            .unwrap()
            .any(|item| item.is_err_and(|e| e.code() == Code::CorruptFile))
    );
    for path in [para.as_str(), RECT] {
        for edit in ["text=Changed", "bold=true", "align=left", "marginLeft=24pt"] {
            let err = file.set(path, wire_entries(&[edit][..])).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedCapability, "{edit}: {err}");
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
    for (change, key, expected) in [
        ("fill=#FF0000", "fill", "#FF0000"),
        ("line=#00FF00", "line", "#00FF00"),
        ("name=Foo", "name", "Foo"),
        ("rotation=10", "rotation", "10"),
        ("x=22pt", "x", "22pt"),
    ] {
        let changed = set(&file, RECT, &[change]);
        assert_eq!(text(&changed, &para), "Rectangle");
        let actual = props(&changed, RECT);
        assert_eq!(actual[key], expected, "{change}");
        assert!(!actual.contains_key("size"));
        same(&changed, RECT, &[change]);
        assert_eq!(
            changed
                .set(para.as_str(), wire_entries(&["text=Changed"][..]))
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability
        );
    }
    let mixed = file
        .set(RECT, wire_entries(&["fill=#FF0000", "text=Changed"][..]))
        .unwrap_err();
    assert_eq!(mixed.code(), Code::UnsupportedCapability);
    let err = file
        .edit(|edit| {
            edit.set("/slide[1]/shape[2]", wire_entries(&["text=Earlier"][..]))?;
            edit.set(RECT, wire_entries(&["text=Later"][..]))
        })
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert_eq!(err.item(), Some(1));
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn disjoint_paragraph_changes_keep_the_middle_paragraph_style() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::query::Query;
    for (seed, value) in [
        ("ABC\rKeep\rD\rEF", "QR"),
        ("AB\rKeep\rC\rDEF", "Different"),
        ("\rKeep\r\rLast\r", "K"),
        ("小📊\rKeep\r📊\r項", "🔺"),
        ("Long\rKeep\rShort\rLast", ""),
    ] {
        let source = set(&open(SHAPES), RECT, &[&format!("text={seed}")]);
        let middle = format!("{RECT}/paragraph[2]");
        let run = format!("{middle}/run[1]");
        let source = set(&source, &middle, &["align=right", "bold=true", "size=33pt"]);
        let before = source.to_bytes().unwrap();
        let query = Query::parse("paragraph[text!=Keep]")
            .unwrap()
            .with_scope(Scope::Path(Box::new(Path::parse(RECT).unwrap())));
        let assignment = format!("text={value}");
        let changed = source
            .set(query.clone(), wire_entries(&[assignment.as_str()][..]))
            .unwrap();
        assert_eq!(source.to_bytes().unwrap(), before);
        let bytes = changed.to_bytes().unwrap();
        let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(text(&reopened, &middle), "Keep");
        assert_eq!(text(&reopened, &run), "Keep");
        assert_eq!(props(&reopened, &run), props(&source, &run));
        assert_eq!(props(&reopened, &middle), props(&source, &middle));
        for (index, old) in seed.split('\r').enumerate() {
            let path = format!("{RECT}/paragraph[{}]", index + 1);
            assert_eq!(
                text(&reopened, &path),
                if old == "Keep" { old } else { value }
            );
        }
        assert_eq!(
            reopened
                .set(query, wire_entries(&[assignment.as_str()][..]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn keyword_lists_and_joined_text_pay_the_same_staging_charge() {
    use litchi_ops::{EditOptions, Key, PropValue, transaction::SemanticLimits};
    let f = open(SHAPES);
    let before = f.to_bytes().unwrap();
    let words = vec!["A".repeat(4096), "B".repeat(4096)];
    let joined = words.join(", ");
    let cost = joined.len() + 1;
    for path in ["/metadata", "/"] {
        for list in [true, false] {
            let apply = |file: &File, limit| {
                let limits = SemanticLimits::builder()
                    .max_staged_bytes(limit)
                    .unwrap()
                    .build()
                    .unwrap();
                let value = if list {
                    PropValue::from(words.clone())
                } else {
                    PropValue::from(joined.as_str())
                };
                file.edit_with_options(EditOptions::new().semantic_limits(limits), |ed| {
                    ed.set(
                        path,
                        litchi_ops::props! {Key::wire("keywords")=>value,Key::wire("author")=>"X"},
                    )
                })
                .map(|t| t.into_file())
            };
            for limit in [1, cost - 1] {
                assert_eq!(apply(&f, limit).unwrap_err().code(), Code::LimitExceeded);
                assert_eq!(f.to_bytes().unwrap(), before);
            }
            let g = apply(&f, cost).unwrap();
            let bytes = g.to_bytes().unwrap();
            let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
            assert_eq!(reopened.metadata().unwrap().unwrap().keywords, words);
            assert_eq!(apply(&reopened, cost).unwrap().to_bytes().unwrap(), bytes);
            assert_eq!(
                apply(&reopened, cost - 1).unwrap_err().code(),
                Code::LimitExceeded
            );
        }
    }
}

#[test]
fn paragraph_queries_share_the_shape_text_and_decoded_runs() {
    let source = set(&open(SHAPES), RECT, &["text=\rOne\rTwo\rThree"]);
    let package = litchi_ppt::Package::from_bytes(&source.to_bytes().unwrap()).unwrap();
    let presentation = package.presentation().unwrap();
    let shape = source.get(RECT).unwrap();
    let id = shape.as_ppt().unwrap().shape().unwrap().id();
    let first = presentation.shared_shape_text_runs(0, id).unwrap().unwrap();
    for _ in 0..3 {
        let mut texts = Vec::new();
        for node in source.query("paragraph").unwrap() {
            let node = node.unwrap();
            if node.path().to_string().starts_with(RECT) {
                let native = node.as_ppt().unwrap().shape().unwrap();
                let addressed = native.paragraph_text().unwrap();
                assert_eq!(addressed, first.text());
                let view = node.view();
                let value = view.text().unwrap().unwrap();
                assert!(matches!(value, std::borrow::Cow::Borrowed(_)));
                texts.push(value.into_owned());
                assert!(std::sync::Arc::ptr_eq(
                    &first,
                    &presentation.shared_shape_text_runs(0, id).unwrap().unwrap()
                ));
            }
        }
        assert_eq!(texts, ["", "One", "Two", "Three"]);
    }
}

fn replace_paragraphs(file: &File, scope: &str, value: &str) -> litchi_ops::Result<Vec<u8>> {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::query::Query;
    let query = Query::parse("paragraph")
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse(scope).unwrap())));
    file.edit(|edit| {
        edit.set(
            query,
            litchi_ops::props! {litchi_ops::Key::wire("text")=>value},
        )
    })
    .and_then(|edit| edit.into_file().to_bytes())
}

#[test]
fn replace_blank_and_mixed_run_paragraphs_together() {
    use litchi_ppt::package::edit::{Position, Target};
    let mut builder = litchi_ppt::writer::Builder::new();
    let slide = builder.add_slide().unwrap();
    builder
        .add_textbox(slide, 10, 10, 500, 300, "AB📊CD\r\rEnd")
        .unwrap();
    let pkg = builder.build().unwrap();
    let mut edit = pkg.edit().unwrap();
    edit.set_run_format(
        Target::new(Position::new(0), Position::new(0)),
        2,
        2,
        &litchi_ppt::text_edit::RunFormat {
            bold: Some(true),
            ..Default::default()
        },
    )
    .unwrap();
    let original = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let source = litchi_ops::open_bytes(original).unwrap();
    let scope = "/slide[1]/shape[1]";
    assert_eq!(text(&source, &format!("{scope}/paragraph[1]/run[2]")), "📊");
    let tail = format!("{scope}/paragraph[3]");
    let source = set(&source, &tail, &["size=30pt", "align=right"]);
    let original = source.to_bytes().unwrap();
    for value in ["X", "書📊"] {
        let bytes = replace_paragraphs(&source, scope, value).unwrap();
        assert_paragraph_publication(&source, scope, 3, value, &bytes);
        let changed = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(text(&changed, scope), [value; 3].join("\r"));
        for i in 1..=3 {
            let run = format!("{scope}/paragraph[{i}]/run[1]");
            assert_eq!(text(&changed, &run), value);
            assert_ne!(
                props(&changed, &run).get("bold").map(String::as_str),
                Some("true")
            );
        }
        assert_eq!(props(&changed, &tail)["align"], "right");
        assert_eq!(props(&changed, &format!("{tail}/run[1]"))["size"], "30pt");
        assert_eq!(replace_paragraphs(&changed, scope, value).unwrap(), bytes);
        assert_eq!(source.to_bytes().unwrap(), original);
    }
}

#[test]
#[ignore = "requires the sorted GovDocs1 PPT sample in LITCHI_PPT_CORPUS"]
fn govdocs_multi_paragraph_selections() {
    use std::path::PathBuf;
    let folder = PathBuf::from(std::env::var_os("LITCHI_PPT_CORPUS").unwrap());
    let mut paths: Vec<_> = std::fs::read_dir(&folder)
        .unwrap()
        .map(|entry| entry.unwrap().path())
        .filter(|p| p.extension().is_some_and(|e| e == "ppt"))
        .collect();
    paths.sort();
    let mixed = litchi_ops::open_bytes(std::fs::read(folder.join("000167.ppt")).unwrap()).unwrap();
    let shape = "/slide[4]/shape[3]";
    let batch = replace_paragraphs(&mixed, shape, "X").unwrap();
    assert_paragraph_publication(&mixed, shape, 3, "X", &batch);
    let (mut applied, mut grouped) = (0, 0);
    for path in &paths[100..160] {
        let bytes = std::fs::read(path).unwrap();
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let mut shapes = Vec::<(String, usize)>::new();
        for node in file.query("paragraph").unwrap() {
            let path = node.unwrap().path().to_string();
            let (shape, _) = path.rsplit_once("/paragraph[").unwrap();
            match shapes.last_mut() {
                Some((previous, count)) if previous == shape => *count += 1,
                _ => shapes.push((shape.to_owned(), 1)),
            }
        }
        for (shape, count) in shapes.into_iter().filter(|(_, n)| *n >= 2).take(5) {
            let result = replace_paragraphs(&file, &shape, "X");
            assert!(file.to_bytes().unwrap() == bytes);
            if shape.contains("/group[") {
                let error = result.unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedCapability);
                assert!(error.to_string().contains("ungroup"));
                grouped += 1;
                continue;
            }
            let output = result.unwrap_or_else(|e| panic!("{path:?} {shape} {e}"));
            assert_paragraph_publication(&file, &shape, count, "X", &output);
            let reopened = litchi_ops::open_bytes(output.clone()).unwrap();
            for i in 1..=count {
                assert_eq!(
                    text(&reopened, &format!("{shape}/paragraph[{i}]")),
                    "X",
                    "{path:?} {shape}"
                );
            }
            assert!(replace_paragraphs(&reopened, &shape, "X").unwrap() == output);
            applied += 1;
        }
    }
    assert_eq!((applied, grouped), (275, 14));
}

#[test]
fn a_thousand_selected_paragraphs_stage_only_the_final_text() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::{EditOptions, query::Query, transaction::SemanticLimits};

    let paragraph = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwx";
    let seed = [paragraph; 1_000].join("\r");
    let file = set(&open(SHAPES), RECT, &[&format!("text={seed}")]);
    let source = file.to_bytes().unwrap();
    let bytes = replace_paragraphs(&file, RECT, "X").unwrap();
    let edited = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert_eq!(text(&edited, RECT), ["X"; 1_000].join("\r"));
    assert_eq!(replace_paragraphs(&edited, RECT, "X").unwrap(), bytes);
    assert!(bytes.len() < source.len() * 2);

    // The final text and selection fit in a fraction of the original body.
    let query = Query::parse("paragraph")
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse(RECT).unwrap())));
    let apply = |budget| {
        let limits = SemanticLimits::builder()
            .max_staged_bytes(budget)
            .unwrap()
            .build()
            .unwrap();
        file.edit_with_options(EditOptions::new().semantic_limits(limits), |edit| {
            edit.set(query.clone(), wire_entries(&["text=X"][..]))
        })
        .and_then(|commit| commit.into_file().to_bytes())
    };
    assert_eq!(apply(1_999).unwrap_err().code(), Code::LimitExceeded);
    assert_eq!(apply(32 * 1024).unwrap(), bytes);
    assert_eq!(file.to_bytes().unwrap(), source);
}

// Compare the live bytes of a single publication with the reference sequence
// of independent paragraph writes. Offsets and superseded revisions differ.
fn assert_paragraph_publication(file: &File, shape: &str, count: usize, value: &str, batch: &[u8]) {
    use litchi_ppt::{CurrentUser, PersistPtrHolder, Record, RecordType, SourceLimits};

    let sequential = file
        .edit(|edit| {
            for i in (1..=count).rev() {
                let path = format!("{shape}/paragraph[{i}]");
                edit.set(
                    path.as_str(),
                    litchi_ops::props! {litchi_ops::Key::wire("text")=>value},
                )?;
            }
            Ok(())
        })
        .unwrap()
        .into_file()
        .to_bytes()
        .unwrap();

    let streams = |bytes: &[u8]| {
        let mut ole = litchi_cfb::OleFile::open(
            std::io::Cursor::new(bytes),
            litchi_cfb::OleFileLimits::default(),
        )
        .unwrap();
        ole.list_streams()
            .into_iter()
            .map(|path| {
                let names = path.iter().map(String::as_str).collect::<Vec<_>>();
                let data = ole.open_stream(&names).unwrap();
                (path, data)
            })
            .collect::<BTreeMap<_, _>>()
    };
    let limits = SourceLimits::default();
    let user = vec!["Current User".to_string()];
    let document = vec!["PowerPoint Document".to_string()];
    let source = streams(&file.to_bytes().unwrap());
    let modern = ["PP97_DUALSTORAGE".to_string(), "Current User".to_string()];
    let previous = CurrentUser::parse(
        source.get(modern.as_slice()).unwrap_or(&source[&user]),
        &limits,
    )
    .unwrap()
    .current_edit_offset();
    let live = |bytes: &[u8], single: bool| {
        let mut parts = streams(bytes);
        let data = parts.remove(&document).unwrap();
        let current = parts.get_mut(&user).unwrap();
        let offset = CurrentUser::parse(current, &limits)
            .unwrap()
            .current_edit_offset();
        current[16..20].fill(0);
        let (edit, _) = Record::parse(&data, offset as usize, &limits).unwrap();
        assert_eq!(edit.record_type, RecordType::UserEditAtom);
        if single {
            assert_eq!(
                u32::from_le_bytes(edit.data[8..12].try_into().unwrap()),
                previous
            );
        }
        let at = u32::from_le_bytes(edit.data[12..16].try_into().unwrap());
        let (directory, _) = Record::parse(&data, at as usize, &limits).unwrap();
        let holder = PersistPtrHolder::parse(&directory).unwrap();
        let mut records = BTreeMap::new();
        for (&id, &offset) in holder.slide_locations() {
            let start = offset as usize;
            let (_, size) = Record::parse(&data, start, &limits).unwrap();
            records.insert(id, data[start..start + size].to_vec());
        }
        assert!(!records.is_empty());
        (records, parts)
    };
    assert!(live(batch, true) == live(&sequential, false), "{shape}");
}

#[test]
fn textbox_insets_and_resize_share_the_existing_drawing() {
    use litchi_ppt::odraw::prop::Id;
    let path = "/slide[1]/textbox[3]";
    let f = open(SHAPES);
    let change = [
        "autoFit=resize",
        "padding.left=2pt",
        "padding.right=4pt",
        "padding.top=3pt",
        "padding.bottom=5pt",
        "wrap=false",
        "valign=bottom",
    ];
    let edited = set(&f, path, &change);
    let read = props(&edited, RECT);
    assert_eq!(read["autoFit"], "shape");
    assert_eq!(read["padding.top"], "3pt");
    assert_eq!(read["padding.bottom"], "5pt");
    assert!(!read.contains_key("margin"));
    assert_eq!(shape_field(&edited, 2, Id::TextLeft), 25_400);
    assert_eq!(shape_field(&edited, 2, Id::TextRight), 50_800);
    let bits = shape_field(&edited, 2, Id::from(0xbf));
    assert_eq!(bits & 0x20002, 0x20002);
    same(&edited, RECT, &change);
    let off = set(&edited, RECT, &["autoFit=none"]);
    assert_eq!(shape_field(&off, 2, Id::from(0xbf)), bits & !2);
    assert_eq!(props(&off, RECT)["autoFit"], "none");
    assert!(
        f.set(RECT, wire_entries(&["margin=1pt", "padding.left=2pt"][..]))
            .is_err()
    );
    assert!(f.set(RECT, wire_entries(&["autoFit=shrink"][..])).is_err());
}

#[test]
fn offset_shadows_use_short_decimals_that_preserve_the_native_values() {
    for (fixture, shapes) in [("ole/ppt/text-margins.ppt", 1..=4), (SHAPES, 2..=5)] {
        let source = open(fixture);
        for shape in shapes {
            let path = format!("/slide[1]/shape[{shape}]");
            for value in [
                "FF0000-0-45-6-60",
                "336699-0-30-5-40",
                "123456-0-120-3-70",
                "AABBCC-0-225-4.25-99.5",
                "007788-0-315.5-3.125-12.75",
            ] {
                let input = format!("shadow={value}");
                let edited = set(&source, &path, &[&input]);
                assert_eq!(
                    props(&edited, &path)["shadow"],
                    format!("#{value}"),
                    "{fixture} {path}"
                );
                same(&edited, &path, &[&input]);
            }
        }
    }
}

#[test]
fn absent_shadow_and_autofit_flags_stay_absent_when_disabled() {
    use litchi_ppt::odraw::prop::Id;
    let source = open(SHAPES);
    for key in ["autoFit", "shadow"] {
        assert!(!props(&source, RECT).contains_key(key));
        same(&source, RECT, &[&format!("{key}=none")]);
    }
    let enabled = set(&source, RECT, &["shadow=true"]);
    for id in [Id::ShadowOffsetX, Id::ShadowOffsetY] {
        assert_eq!(shape_field(&enabled, 2, id), 25_400);
    }
    same(&enabled, RECT, &["shadow=true"]);
}

#[test]
fn shadow_alpha_and_scheme_colors_keep_their_native_encodings() {
    use litchi_ppt::odraw::prop::Id;
    let source = open(SHAPES);
    for color in ["#11223380", "11223380"] {
        let input = format!("shadow={color}");
        let edited = set(&source, RECT, &[&input]);
        assert_eq!(shape_field(&edited, 2, Id::ShadowColor), 0x332211);
        assert_eq!(shape_field(&edited, 2, Id::ShadowOpacity), 32_897);
        assert_eq!(props(&edited, RECT)["shadow"], "#112233-0-45-2.8284-50.197");
        same(&edited, RECT, &[&input]);
    }
    let edited = set(&source, RECT, &["shadow=11223380-0-45-6-60"]);
    assert_eq!(props(&edited, RECT)["shadow"], "#112233-0-45-6-60");
    let scheme = set(&edited, RECT, &["shadow=accent1"]);
    assert_eq!(shape_field(&scheme, 2, Id::ShadowColor), 0x0800_0004);
    assert_eq!(props(&scheme, RECT)["shadow"], "#BBE0E3-0-45-6-60");
    same(&scheme, RECT, &["shadow=accent1"]);
    for input in ["shadow=accent1+shade50", "shadow=windowText"] {
        assert_eq!(
            source
                .set(RECT, wire_entries(&[input][..]))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[cfg(feature = "conversion")]
#[test]
fn shadow_scheme_names_match_the_converted_pptx_theme() {
    use litchi_ppt::odraw::prop::Id;
    let source = open(SHAPES);
    let converted = source.convert_to(FileFormat::Pptx).unwrap();
    let theme = props(&litchi_ops::open_bytes(converted.output).unwrap(), "/theme");
    assert_eq!(theme["accent1"], "#BBE0E3");
    let path = "/slide[1]/shape[2]";
    for (name, key, slot) in [
        ("bg1", "lt1", 0),
        ("tx1", "dk1", 1),
        ("bg2", "lt2", 2),
        ("tx2", "dk2", 3),
        ("accent1", "accent1", 4),
        ("accent2", "accent2", 5),
        ("accent3", "accent3", 6),
        ("accent4", "accent4", 7),
        ("accent5", "accent5", 4),
        ("accent6", "accent6", 5),
        ("hlink", "hyperlink", 6),
        ("folHlink", "followedhyperlink", 7),
    ] {
        let input = format!("shadow={name}");
        let edited = set(&source, path, &[&input]);
        assert_eq!(
            shape_field(&edited, 1, Id::ShadowColor),
            0x0800_0000 | slot,
            "{name}"
        );
        let read = props(&edited, path);
        assert_eq!(
            read["shadow"].split_once('-').unwrap().0,
            theme[key],
            "{name}"
        );
        same(&edited, path, &[&input]);
    }
}

#[test]
fn shadow_roundtrips_in_shape_and_picture_tables() {
    use litchi_ppt::odraw::prop::Id;
    for (name, path, index) in [
        (SHAPES, RECT, 2),
        (PNG, "/slide[1]/picture[1]", 0),
        (CONNECTORS, "/slide[1]/shape[1]", 2),
    ] {
        let source = open(name);
        let fields = ["shadow=#123456-0-90-4-50", "flipH=true"];
        let edited = set(&source, path, &fields);
        assert_eq!(props(&edited, path)["shadow"], "#123456-0-90-4-50");
        assert_eq!(shape_field(&edited, index, Id::ShadowColor), 0x563412);
        assert_eq!(shape_field(&edited, index, Id::ShadowOffsetY), 50800);
        assert_eq!(shape_field(&edited, index, Id::ShadowOpacity), 32768);
        same(&edited, path, &fields);
        let plain = set(&edited, path, &["shadow=none"]);
        assert_eq!(props(&plain, path)["shadow"], "none");
        let black = set(&plain, path, &["shadow=true"]);
        assert_eq!(props(&black, path)["shadow"], "#000000-0-90-4-50");
        assert!(
            edited
                .set(path, wire_entries(&["shadow=112233-3-0-4-50"][..]))
                .is_err()
        );
    }
}

#[test]
fn screen_sizes_follow_the_aspect_ratio_and_invalid_notes_name_the_page() {
    use litchi_ppt::{DocumentDimensions, SlideSizeType};
    let source = open(SHAPES);
    let package = litchi_ppt::Package::from_bytes(&source.to_bytes().unwrap()).unwrap();
    for (width, preset) in [
        (4800, "standard"),
        (5760, "16:10"),
        (6400, "widescreen"),
        (3600, "custom"),
    ] {
        let mut edit = package.edit().unwrap();
        edit.set_page_dimensions(
            DocumentDimensions::new(width, 3600).unwrap(),
            Some(SlideSizeType::Screen),
            None,
        )
        .unwrap();
        let edited =
            litchi_ops::open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
        assert_eq!(props(&edited, "/")["slideSize"], preset);
    }
    let mut edit = package.edit().unwrap();
    let valid = DocumentDimensions::new(5760, 4320).unwrap();
    let err = edit
        .set_page_dimensions(valid, None, Some(DocumentDimensions::default()))
        .unwrap_err();
    assert!(matches!(
        err,
        litchi_ppt::package::edit::Error::Native(litchi_ppt::slide_order::Error::Refused(
            litchi_ppt::slide_order::Refusal::InvalidElementValue {
                element: "notes dimensions",
                ..
            }
        ))
    ));
    let err = source
        .set("/", wire_entries(&["notesWidth=100in"][..]))
        .unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    assert!(err.message().contains("notes dimensions"));
    assert_eq!(err.property_wire(), Some("notesWidth"));
}

#[test]
fn page_presets_and_notes_keep_other_document_settings() {
    use litchi_ppt::{DocumentDimensions, SlideSizeType};
    let atom = |f: &File| {
        litchi_ppt::Package::from_bytes(&f.to_bytes().unwrap())
            .unwrap()
            .presentation()
            .unwrap()
            .document_atom()
            .unwrap()
            .unwrap()
    };
    let source = open(SHAPES);
    let change = ["slideSize=16:9", "notesHeight=11in", "firstSlideNum=12"];
    let edited = set(&source, "/", &change);
    let mut expected = atom(&source);
    expected.slide_size_type = SlideSizeType::Screen;
    expected.slide_size = DocumentDimensions::new(7680, 4320).unwrap();
    expected.notes_size.height = 6336;
    expected.first_slide_number = 12;
    assert_eq!(atom(&edited), expected);
    assert_eq!(props(&edited, "/")["slideSize"], "widescreen");
    same(&edited, "/", &change);
    let paper = set(&edited, "/", &["slideSize=a4", "notesWidth=8in"]);
    assert_eq!(atom(&paper).slide_size_type, SlideSizeType::A4Paper);
    assert_eq!(
        atom(&paper).notes_size,
        DocumentDimensions::new(4608, 6336).unwrap()
    );
    let notes = set(&paper, "/", &["notesHeight=10in"]);
    assert_eq!(atom(&notes).slide_size_type, SlideSizeType::A4Paper);
    assert_eq!(atom(&notes).slide_size, atom(&paper).slide_size);
    let custom = set(&paper, "/", &["slideSize=custom"]);
    assert_eq!(atom(&custom).slide_size, atom(&paper).slide_size);
    assert_eq!(props(&custom, "/")["slideSize"], "custom");
    for bad in [
        &["slideWidth=10in", "slideSize=standard"][..],
        &["notesWidth=57in"],
        &["slideSize=unknown"],
    ] {
        assert!(source.set("/", wire_entries(bad)).is_err());
    }
}

#[test]
fn inherited_text_values_disappear_on_direct_formatting() {
    let base = open(SHAPES);
    let inherited = props(&base, RECT);
    assert_eq!(inherited["effective.italic"], "false");
    let edited = set(&base, RECT, &["italic=true", "size=37pt", "color=#123456"]);
    let read = props(&edited, RECT);
    assert_eq!(read["italic"], "true");
    assert_eq!(read["size"], "37pt");
    for key in ["effective.italic", "effective.size", "effective.color"] {
        assert!(!read.contains_key(key));
    }
}

fn drawing(kind: &'static str) -> litchi_ops::NewNode<'static> {
    use litchi_ops::{Key, NewNode};
    NewNode::wire(kind)
        .prop(Key::wire("width"), "2in")
        .prop(Key::wire("height"), "1in")
}

#[test]
fn new_drawings_have_independent_text_and_reversible_positions() {
    use litchi_ops::{Key, NewNode};
    let before = litchi_ops::create(FileFormat::Ppt).unwrap();
    let bytes = before.to_bytes().unwrap();
    let commit = before
        .edit(|edit| {
            let slide = edit.add("/", NewNode::wire("slide"))?;
            let shape = edit.add(
                &slide,
                drawing("shape")
                    .prop(Key::wire("geometry"), "ellipse")
                    .prop(Key::wire("name"), "Oval")
                    .prop(Key::wire("x"), "-12pt")
                    .prop(Key::wire("flipH"), true)
                    .prop(Key::wire("fill"), "#112233")
                    .prop(Key::wire("text"), "One"),
            )?;
            assert_eq!(shape.to_string(), "/slide[1]/shape[1]");
            edit.set(&shape, wire_entries(&["text=Edited"]))?;
            let first = edit.add(
                &slide,
                drawing("textbox")
                    .prop(Key::wire("zorder"), 1)
                    .prop(Key::wire("text"), "Hello 🌐\nSecond")
                    .prop(Key::wire("size"), "16pt")
                    .prop(Key::wire("bold"), true)
                    .prop(Key::wire("align"), "center"),
            )?;
            assert_eq!(first, shape);
            Ok(())
        })
        .unwrap();
    let output = commit.file().to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(output.clone()).unwrap();
    let path = "/slide[1]/shape[1]";
    assert_eq!(text(&reopened, "/slide[1]/shape[1]/paragraph[2]"), "Second");
    same(&reopened, path, &["bold=true", "size=16pt", "align=center"]);
    assert_eq!(text(&reopened, "/slide[1]/shape[2]"), "Edited");
    same(
        &reopened,
        "/slide[1]/shape[2]",
        &[
            "x=-12pt",
            "name=Oval",
            "fill=#112233",
            "geometry=ellipse",
            "flipH=true",
        ],
    );
    assert!(commit.patch().apply(&before).unwrap().to_bytes().unwrap() == output);
    assert!(
        commit
            .patch()
            .inverse()
            .apply(&reopened)
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
}

#[test]
fn drawing_paths_skip_pictures_and_rejections_leave_the_source_intact() {
    use litchi_ops::Key;
    let file = open(PNG);
    let bytes = file.to_bytes().unwrap();
    for node in [
        drawing("textbox").prop(Key::wire("x"), "90in"),
        drawing("shape").prop(Key::wire("id"), 1),
        drawing("shape").prop(Key::wire("text"), "bad\0text"),
        drawing("shape").prop(Key::wire("zorder"), 2000),
    ] {
        assert!(file.add("/slide[1]", node).is_err());
    }
    assert!(file.to_bytes().unwrap() == bytes);
    let added = file
        .add(
            "/slide[1]",
            drawing("textbox").prop(Key::wire("text"), "Caption"),
        )
        .unwrap();
    let reopened = litchi_ops::open_bytes(added.file.to_bytes().unwrap()).unwrap();
    assert_eq!(text(&reopened, &added.path.to_string()), "Caption");
    assert_eq!(
        props(&file, "/slide[1]/picture[1]"),
        props(&reopened, "/slide[1]/picture[1]")
    );
}

#[test]
fn adds_unattached_connectors_with_strokes_and_generated_ids() {
    use litchi_ops::{Key, NewNode};
    let file = open(SHAPES);
    let authored = |preset, height| {
        NewNode::wire("connector")
            .prop(Key::wire("shape"), preset)
            .prop(Key::wire("x"), "24pt")
            .prop(Key::wire("y"), "36pt")
            .prop(Key::wire("width"), "144pt")
            .prop(Key::wire("height"), height)
            .prop(Key::wire("name"), "Link")
            .prop(Key::wire("lineWidth"), "2pt")
            .prop(Key::wire("lineDash"), "lgDash")
            .prop(Key::wire("tailEnd"), "triangle")
            .prop(Key::wire("color"), "889900")
    };
    let first = file.add("/slide[1]", authored("straight", "0pt")).unwrap();
    let next = first
        .file
        .add("/slide[1]", authored("elbow", "72pt"))
        .unwrap();
    let reopened = litchi_ops::open_bytes(next.file.to_bytes().unwrap()).unwrap();
    assert_eq!(next.path.to_string(), "/slide[1]/connector[2]");
    let first = props(&reopened, "/slide[1]/connector[1]");
    let second = props(&reopened, "/slide[1]/connector[2]");
    assert_ne!(first["id"], second["id"]);
    assert_eq!(first["shape"], "straightConnector1");
    assert_eq!(second["shape"], "bentConnector3");
    for got in [first, second] {
        assert_eq!(got["name"], "Link");
        assert_eq!(got["color"], "#889900");
        assert_eq!(got["lineDash"], "lgDash");
        assert_eq!(got["tailEnd"], "triangle");
        assert!(!got.contains_key("startShape"));
    }
    assert!(
        file.add(
            "/slide[1]",
            authored("straight", "1pt").prop(Key::wire("from"), "123")
        )
        .is_err()
    );
}

#[test]
fn solid_background_changes_only_the_selected_main_or_title_master() {
    let mut deck = open("poi/test-data/slideshow/slide_master.ppt");
    for (path, color) in [
        ("/slideMaster[1]", "#334455"),
        ("/slideMaster[3]", "#558899"),
    ] {
        let other = props(&deck, "/slideMaster[2]");
        let edit = [format!("background={color}")];
        deck = set(&deck, path, &[&edit[0]]);
        assert_eq!(props(&deck, path)["background"], color);
        assert_eq!(props(&deck, "/slideMaster[2]"), other);
        same(&deck, path, &[&edit[0]]);
    }
}
