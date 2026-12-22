//! XLSB worksheet features through the unified API: notes,
//! hyperlinks, pictures, shapes, conditional formats, data validations, the
//! auto-filter and page breaks, each added, read back on both owners, set,
//! queried and removed, with the XLSX vocabulary.
#![cfg(feature = "xlsb")]

use litchi_core::FileFormat;
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{Code, EditOptions, File, NewNode, OpenOptions, SourceMode, props};

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.value().to_string())
}

fn reopen(file: &File, eager: bool) -> File {
    litchi_ops::open_bytes_with(
        file.to_bytes().unwrap(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}

fn workbook() -> File {
    litchi_ops::create(FileFormat::Xlsb).unwrap()
}

#[test]
fn unsigned_feature_snapshot_charge_is_enforced() {
    let probe = workbook()
        .edit(|edit| {
            edit.add(
                "/Sheet1",
                NewNode::wire("comment")
                    .prop(litchi_ops::Key::wire("ref"), "A1")
                    .prop(litchi_ops::Key::wire("text"), "measured"),
            )
        })
        .expect("feature probe");
    assert!(
        probe.diagnostics().snapshot_bytes() > 0,
        "feature commits must report their retained native patch"
    );
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(1)
        .expect("snapshot limit")
        .build()
        .expect("semantic limits");
    let error = workbook()
        .edit_with_options(EditOptions::new().semantic_limits(limits), |edit| {
            edit.add(
                "/Sheet1",
                NewNode::wire("comment")
                    .prop(litchi_ops::Key::wire("ref"), "A1")
                    .prop(litchi_ops::Key::wire("text"), "bounded"),
            )
        })
        .expect_err("feature publication must charge its retained patch");
    assert_eq!(error.code(), Code::LimitExceeded, "{error:?}");

    let exact = SemanticLimits::builder()
        .max_snapshot_bytes(probe.diagnostics().snapshot_bytes())
        .expect("exact snapshot limit")
        .build()
        .expect("exact semantic limits");
    workbook()
        .edit_with_options(EditOptions::new().semantic_limits(exact), |edit| {
            edit.add(
                "/Sheet1",
                NewNode::wire("comment")
                    .prop(litchi_ops::Key::wire("ref"), "A1")
                    .prop(litchi_ops::Key::wire("text"), "measured"),
            )
        })
        .expect("an exact native retained-byte budget must remain valid");
}

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==";

#[test]
fn notes_add_get_set_remove() {
    let file = workbook();
    let before = file.to_bytes().unwrap();
    let added = file
        .add(
            "/Sheet1",
            NewNode::wire("comment")
                .prop(litchi_ops::Key::wire("ref"), "B2")
                .prop(litchi_ops::Key::wire("text"), "Check")
                .prop(litchi_ops::Key::wire("author"), "Ann"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/sheet[1]/comment[1]");
    assert_eq!(file.to_bytes().unwrap(), before);
    let added = added
        .file
        .add(
            "/Sheet1/A1",
            NewNode::wire("note").prop(litchi_ops::Key::wire("text"), "First"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/sheet[1]/comment[1]");
    for eager in [false, true] {
        let file = reopen(&added.file, eager);
        assert_eq!(
            prop(&file, "/Sheet1/comment[1]", "ref").as_deref(),
            Some("A1")
        );
        assert_eq!(
            prop(&file, "/Sheet1/comment[1]", "author").as_deref(),
            Some("Author")
        );
        assert_eq!(
            prop(&file, "/Sheet1/comment[2]", "text").as_deref(),
            Some("Check")
        );
        assert_eq!(
            prop(&file, "/Sheet1/comment[2]", "anchoredTo").as_deref(),
            Some("/Sheet1/B2")
        );
        assert_eq!(file.query("comment").unwrap().count(), 2);
        let edited = file
            .set(
                "/Sheet1/comment[2]",
                props! { litchi_ops::Key::wire("text") => "Done", litchi_ops::Key::wire("ref") => "C3" },
            )
            .unwrap();
        assert_eq!(
            prop(&edited, "/Sheet1/comment[2]", "ref").as_deref(),
            Some("C3")
        );
        assert_eq!(
            prop(&edited, "/Sheet1/comment[2]", "text").as_deref(),
            Some("Done")
        );
        let removed = edited
            .remove("/Sheet1/comment[1]")
            .unwrap()
            .remove("/Sheet1/comment[1]")
            .unwrap();
        assert_eq!(removed.query("comment").unwrap().count(), 0);
    }
    let error = added
        .file
        .add(
            "/Sheet1",
            NewNode::wire("comment").prop(litchi_ops::Key::wire("ref"), "B2"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
}

#[test]
fn cell_display_changes_only_the_link_label() {
    use litchi_ops::Key;
    let file = workbook();
    let path = "/Sheet1/B8";
    let label = || props! { Key::wire("display") => "Visit" };
    assert!(file.set(path, label()).is_err());
    let file = file
        .set(
            path,
            props! {
                Key::wire("link") => "https://example.org/",
                Key::wire("display") => "Open",
                Key::wire("value") => "Stored",
            },
        )
        .unwrap();
    for eager in [false, true] {
        let edited = reopen(&file, eager).set(path, label()).unwrap();
        let saved = reopen(&edited, eager);
        assert_eq!(prop(&saved, path, "display").as_deref(), Some("Stored"));
        assert_eq!(
            prop(&saved, "/Sheet1/hyperlink[1]", "display").as_deref(),
            Some("Visit")
        );
        assert_eq!(
            saved.set(path, label()).unwrap().to_bytes().unwrap(),
            edited.to_bytes().unwrap()
        );
        assert!(
            saved
                .set(
                    path,
                    props! { Key::wire("link") => "none", Key::wire("display") => "Ignored" }
                )
                .is_err()
        );
    }
}

#[test]
fn hyperlinks_as_elements() {
    let file = workbook()
        .add(
            "/Sheet1/A9",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("url"), "https://example.com/")
                .prop(litchi_ops::Key::wire("tooltip"), "Open"),
        )
        .unwrap();
    assert_eq!(file.path.to_string(), "/sheet[1]/hyperlink[1]");
    let file = file.file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(
            prop(&file, "/Sheet1/hyperlink[1]", "ref").as_deref(),
            Some("A9")
        );
        assert_eq!(
            prop(&file, "/Sheet1/hyperlink[1]", "url").as_deref(),
            Some("https://example.com/")
        );
        assert_eq!(
            prop(&file, "/Sheet1/hyperlink[1]", "tooltip").as_deref(),
            Some("Open")
        );
    }
    let file = file
        .add(
            "/Sheet1",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("ref"), "B2")
                .prop(litchi_ops::Key::wire("location"), "Sheet1!A1")
                .prop(litchi_ops::Key::wire("display"), "Top"),
        )
        .unwrap()
        .file;
    assert_eq!(
        prop(&file, "/Sheet1/hyperlink[2]", "location").as_deref(),
        Some("Sheet1!A1")
    );
    let file = file
        .set(
            "/Sheet1/hyperlink[2]",
            props! { litchi_ops::Key::wire("display") => "Home" },
        )
        .unwrap();
    assert_eq!(
        prop(&file, "/Sheet1/hyperlink[2]", "display").as_deref(),
        Some("Home")
    );
    // A link on the same cells replaces the existing one.
    let file = file
        .add(
            "/Sheet1",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("ref"), "A9")
                .prop(litchi_ops::Key::wire("url"), "https://other.test/"),
        )
        .unwrap()
        .file;
    assert_eq!(file.query("hyperlink").unwrap().count(), 2);
    assert_eq!(
        prop(&file, "/Sheet1/hyperlink[1]", "url").as_deref(),
        Some("https://other.test/")
    );
    let file = file.remove("/Sheet1/hyperlink[1]").unwrap();
    assert_eq!(file.query("hyperlink").unwrap().count(), 1);
    let file = file.remove("/Sheet1/hyperlink[1]").unwrap();
    assert_eq!(file.query("hyperlink").unwrap().count(), 0);
    let error = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("ref"), "A1")
                .prop(litchi_ops::Key::wire("url"), "javascript:alert(1)"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn pictures_and_shapes() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(litchi_ops::Key::wire("src"), PNG)
                .prop(litchi_ops::Key::wire("x"), 1)
                .prop(litchi_ops::Key::wire("y"), 2)
                .prop(litchi_ops::Key::wire("width"), 3)
                .prop(litchi_ops::Key::wire("height"), 4)
                .prop(litchi_ops::Key::wire("alt"), "Logo"),
        )
        .unwrap();
    assert_eq!(file.path.to_string(), "/sheet[1]/picture[1]");
    let file = file
        .file
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(litchi_ops::Key::wire("geometry"), "roundRect")
                .prop(litchi_ops::Key::wire("x"), 0)
                .prop(litchi_ops::Key::wire("y"), 4)
                .prop(litchi_ops::Key::wire("width"), 2)
                .prop(litchi_ops::Key::wire("height"), 3)
                .prop(litchi_ops::Key::wire("fill"), "4472C4")
                .prop(litchi_ops::Key::wire("text"), "rect")
                .prop(litchi_ops::Key::wire("color"), "FFFFFF")
                .prop(litchi_ops::Key::wire("bold"), true)
                .prop(litchi_ops::Key::wire("rotation"), 30),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let picture = "/Sheet1/picture[1]";
        assert_eq!(prop(&file, picture, "alt").as_deref(), Some("Logo"));
        assert_eq!(prop(&file, picture, "x").as_deref(), Some("1"));
        assert_eq!(prop(&file, picture, "height").as_deref(), Some("4"));
        assert_eq!(
            prop(&file, picture, "contentType").as_deref(),
            Some("image/png")
        );
        let shape = "/Sheet1/shape[1]";
        assert_eq!(prop(&file, shape, "geometry").as_deref(), Some("roundRect"));
        assert_eq!(prop(&file, shape, "text").as_deref(), Some("rect"));
        assert_eq!(prop(&file, shape, "fill").as_deref(), Some("#4472C4"));
        assert_eq!(prop(&file, shape, "bold").as_deref(), Some("true"));
        assert_eq!(prop(&file, shape, "rotation").as_deref(), Some("30"));
        assert_eq!(file.query("shape").unwrap().count(), 1);
        assert_eq!(file.query("picture").unwrap().count(), 1);
    }
    let file = file
        .set(
            "/Sheet1/picture[1]",
            props! { litchi_ops::Key::wire("x") => 5, litchi_ops::Key::wire("alt") => "Mark" },
        )
        .unwrap();
    assert_eq!(prop(&file, "/Sheet1/picture[1]", "x").as_deref(), Some("5"));
    assert_eq!(
        prop(&file, "/Sheet1/picture[1]", "alt").as_deref(),
        Some("Mark")
    );
    let file = file
        .remove("/Sheet1/picture[1]")
        .unwrap()
        .remove("/Sheet1/shape[1]")
        .unwrap();
    assert_eq!(file.query("picture").unwrap().count(), 0);
    assert_eq!(file.query("shape").unwrap().count(), 0);
}

#[test]
fn conditional_formats_of_every_kind() {
    let rules: &[&[(&str, &str)]] = &[
        &[
            ("type", "cellIs"),
            ("operator", "between"),
            ("value", "50"),
            ("value2", "70"),
            ("fill", "FFEB9C"),
        ],
        &[
            ("type", "containsText"),
            ("text", "error"),
            ("fill", "FFC7CE"),
        ],
        &[("type", "notContains"), ("text", "error")],
        &[("type", "beginsWith"), ("text", "B")],
        &[("type", "endsWith"), ("text", "E")],
        &[("type", "top10"), ("rank", "3"), ("fill", "C6EFCE")],
        &[("type", "topPercent"), ("rank", "25"), ("percent", "true")],
        &[("type", "bottom"), ("rank", "3")],
        &[
            ("type", "aboveAverage"),
            ("aboveAverage", "true"),
            ("stdDev", "1"),
            ("equalAverage", "true"),
        ],
        &[("type", "belowAverage")],
        &[
            ("type", "dataBar"),
            ("color", "638EC6"),
            ("min", "auto"),
            ("max", "auto"),
            ("showValue", "true"),
        ],
        &[
            ("type", "colorScale"),
            ("minColor", "F8696B"),
            ("midColor", "FFEB84"),
            ("maxColor", "63BE7B"),
            ("midpoint", "50"),
        ],
        &[
            ("type", "iconSet"),
            ("iconset", "3Arrows"),
            ("reverse", "true"),
        ],
        &[
            ("type", "formula"),
            ("formula", "ISODD(A2)"),
            ("fill", "BDD7EE"),
        ],
        &[("type", "duplicateValues"), ("fill", "FFC7CE")],
        &[("type", "uniqueValues")],
        &[
            ("type", "dateOccurring"),
            ("period", "thisMonth"),
            ("font.bold", "true"),
        ],
        &[("type", "containsBlanks")],
    ];
    let mut file = workbook();
    for (index, rule) in rules.iter().enumerate() {
        let mut node =
            NewNode::wire("conditionalformatting").prop(litchi_ops::Key::wire("ref"), "A2:A11");
        for (key, value) in *rule {
            node = node.prop(litchi_ops::Key::wire(*key), *value);
        }
        let added = file
            .add("/Sheet1", node)
            .unwrap_or_else(|error| panic!("{rule:?}: {error}"));
        assert_eq!(
            added.path.to_string(),
            format!("/sheet[1]/cf[{}]", index + 1)
        );
        file = added.file;
    }
    let file = file
        .add(
            "/Sheet1",
            NewNode::wire("databar").prop(litchi_ops::Key::wire("ref"), "B2:B9"),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(file.query("cf").unwrap().count(), rules.len() + 1);
        assert_eq!(
            prop(&file, "/Sheet1/cf[1]", "type").as_deref(),
            Some("cellIs")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[1]", "value2").as_deref(),
            Some("70")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[1]", "fill").as_deref(),
            Some("#FFEB9C")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[2]", "text").as_deref(),
            Some("error")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[6]", "type").as_deref(),
            Some("topN")
        );
        assert_eq!(prop(&file, "/Sheet1/cf[6]", "rank").as_deref(), Some("3"));
        assert_eq!(
            prop(&file, "/Sheet1/cf[10]", "aboveAverage").as_deref(),
            Some("false")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[11]", "color").as_deref(),
            Some("#638EC6")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[12]", "midColor").as_deref(),
            Some("#FFEB84")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[13]", "iconset").as_deref(),
            Some("3Arrows")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[14]", "formula").as_deref(),
            Some("ISODD(A2)")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[17]", "period").as_deref(),
            Some("thisMonth")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[17]", "font.bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[19]", "type").as_deref(),
            Some("dataBar")
        );
    }
    let file = file
        .set(
            "/Sheet1/cf[1]",
            props! { litchi_ops::Key::wire("value") => "40", litchi_ops::Key::wire("fill") => "00FF00", litchi_ops::Key::wire("ref") => "C1:C5" },
        )
        .unwrap();
    assert_eq!(prop(&file, "/Sheet1/cf[1]", "value").as_deref(), Some("40"));
    assert_eq!(
        prop(&file, "/Sheet1/cf[1]", "fill").as_deref(),
        Some("#00FF00")
    );
    assert_eq!(
        prop(&file, "/Sheet1/cf[1]", "ref").as_deref(),
        Some("C1:C5")
    );
    let file = file.remove("/Sheet1/cf[1]").unwrap();
    assert_eq!(file.query("cf").unwrap().count(), rules.len());
    let error = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("cf")
                .prop(litchi_ops::Key::wire("type"), "dataBar")
                .prop(litchi_ops::Key::wire("negativeColor"), "FF0000"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn validations_autofilter_and_breaks() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("validation")
                .prop(litchi_ops::Key::wire("type"), "list")
                .prop(litchi_ops::Key::wire("ref"), "A2:A20")
                .prop(litchi_ops::Key::wire("formula1"), "Draft,Review"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("validation")
                .prop(litchi_ops::Key::wire("type"), "whole")
                .prop(litchi_ops::Key::wire("ref"), "B2:B50")
                .prop(litchi_ops::Key::wire("operator"), "between")
                .prop(litchi_ops::Key::wire("formula1"), "1")
                .prop(litchi_ops::Key::wire("formula2"), "100")
                .prop(litchi_ops::Key::wire("errorStyle"), "warn")
                .prop(litchi_ops::Key::wire("prompt"), "1-100"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("autofilter").prop(litchi_ops::Key::wire("range"), "A1:C10"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("rowbreak").prop(litchi_ops::Key::wire("row"), 20),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("pagebreak").prop(litchi_ops::Key::wire("col"), "C"),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(
            prop(&file, "/Sheet1/dataValidation[1]", "formula1").as_deref(),
            Some("\"Draft,Review\"")
        );
        assert_eq!(
            prop(&file, "/Sheet1/validation[2]", "errorStyle").as_deref(),
            Some("warning")
        );
        assert_eq!(
            prop(&file, "/Sheet1/dataValidation[2]", "prompt").as_deref(),
            Some("1-100")
        );
        assert_eq!(
            prop(&file, "/Sheet1/autofilter", "range").as_deref(),
            Some("A1:C10")
        );
        assert_eq!(
            prop(&file, "/Sheet1/rowbreak[1]", "row").as_deref(),
            Some("20")
        );
        assert_eq!(
            prop(&file, "/Sheet1/colbreak[1]", "col").as_deref(),
            Some("3")
        );
    }
    let overlap = file
        .add(
            "/Sheet1",
            NewNode::wire("validation")
                .prop(litchi_ops::Key::wire("type"), "custom")
                .prop(litchi_ops::Key::wire("ref"), "A5")
                .prop(litchi_ops::Key::wire("formula1"), "ISNUMBER(A5)"),
        )
        .unwrap_err();
    assert_eq!(overlap.code(), Code::InvalidArgument);
    let file = file
        .set(
            "/Sheet1/dataValidation[2]",
            props! { litchi_ops::Key::wire("formula2") => "50" },
        )
        .unwrap()
        .set(
            "/Sheet1/autofilter",
            props! { litchi_ops::Key::wire("range") => "A1:D20" },
        )
        .unwrap()
        .set(
            "/Sheet1/rowbreak[1]",
            props! { litchi_ops::Key::wire("row") => 30 },
        )
        .unwrap();
    assert_eq!(
        prop(&file, "/Sheet1/dataValidation[2]", "formula2").as_deref(),
        Some("50")
    );
    assert_eq!(
        prop(&file, "/Sheet1/autofilter", "range").as_deref(),
        Some("A1:D20")
    );
    assert_eq!(
        prop(&file, "/Sheet1/rowbreak[1]", "row").as_deref(),
        Some("30")
    );
    let file = file
        .remove("/Sheet1/dataValidation[1]")
        .unwrap()
        .remove("/Sheet1/autofilter")
        .unwrap()
        .remove("/Sheet1/rowbreak[1]")
        .unwrap()
        .remove("/Sheet1/colbreak[1]")
        .unwrap();
    assert_eq!(file.query("dataValidation").unwrap().count(), 1);
    assert_eq!(file.query("autofilter").unwrap().count(), 0);
    assert_eq!(file.query("rowbreak").unwrap().count(), 0);
}

#[test]
fn removing_everything_restores_the_package() {
    let file = workbook();
    let changed = file
        .add(
            "/Sheet1",
            NewNode::wire("comment")
                .prop(litchi_ops::Key::wire("ref"), "A1")
                .prop(litchi_ops::Key::wire("text"), "x"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("autofilter").prop(litchi_ops::Key::wire("range"), "A1:B2"),
        )
        .unwrap()
        .file
        .remove("/Sheet1/comment[1]")
        .unwrap()
        .remove("/Sheet1/autofilter")
        .unwrap();
    assert_eq!(changed.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn shape_styling() {
    let file = workbook()
        .set(
            "/Sheet1",
            props! { litchi_ops::Key::wire("name") => "Data" },
        )
        .unwrap()
        .add(
            "/Data",
            NewNode::wire("textbox")
                .prop(litchi_ops::Key::wire("anchor"), "K25:L28")
                .prop(litchi_ops::Key::wire("fill"), "accent1")
                .prop(litchi_ops::Key::wire("line"), "C00000:2:dash")
                .prop(litchi_ops::Key::wire("margin"), "6")
                .prop(litchi_ops::Key::wire("flipBoth"), true)
                .prop(litchi_ops::Key::wire("align"), "center")
                .prop(litchi_ops::Key::wire("valign"), "top")
                .prop(litchi_ops::Key::wire("font"), "Georgia")
                .prop(litchi_ops::Key::wire("size"), "12")
                .prop(litchi_ops::Key::wire("text"), "inset"),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let shape = "/Data/shape[1]";
        assert_eq!(prop(&file, shape, "fill").as_deref(), Some("accent1"));
        assert_eq!(prop(&file, shape, "line").as_deref(), Some("#C00000:2"));
        assert_eq!(prop(&file, shape, "margin").as_deref(), Some("6pt"));
        assert_eq!(prop(&file, shape, "flip").as_deref(), Some("both"));
        assert_eq!(prop(&file, shape, "align").as_deref(), Some("center"));
        assert_eq!(prop(&file, shape, "valign").as_deref(), Some("top"));
        assert_eq!(prop(&file, shape, "font").as_deref(), Some("Georgia"));
        assert_eq!(prop(&file, shape, "size").as_deref(), Some("12pt"));
        assert_eq!(prop(&file, shape, "x").as_deref(), Some("10"));
        assert_eq!(prop(&file, shape, "width").as_deref(), Some("2"));
    }
}

#[test]
fn features_compose_with_cell_writes() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("cf")
                .prop(litchi_ops::Key::wire("type"), "cellIs")
                .prop(litchi_ops::Key::wire("ref"), "A1:A5")
                .prop(litchi_ops::Key::wire("value"), "1")
                .prop(litchi_ops::Key::wire("fill"), "FFC7CE"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("validation")
                .prop(litchi_ops::Key::wire("type"), "list")
                .prop(litchi_ops::Key::wire("ref"), "B1:B5")
                .prop(litchi_ops::Key::wire("formula1"), "a,b"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("autofilter").prop(litchi_ops::Key::wire("range"), "A1:B5"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("comment").prop(litchi_ops::Key::wire("ref"), "C3").prop(litchi_ops::Key::wire("text"), "x"),
        )
        .unwrap()
        .file
        .add("/Sheet1", NewNode::wire("shape").prop(litchi_ops::Key::wire("text"), "box"))
        .unwrap()
        .file
        .add("/Sheet1", NewNode::wire("rowbreak").prop(litchi_ops::Key::wire("row"), 5))
        .unwrap()
        .file
        .add(
            "/Sheet1/D4",
            NewNode::wire("hyperlink").prop(litchi_ops::Key::wire("url"), "https://example.test/"),
        )
        .unwrap()
        .file
        .set(
            "/Sheet1/D4",
            props! { litchi_ops::Key::wire("value") => "Repo", litchi_ops::Key::wire("font.bold") => true },
        )
        .unwrap()
        .set("/Sheet1/A1", props! { litchi_ops::Key::wire("value") => 3 })
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(litchi_ops::Key::wire("src"), PNG)
                .prop(litchi_ops::Key::wire("anchor"), "F2:H6"),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        for kind in [
            "cf",
            "dataValidation",
            "autofilter",
            "comment",
            "shape",
            "rowbreak",
            "hyperlink",
            "picture",
        ] {
            assert_eq!(file.query(kind).unwrap().count(), 1, "{kind}");
        }
        assert_eq!(
            file.get("/Sheet1/A1")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("3")
        );
        assert_eq!(prop(&file, "/Sheet1/picture[1]", "x").as_deref(), Some("5"));
        assert_eq!(
            prop(&file, "/Sheet1/picture[1]", "width").as_deref(),
            Some("3")
        );
    }
}

#[test]
fn fixture_features_read_and_keep_their_bytes() {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../test-data/ooxml/xlsb/");
    let file = litchi_ops::open(format!("{root}comments.xlsb")).unwrap();
    assert!(file.query("comment").unwrap().count() > 0);
    let file = litchi_ops::open(format!("{root}hyperlink.xlsb")).unwrap();
    assert_eq!(
        prop(&file, "/sheet[1]/hyperlink[1]", "url").as_deref(),
        Some("http://tika.apache.org/")
    );
    let file = litchi_ops::open(format!("{root}cond_format.xlsb")).unwrap();
    assert_eq!(
        prop(&file, "/sheet[1]/cf[1]", "type").as_deref(),
        Some("cellIs")
    );
    assert_eq!(
        prop(&file, "/sheet[1]/cf[1]", "operator").as_deref(),
        Some("greaterThan")
    );
    assert_eq!(
        prop(&file, "/sheet[1]/cf[1]", "value").as_deref(),
        Some("5")
    );
    let bytes = file.to_bytes().unwrap();
    let changed = file
        .add(
            "/sheet[1]",
            NewNode::wire("rowbreak").prop(litchi_ops::Key::wire("row"), 4),
        )
        .unwrap()
        .file
        .remove("/sheet[1]/rowbreak[1]")
        .unwrap();
    // Every part keeps its payload; the package manifests are re-serialized
    // as every XLSB write re-serializes them.
    let parts = |bytes: &[u8]| -> std::collections::BTreeMap<String, Vec<u8>> {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        (0..archive.len())
            .filter_map(|index| {
                let mut entry = archive.by_index(index).unwrap();
                let name = entry.name().expect("valid ZIP member name").into_owned();
                if name.ends_with(".rels") || name == "[Content_Types].xml" {
                    return None;
                }
                let mut data = Vec::new();
                std::io::Read::read_to_end(&mut entry, &mut data).unwrap();
                Some((name, data))
            })
            .collect()
    };
    assert_eq!(parts(&changed.to_bytes().unwrap()), parts(&bytes));
}

#[test]
fn charts_read_through_the_shared_projection() {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../test-data/");
    let bytes = std::fs::read(format!("{root}poi/test-data/spreadsheet/testVarious.xlsb")).unwrap();
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            bytes.clone(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        assert_eq!(file.query("chart").unwrap().count(), 1);
        let chart = "/sheet[1]/chart[1]";
        let series = prop(&file, chart, "seriesCount").unwrap();
        assert!(prop(&file, chart, "chartType").is_some());
        assert_eq!(prop(&file, chart, "title").as_deref(), Some("myChartTitle"));
        let count: usize = series.parse().unwrap();
        assert!(count > 0);
        assert!(prop(&file, "/sheet[1]/chart[1]/series[1]", "values").is_some());
        assert_eq!(
            file.get("/sheet[1]/chart[1]/series[1]")
                .unwrap()
                .path()
                .to_string(),
            "/sheet[1]/chart[1]/series[1]"
        );
        assert_eq!(file.query("series").unwrap().count(), count);
        let changed = file
            .set(chart, props! {litchi_ops::Key::wire("title")=>"x"})
            .unwrap();
        assert_eq!(prop(&changed, chart, "title").as_deref(), Some("x"));
    }
}

#[test]
#[cfg(feature = "xlsx")]
fn native_worksheet_objects_are_scoped_to_their_sheet_on_both_owners() {
    use litchi_ops::{OpenOptions, SourceMode};
    for extension in ["xlsx", "xlsb"] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            for (book, kind, key, expected) in [
                ("excel-pivot-controls", "pivottable", "name", "PivotTable1"),
                ("excel-pivot-controls", "slicer", "cache", "Slicer_Region"),
                ("excel-pivot-controls", "sparkline", "location", "F2"),
                ("excel-values-formulas-chart", "mergeCell", "ref", "A1:C1"),
            ] {
                let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
                    "../../test-data/microsoft-office/excel/{book}.{extension}"
                ));
                let file =
                    litchi_ops::open_with(&path, &OpenOptions::new().source_mode(mode)).unwrap();
                let nodes = file
                    .query(kind)
                    .unwrap()
                    .collect::<litchi_ops::Result<Vec<_>>>()
                    .unwrap_or_else(|e| panic!("{book}.{extension} {kind} {mode:?}: {e}"));
                assert!(
                    nodes.iter().any(|node| {
                        let path = node.positional_path().to_string();
                        prop(&file, &path, key).as_deref() == Some(expected)
                    }),
                    "{book}.{extension} {kind} {mode:?}"
                );
            }
        }
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn sheet_settings_round_trip_on_both_excel_formats() {
    use litchi_ops::{Key, OpenOptions, Props, SourceMode};
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let file = litchi_ops::create(format).unwrap();
        let settings = Props::new()
            .with(Key::wire("freeze"), "B2")
            .with(Key::wire("zoom"), 150)
            .with(Key::wire("tabColor"), "#4472C4")
            .with(Key::wire("protect"), true)
            .with(Key::wire("printArea"), "A1:C20")
            .with(Key::wire("autoFilter"), "A1:C8");
        let edited = file
            .set("/sheet[1]", settings)
            .unwrap_or_else(|e| panic!("{format:?}: {e} {:?}", e.leaf()));
        let bytes = edited.to_bytes().unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let book =
                litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                    .unwrap();
            for (key, expected) in [
                ("freeze", "B2"),
                ("zoom", "150"),
                ("tabColor", "#4472C4"),
                ("protect", "true"),
                ("printArea", "A1:C20"),
                ("autoFilter", "A1:C8"),
            ] {
                assert_eq!(
                    prop(&book, "/sheet[1]", key).as_deref(),
                    Some(expected),
                    "{format:?} {key} {mode:?}"
                );
            }
            let cleared = book
                .set(
                    "/sheet[1]",
                    Props::new()
                        .with(Key::wire("freeze"), "none")
                        .with(Key::wire("zoomscale"), 100)
                        .with(Key::wire("protect"), false)
                        .with(Key::wire("printArea"), "none")
                        .with(Key::wire("autoFilter"), "none"),
                )
                .unwrap();
            for key in ["freeze", "zoom", "protect", "printArea", "autoFilter"] {
                assert_eq!(prop(&cleared, "/sheet[1]", key), None, "{key}");
            }
            assert!(
                book.set("/sheet[1]", Props::new().with(Key::wire("zoom"), 401))
                    .is_err()
            );
            // Sheet settings filter queries.
            assert_eq!(book.query("sheet[zoom=150]").unwrap().count(), 1);
            assert_eq!(book.query("sheet[freeze=B2]").unwrap().count(), 1);
            assert_eq!(book.query("sheet[zoom=100]").unwrap().count(), 0);
        }
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn cell_link_and_tooltip_survive_edits_and_reopen() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let input = litchi_ops::create(format).unwrap();
        let file=input.set("/sheet[1]/B4",props!{litchi_ops::Key::wire("value")=>"Details",litchi_ops::Key::wire("link")=>"https://example.org/report",litchi_ops::Key::wire("tooltip")=>"Report"}).unwrap();
        for file in [reopen(&file, false), reopen(&file, true)] {
            assert_eq!(
                prop(&file, "/sheet[1]/B4", "link").as_deref(),
                Some("https://example.org/report")
            );
            assert_eq!(
                prop(&file, "/sheet[1]/B4", "tooltip").as_deref(),
                Some("Report")
            );
            let linked: Vec<_> = file
                .query("cell[link='https://example.org/report']")
                .unwrap()
                .map(|node| node.unwrap().path().to_string())
                .collect();
            assert_eq!(linked, ["/sheet[1]/B4"], "{format:?}");
            let updated = file
                .set(
                    "/sheet[1]/B4",
                    props! {litchi_ops::Key::wire("link")=>"#Sheet1!A1"},
                )
                .unwrap();
            assert_eq!(
                prop(&updated, "/sheet[1]/B4", "link").as_deref(),
                Some("#Sheet1!A1")
            );
            let removed = updated
                .set(
                    "/sheet[1]/B4",
                    props! {litchi_ops::Key::wire("link")=>"none"},
                )
                .unwrap();
            assert_eq!(prop(&removed, "/sheet[1]/B4", "link"), None);
        }
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn xlsx_defined_name_crud_preserves_scope_and_comment() {
    use litchi_ops::{Key, Props};
    let input = litchi_ops::create(FileFormat::Xlsx).unwrap();
    let file = input
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("ref"), "Sheet1!$A$1")
                .prop(Key::wire("scope"), "Sheet1"),
        )
        .unwrap()
        .file;
    let file = file
        .set(
            "/namedrange[1]",
            Props::new()
                .with(Key::wire("ref"), "Sheet1!$B$2")
                .with(Key::wire("comment"), "Net sales"),
        )
        .unwrap();
    for file in [reopen(&file, false), reopen(&file, true)] {
        for (key, expected) in [
            ("name", "Sales"),
            ("ref", "Sheet1!$B$2"),
            ("scope", "Sheet1"),
            ("comment", "Net sales"),
        ] {
            assert_eq!(
                prop(&file, "/namedrange[1]", key).as_deref(),
                Some(expected)
            );
        }
        assert!(
            file.add(
                "/",
                NewNode::wire("namedrange")
                    .prop(Key::wire("name"), "Sales")
                    .prop(Key::wire("scope"), "Sheet1")
                    .prop(Key::wire("ref"), "Sheet1!$A$1")
            )
            .is_err()
        );
        assert!(
            file.remove("/namedrange[1]")
                .unwrap()
                .find("/namedrange[1]")
                .unwrap()
                .is_none()
        );
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn table_style_edits_keep_columns_on_both_formats() {
    use litchi_ops::{Key, Props};
    for ext in ["xlsx", "xlsb"] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
            "../../test-data/microsoft-office/excel/excel-values-formulas-chart.{ext}"
        ));
        let file = litchi_ops::open(path).unwrap();
        let path = file
            .query("listobject")
            .unwrap()
            .next()
            .unwrap()
            .unwrap()
            .positional_path()
            .to_string();
        let columns = prop(&file, &path, "columns");
        let edited = file
            .set(
                path.as_str(),
                Props::new()
                    .with(Key::wire("style"), "TableStyleMedium9")
                    .with(Key::wire("showFirstColumn"), true)
                    .with(Key::wire("showLastColumn"), true)
                    .with(Key::wire("showColumnStripes"), true)
                    .with(Key::wire("showRowStripes"), true),
            )
            .unwrap();
        for i in [false, true] {
            let reopened = reopen(&edited, i);
            assert_eq!(prop(&reopened, &path, "columns"), columns);
            assert_eq!(
                prop(&reopened, &path, "style").as_deref(),
                Some("TableStyleMedium9")
            );
            for key in ["firstCol", "lastCol", "bandedRows", "bandedCols"] {
                assert_eq!(prop(&reopened, &path, key).as_deref(), Some("true"));
            }
        }
    }
}

#[test]
fn binary_chart_title_and_legend_persist_with_the_series() {
    use litchi_ops::{Key, Props};
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/testVarious.xlsb"
    ))
    .unwrap();
    let path = "/sheet[1]/chart[1]";
    let before = prop(&file, "/sheet[1]/chart[1]/series[1]", "values");
    let changed = file
        .set(
            path,
            Props::new()
                .with(Key::wire("title"), "Sales")
                .with(Key::wire("title.bold"), true)
                .with(Key::wire("chartFill"), "abcdef")
                .with(Key::wire("legend"), "bottom"),
        )
        .unwrap();
    for i in [false, true] {
        let reopened = reopen(&changed, i);
        assert_eq!(prop(&reopened, path, "title").as_deref(), Some("Sales"));
        assert_eq!(prop(&reopened, path, "title.bold").as_deref(), Some("true"));
        assert_eq!(
            prop(&reopened, path, "chartFill").as_deref(),
            Some("#ABCDEF")
        );
        assert_eq!(prop(&reopened, path, "legend").as_deref(), Some("bottom"));
        assert_eq!(
            prop(&reopened, "/sheet[1]/chart[1]/series[1]", "values"),
            before
        );
    }
}

#[test]
fn shared_rich_strings_expose_utf16_runs_and_edit_one_cell() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-metadata.xlsb"
    );
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = litchi_ops::open_with(path, &OpenOptions::new().source_mode(mode)).unwrap();
        let cell = "/sheet[1]/A2";
        assert_eq!(prop(&file, cell, "richtext").as_deref(), Some("true"));
        let run = "/sheet[1]/A2/run[2]";
        let node = file.get(run).unwrap();
        assert_eq!(node.positional_path().to_string(), run);
        assert_eq!(node.view().text().unwrap().as_deref(), Some("bold"));
        assert_eq!(prop(&file, run, "bold").as_deref(), Some("true"));
        let changed = file
            .set(run, props! {litchi_ops::Key::wire("text")=>"😀new"})
            .unwrap();
        let changed = reopen(&changed, false);
        assert_eq!(
            changed.get(cell).unwrap().view().text().unwrap().as_deref(),
            Some("RICH_TEXT_015 😀new italic")
        );
        assert_eq!(
            changed
                .get("/sheet[1]/A2/run[4]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("italic")
        );
        assert_eq!(prop(&changed, run, "bold").as_deref(), Some("true"));
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn new_worksheets_accept_filter_and_tab_colour() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let file = litchi_ops::create(format)
            .unwrap()
            .add(
                "/",
                NewNode::wire("sheet")
                    .prop(litchi_ops::Key::wire("name"), "Team")
                    .prop(litchi_ops::Key::wire("tabColor"), "#112233")
                    .prop(litchi_ops::Key::wire("autoFilter"), "A1:C4"),
            )
            .unwrap()
            .file;
        assert_eq!(
            prop(&reopen(&file, false), "/Team", "tabColor").as_deref(),
            Some("#112233")
        );
        assert_eq!(
            prop(&reopen(&file, true), "/Team", "autoFilter").as_deref(),
            Some("A1:C4")
        );
    }
}

#[test]
fn binary_styles_project_font_effects_pattern_diagonals_and_xf_flags() {
    use litchi_ops::{Key, Props};
    use litchi_xlsb::raw::{Limits, Records, kind};
    let file = litchi_ops::create(FileFormat::Xlsb)
        .unwrap()
        .set(
            "/sheet[1]/A1",
            Props::new()
                .with(Key::wire("value"), 1)
                .with(Key::wire("font.name"), "Test Font")
                .with(Key::wire("fill"), "#445566")
                .with(Key::wire("border.left"), "thin"),
        )
        .unwrap();
    let mut package = litchi_opc::OpcPackage::from_vec(
        file.to_bytes().unwrap(),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap();
    let uri = litchi_opc::PackURI::new("/xl/styles.bin").unwrap();
    let source = package.get_part(&uri).unwrap().blob();
    let mut result = Vec::new();
    let mut w = litchi_xlsb::raw::Encoder::new(&mut result, Limits::DEFAULT);
    let mut font = 0;
    let mut fill = 0;
    let mut border = 0;
    for r in Records::new(source, Limits::DEFAULT) {
        let r = r.unwrap();
        let mut v = r.payload().to_vec();
        match r.kind() {
            kind::FONT => {
                if font > 0 {
                    v[2] |= 0xf0;
                    v[6] = 1;
                    v[9] = 2;
                    v[10] = 128;
                    v[20] = 1;
                }
                font += 1;
            },
            kind::FILL => {
                if fill > 1 {
                    v[0..4].copy_from_slice(&3u32.to_le_bytes());
                    v[12..20].copy_from_slice(&[5, 255, 0, 0, 0x22, 0x33, 0x44, 255]);
                }
                fill += 1;
            },
            kind::BORDER => {
                if border > 0 {
                    v[0] = 3;
                    v[41] = 1;
                    v[43..51].copy_from_slice(&[5, 255, 0, 0, 0x22, 0x33, 0x44, 255]);
                }
                border += 1;
            },
            kind::XF => {
                v[12] |= 0x80;
                v[13] |= 0xb0;
            },
            _ => {},
        }
        w.write_record(r.kind(), &v).unwrap();
    }
    package.get_part_mut(&uri).unwrap().set_blob(result);
    let bytes = litchi_opc::PackageWriter::to_bytes(&package).unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let book =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let unchanged = book
            .set(
                "/sheet[1]/A1",
                props! {
                    Key::wire("fillBg") => "223344", Key::wire("border.diagonal.color") => "223344",
                    Key::wire("superscript") => true, Key::wire("locked") => true,
                },
            )
            .unwrap();
        assert_eq!(unchanged.to_bytes().unwrap(), bytes);
        for (k, v) in [
            ("superscript", "true"),
            ("font.outline", "true"),
            ("font.shadow", "true"),
            ("font.condense", "true"),
            ("font.extend", "true"),
            ("font.family", "2"),
            ("font.charset", "128"),
            ("font.scheme", "major"),
            ("fill", "#445566"),
            ("fillPattern", "darkGray"),
            ("fillBg", "#223344"),
            ("border.diagonal", "thin"),
            ("border.diagonal.color", "#223344"),
            ("border.diagonalUp", "true"),
            ("border.diagonalDown", "true"),
            ("protection.locked", "true"),
            ("protection.hidden", "true"),
            ("quotePrefix", "true"),
            ("alignment.justifyLastLine", "true"),
        ] {
            assert_eq!(prop(&book, "/sheet[1]/A1", k).as_deref(), Some(v), "{k}");
        }
    }
}

#[cfg(all(feature = "xlsx", feature = "conversion"))]
#[test]
fn excel_freeze_panes_survive_facade_reads_and_xlsx_conversion() {
    let base = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel");
    let original = litchi_ops::open(base.join("excel-values-formulas-chart.xlsb")).unwrap();
    for mode in [false, true] {
        let book = reopen(&original, mode);
        assert_eq!(prop(&book, "/Sheet1", "freeze").as_deref(), Some("B2"));
        book.get("/sheet[2]")
            .unwrap()
            .view()
            .format()
            .unwrap()
            .for_each(drop);
        assert!(
            book.query("sheet")
                .unwrap()
                .collect::<litchi_ops::Result<Vec<_>>>()
                .unwrap()
                .len()
                >= 2
        );
        book.dump().unwrap();
    }
    let direct = original
        .set("/Sheet1", props! {litchi_ops::Key::wire("freeze")=>"C2"})
        .unwrap()
        .to_bytes()
        .unwrap();
    let xml = litchi_ops::open(base.join("excel-values-formulas-chart.xlsx")).unwrap();
    let converted = xml.convert_to(FileFormat::Xlsb).unwrap().output;
    for (bytes, anchor, columns, rows) in [(direct, "C2", 2.0, 1.0), (converted, "B2", 1.0, 1.0)] {
        let bin = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(prop(&bin, "/Sheet1", "freeze").as_deref(), Some(anchor));
        let native = litchi_xlsb::SourceBackedWorkbook::from_reader(bytes.as_slice()).unwrap();
        let read = native
            .worksheet_by_name("Sheet1")
            .unwrap()
            .unwrap()
            .features(litchi_xlsb::sheet::FeatureSet::VIEW)
            .unwrap();
        assert!(read.tolerance.is_clean());
        let pane = read.view.unwrap().pane.unwrap();
        assert_eq!(
            (pane.horizontal.unwrap().get(), pane.vertical.unwrap().get()),
            (columns, rows)
        );
        assert_eq!(pane.state, litchi_sheet::view::State::Frozen);
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn sheet_and_link_assignments_cross_scalar_transaction_boundaries_on_excel_files() {
    use litchi_ops::{BatchItem, BatchMode, Key, Props};
    for ext in ["xlsx", "xlsb"] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
            "../../test-data/microsoft-office/excel/excel-metadata.{ext}"
        ));
        let file = litchi_ops::open(path).unwrap();
        let link = Props::new()
            .with(Key::wire("url"), "https://example.org/tx")
            .with(Key::wire("value"), "Label")
            .with(Key::wire("tooltip"), "Details");
        let sheet = Props::new()
            .with(Key::wire("freeze"), "C2")
            .with(Key::wire("zoom"), 125)
            .with(Key::wire("tabColor"), "#445566")
            .with(Key::wire("autoFilter"), "A1:C5")
            .with(Key::wire("printArea"), "A1:D5")
            .with(Key::wire("protect"), true);
        let assignments = [
            (
                "/sheet[1]/S2",
                Props::new().with(Key::wire("value"), "Before"),
            ),
            ("/sheet[1]/S3", link),
            ("/sheet[1]", sheet),
        ];
        let transaction = file
            .edit(|edit| {
                for (path, props) in &assignments {
                    edit.set(*path, props)?;
                }
                Ok(())
            })
            .unwrap()
            .into_file();
        let items: Vec<_> = assignments
            .iter()
            .map(|(path, props)| {
                let mut item = BatchItem::new("set");
                item.path = Some((*path).into());
                item.props = Some(props.clone());
                item
            })
            .collect();
        let batch = file.batch(&items, BatchMode::Atomic).unwrap();
        for book in [&transaction, batch.file()] {
            let saved = reopen(book, false);
            for (key, want) in [
                ("freeze", "C2"),
                ("zoom", "125"),
                ("tabColor", "#445566"),
                ("autoFilter", "A1:C5"),
                ("printArea", "A1:D5"),
                ("protect", "true"),
            ] {
                assert_eq!(
                    prop(&saved, "/sheet[1]", key).as_deref(),
                    Some(want),
                    "{ext} {key}"
                );
            }
            assert_eq!(
                prop(&saved, "/sheet[1]/S3", "link").as_deref(),
                Some("https://example.org/tx")
            );
            assert_eq!(
                prop(&saved, "/sheet[1]/S3", "tooltip").as_deref(),
                Some("Details")
            );
        }
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn paired_excel_objects_report_their_source_and_destination_ranges() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel");
    for mode in [SourceMode::Eager, SourceMode::Auto] {
        let options = OpenOptions::new().source_mode(mode);
        let binary =
            litchi_ops::open_with(root.join("excel-pivot-controls.xlsb"), &options).unwrap();
        let xml = litchi_ops::open_with(root.join("excel-pivot-controls.xlsx"), &options).unwrap();
        for (kind, key) in [("pivottable", "ref"), ("sparkline", "dataRange")] {
            let data = |file: &File| {
                file.query(kind)
                    .unwrap()
                    .map(|node| {
                        prop(file, &node.unwrap().positional_path().to_string(), key).unwrap()
                    })
                    .collect::<Vec<_>>()
            };
            let expected = data(&xml);
            assert!(!expected.is_empty());
            assert_eq!(data(&binary), expected);
        }
        let book = litchi_ops::open_with(root.join("excel-metadata.xlsb"), &options).unwrap();
        assert_eq!(
            prop(&book, "/sheet[1]/A2/run[2]", "text").as_deref(),
            Some("bold")
        );
    }
}

#[cfg(all(feature = "xlsx", feature = "encryption"))]
#[test]
fn excel_encrypted_workbooks_report_the_same_edit_verbs() {
    use litchi_ops::capabilities::Capabilities;
    for ext in ["xlsx", "xlsb"] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
            "../../test-data/microsoft-office/excel/excel-encrypted.{ext}"
        ));
        let File::Locked(locked) = litchi_ops::open(path).unwrap() else {
            panic!("expected encrypted fixture")
        };
        let book = locked
            .unlock(litchi_ops::Password::new("OfficeFixture42!".into()))
            .unwrap();
        let caps = serde_json::to_value(Capabilities::of(book.format().unwrap())).unwrap();
        let gaps = caps["gaps"].as_array().unwrap();
        for verb in ["add", "remove", "edit", "set", "batch"] {
            assert!(gaps.iter().any(|g| g["verb"] == verb
                && g["context"] == "unlocked-encrypted-owner"
                && g["code"] == "document_protected"));
        }
        assert!(
            gaps.iter()
                .any(|g| g["verb"] == "save" && g["context"] == "encrypted-without-reencrypt")
        );
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn excel_multi_range_print_areas_round_trip_and_clear_before_print_titles() {
    use litchi_ops::Key;
    for ext in ["xlsx", "xlsb"] {
        let fixture = if ext == "xlsb" {
            "excel-interaction-print.xlsb"
        } else {
            "excel-date1904-breaks.xlsx"
        };
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office/excel")
            .join(fixture);
        let book = litchi_ops::open(path).unwrap();
        let original_names = book
            .query("namedrange")
            .unwrap()
            .map(|n| prop(&book, &n.unwrap().positional_path().to_string(), "name").unwrap())
            .filter(|s| !s.ends_with("Print_Area"))
            .collect::<Vec<_>>();
        let sheet = "/sheet[1]";
        let edited = book
            .set(sheet, props! {Key::wire("printArea")=>"A1:B2,D1:E2"})
            .unwrap();
        for eager in [false, true] {
            let read = reopen(&edited, eager);
            let area = prop(&read, sheet, "printArea").unwrap();
            assert_eq!(area, "A1:B2,D1:E2", "{ext}");
            let again = read
                .set(sheet, props! {Key::wire("printArea")=>area.as_str()})
                .unwrap();
            let cleared = again
                .set(sheet, props! {Key::wire("printArea")=>"none"})
                .unwrap();
            let cleared = reopen(&cleared, eager);
            assert_eq!(prop(&cleared, sheet, "printArea"), None);
            assert_eq!(
                cleared.query("namedrange").unwrap().count(),
                original_names.len()
            );
            let names = cleared
                .query("namedrange")
                .unwrap()
                .map(|n| prop(&cleared, &n.unwrap().positional_path().to_string(), "name").unwrap())
                .collect::<Vec<_>>();
            assert_eq!(names, original_names);
        }
    }
}

#[test]
fn excel_formula_bindings_stay_native_when_setting_a_print_area() {
    use litchi_ops::Key;
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            bytes.to_vec(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        assert_eq!(file.query("namedrange").unwrap().count(), 0);
        assert!(file.find("/namedrange[1]").unwrap().is_none());
        let original = litchi_xlsb::Package::from_bytes(bytes)
            .unwrap()
            .workbook()
            .unwrap()
            .defined_name_entries()
            .unwrap();
        assert_eq!(original.len(), 4);
        assert!(original.iter().all(|entry| entry.formula_binding));
        let File::Xlsb(handle) = &file else {
            panic!("expected XLSB")
        };
        assert!(
            handle
                .tolerance_report()
                .unwrap()
                .count(litchi_xlsb::LayoutDefect::NameWithoutShortcut)
                > 0
        );
        let changed = file
            .set("/sheet[1]", props! {Key::wire("printArea")=>"A1:B4"})
            .unwrap();
        let read = reopen(&changed, eager);
        assert_eq!(read.query("namedrange").unwrap().count(), 1);
        assert!(
            prop(&read, "/namedrange[1]", "name")
                .unwrap()
                .ends_with("Print_Area")
        );
        let after = litchi_xlsb::Package::from_bytes(&read.to_bytes().unwrap())
            .unwrap()
            .workbook()
            .unwrap()
            .defined_name_entries()
            .unwrap();
        assert_eq!(&after[..original.len()], original.as_slice());
        assert_eq!(
            prop(&read, "/sheet[1]", "printArea").as_deref(),
            Some("A1:B4")
        );
    }
}

#[test]
fn xlsb_named_range_positions_skip_bindings_but_keep_explicit_reserved_spellings() {
    use litchi_ops::Key;
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");
    let source = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    for eager in [false, true] {
        let mut file = reopen(&source, eager);
        for (i, name) in ["_xlfn.CustomRate", "_xlpm.rate"].into_iter().enumerate() {
            let added = file
                .add(
                    "/",
                    NewNode::wire("namedrange")
                        .prop(Key::wire("name"), name)
                        .prop(Key::wire("ref"), "Sheet2!$A$1"),
                )
                .unwrap();
            assert_eq!(added.path.to_string(), format!("/namedrange[{}]", i + 1));
            file = reopen(&added.file, eager);
            assert_eq!(
                prop(&file, &added.path.to_string(), "name").as_deref(),
                Some(name)
            );
        }
        let changed = file
            .set(
                "/namedrange[2]",
                props! { Key::wire("ref") => "Sheet2!$D$8" },
            )
            .unwrap();
        let removed = reopen(&changed, eager).remove("/namedrange[1]").unwrap();
        let read = reopen(&removed, eager);
        assert_eq!(read.query("namedrange").unwrap().count(), 1);
        assert_eq!(
            prop(&read, "/namedrange[1]", "name").as_deref(),
            Some("_xlpm.rate")
        );
        assert_eq!(
            prop(&read, "/namedrange[1]", "ref").as_deref(),
            Some("Sheet2!$D$8")
        );
        let native = litchi_xlsb::Package::from_bytes(&read.to_bytes().unwrap()).unwrap();
        let entries = native.workbook().unwrap().defined_name_entries().unwrap();
        assert_eq!(entries.len(), 5);
        assert!(entries[..4].iter().all(|entry| entry.formula_binding));
    }
}

#[test]
fn deleting_a_middle_excel_name_rebases_formula_operands_and_protects_a_used_name() {
    use litchi_ops::Key;
    use litchi_xlsb::cell_values::{CellFormula, Reference, StyleIndex, Value};
    let source =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-interaction-print.xlsb");
    let package = litchi_xlsb::Package::from_bytes(source).unwrap();
    let mut edit = package
        .edit_cell_values(0)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    let reference = Reference::new(1, 25).unwrap();
    let formula = CellFormula::new(
        0,
        vec![0x43, 3, 0, 0, 0, 0x1e, 2, 0, 0x05],
        vec![],
        litchi_xlsb::raw::Limits::DEFAULT,
    )
    .unwrap();
    edit.insert_formula(
        reference,
        StyleIndex::new(0).unwrap(),
        Value::FormulaNumberCache(0.0),
        formula,
    )
    .unwrap();
    let before = edit.commit().unwrap().into_package();
    let file = litchi_ops::open_bytes(before.to_bytes().unwrap()).unwrap();
    let changed = file
        .set("/sheet[1]", props! {Key::wire("printArea")=>"none"})
        .unwrap();
    let read = reopen(&changed, false);
    assert!(
        prop(&read, "/sheet[1]/Z2", "formula")
            .unwrap()
            .contains("Print_Titles")
    );
    let error = read.remove("/namedrange[2]").unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
    assert!(error.message().contains("Z2"), "{error}");
    assert!(
        read.set("/namedrange[2]", props! {Key::wire("ref")=>"SUM(1,"})
            .is_err()
    );
}

#[cfg(feature = "xlsx")]
#[test]
fn excel_name_table_chart_axis_and_run_sets_match_batch_and_transaction_reads() {
    use litchi_ops::{BatchItem, BatchMode, Key, Props};
    fn first(file: &File, kind: &str) -> String {
        file.query(kind)
            .unwrap()
            .next()
            .unwrap()
            .unwrap()
            .positional_path()
            .to_string()
    }
    fn check(file: &File, path: &str, props: Props<'_>) {
        let one = file
            .set(path, &props)
            .unwrap_or_else(|e| panic!("{path}: {e}"));
        let tx = file
            .edit(|edit| edit.set(path, &props))
            .unwrap()
            .into_file();
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        let batch = file.batch(&[item], BatchMode::Atomic).unwrap();
        let view = |f: &File| {
            let n = f.get(path).unwrap();
            (
                n.view().text().unwrap().map(|v| v.into_owned()),
                n.view()
                    .format()
                    .unwrap()
                    .map(|p| (p.key(), p.to_string()))
                    .collect::<Vec<_>>(),
            )
        };
        assert_eq!(view(&one), view(&tx), "{path}");
        assert_eq!(view(&one), view(batch.file()), "{path}");
    }
    let base = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel");
    for ext in ["xlsx", "xlsb"] {
        let open = |s: &str| litchi_ops::open(base.join(format!("excel-{s}.{ext}"))).unwrap();
        let renamed = open("formula-owners")
            .set("/Sheet1", Props::new().with(Key::wire("name"), "C3"))
            .unwrap();
        check(&renamed, "/C3", Props::new().with(Key::wire("zoom"), 175));
        let cells = open("metadata");
        let added = cells
            .add(
                "/",
                NewNode::wire("namedrange")
                    .prop(Key::wire("name"), "AuditName")
                    .prop(Key::wire("ref"), "Sheet1!A1"),
            )
            .unwrap();
        let mut names = Props::new().with(Key::wire("ref"), "Sheet1!B2");
        if ext == "xlsx" {
            names = names
                .with(Key::wire("name"), "ReviewedName")
                .with(Key::wire("scope"), "Sheet1")
                .with(Key::wire("comment"), "Quarterly");
            let err = added
                .file
                .set(
                    &added.path.to_string(),
                    props! {Key::wire("volatile")=>true},
                )
                .unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
        }
        check(&added.file, &added.path.to_string(), names);
        check(
            &cells,
            "/Sheet1/A2/run[2]",
            Props::new().with(Key::wire("text"), "bold label"),
        );
        let tables = open("visual-analytics");
        check(
            &tables,
            &first(&tables, "listobject"),
            Props::new()
                .with(Key::wire("style"), "TableStyleMedium5")
                .with(Key::wire("ref"), "A1:F10")
                .with(Key::wire("headerRow"), false)
                .with(Key::wire("totalRow"), true)
                .with(Key::wire("firstCol"), true)
                .with(Key::wire("lastCol"), true)
                .with(Key::wire("bandedRows"), false)
                .with(Key::wire("bandedCols"), true),
        );
        let charts = litchi_ops::open(
            std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data/poi/test-data/spreadsheet")
                .join(if ext == "xlsb" {
                    "testVarious.xlsb"
                } else {
                    "45540_classic_Header.xlsx"
                }),
        )
        .unwrap();
        check(
            &charts,
            &first(&charts, "chart"),
            Props::new()
                .with(Key::wire("title"), "Reviewed chart")
                .with(Key::wire("legend"), "bottom"),
        );
        let charts = open("chart-families");
        let axis = charts
            .query("axis")
            .unwrap()
            .map(|n| n.unwrap().positional_path().to_string())
            .find(|p| prop(&charts, p, "role").as_deref() == Some("value"))
            .unwrap();
        check(
            &charts,
            &axis,
            Props::new()
                .with(Key::wire("title"), "Reviewed axis")
                .with(Key::wire("min"), 0)
                .with(Key::wire("max"), 100),
        );
    }
}

#[test]
fn binary_chart_can_add_text_to_a_formatted_title() {
    use litchi_ops::{Key, Props};
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-chart-families.xlsb"
    ))
    .unwrap();
    let path = "/sheet[1]/chart[1]";
    let changed = file
        .set(
            path,
            Props::new()
                .with(Key::wire("title"), "Sales")
                .with(Key::wire("legend.font"), "12:112233:Arial"),
        )
        .unwrap();
    let reopened = reopen(&changed, false);
    assert_eq!(prop(&reopened, path, "title").as_deref(), Some("Sales"));
    assert_eq!(prop(&reopened, path, "title.size").as_deref(), Some("14pt"));
    assert_eq!(
        prop(&reopened, path, "legendFont").as_deref(),
        Some("12:112233:Arial")
    );
}

#[test]
fn single_column_edits_split_spans_and_undo_exactly() {
    use litchi_ops::Key;
    use litchi_xlsb::builder::{Builder, Worksheet};
    let mut sheet = Worksheet::new("Data");
    sheet.set_column_span(0, 4, Some(12.5), true);
    sheet.set_cell(4, 2, "wide text in column C");
    let mut book = Builder::new();
    book.add_worksheet(sheet);
    let bytes = book.build().unwrap().to_bytes().unwrap();

    for eager in [false, true] {
        let original = reopen(&litchi_ops::open_bytes(bytes.clone()).unwrap(), eager);
        let column = "/Data/col[C]";
        let assignments = || {
            props! { Key::wire("width") => 18.25, Key::wire("hidden") => false, Key::wire("group") => 2,
            Key::wire("collapsed") => true, Key::wire("numfmt") => "0.0000%" }
        };
        let commit = original
            .edit(|edit| edit.set(column, assignments()))
            .unwrap();
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), original.to_bytes().unwrap());
        let file = reopen(commit.file(), eager);
        for neighbour in ["/Data/col[B]", "/Data/col[D]"] {
            assert_eq!(prop(&file, neighbour, "width").as_deref(), Some("12.5"));
            assert_eq!(prop(&file, neighbour, "hidden").as_deref(), Some("true"));
            assert_eq!(prop(&file, neighbour, "numberformat"), None);
        }
        assert_eq!(prop(&file, column, "width").as_deref(), Some("18.25"));
        assert_eq!(prop(&file, column, "hidden"), None);
        assert_eq!(prop(&file, column, "outlineLevel").as_deref(), Some("2"));
        assert_eq!(prop(&file, column, "collapsed").as_deref(), Some("true"));
        assert_eq!(
            prop(&file, column, "numberformat").as_deref(),
            Some("0.0000%")
        );
        let again = file.set(column, assignments()).unwrap();
        assert_eq!(again.to_bytes().unwrap(), file.to_bytes().unwrap());
        let fit = file
            .set(column, props! {Key::wire("autofit")=>true})
            .unwrap();
        assert_eq!(
            prop(&reopen(&fit, eager), column, "width").as_deref(),
            Some("23")
        );
    }
}

#[test]
fn sparse_row_and_column_layout_reopens_but_is_omitted_from_dump() {
    use litchi_ops::{BatchMode, Key, PropValue};
    let row = "/Sheet1/row[3]";
    let col = "/Sheet1/col[XFD]";
    let file = workbook()
        .set("/Sheet1/A5", props! {Key::wire("value")=>"untouched"})
        .unwrap()
        .set(
            col,
            props! {Key::wire("hidden")=>true,Key::wire("width")=>14},
        )
        .unwrap()
        .set(
            row,
            props! {
                Key::wire("height") => "23.5pt",
                Key::wire("outline") => 7,
                Key::wire("hidden") => true,
                Key::wire("collapsed") => true
            },
        )
        .unwrap();
    let file = reopen(&file, false);
    assert_eq!(prop(&file, col, "width").as_deref(), Some("14"));
    assert_eq!(prop(&file, row, "outlineLevel").as_deref(), Some("7"));
    let height = file
        .get(row)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == "height")
        .unwrap()
        .to_string();
    assert_eq!(height, "23.5pt");
    assert_eq!(prop(&file, row, "collapsed").as_deref(), Some("true"));
    assert!(file.text().unwrap().contains("untouched"));
    let dump = file.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    assert!(dump.warnings()[0].message().contains("/sheet[1]"));
    let replayed = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(prop(replayed.file(), row, "outlineLevel"), None);
    assert_eq!(prop(replayed.file(), col, "width"), None);
    assert_eq!(replayed.file().text().unwrap(), file.text().unwrap());
    let cleared = file
        .set(
            row,
            props! {Key::wire("height")=>PropValue::Null, Key::wire("outlineLevel")=>0},
        )
        .unwrap();
    assert_eq!(prop(&cleared, row, "height"), None);
    assert_eq!(prop(&cleared, row, "outlineLevel"), None);
    assert_eq!(prop(&cleared, row, "hidden").as_deref(), Some("true"));
    assert!(
        file.set(row, props! {Key::wire("group")=>3, Key::wire("outline")=>2})
            .is_err()
    );
    assert!(file.set(col, props! {Key::wire("outline")=>8}).is_err());
    assert!(file.set(col, props! {Key::wire("width")=>256}).is_err());
}

#[test]
fn row_layout_does_not_break_up_a_large_cell_replay() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    let build = |formatted| {
        let mut sheet = Worksheet::new("Data");
        for row in 0..3000 {
            sheet.set_cell(row, 0, "value");
            if formatted {
                sheet.set_row_height(row, 20.0);
            }
        }
        let mut book = Builder::new();
        book.add_worksheet(sheet);
        litchi_ops::open_bytes(book.build().unwrap().to_bytes().unwrap()).unwrap()
    };
    let source = build(true);
    let dump = source.dump().unwrap();
    let plain = build(false).dump().unwrap();
    assert!(plain.warnings().is_empty());
    assert_eq!(dump.warnings().len(), 1);
    assert_eq!(dump.items(), plain.items());
    assert_eq!(dump.items().len(), 3002);
    let replay = workbook()
        .batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().text().unwrap(), source.text().unwrap());
}

#[test]
fn workbook_dump_restores_dates_and_calculation_in_one_item() {
    use litchi_ops::Key;
    let source = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsb"
    ))
    .unwrap()
    .set(
        "/",
        props! {
            Key::wire("calc.mode") => "manual",
            Key::wire("calc.iterate") => true,
            Key::wire("calc.iterateCount") => 175,
            Key::wire("calc.iterateDelta") => 0.025,
            Key::wire("calc.fullPrecision") => false
        },
    )
    .unwrap();
    let dump = source.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|item| item.path.as_deref() == Some("/"))
            .count(),
        1
    );
    let replay = workbook()
        .batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .unwrap();
    let reopened = reopen(replay.file(), false);
    for key in [
        "workbook.date1904",
        "calc.mode",
        "calc.iterate",
        "calc.iterateCount",
        "calc.iterateDelta",
        "calc.fullPrecision",
    ] {
        assert_eq!(prop(&reopened, "/", key), prop(&source, "/", key), "{key}");
    }
    for (cell, date) in [("B3", "1904-01-01 00:00:00"), ("B4", "1904-01-02 00:00:00")] {
        assert_eq!(
            prop(&reopened, &format!("/sheet[1]/{cell}"), "display").as_deref(),
            Some(date)
        );
    }
}

#[test]
fn workbook_dump_warns_on_unwritable_calculation_values_and_column_only_layout() {
    use litchi_xlsb::{
        builder::{Builder, Worksheet},
        calc::{Delta, Mode},
    };
    let mut book = Builder::new();
    book.calc_mut()
        .set_mode(Mode::Manual)
        .set_iters(0)
        .set_delta(Delta::new(-1.0).unwrap());
    let mut sheet = Worksheet::new("Data");
    sheet.set_column_width(3, 20.0);
    book.add_worksheet(sheet);
    book.add_worksheet(Worksheet::new("Plain"));
    let source = litchi_ops::open_bytes(book.build().unwrap().to_bytes().unwrap()).unwrap();
    let dump = source.dump().unwrap();
    assert_eq!(dump.warnings().len(), 3);
    for key in ["calc.iterateCount", "calc.iterateDelta"] {
        assert!(
            dump.warnings()
                .iter()
                .any(|warning| warning.property_wire() == Some(key))
        );
    }
    assert!(
        dump.warnings()
            .iter()
            .any(|warning| warning.message().contains("/sheet[1]"))
    );
    let replay = workbook()
        .batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        prop(replay.file(), "/", "calc.mode").as_deref(),
        Some("manual")
    );
}

#[test]
fn workbook_date_and_calculation_edits_keep_other_settings() {
    use litchi_ops::Key;
    let original = workbook();
    let edit = original
        .edit(|tx| {
            tx.set(
                "/",
                props! {
                    Key::wire("workbook.date1904") => true,
                    Key::wire("calc.mode") => "manual",
                    Key::wire("calc.iterate") => true,
                    Key::wire("calc.iterateCount") => 200,
                    Key::wire("calc.iterateDelta") => 0.025,
                    Key::wire("calc.fullPrecision") => false
                },
            )
        })
        .unwrap();
    let restored = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), original.to_bytes().unwrap());
    for eager in [false, true] {
        let file = reopen(edit.file(), eager);
        for (key, value) in [
            ("workbook.date1904", "true"),
            ("calc.mode", "manual"),
            ("calc.iterate", "true"),
            ("calc.iterateCount", "200"),
            ("calc.iterateDelta", "0.025"),
            ("calc.fullPrecision", "false"),
        ] {
            assert_eq!(prop(&file, "/", key).as_deref(), Some(value), "{key}");
        }
        let later = file
            .set("/", props! {Key::wire("calcmode")=>"autoExceptTables"})
            .unwrap();
        assert_eq!(
            prop(&later, "/", "calc.mode").as_deref(),
            Some("autoExceptTables")
        );
        assert_eq!(
            prop(&later, "/", "calc.iterateCount").as_deref(),
            Some("200")
        );
        assert!(
            file.set("/", props! {Key::wire("calc.iterateCount")=>0})
                .is_err()
        );
    }
}

#[test]
fn first_custom_column_format_in_an_excel_workbook() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-metadata.xlsb"
    ))
    .unwrap();
    let column = "/sheet[1]/col[C]";
    let edited = file
        .set(
            column,
            props! { litchi_ops::keys::column::NUMBERFORMAT => "0.0000%" },
        )
        .unwrap();
    assert_eq!(
        prop(&reopen(&edited, false), column, "numberformat").as_deref(),
        Some("0.0000%")
    );
}

#[test]
fn layout_refuses_locked_and_cached_only_sheets() {
    use litchi_ops::Key;
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};

    let locked = workbook()
        .set("/Sheet1", props! {Key::wire("protect") => true})
        .unwrap();
    let mut package = litchi_opc::OpcPackage::from_vec(
        locked.to_bytes().unwrap(),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    let sheet = package.get_part(&uri).unwrap().blob();
    let base = Records::new(sheet, Limits::DEFAULT)
        .map(Result::unwrap)
        .find(|r| r.kind() == kind::SHEET_PROTECTION)
        .unwrap();
    let mut iso = 100_000u32.to_le_bytes().to_vec();
    iso.extend_from_slice(&base.payload()[2..]);
    iso.extend_from_slice(&[1, 0, 0, 0, 42, 1, 0, 0, 0, 43]);
    Encoder::new(&mut iso, Limits::DEFAULT)
        .write_wide_string("SHA-512")
        .unwrap();
    let mut bytes = sheet[..base.offset()].to_vec();
    Encoder::new(&mut bytes, Limits::DEFAULT)
        .write_record(kind::SHEET_PROTECTION_ISO, &iso)
        .unwrap();
    bytes.extend_from_slice(&sheet[base.offset()..]);
    package.get_part_mut(&uri).unwrap().set_blob(bytes);
    let strong =
        litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&package).unwrap()).unwrap();
    for file in [locked, strong] {
        for (path, key, what) in [
            ("/Sheet1/col[C]", "width", "column index 2"),
            ("/Sheet1/row[2]", "height", "row index 1"),
        ] {
            let error = file.set(path, props! {Key::wire(key) => 20}).unwrap_err();
            assert_eq!(error.code(), Code::DocumentProtected);
            assert_eq!(
                error.message(),
                format!("cannot edit {what} on sheet 'Sheet1': the worksheet is protected")
            );
        }
    }
    let cached = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/pivot-cache-ac-prefixed.xlsb"
    ))
    .unwrap();
    for path in ["/sheet[1]/row[1]", "/sheet[1]/col[A]"] {
        let error = cached
            .set(path, props! {Key::wire("hidden")=>true})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains("cached"), "{error:?}");
    }
}

#[test]
fn layout_errors_identify_the_property_or_selector() {
    use litchi_ops::Key;
    let file = workbook()
        .set("/Sheet1/row[2]", props! {Key::wire("height")=>"20pt"})
        .unwrap();
    for path in ["/Sheet1/row[2]", "/Sheet1/col[A]"] {
        let error = file
            .set(path, props! {Key::wire("hidde")=>true})
            .unwrap_err();
        assert_eq!(error.property_wire(), Some("hidde"));
    }
    let error = file
        .set("/Sheet1/row[height>1]", props! {Key::wire("hidden")=>true})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(error.message().contains("single row or column path"));
}

#[test]
fn unchanged_width_keeps_the_best_fit_span() {
    use litchi_ops::Key;
    use litchi_xlsb::builder::{Builder, ColumnSpan, Worksheet};
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_column_span_with(
        0,
        3,
        ColumnSpan {
            width: Some(17.5),
            best_fit: true,
            ..Default::default()
        },
    );
    let mut writer = Builder::new();
    writer.add_worksheet(sheet);
    let file = litchi_ops::open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    let commit = file
        .edit(|edit| edit.set("/Sheet1/col[B]", props! {Key::wire("width")=>17.5}))
        .unwrap();
    assert!(commit.patch().is_noop());
    assert_eq!(commit.file().to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn autofit_counts_wide_characters_and_limits_the_longest_line() {
    use litchi_ops::Key;
    let col = "/Sheet1/col[C]";
    for (text, expected) in [
        ("short\n日本語の長いテキストです", "26"),
        ("界Aﾊ☕", "8"),
        ("漢".repeat(150).as_str(), "255"),
    ] {
        let file = workbook()
            .set("/Sheet1/C1", props! {Key::wire("value") => text})
            .unwrap()
            .set(col, props! {Key::wire("autofit") => true})
            .unwrap();
        assert_eq!(prop(&file, col, "width").as_deref(), Some(expected));
    }
}

#[test]
fn malformed_number_formats_are_rejected_only_for_columns() {
    use litchi_ops::Key;
    let col = "/Sheet1/col[C]";
    let file = workbook();
    for code in [
        "[Bad",
        "0]",
        "[[Red]]0",
        "0;0;0;0;0",
        "0\"text",
        "0*",
        "0_",
        "0\\",
    ] {
        let error = file
            .set(col, props! {Key::wire("numberformat") => code})
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{code}: {error:?}");
    }
    let code = r#"[Red]0.00;0";[";0;@"#;
    let changed = file
        .set(col, props! {Key::wire("numberformat") => code})
        .unwrap();
    assert_eq!(prop(&changed, col, "numberformat").as_deref(), Some(code));
    file.set("/Sheet1/C1", props! {Key::wire("numberformat") => "[Bad"})
        .unwrap();
}
