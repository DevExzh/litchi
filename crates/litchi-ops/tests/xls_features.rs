//! XLS worksheet features through the unified API: notes,
//! hyperlinks, pictures, shapes, conditional formats, data validations, the
//! auto-filter and page breaks, each added, read back on both owners, set,
//! queried and removed, with the XLSX vocabulary.
#![cfg(feature = "xls")]

use litchi_core::FileFormat;
use litchi_ops::{Code, File, NewNode, OpenOptions, SourceMode, props};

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

/// The Workbook stream: what the editor keeps exact (the compound file
/// around it is re-rendered by every XLS write).
fn stream(file: &File) -> Vec<u8> {
    let bytes = file.to_bytes().unwrap();
    let mut ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(bytes),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    ole.open_stream(&["Workbook"]).unwrap()
}

fn workbook() -> File {
    litchi_ops::create(FileFormat::Xls).unwrap()
}

fn fixture(name: &str) -> File {
    litchi_ops::open(format!(
        "{}/../../test-data/ole/xls/{name}",
        env!("CARGO_MANIFEST_DIR")
    ))
    .unwrap()
}

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";

#[test]
fn notes_add_get_set_remove() {
    let file = workbook();
    let before = stream(&file);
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
    assert_eq!(stream(&file), before);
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
        assert_eq!(stream(&removed), before);
    }
    let duplicate_target = added
        .file
        .set(
            "/Sheet1/comment[2]",
            props! { litchi_ops::Key::wire("ref") => "A1" },
        )
        .unwrap_err();
    assert_eq!(duplicate_target.code(), Code::InvalidValue);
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
                .prop(litchi_ops::Key::wire("line"), "C00000:2")
                .prop(litchi_ops::Key::wire("text"), "rect")
                .prop(litchi_ops::Key::wire("rotation"), 30),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let picture = "/Sheet1/picture[1]";
        assert_eq!(prop(&file, picture, "alt").as_deref(), Some("Logo"));
        assert_eq!(prop(&file, picture, "name").as_deref(), Some("Picture 1"));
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
        assert_eq!(prop(&file, shape, "line").as_deref(), Some("#C00000:2"));
        assert_eq!(prop(&file, shape, "rotation").as_deref(), Some("30"));
        assert_eq!(file.query("shape").unwrap().count(), 1);
        assert_eq!(file.query("picture").unwrap().count(), 1);
    }
    let file = file
        .set(
            "/Sheet1/picture[1]",
            props! { litchi_ops::Key::wire("x") => 5, litchi_ops::Key::wire("alt") => "Mark", litchi_ops::Key::wire("flip") => "h" },
        )
        .unwrap();
    assert_eq!(prop(&file, "/Sheet1/picture[1]", "x").as_deref(), Some("5"));
    assert_eq!(
        prop(&file, "/Sheet1/picture[1]", "alt").as_deref(),
        Some("Mark")
    );
    assert_eq!(
        prop(&file, "/Sheet1/picture[1]", "flip").as_deref(),
        Some("h")
    );
    let file = file
        .remove("/Sheet1/picture[1]")
        .unwrap()
        .remove("/Sheet1/shape[1]")
        .unwrap();
    assert_eq!(file.query("picture").unwrap().count(), 0);
    assert_eq!(file.query("shape").unwrap().count(), 0);
    assert_eq!(stream(&file), stream(&workbook()));
    // Shape text formatting and drawing effects are typed gaps.
    for (key, value) in [("bold", "true"), ("font", "Georgia"), ("shadow", "000000")] {
        let error = workbook()
            .add(
                "/Sheet1",
                NewNode::wire("shape")
                    .prop(litchi_ops::Key::wire("text"), "x")
                    .prop(litchi_ops::Key::wire(key), value),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key}");
    }
    // Drawings are anchored to cells.
    let error = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("shape").prop(litchi_ops::Key::wire("width"), "2in"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn conditional_formats_of_every_kind() {
    let rules: &[&[(&str, &str)]] = &[
        &[
            ("type", "cellIs"),
            ("operator", "between"),
            ("value", "50"),
            ("value2", "70"),
            ("fill", "FFFF00"),
        ],
        &[
            ("type", "containsText"),
            ("text", "error"),
            ("fill", "FF0000"),
        ],
        &[("type", "notContains"), ("text", "error")],
        &[("type", "beginsWith"), ("text", "B")],
        &[("type", "endsWith"), ("text", "E")],
        &[("type", "top10"), ("rank", "3"), ("fill", "00FF00")],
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
            ("formula", "MOD(A2,2)=1"),
            ("fill", "CCFFFF"),
        ],
        &[("type", "duplicateValues"), ("fill", "FF0000")],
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
            Some("#FFFF00")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[2]", "text").as_deref(),
            Some("error")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[2]", "type").as_deref(),
            Some("containsText")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[3]", "type").as_deref(),
            Some("notContainsText")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[6]", "type").as_deref(),
            Some("topN")
        );
        assert_eq!(prop(&file, "/Sheet1/cf[6]", "rank").as_deref(), Some("3"));
        assert_eq!(
            prop(&file, "/Sheet1/cf[7]", "percent").as_deref(),
            Some("true")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[8]", "bottom").as_deref(),
            Some("true")
        );
        assert_eq!(prop(&file, "/Sheet1/cf[9]", "stdDev").as_deref(), Some("1"));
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
            prop(&file, "/Sheet1/cf[12]", "midpoint").as_deref(),
            Some("50")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[13]", "iconset").as_deref(),
            Some("3Arrows")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[13]", "reverse").as_deref(),
            Some("true")
        );
        // The renderer parenthesizes every binary operation, as XLSB reads.
        assert_eq!(
            prop(&file, "/Sheet1/cf[14]", "formula").as_deref(),
            Some("(MOD(A2,2)=1)")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[15]", "type").as_deref(),
            Some("duplicateValues")
        );
        assert_eq!(
            prop(&file, "/Sheet1/cf[16]", "type").as_deref(),
            Some("uniqueValues")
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
            prop(&file, "/Sheet1/cf[18]", "type").as_deref(),
            Some("containsBlanks")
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
    let file = file
        .set(
            "/Sheet1/cf[2]",
            props! { litchi_ops::Key::wire("ref") => "D1:D3" },
        )
        .unwrap();
    assert_eq!(
        prop(&file, "/Sheet1/cf[2]", "ref").as_deref(),
        Some("D1:D3")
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
    // A formatting color outside the workbook palette is refused.
    let error = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("cf")
                .prop(litchi_ops::Key::wire("type"), "cellIs")
                .prop(litchi_ops::Key::wire("value"), "1")
                .prop(litchi_ops::Key::wire("fill"), "FFEB9C"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn moving_a_validation_keeps_both_formula_targets() {
    use litchi_ops::Key;
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("validation")
                .prop(Key::wire("type"), "whole")
                .prop(Key::wire("ref"), "D5:D10")
                .prop(Key::wire("operator"), "between")
                .prop(Key::wire("formula1"), "A$1")
                .prop(Key::wire("formula2"), "SUM($B2:C3)"),
        )
        .unwrap()
        .file;
    let path = "/Sheet1/validation[1]";
    for range in ["A1", "IV65536"] {
        let moved = file.set(path, props! {Key::wire("range")=>range}).unwrap();
        for key in ["formula1", "formula2"] {
            assert_eq!(prop(&moved, path, key), prop(&file, path, key));
        }
    }
}

#[test]
fn a_validation_of_a_deleted_area_moves() {
    use litchi_ops::Key;
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/poi/test-data/spreadsheet/50939.xls").to_vec(),
    )
    .unwrap();
    let path = "/sheet[1]/dataValidation[2]";
    let moved = file.set(path, props! {Key::wire("ref")=>"Z40"}).unwrap();
    let saved = litchi_ops::open_bytes(moved.to_bytes().unwrap()).unwrap();
    assert_eq!(prop(&saved, path, "ref").as_deref(), Some("Z40"));
    assert_eq!(
        prop(&saved, path, "formula1"),
        prop(&file, path, "formula1")
    );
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
            prop(&file, "/Sheet1/dataValidation[2]", "formula2").as_deref(),
            Some("100")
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
    let error = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("autofilter")
                .prop(litchi_ops::Key::wire("range"), "A1:B5")
                .prop(litchi_ops::Key::wire("criteria0.dynamic"), "today"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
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
                .prop(litchi_ops::Key::wire("fill"), "FF0000"),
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
            NewNode::wire("comment")
                .prop(litchi_ops::Key::wire("ref"), "C3")
                .prop(litchi_ops::Key::wire("text"), "x"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("shape").prop(litchi_ops::Key::wire("text"), "box"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("rowbreak").prop(litchi_ops::Key::wire("row"), 5),
        )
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
            props! { litchi_ops::Key::wire("value") => "Repo" },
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
fn fixture_features_read_and_keep_their_records() {
    let file = fixture("SimpleWithComments.xls");
    assert_eq!(file.query("comment").unwrap().count(), 3);
    let file = fixture("SimpleWithImages.xls");
    assert_eq!(file.query("picture").unwrap().count(), 4);
    assert_eq!(
        prop(&file, "/sheet[1]/picture[1]", "contentType").as_deref(),
        Some("image/jpeg")
    );
    let file = fixture("SimpleWithAutofilter.xls");
    assert_eq!(
        prop(&file, "/sheet[1]/autofilter", "range").as_deref(),
        Some("A1:B4")
    );
    let file = fixture("WithConditionalFormatting.xls");
    assert!(file.query("cf").unwrap().count() > 0);
    let file = fixture("WithHyperlink.xls");
    assert!(file.query("hyperlink").unwrap().count() > 0);
    // An add and a remove keep the Workbook stream byte for byte.
    let before = stream(&file);
    let changed = file
        .add(
            "/sheet[1]",
            NewNode::wire("rowbreak").prop(litchi_ops::Key::wire("row"), 4),
        )
        .unwrap()
        .file
        .remove("/sheet[1]/rowbreak[1]")
        .unwrap();
    assert_eq!(stream(&changed), before);
}

#[test]
fn changing_a_validation_prompt_preserves_operand_tokens() {
    let input = include_bytes!("../../../test-data/biff8/ordinary-validation-operands.xls");
    let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
    let edited = file
        .set(
            "/Data/validation[1]",
            props! { litchi_ops::Key::wire("prompt") => "Enter the amount" },
        )
        .unwrap();
    let tokens = |bytes: &[u8]| {
        let package = litchi_xls::Package::from_bytes(bytes).unwrap();
        let rule = &package
            .reader_ref()
            .unwrap()
            .xls_worksheet(0)
            .unwrap()
            .data_validations()[0];
        (
            rule.formula1().unwrap().tokens().to_vec(),
            rule.formula2().unwrap().tokens().to_vec(),
        )
    };
    let (lower, upper) = tokens(input);
    assert_eq!(
        tokens(&edited.to_bytes().unwrap()),
        (lower.clone(), upper.clone())
    );
    let fields = [
        [0xa5, 0x73].as_slice(),
        lower.as_slice(),
        &[9, 0, 0x12, 0x34],
        upper.as_slice(),
    ]
    .concat();
    assert!(
        stream(&edited)
            .windows(fields.len())
            .any(|window| window == fields)
    );
    let edited = edited
        .set(
            "/Data/validation[1]",
            props! { litchi_ops::Key::wire("formula1") => "C5+18" },
        )
        .unwrap();
    assert_eq!(tokens(&edited.to_bytes().unwrap()).1, tokens(input).1);
}

#[test]
fn data_bar_threshold_requires_absolute_reference_axes() {
    let file = workbook();
    for operand in ["C5", "$C5", "C$5"] {
        let result = file.add(
            "/Sheet1",
            NewNode::wire("databar")
                .prop(litchi_ops::Key::wire("ref"), "D6:E8")
                .prop(litchi_ops::Key::wire("min"), format!("formula:{operand}")),
        );
        assert!(result.is_err(), "{operand}");
    }
    file.add(
        "/Sheet1",
        NewNode::wire("databar")
            .prop(litchi_ops::Key::wire("ref"), "D6:E8")
            .prop(litchi_ops::Key::wire("min"), "formula:$C$5"),
    )
    .unwrap();
}

#[test]
fn moving_a_validation_compiles_each_supplied_operand_at_the_destination() {
    let input = include_bytes!("../../../test-data/biff8/ordinary-validation-operands.xls");
    let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
    let original = litchi_xls::Package::from_bytes(input).unwrap();
    let sheet = original.reader_ref().unwrap().xls_worksheet(0).unwrap();
    let original = &sheet.data_validations()[0];
    for (key, text, first) in [
        ("formula1", "(C5+12)", true),
        ("formula2", "($B6+25)", false),
    ] {
        let edited = file
            .set(
                "/Data/validation[1]",
                props! {
                    litchi_ops::Key::wire("ref") => "H8:H9",
                    litchi_ops::Key::wire(key) => text
                },
            )
            .unwrap();
        let package = litchi_xls::Package::from_bytes(&edited.to_bytes().unwrap()).unwrap();
        let rule = &package
            .reader_ref()
            .unwrap()
            .xls_worksheet(0)
            .unwrap()
            .data_validations()[0];
        let (changed, untouched, before) = if first {
            (rule.formula1(), rule.formula2(), original.formula2())
        } else {
            (rule.formula2(), rule.formula1(), original.formula1())
        };
        // The other operand still names the same cells, so the relative
        // coordinates change when its origin moves to H8.
        let untouched = untouched.unwrap();
        let before = before.unwrap();
        assert_eq!(untouched.rendered(), before.rendered());
        assert_eq!(untouched.tokens()[0], before.tokens()[0]);
        assert_eq!(
            changed
                .unwrap()
                .rendered()
                .unwrap()
                .replace(['(', ')', '='], ""),
            text.replace(['(', ')'], "")
        );
    }
}

#[test]
fn an_implicit_prefix_uses_the_cell_font() {
    let file = fixture("ConditionalFormattingSamples.xls");
    let path = "/sheet[1]/B5/run[2]";
    assert_eq!(prop(&file, path, "text").as_deref(), Some("Worksheet"));
    assert_eq!(prop(&file, path, "bold").as_deref(), Some("true"));
    assert_eq!(
        prop(&file, "/sheet[1]/B5/run[3]", "text").as_deref(),
        Some(" column.")
    );
}

#[test]
fn shared_string_runs_keep_their_cell_and_font_identity() {
    use litchi_ops::{Key, Placement, PropValue};
    let mut builder = litchi_xls::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    for col in 0..2 {
        builder.write_string(data, 0, col, "😀").unwrap();
    }
    let file = litchi_ops::open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let before = file.to_bytes().unwrap();
    let run = NewNode::wire("run")
        .prop(Key::wire("text"), "x")
        .prop(Key::wire("bold"), true)
        .prop(Key::wire("italic"), true)
        .prop(Key::wire("font"), "Liberation Serif")
        .prop(Key::wire("size"), "14pt")
        .prop(Key::wire("color"), "#FF0000")
        .prop(Key::wire("superscript"), true);
    let added = file.add("/Data/A1", run).unwrap();
    assert_eq!(file.to_bytes().unwrap(), before);
    assert_eq!(added.path.to_string(), "/sheet[1]/A1/run[2]");
    let saved = added.file.to_bytes().unwrap();
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("runs.xls");
    std::fs::write(&path, &saved).unwrap();
    for file in [reopen(&added.file, true), litchi_ops::open(&path).unwrap()] {
        let second = "/Data/A1/r[2]";
        assert_eq!(
            file.get(second).unwrap().view().path().to_string(),
            added.path.to_string()
        );
        assert_eq!(file.query("run").unwrap().count(), 2);
        assert_eq!(
            file.get("/Data/B1/run[1]").unwrap_err().code(),
            Code::PathNotFound
        );
        for (key, want) in [
            ("text", "x"),
            ("bold", "true"),
            ("italic", "true"),
            ("font", "Liberation Serif"),
            ("size", "14pt"),
            ("color", "#FF0000"),
            ("superscript", "true"),
        ] {
            assert_eq!(prop(&file, second, key).as_deref(), Some(want), "{key}");
        }
        assert_eq!(file.to_bytes().unwrap(), saved);
        let set = file
            .set(
                second,
                props! {Key::wire("subscript")=>true, Key::wire("italic")=>PropValue::Null},
            )
            .unwrap();
        assert_eq!(prop(&set, second, "superscript"), None);
        assert_eq!(prop(&set, second, "italic"), None);
        assert_eq!(prop(&set, second, "subscript").as_deref(), Some("true"));
        assert_eq!(prop(&set, second, "bold").as_deref(), Some("true"));
        let inserted = set
            .add(
                "/Data/A1",
                NewNode::wire("r")
                    .at(Placement::Start)
                    .prop(Key::wire("text"), "a"),
            )
            .unwrap()
            .file;
        let edited = inserted
            .set("/Data/A1/run[1]", props! {Key::wire("text")=>"水😀"})
            .unwrap();
        assert_eq!(
            prop(&edited, "/Data/A1/run[3]", "text").as_deref(),
            Some("x")
        );
        let plain = edited
            .remove("/Data/A1/run[3]")
            .unwrap()
            .remove("/Data/A1/run[1]")
            .unwrap();
        assert_eq!(plain.query("run").unwrap().count(), 0);
        assert_eq!(
            plain
                .get("/Data/A1")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("😀")
        );
    }
}

#[test]
fn run_on_empty_cell_and_invalid_edits() {
    use litchi_ops::Key;
    let path = "/Sheet1/C4/run[1]";
    let file = workbook()
        .add(
            "/Sheet1/C4",
            NewNode::wire("run")
                .prop(Key::wire("text"), "漢".repeat(5000))
                .prop(Key::wire("bold"), true),
        )
        .unwrap()
        .file;
    let original = file.to_bytes().unwrap();
    assert_eq!(prop(&file, path, "text").unwrap(), "漢".repeat(5000));
    assert_eq!(
        file.set(path, props! {Key::wire("font.bold")=>true})
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
    assert!(
        file.set(
            path,
            props! {Key::wire("subscript")=>true,Key::wire("superscript")=>true}
        )
        .is_err()
    );
    assert!(file.set(path, props! {Key::wire("text")=>""}).is_err());
    assert!(
        file.set(path, props! {Key::wire("size")=>"12.01pt"})
            .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), original);
    let empty = file.remove(path).unwrap();
    assert_eq!(
        empty
            .get("/Sheet1/C4")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("")
    );
}

#[test]
fn surrogate_split_is_dropped_on_read_and_refused_on_edit() {
    use litchi_ops::Key;
    let path = "/Sheet1/A1";
    let mut file = workbook()
        .set(path, props! {Key::wire("value") => "x"})
        .unwrap();
    for (text, flag) in [("😀😀", "bold"), ("y", "italic")] {
        file = file
            .add(
                path,
                NewNode::wire("run")
                    .prop(Key::wire("text"), text)
                    .prop(Key::wire(flag), true),
            )
            .unwrap()
            .file;
    }
    let mut bytes = file.to_bytes().unwrap();
    // Move the last marker from after both emoji to inside the first one.
    let markers = [0, 0, 0, 0, 1, 0, 1, 0, 5, 0, 2, 0];
    let pos = bytes
        .windows(markers.len())
        .position(|window| window == markers)
        .unwrap();
    bytes[pos + 8] = 2;
    let dir = tempfile::tempdir().unwrap();
    let disk = dir.path().join("surrogate.xls");
    std::fs::write(&disk, &bytes).unwrap();
    for file in [
        litchi_ops::open(&disk).unwrap(),
        litchi_ops::open_bytes_with(
            bytes.clone(),
            &OpenOptions::new().source_mode(SourceMode::Eager),
        )
        .unwrap(),
    ] {
        let cell = file.get(path).unwrap();
        assert_eq!(cell.view().child_count().unwrap(), Some(2));
        assert_eq!(cell.view().text().unwrap().as_deref(), Some("x😀😀y"));
        assert_eq!(
            prop(&file, "/Sheet1/A1/run[2]", "text").as_deref(),
            Some("😀😀y")
        );
        assert_eq!(file.query("run").unwrap().count(), 2);
        let error = file
            .set("/Sheet1/A1/run[1]", props! {Key::wire("text")=>"a"})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains("surrogate pair"));
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn inline_text_run_refusal_identifies_the_storage() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/biff8/inline-rich.xls"
    ))
    .unwrap();
    let err = file
        .add(
            "/sheet[1]/A1",
            NewNode::wire("run").prop(litchi_ops::Key::wire("text"), "more"),
        )
        .unwrap_err();
    assert!(err.message().contains("inline"), "{}", err.message());
}

#[path = "xls_features/picture.rs"]
mod picture;

#[path = "xls_features/rule_formula.rs"]
mod rule_formula;
