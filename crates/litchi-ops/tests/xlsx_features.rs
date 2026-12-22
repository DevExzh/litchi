//! XLSX worksheet features through the unified API: notes,
//! hyperlinks, pictures, shapes, conditional formats, data validations, the
//! auto-filter and page breaks, each added, read back on both owners, set,
//! queried and removed.
#![cfg(feature = "xlsx")]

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
    litchi_ops::create(FileFormat::Xlsx).unwrap()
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
fn note_fonts_and_rich_runs() {
    // `font.*` writes one formatted run, `runs` a rich note.
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("comment")
                .prop(litchi_ops::Key::wire("ref"), "B2")
                .prop(litchi_ops::Key::wire("text"), "Bold red")
                .prop(litchi_ops::Key::wire("font.bold"), true)
                .prop(litchi_ops::Key::wire("font.color"), "FF0000")
                .prop(litchi_ops::Key::wire("font.size"), "12pt"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("comment").prop(litchi_ops::Key::wire("ref"), "C3").prop(
                litchi_ops::Key::wire("runs"),
                r#"[{"text":"Alice:","bold":true,"color":"0000FF"},{"text":" check","italic":true,"underline":"double","superscript":true}]"#,
            ),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let get = |path: &str, key: &str| prop(&file, path, key);
        assert_eq!(
            get("/Sheet1/comment[1]", "text").as_deref(),
            Some("Bold red")
        );
        assert_eq!(
            get("/Sheet1/comment[1]", "font.bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            get("/Sheet1/comment[1]", "font.color").as_deref(),
            Some("#FF0000")
        );
        assert!(get("/Sheet1/comment[1]", "font.size").is_some());
        // Excel's note typeface is not reported.
        assert_eq!(get("/Sheet1/comment[1]", "font.name"), None);
        assert_eq!(get("/Sheet1/comment[1]", "runs"), None);
        assert_eq!(
            get("/Sheet1/comment[2]", "text").as_deref(),
            Some("Alice: check")
        );
        let runs = get("/Sheet1/comment[2]", "runs").unwrap();
        // JSON object ordering depends on serde_json's feature set; the
        // stored text and formatting values are the public contract.
        let runs: serde_json::Value = serde_json::from_str(&runs).unwrap();
        assert_eq!(runs.as_array().unwrap().len(), 2);
        assert_eq!(runs[0]["text"], "Alice:");
        assert_eq!(runs[0]["bold"], true);
        assert_eq!(runs[0]["color"], "#0000FF");
        assert_eq!(runs[1]["text"], " check");
        assert_eq!(runs[1]["italic"], true);
        assert_eq!(runs[1]["underline"], "double");
        assert_eq!(runs[1]["superscript"], true);
        assert_eq!(get("/Sheet1/comment[2]", "font.bold"), None);
        // `font.*` alone keeps the text and rebuilds one run.
        let edited = file
            .set(
                "/Sheet1/comment[2]",
                props! { litchi_ops::Key::wire("font.italic") => true },
            )
            .unwrap();
        assert_eq!(
            prop(&edited, "/Sheet1/comment[2]", "text").as_deref(),
            Some("Alice: check")
        );
        assert_eq!(
            prop(&edited, "/Sheet1/comment[2]", "font.italic").as_deref(),
            Some("true")
        );
        assert_eq!(prop(&edited, "/Sheet1/comment[2]", "runs"), None);
        // Moving a rich note keeps its runs; an equal set is an exact no-op.
        let moved = file
            .set(
                "/Sheet1/comment[2]",
                props! { litchi_ops::Key::wire("ref") => "D9" },
            )
            .unwrap();
        assert!(prop(&moved, "/Sheet1/comment[2]", "runs").is_some());
        let same = file
            .set(
                "/Sheet1/comment[2]",
                props! { litchi_ops::Key::wire("author") => "Author" },
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        // A new text alone writes plain text.
        let plain = file
            .set(
                "/Sheet1/comment[1]",
                props! { litchi_ops::Key::wire("text") => "plain" },
            )
            .unwrap();
        assert_eq!(prop(&plain, "/Sheet1/comment[1]", "font.bold"), None);
    }
    for bad in ["not json", "{}", "[1, 2]"] {
        let error = workbook()
            .add(
                "/Sheet1",
                NewNode::wire("comment")
                    .prop(litchi_ops::Key::wire("ref"), "A1")
                    .prop(litchi_ops::Key::wire("runs"), bad),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{bad}");
    }
}

#[test]
fn hyperlinks_as_elements_and_cell_properties() {
    let file = workbook()
        .set(
            "/Sheet1/A9",
            props! { litchi_ops::Key::wire("value") => "Repo", litchi_ops::Key::wire("link") => "https://example.com/", litchi_ops::Key::wire("tooltip") => "Open" },
        )
        .unwrap();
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
        assert_eq!(
            file.get("/Sheet1/A9")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Repo")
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
    let file = file
        .set(
            "/Sheet1/A9",
            props! { litchi_ops::Key::wire("link") => "none" },
        )
        .unwrap();
    assert_eq!(file.query("hyperlink").unwrap().count(), 1);
    let file = file.remove("/Sheet1/hyperlink[1]").unwrap();
    assert_eq!(file.query("hyperlink").unwrap().count(), 0);
    let error = workbook()
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("link") => "javascript:alert(1)" },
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
        assert_eq!(prop(&file, "/Sheet1", "rowBreaks").as_deref(), Some("20"));
        assert_eq!(prop(&file, "/Sheet1", "colBreaks").as_deref(), Some("3"));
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
fn sheet_auto_filter_and_shape_styling() {
    let file = workbook()
        .set(
            "/Sheet1",
            props! { litchi_ops::Key::wire("autoFilter") => "A1:B5", litchi_ops::Key::wire("name") => "Data" },
        )
        .unwrap();
    assert_eq!(
        prop(&file, "/Data/autofilter", "range").as_deref(),
        Some("A1:B5")
    );
    let file = file
        .set(
            "/Data",
            props! { litchi_ops::Key::wire("autoFilter") => "none" },
        )
        .unwrap();
    assert_eq!(file.query("autofilter").unwrap().count(), 0);
    let file = file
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
fn sheet_auto_filter_snapshot_limit_covers_native_patch() {
    let original = workbook();
    let probe = original
        .edit(|transaction| {
            transaction.set(
                "/Sheet1",
                props! { litchi_ops::Key::wire("autoFilter") => "A1:B5" },
            )
        })
        .unwrap();
    let charge = probe.diagnostics().snapshot_bytes();
    assert!(charge > 0);

    let strict = SemanticLimits::builder()
        .max_snapshot_bytes(charge - 1)
        .unwrap()
        .build()
        .unwrap();
    let error = original
        .edit_with_options(EditOptions::new().semantic_limits(strict), |transaction| {
            transaction.set(
                "/Sheet1",
                props! { litchi_ops::Key::wire("autoFilter") => "A1:B5" },
            )
        })
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);

    let exact = SemanticLimits::builder()
        .max_snapshot_bytes(charge)
        .unwrap()
        .build()
        .unwrap();
    let committed = original
        .edit_with_options(EditOptions::new().semantic_limits(exact), |transaction| {
            transaction.set(
                "/Sheet1",
                props! { litchi_ops::Key::wire("autoFilter") => "A1:B5" },
            )
        })
        .unwrap();
    assert_eq!(
        prop(committed.file(), "/Sheet1/autofilter", "range").as_deref(),
        Some("A1:B5")
    );
}

#[test]
fn combined_sheet_rename_shrinking_and_auto_filter_snapshot_limit_is_exact() {
    let original = workbook();
    let probe = original
        .edit(|transaction| {
            transaction.set(
                "/Sheet1",
                props! { litchi_ops::Key::wire("name") => "Data", litchi_ops::Key::wire("autoFilter") => "A1:B5" },
            )
        })
        .unwrap();
    let charge = probe.diagnostics().snapshot_bytes();
    assert!(charge > 0);

    let strict = SemanticLimits::builder()
        .max_snapshot_bytes(charge - 1)
        .unwrap()
        .build()
        .unwrap();
    let error = original
        .edit_with_options(EditOptions::new().semantic_limits(strict), |transaction| {
            transaction.set(
                "/Sheet1",
                props! { litchi_ops::Key::wire("name") => "Data", litchi_ops::Key::wire("autoFilter") => "A1:B5" },
            )
        })
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);

    let exact = SemanticLimits::builder()
        .max_snapshot_bytes(charge)
        .unwrap()
        .build()
        .unwrap();
    let committed = original
        .edit_with_options(EditOptions::new().semantic_limits(exact), |transaction| {
            transaction.set(
                "/Sheet1",
                props! { litchi_ops::Key::wire("name") => "Data", litchi_ops::Key::wire("autoFilter") => "A1:B5" },
            )
        })
        .unwrap();
    assert_eq!(
        prop(committed.file(), "/Data/autofilter", "range").as_deref(),
        Some("A1:B5")
    );
}

#[test]
fn combined_sheet_rename_expanding_and_auto_filter_snapshot_limit_is_exact() {
    let original = workbook();
    let probe = original
        .edit(|transaction| {
            transaction.set(
                "/Sheet1",
                props! { litchi_ops::Key::wire("name") => "FilteredDataSheet", litchi_ops::Key::wire("autoFilter") => "A1:B5" },
            )
        })
        .unwrap();
    let charge = probe.diagnostics().snapshot_bytes();
    assert!(charge > 0);

    let strict = SemanticLimits::builder()
        .max_snapshot_bytes(charge - 1)
        .unwrap()
        .build()
        .unwrap();
    let error = original
        .edit_with_options(EditOptions::new().semantic_limits(strict), |transaction| {
            transaction.set(
                "/Sheet1",
                props! { litchi_ops::Key::wire("name") => "FilteredDataSheet", litchi_ops::Key::wire("autoFilter") => "A1:B5" },
            )
        })
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);

    let exact = SemanticLimits::builder()
        .max_snapshot_bytes(charge)
        .unwrap()
        .build()
        .unwrap();
    let committed = original
        .edit_with_options(EditOptions::new().semantic_limits(exact), |transaction| {
            transaction.set(
                "/Sheet1",
                props! { litchi_ops::Key::wire("name") => "FilteredDataSheet", litchi_ops::Key::wire("autoFilter") => "A1:B5" },
            )
        })
        .unwrap();
    assert_eq!(
        prop(committed.file(), "/FilteredDataSheet/autofilter", "range").as_deref(),
        Some("A1:B5")
    );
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
        .set(
            "/Sheet1/D4",
            props! { litchi_ops::Key::wire("value") => "Repo", litchi_ops::Key::wire("link") => "https://example.test/", litchi_ops::Key::wire("font.bold") => true },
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
fn hyperlinks_on_a_new_sheet_add_set_and_remove() {
    let file = workbook()
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Links ✓"),
        )
        .unwrap()
        .file
        .set(
            "/Links ✓/A1",
            props! { litchi_ops::Key::wire("value") => "Repo", litchi_ops::Key::wire("link") => "https://example.com/仓库", litchi_ops::Key::wire("tooltip") => "打开" },
        )
        .unwrap()
        .add(
            "/Links ✓",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("ref"), "B2:C3")
                .prop(litchi_ops::Key::wire("location"), "Sheet1!A1")
                .prop(litchi_ops::Key::wire("display"), "Top"),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(file.query("hyperlink").unwrap().count(), 2);
        assert_eq!(
            prop(&file, "/Links ✓/hyperlink[1]", "url").as_deref(),
            Some("https://example.com/仓库")
        );
        assert_eq!(
            prop(&file, "/Links ✓/hyperlink[1]", "tooltip").as_deref(),
            Some("打开")
        );
        assert_eq!(
            prop(&file, "/Links ✓/hyperlink[2]", "ref").as_deref(),
            Some("B2:C3")
        );
        assert_eq!(
            prop(&file, "/Links ✓/hyperlink[2]", "display").as_deref(),
            Some("Top")
        );
    }
    let file = file
        .set(
            "/Links ✓/hyperlink[1]",
            props! { litchi_ops::Key::wire("url") => "https://example.com/new" },
        )
        .unwrap();
    let file = reopen(&file, false);
    assert_eq!(
        prop(&file, "/Links ✓/hyperlink[1]", "url").as_deref(),
        Some("https://example.com/new")
    );
    let file = file.remove("/Links ✓/hyperlink[1]").unwrap();
    let file = file.remove("/Links ✓/hyperlink[1]").unwrap();
    assert_eq!(reopen(&file, true).query("hyperlink").unwrap().count(), 0);
}

#[test]
fn a_transaction_adds_a_sheet_and_links_it() {
    let file = workbook();
    let commit = file
        .edit(|transaction| {
            let added = transaction.add(
                "/",
                NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Data"),
            )?;
            transaction.add(
                &added,
                NewNode::wire("hyperlink")
                    .prop(litchi_ops::Key::wire("ref"), "A1")
                    .prop(litchi_ops::Key::wire("url"), "https://example.com/data"),
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let file = reopen(commit.file(), true);
    assert_eq!(
        prop(&file, "/Data/hyperlink[1]", "url").as_deref(),
        Some("https://example.com/data")
    );
}

#[test]
fn a_new_cell_link_replaces_the_hyperlink_and_none_is_a_no_op_without_one() {
    let file = workbook()
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("link") => "https://a.test/", litchi_ops::Key::wire("tooltip") => "A" },
        )
        .unwrap()
        .set("/Sheet1/A1", props! { litchi_ops::Key::wire("display") => "Shown" })
        .unwrap();
    assert_eq!(
        prop(&file, "/Sheet1/hyperlink[1]", "tooltip").as_deref(),
        Some("A")
    );
    assert_eq!(
        prop(&file, "/Sheet1/hyperlink[1]", "display").as_deref(),
        Some("Shown")
    );
    let file = file
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("link") => "#Sheet1!B2" },
        )
        .unwrap();
    assert_eq!(
        prop(&file, "/Sheet1/hyperlink[1]", "location").as_deref(),
        Some("Sheet1!B2")
    );
    assert_eq!(prop(&file, "/Sheet1/hyperlink[1]", "tooltip"), None);
    let empty = workbook();
    let unchanged = empty
        .set(
            "/Sheet1/B5",
            props! { litchi_ops::Key::wire("link") => "none" },
        )
        .unwrap();
    assert_eq!(unchanged.to_bytes().unwrap(), empty.to_bytes().unwrap());
    let error = empty
        .set(
            "/Sheet1/B5",
            props! { litchi_ops::Key::wire("tooltip") => "x" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn auto_filter_column_criteria() {
    use litchi_xlsx::auto_filter::{Operator, Payload};
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("autofilter")
                .prop(litchi_ops::Key::wire("range"), "A1:D20")
                .prop(litchi_ops::Key::wire("criteria0.equals"), "Red")
                .prop(litchi_ops::Key::wire("criteria1.between"), "10,20")
                .prop(litchi_ops::Key::wire("criteria2.top"), "5")
                .prop(litchi_ops::Key::wire("criteria3.values"), "a, b"),
        )
        .unwrap()
        .file;
    let package = litchi_xlsx::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let filter = package
        .workbook()
        .sheet(0)
        .unwrap()
        .unwrap()
        .auto_filter()
        .unwrap()
        .unwrap();
    let columns = filter.columns();
    assert_eq!(columns.len(), 4);
    match columns[0].payload() {
        Some(Payload::Custom(customs)) => {
            assert_eq!(customs.filters()[0].operator(), Operator::Equal);
            assert_eq!(customs.filters()[0].value(), "Red");
        },
        other => panic!("{other:?}"),
    }
    match columns[1].payload() {
        Some(Payload::Custom(customs)) => {
            assert!(customs.and());
            assert_eq!(customs.filters().len(), 2);
        },
        other => panic!("{other:?}"),
    }
    assert!(matches!(columns[2].payload(), Some(Payload::Top10(_))));
    match columns[3].payload() {
        Some(Payload::Values(values)) => assert_eq!(values.items().len(), 2),
        other => panic!("{other:?}"),
    }
    assert_eq!(
        prop(&file, "/Sheet1/autofilter", "range").as_deref(),
        Some("A1:D20")
    );
    let error = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("autofilter")
                .prop(litchi_ops::Key::wire("range"), "A1:B2")
                .prop(litchi_ops::Key::wire("criteria0.near"), "x"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn excel_defined_names_validate_formulas_and_protect_referencing_cells() {
    use litchi_ops::{Key, NewNode};
    let book = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-metadata.xlsx"
    ))
    .unwrap();
    let name = |s: &'static str, r: &'static str| {
        NewNode::wire("namedrange")
            .prop(Key::wire("name"), s)
            .prop(Key::wire("ref"), r)
    };
    for formula in ["SUM(1,", "==SUM(1,2)", ""] {
        let error = book.add("/", name("Bad", formula)).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
    }
    let added = book.add("/", name("Rate", "=SUM(1,2)")).unwrap();
    let path = added.path.to_string();
    let book = added
        .file
        .set("/sheet[1]/S2", props! {Key::wire("formula")=>"Rate*2"})
        .unwrap();
    for operation in [
        book.remove(path.as_str()),
        book.set(path.as_str(), props! {Key::wire("name")=>"NewRate"}),
    ] {
        let error = operation.unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument);
        assert!(error.message().contains("/sheet[1]/S2"), "{error}");
    }
    assert_eq!(
        book.set(path.as_str(), props! {Key::wire("ref")=>"SUM(1,"})
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
    let book = book
        .set(
            "/sheet[1]/S2",
            props! {Key::wire("formula")=>"LEN(\"Rate\")"},
        )
        .unwrap();
    let book = book.remove(path.as_str()).unwrap();
    let added = book.add("/", name("TÄUX", "=1")).unwrap();
    let path = added.path.to_string();
    let book = added
        .file
        .set("/sheet[1]/S3", props! {Key::wire("formula")=>"täux*2"})
        .unwrap();
    let error = book.remove(path.as_str()).unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
    assert!(error.message().contains("/sheet[1]/S3"), "{error}");
}

#[test]
fn excel_table_totals_append_a_free_row_and_hiding_headers_removes_its_filter() {
    let base = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel");
    let occupied = litchi_ops::open(base.join("excel-values-formulas-chart.xlsx")).unwrap();
    let path = occupied
        .query("listobject")
        .unwrap()
        .next()
        .unwrap()
        .unwrap()
        .positional_path()
        .to_string();
    let result = occupied.set(
        path.as_str(),
        props! {litchi_ops::Key::wire("totalRow")=>true},
    );
    assert!(
        result.unwrap_err().message().contains("occupied"),
        "native row 6 holds data"
    );
    assert_eq!(prop(&occupied, &path, "ref").as_deref(), Some("A1:E5"));
    let file = litchi_ops::open(base.join("excel-visual-analytics.xlsx")).unwrap();
    let table = file
        .query("listobject")
        .unwrap()
        .next()
        .unwrap()
        .unwrap()
        .positional_path()
        .to_string();
    let with_totals = file
        .set(
            table.as_str(),
            props! { litchi_ops::Key::wire("totalRow") => true },
        )
        .unwrap();
    let native = litchi_xlsx::Package::from_bytes(&with_totals.to_bytes().unwrap()).unwrap();
    let host = native
        .workbook_ref()
        .sheets()
        .find(|sheet| {
            sheet.kind() == litchi_xlsx::WorksheetKind::Worksheet
                && !sheet.tables().unwrap().is_empty()
        })
        .unwrap();
    let parts = host.tables().unwrap();
    assert_eq!(parts[0].table().ref_range, "A1:F10");
    assert_eq!(parts[0].table().auto_filter_range.as_deref(), Some("A1:F9"));
    let removed = with_totals
        .set(
            table.as_str(),
            props! {litchi_ops::Key::wire("totalRow") => false},
        )
        .unwrap();
    assert_eq!(prop(&removed, &table, "ref").as_deref(), Some("A1:F9"));
    let edited = file
        .set(
            table.as_str(),
            props! {
                litchi_ops::Key::wire("totalRow") => true,
                litchi_ops::Key::wire("headerRow") => false,
            },
        )
        .unwrap();
    let bytes = edited.to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert_eq!(prop(&reopened, &table, "ref").as_deref(), Some("A1:F10"));
    let package = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
    let mut checked = false;
    for sheet in package
        .workbook_ref()
        .sheets()
        .filter(|s| s.kind() == litchi_xlsx::WorksheetKind::Worksheet)
    {
        for part in sheet.tables().unwrap() {
            assert!(part.table().auto_filter_range.is_none());
            checked = true;
        }
    }
    assert!(checked);
}

#[test]
fn excel_table_totals_check_only_the_worksheet_records_below_the_table() {
    use litchi_opc::{OpcPackage, PackURI};

    let source =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-visual-analytics.xlsx");
    let mut package = OpcPackage::from_bytes(source, Default::default()).unwrap();
    let strings = PackURI::new("/xl/sharedStrings.xml").unwrap();
    let unrelated = b"<unrelated/>".to_vec();
    package
        .replace_part_payloads(vec![(strings.clone(), unrelated.clone())])
        .unwrap();
    let sheet = PackURI::new("/xl/worksheets/sheet2.xml").unwrap();
    let xml = std::str::from_utf8(package.get_part(&sheet).unwrap().blob())
        .unwrap()
        .to_owned();

    for (cell, merged, occupied) in [
        (r#"<c s="1"/>"#, "", false),
        (r#"<c r="H10" t="s"><v>1</v></c>"#, "", false),
        (r#"<c t="s"><v>1</v></c>"#, "", true),
        (r#"<c t="str"/>"#, "", true),
        ("<c><f>1+1</f></c>", "", true),
        (
            "",
            r#"<mergeCells count="1"><mergeCell ref="A10:B11"/></mergeCells>"#,
            true,
        ),
    ] {
        let mut variant = package.clone();
        let changed = xml.replace(
            "</sheetData>",
            &format!("<row>{cell}</row></sheetData>{merged}"),
        );
        variant
            .replace_part_payloads(vec![(sheet.clone(), changed.into_bytes())])
            .unwrap();
        let mut bytes = Vec::new();
        variant.write_to(&mut bytes).unwrap();
        let book = litchi_ops::open_bytes(bytes).unwrap();
        let result = book.set(
            "/sheet[2]/table[1]",
            props! { litchi_ops::Key::wire("totalRow") => true },
        );
        if occupied {
            let error = result.unwrap_err();
            assert!(error.message().contains("occupied"), "{cell}: {error}");
        } else {
            let bytes = result.unwrap().to_bytes().unwrap();
            let saved = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
            assert_eq!(saved.get_part(&strings).unwrap().blob(), unrelated);
            assert_eq!(
                prop(
                    &litchi_ops::open_bytes(bytes).unwrap(),
                    "/sheet[2]/table[1]",
                    "ref"
                )
                .as_deref(),
                Some("A1:F10")
            );
        }
    }
}

#[test]
fn native_excel_controls_survive_a_view_edit_byte_for_byte() {
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-form-controls.xlsx");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let changed = file
        .set(
            "/sheet[1]",
            props! {litchi_ops::Key::wire("freeze")=>"C2",litchi_ops::Key::wire("zoom")=>125},
        )
        .unwrap();
    let controls = |source: &[u8]| {
        let pkg = litchi_opc::OpcPackage::from_bytes(source, Default::default()).unwrap();
        let xml = pkg
            .get_part(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
            .unwrap()
            .blob();
        let start = xml
            .windows(b"<mc:AlternateContent".len())
            .position(|s| s == b"<mc:AlternateContent")
            .unwrap();
        let end = xml[start..]
            .windows(b"</mc:AlternateContent>".len())
            .position(|s| s == b"</mc:AlternateContent>")
            .unwrap();
        xml[start..start + end + b"</mc:AlternateContent>".len()].to_vec()
    };
    assert_eq!(controls(bytes), controls(&changed.to_bytes().unwrap()));
    assert_eq!(
        prop(&reopen(&changed, false), "/sheet[1]", "freeze").as_deref(),
        Some("C2")
    );
}

#[test]
fn merge_and_hyperlink_conflicts_identify_both_operations() {
    use litchi_ops::Key;
    let file = workbook();
    let before = file.to_bytes().unwrap();
    let add = file
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "B2")
                .prop(Key::wire("link"), "https://example.org/")
                .prop(Key::wire("merge"), "B2:C3"),
        )
        .unwrap_err();
    let set = file
        .set(
            "/Sheet1/B2",
            props! {Key::wire("merge") => false, Key::wire("link") => "none"},
        )
        .unwrap_err();
    for error in [add, set] {
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert_eq!(error.property_wire(), Some("merge"));
        assert!(error.message().contains("merge") && error.message().contains("hyperlink"));
    }
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn read_only_workbook_and_sheet_keys_are_distinct_from_unknown_keys() {
    let file = workbook();
    for (path, key) in [
        ("/", "workbook.codeName"),
        ("/", "calc.fullCalcOnLoad"),
        ("/Sheet1", "paperSize"),
        ("/Sheet1", "rowBreaks"),
        ("/Sheet1", "protection.salt"),
    ] {
        let error = file
            .set(path, props! {litchi_ops::Key::wire(key) => "x"})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
        assert!(error.message().contains("read-only"), "{error}");
    }
    let unknown = file
        .set("/Sheet1", props! {litchi_ops::Key::wire("unknownKey") => 1})
        .unwrap_err();
    assert!(!unknown.message().contains("read-only"));
}

#[test]
fn cell_add_accepts_lock_link_and_merge_assignments() {
    use litchi_ops::Key;
    let linked = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "A1")
                .prop(Key::wire("value"), "site")
                .prop(Key::wire("locked"), false)
                .prop(Key::wire("link"), "https://example.org/")
                .prop(Key::wire("tooltip"), "visit")
                .prop(Key::wire("display"), "site"),
        )
        .unwrap()
        .file;
    let merged = linked
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "A2")
                .prop(Key::wire("value"), "merged")
                .prop(Key::wire("merge"), "A2:B2"),
        )
        .unwrap()
        .file;
    let styled = merged
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "A3")
                .prop(Key::wire("clear"), true)
                .prop(Key::wire("font.bold"), true),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&styled, eager);
        for (path, key, value) in [
            ("/Sheet1/A1", "protection.locked", "false"),
            ("/Sheet1/A1", "link", "https://example.org/"),
            ("/Sheet1/A1", "tooltip", "visit"),
            ("/Sheet1/hyperlink[1]", "display", "site"),
            ("/Sheet1/A2", "merge", "A2:B2"),
            ("/Sheet1/A3", "empty", "true"),
            ("/Sheet1/A3", "font.bold", "true"),
        ] {
            assert_eq!(prop(&file, path, key).as_deref(), Some(value), "{key}");
        }
    }
}

#[test]
fn pivot_settings_preserve_cache_and_round_trip_on_both_owners() {
    use litchi_ops::Key;
    let input = include_bytes!("../../../test-data/ooxml/xlsx/Pivot2_Row_Grand_Subtotals.xlsx");
    let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
    let path = "/Sheet2/pivottable[1]";
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let check = |f: &File, expected: &[(&str, &str)]| {
            for &(key, value) in expected {
                assert_eq!(prop(f, path, key).as_deref(), Some(value), "{key}");
            }
        };
        check(
            &file,
            &[
                ("name", "PivotTable1"),
                ("style", "PivotStyleLight24"),
                ("fieldCount", "3"),
                ("dataFieldCount", "1"),
                ("rows", "Type,Name"),
                ("source", "Sheet1!A1:C6"),
                ("values", "Price:sum"),
                ("layout", "tabular"),
                ("subtotals", "on"),
                ("location", "A3:C12"),
                ("refreshOnLoad", "false"),
            ],
        );
        let styled = file
            .set(
                path,
                props! {
                    Key::wire("name") => "Totals",
                    Key::wire("style") => "PivotStyleMedium9",
                    Key::wire("showRowStripes") => true,
                    Key::wire("showColHeaders") => false
                },
            )
            .unwrap();
        check(
            &reopen(&styled, eager),
            &[
                ("name", "Totals"),
                ("style", "PivotStyleMedium9"),
                ("showRowStripes", "true"),
                ("showColHeaders", "false"),
                ("refreshOnLoad", "false"),
            ],
        );
        let edited = styled
            .set(
                path,
                props! {
                    Key::wire("grandTotals") => "rows",
                    Key::wire("grandTotalCaption") => "A & B _x0041_",
                    Key::wire("layout") => "outline",
                    Key::wire("blankRows") => true,
                    Key::wire("subtotals") => "hide"
                },
            )
            .unwrap();
        let records = |bytes: &[u8]| {
            litchi_opc::OpcPackage::from_bytes(bytes, Default::default())
                .unwrap()
                .get_part(
                    &litchi_opc::PackURI::new("/xl/pivotCache/pivotCacheRecords1.xml").unwrap(),
                )
                .unwrap()
                .blob_arc()
        };
        assert_eq!(records(input), records(&edited.to_bytes().unwrap()));
        let result = reopen(&edited, eager);
        check(
            &result,
            &[
                ("rowGrandTotals", "true"),
                ("colGrandTotals", "false"),
                ("grandTotalCaption", "A & B _x0041_"),
                ("subtotals", "off"),
                ("layout", "outline"),
                ("blankRows", "true"),
                ("refreshOnLoad", "true"),
                ("style", "PivotStyleMedium9"),
                ("values", "Price:sum"),
            ],
        );
        assert_eq!(result.query("pivottable").unwrap().count(), 1);
        assert!(
            file.set(path, props! {Key::wire("layout") => "grid"})
                .is_err()
        );
        assert!(
            file.set(
                path,
                props! {
                    Key::wire("grandTotals") => "both", Key::wire("colGrandTotals") => false
                }
            )
            .is_err()
        );
        assert!(
            file.set(path, props! {Key::wire("source") => "[other]Sheet1!A1:C6"})
                .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), input.as_slice());
    }
}

#[test]
fn pivot_page_fields_and_linked_controls() {
    use litchi_ops::Key;
    let input =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-pivot-controls.xlsx");
    let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
    let path = "/Sheet2/pivottable[1]";
    for (key, value) in [
        ("source", "Table1"),
        ("rows", "Region"),
        ("cols", "Product"),
        ("filters", "Status"),
        ("values", "Revenue:sum"),
    ] {
        assert_eq!(prop(&file, path, key).as_deref(), Some(value), "{key}");
    }
    assert!(file.set(path, props! {Key::wire("name")=>"New"}).is_err());
    let updated = file
        .set(path, props! {Key::wire("showLastColumn")=>false})
        .unwrap();
    assert_eq!(
        prop(&updated, path, "showLastColumn").as_deref(),
        Some("false")
    );
}

fn pivot_definition(file: &File, index: u32) -> String {
    let pkg =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let name = format!("/xl/pivotTables/pivotTable{index}.xml");
    let part = pkg
        .get_part(&litchi_opc::PackURI::new(name).unwrap())
        .unwrap();
    String::from_utf8(part.blob().to_vec()).unwrap()
}

#[test]
fn pivot_subtotal_items_match_the_field_and_count() {
    use litchi_ops::Key;
    let path = "/Sheet2/pivottable[1]";
    for (input, on) in [
        (
            include_bytes!("../../../test-data/ooxml/xlsx/Pivot1_Row.xlsx").as_slice(),
            true,
        ),
        (
            include_bytes!("../../../test-data/ooxml/xlsx/Pivot2_Row_Grand_Subtotals.xlsx")
                .as_slice(),
            false,
        ),
    ] {
        let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
        let updated = file
            .set(path, props! {Key::wire("defaultSubtotal") => on})
            .unwrap();
        let xml = pivot_definition(&updated, 1);
        let fields: Vec<_> = xml.split("<pivotField axis=\"axisRow\"").skip(1).collect();
        assert_eq!(fields.len(), 2);
        for (field, ordinary) in fields.iter().zip([5, 3]) {
            let (flag, items) = field.split_once("<items ").unwrap();
            let items = items.split_once("</items>").unwrap().0;
            let n = ordinary + usize::from(on);
            assert!(flag.contains(if on {
                r#"defaultSubtotal="1""#
            } else {
                r#"defaultSubtotal="0""#
            }));
            assert!(items.starts_with(&format!(r#"count="{n}">"#)));
            assert_eq!(items.matches("<item ").count(), n);
            assert_eq!(items.matches(r#"t="default""#).count(), usize::from(on));
            assert_eq!(items.ends_with(r#"<item t="default"/>"#), on);
        }
        assert_eq!(
            prop(&reopen(&updated, false), path, "refreshOnLoad").as_deref(),
            Some("true")
        );
        let repeated = updated
            .set(path, props! {Key::wire("defaultSubtotal") => on})
            .unwrap();
        assert_eq!(updated.to_bytes().unwrap(), repeated.to_bytes().unwrap());
    }
}

#[test]
fn pivot_equal_values_do_not_rewrite_or_request_refresh() {
    use litchi_ops::Key;
    let path = "/Sheet2/pivottable[1]";
    let input = include_bytes!("../../../test-data/ooxml/xlsx/Pivot2_Row_Grand.xlsx");
    let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
    let unchanged = file
        .set(
            path,
            props! {
                Key::wire("name") => "PivotTable1",
                Key::wire("rowGrandTotals") => true,
                Key::wire("colGrandTotals") => true,
                Key::wire("blankRows") => false,
                Key::wire("layout") => "tabular",
                Key::wire("subtotals") => "off",
                Key::wire("repeatLabels") => false,
                Key::wire("showRowHeaders") => true
            },
        )
        .unwrap();
    assert_eq!(unchanged.to_bytes().unwrap(), input.as_slice());
    let styled = file
        .set(
            path,
            props! {Key::wire("grandTotals") => "yes", Key::wire("showRowStripes") => true},
        )
        .unwrap();
    assert_eq!(
        prop(&styled, path, "refreshOnLoad").as_deref(),
        Some("false")
    );
    for (alias, canonical) in [
        ("0", "none"),
        ("1", "both"),
        ("yes", "both"),
        ("no", "none"),
        ("row", "rows"),
        ("col", "cols"),
        ("columns", "cols"),
    ] {
        let changed = file
            .set(path, props! {Key::wire("grandTotals") => alias})
            .unwrap();
        assert_eq!(
            prop(&changed, path, "grandTotals").as_deref(),
            Some(canonical)
        );
    }
}

#[test]
fn pivot_blank_rows_follow_axis_order_and_layout_clears_classic_drop_zones() {
    use litchi_ops::Key;
    let input = include_bytes!("../../../test-data/ooxml/xlsx/Pivot2_Row.xlsx");
    let path = "/Sheet2/pivottable[1]";
    let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
    let changed = file
        .set(path, props! {Key::wire("blankRows") => true})
        .unwrap();
    let xml = pivot_definition(&changed, 1);
    let (first, rest) = xml.split_once("</pivotField>").unwrap();
    assert!(!first.contains("insertBlankRow"));
    assert_eq!(rest.matches(r#"insertBlankRow="1""#).count(), 1);
    assert_eq!(prop(&changed, path, "blankRows").as_deref(), Some("true"));
    let columns =
        include_bytes!("../../../test-data/ooxml/xlsx/Pivot3_Column_Grand_Subtotals.xlsx");
    let file = litchi_ops::open_bytes(columns.to_vec()).unwrap();
    assert!(
        file.set(path, props! {Key::wire("blankRows") => true})
            .is_err()
    );
    let same = file
        .set(path, props! {Key::wire("blankRows") => false})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), columns.as_slice());
    let classic =
        include_bytes!("../../../test-data/poi/test-data/spreadsheet/WithChartSheet.xlsx");
    let file = litchi_ops::open_bytes(classic.to_vec()).unwrap();
    let path = "/sheet[5]/pivottable[1]";
    assert_eq!(prop(&file, path, "layout").as_deref(), Some("classic"));
    let same = file
        .set(path, props! {Key::wire("layout") => "classic"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), classic.as_slice());
    for layout in ["compact", "outline", "tabular"] {
        let changed = file
            .set(path, props! {Key::wire("layout")=>layout})
            .unwrap();
        assert_eq!(prop(&changed, path, "layout").as_deref(), Some(layout));
        assert!(pivot_definition(&changed, 4).contains(r#"gridDropZones="0""#));
    }
}

#[test]
fn pivot_outer_subtotals_and_repeated_labels_survive_refresh_requests() {
    use litchi_ops::Key;
    let input = include_bytes!("../../../test-data/ooxml/xlsx/Pivot2_Row_Grand_Subtotals.xlsx");
    let path = "/Sheet2/pivottable[1]";
    let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
    let original = pivot_definition(&file, 1);
    let inner = original
        .split_once("</pivotField>")
        .unwrap()
        .0
        .split_once("<pivotFields")
        .unwrap()
        .1;
    for eager in [true, false] {
        let updated = reopen(&file, eager)
            .set(
                path,
                props! {
                    Key::wire("subtotals") => "off",
                    Key::wire("repeatLabels") => true,
                    Key::wire("layout") => "classic"
                },
            )
            .unwrap();
        let xml = pivot_definition(&updated, 1);
        assert!(xml.contains(inner));
        assert_eq!(xml.matches("fillDownLabels=").count(), 1);
        let saved = reopen(&updated, eager);
        for (key, value) in [
            ("subtotals", "off"),
            ("repeatLabels", "true"),
            ("layout", "classic"),
            ("refreshOnLoad", "true"),
        ] {
            assert_eq!(prop(&saved, path, key).as_deref(), Some(value));
        }
        let same = saved
            .set(path, props! {Key::wire("repeatLabels") => true})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), saved.to_bytes().unwrap());
        let off = saved
            .set(path, props! {Key::wire("repeatLabels") => false})
            .unwrap();
        assert_eq!(
            prop(&reopen(&off, eager), path, "repeatLabels").as_deref(),
            Some("false")
        );
    }
}

#[test]
fn sparkline_members_share_formatting_and_keep_individual_ranges() {
    use litchi_ops::Key;
    for bytes in [
        include_bytes!("../../../test-data/microsoft-office/excel/excel-visual-analytics.xlsx")
            .as_slice(),
        include_bytes!(
            "../../../test-data/microsoft-office/excel/excel-visual-analytics-strict.xlsx"
        )
        .as_slice(),
    ] {
        let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let first = "/Sheet3/sparkline[1]";
        let second = "/Sheet3/sparkline[2]";
        for eager in [false, true] {
            let file = reopen(&file, eager);
            let before = file.to_bytes().unwrap();
            let edit = file
                .edit(|tx| {
                    tx.set(second,props! {
                    Key::wire("location") => "H4", Key::wire("dataRange") => "'Sheet1'!$C$2:$C$4",
                    Key::wire("type") => "win-loss", Key::wire("color") => "accent2+tint-25",
                    Key::wire("lineWeight") => 1.5, Key::wire("highPoint") => true
                })?;
                    Ok::<_, litchi_ops::Error>(())
                })
                .unwrap();
            let changed = reopen(edit.file(), eager);
            for path in [first, second] {
                assert_eq!(prop(&changed, path, "type").as_deref(), Some("winloss"));
                assert_eq!(
                    prop(&changed, path, "color").as_deref(),
                    Some("accent2+tint-25")
                );
                assert_eq!(prop(&changed, path, "lineWeight").as_deref(), Some("1.5"));
            }
            assert_eq!(prop(&changed, first, "location").as_deref(), Some("G2"));
            assert_eq!(prop(&changed, second, "location").as_deref(), Some("H4"));
            assert_eq!(
                prop(&changed, first, "dataRange").as_deref(),
                Some("Sheet3!B2:E2")
            );
            assert_eq!(
                prop(&changed, second, "dataRange").as_deref(),
                Some("'Sheet1'!$C$2:$C$4")
            );
            assert_eq!(
                prop(&changed, "/Sheet3/sparkline[3]", "type").as_deref(),
                Some("line")
            );
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
            let one = changed.remove(first).unwrap();
            assert_eq!(prop(&one, first, "location").as_deref(), Some("H4"));
            let rest = one.remove(first).unwrap();
            assert_eq!(prop(&rest, first, "location").as_deref(), Some("F2"));
        }
    }
}

#[test]
fn sparkline_add_clear_and_remove() {
    use litchi_ops::{Key, PropValue};
    let file = workbook()
        .set("/Sheet1", props! {Key::wire("name") => "O'Brien & Co"})
        .unwrap();
    let mut node = NewNode::wire("sparkline")
        .prop(Key::wire("range"), "A1:A4")
        .prop(Key::wire("cell"), "B1")
        .prop(Key::wire("displayEmptyCellsAs"), "span");
    let flags = [
        "markers",
        "highPoint",
        "lowPoint",
        "firstPoint",
        "lastPoint",
        "negative",
        "displayXAxis",
        "rightToLeft",
        "dateAxis",
    ];
    let colors = [
        "negativeColor",
        "markersColor",
        "firstMarkerColor",
        "lastMarkerColor",
        "highMarkerColor",
        "lowMarkerColor",
    ];
    for name in flags {
        node = node.prop(Key::wire(name), true);
    }
    for name in colors {
        node = node.prop(Key::wire(name), "#AABBCC");
    }
    let add = file.add("/sheet[1]", node).unwrap();
    let path = "/sheet[1]/sparkline[1]";
    assert_eq!(add.path.to_string(), path);
    let file = reopen(&add.file, false);
    assert_eq!(
        prop(&file, path, "dataRange").as_deref(),
        Some("'O''Brien & Co'!A1:A4")
    );
    for name in flags {
        assert_eq!(prop(&file, path, name).as_deref(), Some("true"), "{name}");
    }
    for name in colors {
        assert_eq!(
            prop(&file, path, name).as_deref(),
            Some("#AABBCC"),
            "{name}"
        );
    }
    let add = |location| {
        file.add(
            "/sheet[1]",
            NewNode::wire("sparkline")
                .prop(Key::wire("location"), location)
                .prop(Key::wire("dataRange"), "A4:C4"),
        )
    };
    assert!(add("$b$1").is_err());
    let two = add("G2").unwrap().file;
    for eager in [false, true] {
        let dump = reopen(&two, eager).dump().unwrap();
        let warnings: Vec<_> = dump
            .warnings()
            .iter()
            .filter(|w| w.message().contains("sparkline"))
            .collect();
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].message().contains("/sheet[1]"));
    }
    let cleared = two
        .set(
            path,
            props! {Key::wire("color")=>PropValue::Null,Key::wire("markers")=>PropValue::Null},
        )
        .unwrap();
    assert_eq!(prop(&cleared, path, "markers").as_deref(), Some("false"));
    assert_eq!(prop(&cleared, path, "color"), None);
    assert_eq!(
        prop(&cleared, path, "markersColor").as_deref(),
        Some("#AABBCC")
    );
    assert_eq!(
        prop(&cleared, path, "displayEmptyCellsAs").as_deref(),
        Some("span")
    );
    let removed = cleared
        .remove("/sheet[1]/sparkline[last()]")
        .unwrap()
        .remove(path)
        .unwrap();
    assert!(!sparkline_xml(&removed).contains("extLst"));
    assert_eq!(
        reopen(&removed, true).query("sparkline").unwrap().count(),
        0
    );
    for (k, v) in [
        ("location", "G2"),
        ("location", "A1:B2"),
        ("dataRange", "A1:B2"),
        ("dataRange", "A1:XFE1"),
        ("dataRange", "'Unknown'!A1"),
        ("dataRange", "'O'Brien & Co'!A1"),
        ("dataRange", "A1:A0"),
        ("type", "pie"),
        ("lineWeight", "1585"),
        ("color", "accent1+tint200"),
    ] {
        let err = two.set(path, props! {Key::wire(k)=>v}).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue, "{k}={v}");
        assert_eq!(err.property_wire(), Some(k));
    }
}

fn sparkline_file(xml: &str) -> File {
    let mut opc = litchi_xlsx::Package::new().unwrap().into_plain_opc();
    let sheet = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    opc.get_part_mut(&sheet)
        .unwrap()
        .set_blob(xml.as_bytes().to_vec());
    let bytes = litchi_xlsx::Package::from_opc(opc)
        .unwrap()
        .to_plain_bytes()
        .unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

fn sparkline_xml(file: &File) -> String {
    let package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let sheet = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    String::from_utf8(package.get_part(&sheet).unwrap().blob().to_vec()).unwrap()
}

fn sparkline_sheet(inside: &str) -> File {
    sparkline_sheet_with_root("", inside)
}

fn sparkline_sheet_with_root(attrs: &str, inside: &str) -> File {
    sparkline_file(&format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
     xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
     xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" {attrs}>
     <sheetData/><extLst><ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}">
     <x14:sparklineGroups>{inside}</x14:sparklineGroups></ext></extLst></worksheet>"#
    ))
}

#[test]
fn cell_edits_keep_sparkline_date_ranges() {
    let group = concat!(
        r#"<x14:sparklineGroup dateAxis="1"><xm:f>Sheet1!A1:C1</xm:f>"#,
        "<x14:sparklines><x14:sparkline><xm:f>Sheet1!A2:C2</xm:f>",
        "<xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>",
    );
    let file = sparkline_sheet(group);
    let edited = file
        .set("/Sheet1/A2", props! {litchi_ops::Key::wire("value") => 9})
        .unwrap();
    let saved = sparkline_xml(&edited);
    assert!(saved.contains(group), "{saved}");
    assert_eq!(
        edited
            .get("/Sheet1/A2")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("9")
    );
}

#[test]
fn sparkline_splices_keep_prefixes_group_dates_and_other_extensions() {
    use litchi_ops::Key;
    let xml = r#"<s:worksheet xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:m="http://schemas.microsoft.com/office/excel/2006/main">
<s:sheetData/><s:extLst><s:ext uri="untouched"><m:f>Sheet1!A2</m:f></s:ext>
<s:ext uri="{05c60535-1f16-4fd2-b633-f4f36f0b64e0}" xmlns:g="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
<g:sparklineGroups><g:sparklineGroup  high = '1' displayHidden='true'>
<g:colorAxis theme="2"/><m:f>Sheet1!A2:A4</m:f>
<g:sparklines><g:sparkline><m:f>Sheet1!B2:B4</m:f><m:sqref>C1</m:sqref></g:sparkline></g:sparklines>
</g:sparklineGroup></g:sparklineGroups></s:ext><s:ext uri="after"><m:f>unchanged</m:f></s:ext></s:extLst></s:worksheet>"#;
    let file = sparkline_file(xml).set("/Sheet1/sparkline[1]",props!{
        Key::wire("highPoint")=>false, Key::wire("color")=>"#123ABC", Key::wire("firstMarkerColor")=>"#FF0000", Key::wire("location")=>"D3"
    }).unwrap();
    let expected=xml.replace("high = '1'", "high = '0'").replace("C1</m:sqref>", "D3</m:sqref>")
        .replace(r#"<g:colorAxis theme="2"/>"#,r#"<g:colorSeries rgb="FF123ABC"/><g:colorAxis theme="2"/><g:colorFirst rgb="FFFF0000"/>"#);
    assert_eq!(sparkline_xml(&file), expected);
    let removed = file.remove("/Sheet1/sparkline").unwrap();
    let after = sparkline_xml(&removed);
    assert!(after.contains(r#"<s:extLst><s:ext uri="untouched">"#));
    assert!(after.contains(r#"<s:ext uri="after">"#));
    assert!(!after.contains("sparklineGroups"));
}

#[test]
fn conditional_sparkline_colors_refuse_set_and_clear() {
    use litchi_ops::{Key, PropValue};
    let file = sparkline_sheet(
        r#"<x14:sparklineGroup>
      <alt:AlternateContent xmlns:alt="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <alt:Choice Requires="x14"><x14:colorSeries rgb="FF000001"/></alt:Choice>
        <alt:Fallback><x14:colorSeries rgb="FF000002"/></alt:Fallback>
      </alt:AlternateContent>
      <x14:sparklines><x14:sparkline><xm:f>Sheet1!A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines>
    </x14:sparklineGroup>"#,
    );
    let path = "/Sheet1/sparkline[1]";
    assert_eq!(prop(&file, path, "color").as_deref(), Some("#000001"));
    let before = file.to_bytes().unwrap();
    for value in [PropValue::from("#112233"), PropValue::Null] {
        let err = file
            .set(path, props! { Key::wire("color") => value })
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

#[test]
fn sparkline_process_content_preserves_reads_and_refuses_member_edits() {
    use litchi_ops::{Key, PropValue};
    let attrs = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:z="urn:wrapper" mc:Ignorable="z" mc:ProcessContent="z:wrap""#;
    let path = "/Sheet1/sparkline[1]";
    for (markup, key) in [
        (
            r#"<z:wrap><x14:colorSeries rgb="FF000001"/></z:wrap>"#,
            "color",
        ),
        (
            r#"<x14:colorSeries rgb="FF000001"/><z:wrap><xm:f>Sheet1!A1:C1</xm:f></z:wrap>"#,
            "lowMarkerColor",
        ),
    ] {
        let group = format!(
            r#"<x14:sparklineGroup dateAxis="1">{markup}
            <x14:sparklines><x14:sparkline><xm:f>Sheet1!A2:C2</xm:f><xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklines>
            </x14:sparklineGroup>"#
        );
        let file = sparkline_sheet_with_root(attrs, &group);
        let before = file.to_bytes().unwrap();
        assert_eq!(prop(&file, path, "color").as_deref(), Some("#000001"));
        assert!(
            file.dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|w| w.message().contains("sparkline"))
        );
        let add = NewNode::wire("sparkline")
            .prop(Key::wire("location"), "D3")
            .prop(Key::wire("dataRange"), "A3:C3");
        for err in [
            file.set(path, props! {Key::wire(key) => "#112233"})
                .unwrap_err(),
            file.set(path, props! {Key::wire("color") => PropValue::Null})
                .unwrap_err(),
            file.add("/Sheet1", add).unwrap_err(),
            file.remove(path).unwrap_err(),
        ] {
            assert_eq!(err.code(), Code::UnsupportedCapability);
        }
        assert_eq!(file.to_bytes().unwrap(), before);
        let edited = file
            .set("/Sheet1/A1", props! { Key::wire("value") => 9 })
            .unwrap();
        assert_eq!(
            prop(&reopen(&edited, false), path, "color").as_deref(),
            Some("#000001")
        );
    }
}

#[test]
fn sparkline_range_split_by_a_wrapper_refuses_edits() {
    use litchi_ops::Key;
    let attrs = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:z="urn:wrapper" mc:Ignorable="z" mc:ProcessContent="z:wrap""#;
    let file = sparkline_sheet_with_root(
        attrs,
        r#"<x14:sparklineGroup><x14:sparklines><x14:sparkline>
        <xm:f>Sheet1!A2<z:wrap>:C2</z:wrap></xm:f><xm:sqref>D2</xm:sqref>
        </x14:sparkline></x14:sparklines></x14:sparklineGroup>"#,
    );
    let path = "/Sheet1/sparkline[1]";
    assert_eq!(
        prop(&file, path, "dataRange").as_deref(),
        Some("Sheet1!A2:C2")
    );
    let err = file
        .set(path, props! { Key::wire("dataRange") => "Sheet1!A2" })
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
}

#[test]
fn sparkline_many_groups_read_and_append() {
    use litchi_ops::Key;
    let mut groups = String::new();
    for row in 1..=256 {
        groups.push_str(&format!("<x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Sheet1!A{row}:C{row}</xm:f><xm:sqref>D{row}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"));
    }
    let file = sparkline_sheet(&groups);
    assert_eq!(file.query("sparkline").unwrap().count(), 256);
    let added = file
        .add(
            "/Sheet1",
            NewNode::wire("sparkline")
                .prop(Key::wire("location"), "D257")
                .prop(Key::wire("dataRange"), "A257:C257"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/sheet[1]/sparkline[257]");
    assert_eq!(
        prop(
            &reopen(&added.file, false),
            "/Sheet1/sparkline[last()]",
            "location"
        )
        .as_deref(),
        Some("D257")
    );
}

#[test]
fn sparkline_reported_values_reapply_without_changing_bytes() {
    use litchi_ops::{Key, Props};
    let file = sparkline_sheet(
        r#"<x14:sparklineGroup markers="true" displayEmptyCellsAs="zero">
        <x14:colorSeries theme="4" tint="-0.249977111117893"/><x14:colorNegative rgb="ffaabbcc"/>
        <x14:colorMarkers rgb="ff00b050"/><x14:colorFirst theme="2"/><x14:colorLast theme="7"/>
        <x14:colorHigh theme="3" tint="0.001"/><x14:colorLow theme="6"/>
        <x14:sparklines>
        <x14:sparkline><xm:f>'Sheet1'!A1:C1</xm:f><xm:sqref> $d$1 </xm:sqref></x14:sparkline>
        <x14:sparkline><xm:f><![CDATA[Sheet1!A2:C2]]></xm:f><xm:sqref>D2</xm:sqref></x14:sparkline>
        </x14:sparklines></x14:sparklineGroup>"#,
    );
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let before = file.to_bytes().unwrap();
        for path in ["/Sheet1/sparkline[1]", "/Sheet1/sparkline[2]"] {
            let node = file.get(path).unwrap();
            let view = node.view();
            let mut all = Props::new();
            for p in view.format().unwrap() {
                let key = Key::wire(p.key());
                let value = p.value().to_string();
                let same = file.set(path, props! {key.clone()=>value.clone()}).unwrap();
                assert_eq!(same.to_bytes().unwrap(), before, "{}", p.key());
                all.push(key, value);
            }
            assert_eq!(all.len(), 21);
            assert_eq!(file.set(path, all).unwrap().to_bytes().unwrap(), before);
        }
        let changed = file
            .set(
                "/Sheet1/sparkline[1]",
                props! {
                    Key::wire("markers")=>true, Key::wire("color")=>"accent1+tint-25",
                    Key::wire("markersColor")=>"#112233", Key::wire("lineWeight")=>1.5
                },
            )
            .unwrap();
        let xml = sparkline_xml(&changed);
        assert!(xml.contains(r#"tint="-0.249977111117893""#));
        assert!(xml.contains(r#"markers="true""#));
        assert!(xml.contains(r#"rgb="FF112233""#));
        assert!(xml.contains(r#"lineWeight="1.5""#));
    }
}

#[test]
fn appended_sparkline_inherits_namespaces_and_gets_a_distinct_revision_id() {
    use litchi_ops::Key;
    let file = sparkline_sheet(
        r#"<x14:sparklineGroup xmlns:r2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2" r2:uid="{01234567-89AB-CDEF-0123-456789ABCDEF}">
    <x14:sparklines><x14:sparkline><xm:f>Sheet1!A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines>
    </x14:sparklineGroup>"#,
    );
    let mut file = file;
    for location in ["D2", "D3"] {
        file = file
            .add(
                "/Sheet1",
                NewNode::wire("sparkline")
                    .prop(Key::wire("location"), location)
                    .prop(Key::wire("dataRange"), "A1:C1"),
            )
            .unwrap()
            .file;
    }
    let xml = sparkline_xml(&file);
    assert_eq!(xml.matches("xmlns:x14=").count(), 1);
    assert_eq!(xml.matches("xmlns:xm=").count(), 1);
    let groups = litchi_xlsx::sheet::sparklines::parse_groups(&xml).unwrap();
    let ids: std::collections::BTreeSet<_> = groups
        .iter()
        .flat_map(|g| &g.extra_attributes)
        .filter(|(k, _)| k == "xr2:uid")
        .map(|(_, v)| v)
        .collect();
    assert_eq!(ids.len(), 3);
    assert!(
        !sparkline_xml(&file.remove("/Sheet1/sparkline").unwrap()).contains("r2:uid=\"{01234567")
    );
}
