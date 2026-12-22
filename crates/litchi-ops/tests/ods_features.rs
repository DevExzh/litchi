//! ODS worksheet features through the unified API:
//! hyperlinks, pictures, shapes, conditional formats, content validations,
//! the auto-filter and page breaks, each added, read back on both owners,
//! set, queried and removed, with the XLSX vocabulary.
#![cfg(feature = "ods")]

use std::io::Read as _;

use litchi_core::FileFormat;
use litchi_ops::{Code, File, NewNode, OpenOptions, SourceMode, props};

/// Unwrap with the whole error chain in the panic message.
trait Must<T> {
    fn must(self) -> T;
}

impl<T> Must<T> for litchi_ops::Result<T> {
    fn must(self) -> T {
        match self {
            Ok(value) => value,
            Err(error) => {
                let mut message = format!("{:?}: {error}", error.code());
                let mut source = std::error::Error::source(&error);
                while let Some(cause) = source {
                    message.push_str(" <- ");
                    message.push_str(&cause.to_string());
                    source = cause.source();
                }
                panic!("{message}")
            },
        }
    }
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .must()
        .view()
        .format()
        .must()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.value().to_string())
}

fn reopen(file: &File, eager: bool) -> File {
    litchi_ops::open_bytes_with(
        file.to_bytes().must(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .must()
}

/// One part of the package.
fn part(file: &File, name: &str) -> String {
    let bytes = file.to_bytes().must();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut entry = archive.by_name(name).unwrap();
    let mut text = String::new();
    entry.read_to_string(&mut text).unwrap();
    text
}

/// A LibreOffice spreadsheet (with `styles.xml`).
fn calc() -> File {
    litchi_ops::open(format!(
        "{}/../../test-data/odf/corpus/calc-two-sheets.ods",
        env!("CARGO_MANIFEST_DIR")
    ))
    .must()
}

fn workbook() -> File {
    let file = litchi_ops::create(FileFormat::Ods).must();
    file.set("/Sheet1/A1", props! { litchi_ops::Key::wire("value") => 1 })
        .must()
        .set("/Sheet1/A2", props! { litchi_ops::Key::wire("value") => 2 })
        .must()
        .set(
            "/Sheet1/A3",
            props! { litchi_ops::Key::wire("value") => "x" },
        )
        .must()
}

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";

#[test]
fn comments_report_their_anchor() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("comment")
                .prop(litchi_ops::Key::wire("ref"), "A2")
                .prop(litchi_ops::Key::wire("text"), "Check"),
        )
        .must()
        .file;
    assert_eq!(
        prop(&file, "/Sheet1/comment[1]", "anchoredTo").as_deref(),
        Some("/Sheet1/A2")
    );
}

#[test]
fn hyperlinks_as_elements() {
    let added = workbook()
        .add(
            "/Sheet1/B4",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("url"), "https://example.com/")
                .prop(litchi_ops::Key::wire("tooltip"), "Open"),
        )
        .must();
    assert_eq!(added.path.to_string(), "/sheet[1]/hyperlink[1]");
    for eager in [false, true] {
        let file = reopen(&added.file, eager);
        assert_eq!(
            prop(&file, "/Sheet1/hyperlink[1]", "ref").as_deref(),
            Some("B4")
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
            prop(&file, "/Sheet1/B4", "link").as_deref(),
            Some("https://example.com/")
        );
        let internal = file
            .add(
                "/Sheet1",
                NewNode::wire("hyperlink")
                    .prop(litchi_ops::Key::wire("ref"), "A3")
                    .prop(litchi_ops::Key::wire("location"), "Sheet1!C9"),
            )
            .must();
        assert_eq!(internal.path.to_string(), "/sheet[1]/hyperlink[1]");
        assert_eq!(
            prop(&internal.file, "/Sheet1/hyperlink[1]", "location").as_deref(),
            Some("Sheet1!C9")
        );
        assert_eq!(
            prop(&internal.file, "/Sheet1/hyperlink[1]", "display").as_deref(),
            Some("x")
        );
        let edited = internal
            .file
            .set(
                "/Sheet1/hyperlink[2]",
                props! { litchi_ops::Key::wire("display") => "Docs", litchi_ops::Key::wire("url") => "https://example.org/" },
            )
            .must();
        assert_eq!(
            prop(&edited, "/Sheet1/hyperlink[2]", "display").as_deref(),
            Some("Docs")
        );
        assert_eq!(
            prop(&edited, "/Sheet1/B4", "link").as_deref(),
            Some("https://example.org/")
        );
        let moved = edited
            .set(
                "/Sheet1/hyperlink[2]",
                props! { litchi_ops::Key::wire("ref") => "D1" },
            )
            .must();
        assert_eq!(
            prop(&moved, "/Sheet1/hyperlink[1]", "ref").as_deref(),
            Some("D1")
        );
        let removed = moved
            .remove("/Sheet1/hyperlink[1]")
            .must()
            .remove("/Sheet1/hyperlink[1]")
            .must();
        assert_eq!(removed.query("hyperlink").must().count(), 0);
        let error = removed
            .add(
                "/Sheet1",
                NewNode::wire("hyperlink")
                    .prop(litchi_ops::Key::wire("ref"), "A1:B2")
                    .prop(litchi_ops::Key::wire("url"), "https://example.com/"),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
    }
}

#[test]
fn pictures_and_shapes() {
    let before = part(&workbook(), "content.xml");
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(litchi_ops::Key::wire("src"), PNG)
                .prop(litchi_ops::Key::wire("alt"), "Logo")
                .prop(litchi_ops::Key::wire("title"), "Brand")
                .prop(litchi_ops::Key::wire("x"), "1cm")
                .prop(litchi_ops::Key::wire("y"), "2cm")
                .prop(litchi_ops::Key::wire("width"), "3cm")
                .prop(litchi_ops::Key::wire("height"), "1.5cm"),
        )
        .must();
    assert_eq!(file.path.to_string(), "/sheet[1]/picture[1]");
    let file = file
        .file
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(litchi_ops::Key::wire("geometry"), "ellipse")
                .prop(litchi_ops::Key::wire("text"), "Hello")
                .prop(litchi_ops::Key::wire("fill"), "#FF0000")
                .prop(litchi_ops::Key::wire("line"), "#0000FF:2")
                .prop(litchi_ops::Key::wire("width"), "4cm")
                .prop(litchi_ops::Key::wire("height"), "2cm"),
        )
        .must()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(
            prop(&file, "/Sheet1/picture[1]", "alt").as_deref(),
            Some("Logo")
        );
        assert_eq!(
            prop(&file, "/Sheet1/picture[1]", "title").as_deref(),
            Some("Brand")
        );
        assert_eq!(
            prop(&file, "/Sheet1/picture[1]", "x").as_deref(),
            Some("360000emu")
        );
        assert_eq!(
            prop(&file, "/Sheet1/picture[1]", "contentType").as_deref(),
            Some("image/png")
        );
        assert_eq!(
            prop(&file, "/Sheet1/picture[1]", "anchorMode").as_deref(),
            Some("absolute")
        );
        assert_eq!(
            prop(&file, "/Sheet1/shape[1]", "geometry").as_deref(),
            Some("ellipse")
        );
        assert_eq!(
            prop(&file, "/Sheet1/shape[1]", "text").as_deref(),
            Some("Hello")
        );
        assert_eq!(
            prop(&file, "/Sheet1/shape[1]", "fill").as_deref(),
            Some("#FF0000")
        );
        assert_eq!(
            prop(&file, "/Sheet1/shape[1]", "line").as_deref(),
            Some("#0000FF:2")
        );
        assert_eq!(
            prop(&file, "/Sheet1/shape[1]", "name").as_deref(),
            Some("Shape 1")
        );
        let edited = file
            .set(
                "/Sheet1/picture[1]",
                props! { litchi_ops::Key::wire("width") => "6cm", litchi_ops::Key::wire("name") => "Logo", litchi_ops::Key::wire("alt") => "New" },
            )
            .must();
        assert_eq!(
            prop(&edited, "/Sheet1/picture[1]", "width").as_deref(),
            Some("2160000emu")
        );
        assert_eq!(
            prop(&edited, "/Sheet1/picture[1]", "name").as_deref(),
            Some("Logo")
        );
        let error = edited
            .set(
                "/Sheet1/shape[1]",
                props! { litchi_ops::Key::wire("rotation") => 45 },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        let error = edited
            .set(
                "/Sheet1/shape[1]",
                props! { litchi_ops::Key::wire("x") => 2 },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        let removed = edited
            .remove("/Sheet1/picture[1]")
            .must()
            .remove("/Sheet1/shape[1]")
            .must();
        assert_eq!(part(&removed, "content.xml"), before);
        assert_eq!(removed.query("picture").must().count(), 0);
    }
}

#[test]
fn conditional_formats_of_every_kind() {
    let file = calc();
    let before = part(&file, "content.xml");
    let styles = part(&file, "styles.xml");
    let added = file
        .add(
            "/sheet1/A1:A10",
            NewNode::wire("cf")
                .prop(litchi_ops::Key::wire("type"), "cellIs")
                .prop(litchi_ops::Key::wire("operator"), "greaterThan")
                .prop(litchi_ops::Key::wire("value"), "B1")
                .prop(litchi_ops::Key::wire("fill"), "#FFC7CE")
                .prop(litchi_ops::Key::wire("font.bold"), true),
        )
        .must();
    assert_eq!(added.path.to_string(), "/sheet[1]/cf[1]");
    let content = part(&added.file, "content.xml");
    assert!(content.contains("calcext:value=\"&gt;[.B1]\""), "{content}");
    assert!(part(&added.file, "styles.xml").contains("Litchi_CF_1"));
    let mut file = added.file;
    for (kind, extra) in [
        ("formula", vec![("formula", "MOD(A1,2)=1")]),
        ("containsText", vec![("text", "x")]),
        ("top10", vec![("rank", "3")]),
        ("belowAverage", vec![]),
        ("duplicateValues", vec![]),
        ("containsBlanks", vec![]),
        ("containsErrors", vec![]),
        ("timePeriod", vec![("period", "last7Days")]),
        ("colorScale", vec![("midColor", "#FFFF00")]),
        ("dataBar", vec![("color", "#00FF00"), ("minLength", "10")]),
        ("iconSet", vec![("iconset", "3Arrows")]),
    ] {
        let mut node = NewNode::wire("cf")
            .prop(litchi_ops::Key::wire("type"), kind)
            .prop(litchi_ops::Key::wire("ref"), "C1:C5");
        for (key, value) in extra {
            node = node.prop(litchi_ops::Key::wire(key), value);
        }
        file = file.add("/sheet1", node).must().file;
    }
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let types: Vec<String> = (1..=12)
            .map(|index| prop(&file, &format!("/sheet1/cf[{index}]"), "type").unwrap())
            .collect();
        assert_eq!(
            types,
            [
                "cellIs",
                "formula",
                "containsText",
                "topN",
                "aboveAverage",
                "duplicateValues",
                "containsBlanks",
                "containsErrors",
                "timePeriod",
                "colorScale",
                "dataBar",
                "iconSet"
            ]
        );
        assert_eq!(prop(&file, "/sheet1/cf[1]", "value").as_deref(), Some("B1"));
        assert_eq!(
            prop(&file, "/sheet1/cf[1]", "operator").as_deref(),
            Some("greaterThan")
        );
        assert_eq!(
            prop(&file, "/sheet1/cf[1]", "ref").as_deref(),
            Some("A1:A10")
        );
        assert_eq!(
            prop(&file, "/sheet1/cf[1]", "fill").as_deref(),
            Some("#FFC7CE")
        );
        assert_eq!(
            prop(&file, "/sheet1/cf[1]", "font.bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            prop(&file, "/sheet1/cf[2]", "formula").as_deref(),
            Some("MOD(A1,2)=1")
        );
        assert_eq!(prop(&file, "/sheet1/cf[3]", "text").as_deref(), Some("x"));
        assert_eq!(prop(&file, "/sheet1/cf[4]", "rank").as_deref(), Some("3"));
        assert_eq!(
            prop(&file, "/sheet1/cf[5]", "aboveAverage").as_deref(),
            Some("false")
        );
        assert_eq!(
            prop(&file, "/sheet1/cf[9]", "period").as_deref(),
            Some("last7Days")
        );
        assert!(prop(&file, "/sheet1/cf[10]", "midColor").is_some());
        assert_eq!(
            prop(&file, "/sheet1/cf[11]", "minLength").as_deref(),
            Some("10")
        );
        assert_eq!(
            prop(&file, "/sheet1/cf[12]", "iconset").as_deref(),
            Some("3Arrows")
        );
        let edited = file
            .set(
                "/sheet1/cf[1]",
                props! { litchi_ops::Key::wire("value") => "5", litchi_ops::Key::wire("ref") => "A1:A4", litchi_ops::Key::wire("font.italic") => true },
            )
            .must();
        assert_eq!(
            prop(&edited, "/sheet1/cf[1]", "value").as_deref(),
            Some("5")
        );
        assert_eq!(
            prop(&edited, "/sheet1/cf[1]", "ref").as_deref(),
            Some("A1:A4")
        );
        assert_eq!(
            prop(&edited, "/sheet1/cf[1]", "font.italic").as_deref(),
            Some("true")
        );
        let error = edited
            .set(
                "/sheet1/cf[1]",
                props! { litchi_ops::Key::wire("stopIfTrue") => true },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        let mut removed = edited;
        for _ in 0..12 {
            removed = removed.remove("/sheet1/cf[1]").must();
        }
        assert_eq!(part(&removed, "content.xml"), before);
        assert_eq!(part(&removed, "styles.xml"), styles);
    }
}

#[test]
fn validations_bind_cells() {
    let added = workbook()
        .add(
            "/Sheet1/B2:C4",
            NewNode::wire("dataValidation")
                .prop(litchi_ops::Key::wire("type"), "whole")
                .prop(litchi_ops::Key::wire("operator"), "between")
                .prop(litchi_ops::Key::wire("formula1"), "1")
                .prop(litchi_ops::Key::wire("formula2"), "10")
                .prop(litchi_ops::Key::wire("prompt"), "Pick")
                .prop(litchi_ops::Key::wire("errorStyle"), "warning"),
        )
        .must();
    assert_eq!(added.path.to_string(), "/sheet[1]/dataValidation[1]");
    let file = added
        .file
        .add(
            "/Sheet1",
            NewNode::wire("dataValidation")
                .prop(litchi_ops::Key::wire("ref"), "A1:A3")
                .prop(litchi_ops::Key::wire("type"), "list")
                .prop(litchi_ops::Key::wire("formula1"), "\"a,b,c\""),
        )
        .must()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(
            prop(&file, "/Sheet1/dataValidation[1]", "ref").as_deref(),
            Some("B2:C4")
        );
        assert_eq!(
            prop(&file, "/Sheet1/dataValidation[1]", "type").as_deref(),
            Some("whole")
        );
        assert_eq!(
            prop(&file, "/Sheet1/dataValidation[1]", "formula2").as_deref(),
            Some("10")
        );
        assert_eq!(
            prop(&file, "/Sheet1/dataValidation[1]", "prompt").as_deref(),
            Some("Pick")
        );
        assert_eq!(
            prop(&file, "/Sheet1/dataValidation[1]", "errorStyle").as_deref(),
            Some("warning")
        );
        assert_eq!(
            prop(&file, "/Sheet1/dataValidation[2]", "formula1").as_deref(),
            Some("\"a,b,c\"")
        );
        // Cell values survive the binding.
        assert_eq!(prop(&file, "/Sheet1/A3", "type").as_deref(), Some("String"));
        // The worksheet family refuses a cell write that would drop the
        // binding, so the validation stays whole.
        let error = file
            .set("/Sheet1/A2", props! { litchi_ops::Key::wire("value") => 7 })
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        let edited = file
            .set(
                "/Sheet1/dataValidation[1]",
                props! { litchi_ops::Key::wire("ref") => "D1:D2", litchi_ops::Key::wire("operator") => "greaterThan", litchi_ops::Key::wire("formula1") => "B1" },
            )
            .must();
        assert_eq!(
            prop(&edited, "/Sheet1/dataValidation[1]", "ref").as_deref(),
            Some("D1:D2")
        );
        assert_eq!(
            prop(&edited, "/Sheet1/dataValidation[1]", "formula1").as_deref(),
            Some("B1")
        );
        let error = edited
            .add(
                "/Sheet1/A2",
                NewNode::wire("dataValidation")
                    .prop(litchi_ops::Key::wire("type"), "decimal")
                    .prop(litchi_ops::Key::wire("operator"), "lessThan")
                    .prop(litchi_ops::Key::wire("formula1"), "3"),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument);
        let removed = edited
            .remove("/Sheet1/dataValidation[1]")
            .must()
            .remove("/Sheet1/dataValidation[1]")
            .must();
        assert_eq!(removed.query("dataValidation").must().count(), 0);
        assert!(!part(&removed, "content.xml").contains("content-validation"));
    }
}

#[test]
fn auto_filter_and_page_breaks() {
    let file = workbook();
    let before = part(&file, "content.xml");
    let added = file
        .add(
            "/Sheet1",
            NewNode::wire("autofilter").prop(litchi_ops::Key::wire("range"), "A1:C20"),
        )
        .must();
    assert_eq!(added.path.to_string(), "/sheet[1]/autofilter");
    let file = added
        .file
        .add(
            "/Sheet1",
            NewNode::wire("rowbreak").prop(litchi_ops::Key::wire("row"), 2),
        )
        .must()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("colbreak").prop(litchi_ops::Key::wire("col"), "B"),
        )
        .must()
        .file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(
            prop(&file, "/Sheet1/autofilter", "range").as_deref(),
            Some("A1:C20")
        );
        assert_eq!(
            prop(&file, "/Sheet1/rowbreak[1]", "row").as_deref(),
            Some("2")
        );
        assert_eq!(
            prop(&file, "/Sheet1/colbreak[1]", "col").as_deref(),
            Some("2")
        );
        let edited = file
            .set(
                "/Sheet1/autofilter",
                props! { litchi_ops::Key::wire("range") => "A1:B5" },
            )
            .must()
            .set(
                "/Sheet1/rowbreak[1]",
                props! { litchi_ops::Key::wire("row") => 3 },
            )
            .must();
        assert_eq!(
            prop(&edited, "/Sheet1/autofilter", "range").as_deref(),
            Some("A1:B5")
        );
        assert_eq!(
            prop(&edited, "/Sheet1/rowbreak[1]", "row").as_deref(),
            Some("3")
        );
        let error = edited
            .set(
                "/Sheet1/rowbreak[1]",
                props! { litchi_ops::Key::wire("min") => 1 },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        let removed = edited
            .remove("/Sheet1/autofilter")
            .must()
            .remove("/Sheet1/rowbreak[1]")
            .must()
            .remove("/Sheet1/colbreak[1]")
            .must();
        assert_eq!(removed.query("rowbreak").must().count(), 0);
        assert_eq!(removed.query("autofilter").must().count(), 0);
        let content = part(&removed, "content.xml");
        assert!(!content.contains("database-range"));
        assert!(!content.contains("fo:break-before=\"page\""));
        if before.len() == content.len() {
            assert_eq!(content, before);
        }
    }
}

#[test]
fn queries_list_features() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("autofilter").prop(litchi_ops::Key::wire("range"), "A1:A3"),
        )
        .must()
        .file
        .add(
            "/Sheet1/A1:A3",
            NewNode::wire("databar").prop(litchi_ops::Key::wire("color"), "#FF0000"),
        )
        .must()
        .file;
    assert_eq!(file.query("cf").must().count(), 1);
    assert_eq!(file.query("autofilter").must().count(), 1);
    assert_eq!(
        prop(&file, "/Sheet1/cf[1]", "type").as_deref(),
        Some("dataBar")
    );
}

#[test]
fn calc_view_replaces_the_original_sheet_entry_and_preserves_other_parts() {
    use litchi_ops::Key;
    let file = calc();
    let edited = file
        .set(
            "/sheet1",
            props! {Key::wire("freeze") => "B3", Key::wire("zoom") => 130},
        )
        .must();
    for path in ["content.xml", "styles.xml", "meta.xml"] {
        assert_eq!(part(&edited, path), part(&file, path));
    }
    let count = |f: &File| {
        part(f, "settings.xml")
            .matches("<config:config-item-map-entry")
            .count()
    };
    assert_eq!(count(&file), count(&edited));
    assert_eq!(prop(&edited, "/sheet1", "freeze").as_deref(), Some("B3"));
    assert_eq!(prop(&edited, "/sheet1", "zoom").as_deref(), Some("130"));
}

fn layout_file(table_attrs: &str, rows: &str) -> File {
    let xml = format!(
        concat!(
            r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
            r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
            r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
            r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3">"#,
            r#"<office:automatic-styles><style:style style:name="ce1" style:family="table-cell"/>"#,
            r#"<style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="18pt"/></style:style>"#,
            r#"</office:automatic-styles><office:body><office:spreadsheet>"#,
            r#"<table:table table:name="Data"{}><table:table-column/>{}</table:table>"#,
            r#"</office:spreadsheet></office:body></office:document-content>"#,
        ),
        table_attrs, rows
    );
    let book = litchi_ods::Builder::new().content_xml(xml).build().unwrap();
    litchi_ops::open_bytes(book.as_bytes().to_vec()).must()
}

#[test]
fn dump_keeps_cells_together_for_hidden_filtered_and_styled_rows() {
    use litchi_ops::{BatchMode, Key};
    let mut rows = String::new();
    for i in 0..128 {
        let visibility = ["visible", "collapse", "filter"][i % 3];
        rows.push_str(&format!(r#"<table:table-row table:visibility="{visibility}" table:style-name="ro1" table:default-cell-style-name="ce1"><table:table-cell office:value-type="float" office:value="{i}"><text:p>{i}</text:p></table:table-cell></table:table-row>"#));
    }
    let file = layout_file("", &rows)
        .set(
            "/Data/col[A]",
            props! {Key::wire("width") => "2cm", Key::wire("hidden") => true},
        )
        .must()
        .set(
            "/Data",
            props! {
                Key::wire("tabColor") => "#FF1234",
                Key::wire("freeze") => "B3",
                Key::wire("zoom") => 120,
                Key::wire("gridlines") => false,
                Key::wire("direction") => "rtl",
                Key::wire("printArea") => "A1:A5",
                Key::wire("protect") => true,
            },
        )
        .must();
    let dump = file.dump().must();
    assert_eq!(dump.warnings().len(), 1);
    assert_eq!(dump.warnings()[0].code(), Code::UnsupportedProperty);
    let items = dump.items();
    assert_eq!(items.len(), 130);
    for (i, item) in items[2..].iter().enumerate() {
        assert_eq!(
            item.path.as_deref().unwrap(),
            format!("/sheet[1]/A{}", i + 1)
        );
    }
    let replay = litchi_ops::create(FileFormat::Ods)
        .must()
        .batch(items, BatchMode::Atomic)
        .must()
        .into_file();
    assert_eq!(file.text().must(), replay.text().must());
    assert_eq!(dump.items(), replay.dump().must().items());
}

#[test]
fn cell_splices_preserve_visibility_on_split_row_runs() {
    use litchi_ops::Key;
    let rows = concat!(
        r#"<table:table-row table:visibility="filter" table:number-rows-repeated="3">"#,
        r#"<table:table-cell office:value-type="float" office:value="7"/></table:table-row>"#,
    );
    let file = layout_file("", rows)
        .set("/Data/A2", props! {Key::wire("value") => 8})
        .must()
        .set("/Data/row[3]", props! {Key::wire("hidden") => true})
        .must()
        .set("/Data/A3", props! {Key::wire("value") => 9})
        .must();
    let xml = part(&file, "content.xml");
    assert_eq!(xml.matches(r#"table:visibility="filter""#).count(), 2);
    assert_eq!(xml.matches(r#"table:visibility="collapse""#).count(), 1);
    assert_eq!(file.query("row[hidden=true]").must().count(), 3);
    assert_eq!(prop(&file, "/Data/A3", "value").as_deref(), Some("9"));
}

#[test]
fn the_last_visible_sheet_stays_visible_through_replay() {
    use litchi_ops::Key;
    let file = calc()
        .set("/sheet1", props! {Key::wire("hidden") => true})
        .must();
    let error = file
        .set("/sheet2", props! {Key::wire("hidden") => true})
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
    assert_eq!(error.property_wire(), Some("hidden"));
    let dump = file.dump().must();
    let replay = litchi_ops::create(FileFormat::Ods)
        .must()
        .batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .must()
        .into_file();
    assert_eq!(prop(&replay, "/sheet1", "hidden").as_deref(), Some("true"));
}

#[test]
fn protection_can_only_be_cleared_separately_without_a_key() {
    use litchi_ops::Key;
    let file = calc();
    let locked = file
        .set("/sheet2", props! {Key::wire("protect") => true})
        .must();
    assert_eq!(
        locked
            .set(
                "/sheet2",
                props! {Key::wire("protect")=>false, Key::wire("tabColor")=>"#1155AA"}
            )
            .unwrap_err()
            .code(),
        Code::DocumentProtected
    );
    let unlocked = reopen(&locked, false)
        .set("/sheet2", props! {Key::wire("protect")=>false})
        .must();
    assert_eq!(
        prop(&unlocked, "/sheet2", "protect").as_deref(),
        Some("false")
    );
    unlocked
        .set("/sheet2/A1", props! {Key::wire("value") => 123})
        .must();
    let keyed = layout_file(
        r#" table:protected="true" table:protection-key="AQI=""#,
        "<table:table-row/>",
    );
    assert_eq!(
        keyed
            .set("/Data", props! {Key::wire("protect")=>false})
            .unwrap_err()
            .code(),
        Code::DocumentProtected
    );
    let package = litchi_ods::Package::from_bytes(&file.to_bytes().must()).unwrap();
    let mut edit = package.edit().unwrap();
    edit.protection(|metadata| {
        metadata.document_mut().structure_protected = Some(true);
        Ok(())
    })
    .unwrap();
    let bytes = edit.commit().unwrap().into_package().as_bytes().to_vec();
    let structural = litchi_ops::open_bytes(bytes).must();
    assert_eq!(
        structural
            .set("/sheet2", props! {Key::wire("protect") => false})
            .unwrap_err()
            .code(),
        Code::DocumentProtected
    );
}

#[test]
fn freezing_scrolled_views_resets_only_the_fixed_axes() {
    use litchi_ops::Key;
    use std::io::{Cursor, Write};
    let file = calc();
    let xml = part(&file, "settings.xml");
    let (start, rest) = xml
        .split_once("<config:config-item-map-indexed config:name=\"Views\">")
        .unwrap();
    let (view, end) = rest
        .split_once("</config:config-item-map-indexed>")
        .unwrap();
    let scroll = view
        .replace(
            "PositionLeft\" config:type=\"int\">0",
            "PositionLeft\" config:type=\"int\">8",
        )
        .replace(
            "PositionTop\" config:type=\"int\">0",
            "PositionTop\" config:type=\"int\">12",
        );
    assert_ne!(scroll, view);
    let settings = format!(
        "{start}<config:config-item-map-indexed config:name=\"Views\">{scroll}{scroll}</config:config-item-map-indexed>{end}"
    );
    let mut input = zip::ZipArchive::new(Cursor::new(file.to_bytes().must())).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..input.len() {
        let entry = input.by_index(i).unwrap();
        if entry.name().unwrap() == "settings.xml" {
            output
                .start_file("settings.xml", zip::write::SimpleFileOptions::default())
                .unwrap();
            output.write_all(settings.as_bytes()).unwrap();
        } else {
            output.raw_copy_file(entry).unwrap();
        }
    }
    let mut file = litchi_ops::open_bytes(output.finish().unwrap().into_inner()).must();
    for (freeze, left, top, right, bottom) in
        [("D1", 0, 12, 3, 0), ("C5", 0, 0, 2, 4), ("B2", 0, 0, 1, 1)]
    {
        file = file
            .set("/sheet1", props! {Key::wire("freeze")=>freeze})
            .must();
        let xml = part(&file, "settings.xml");
        assert!(xml.contains(&scroll));
        let entry = xml
            .split_once("config:name=\"sheet1\"")
            .unwrap()
            .1
            .split_once("</config:config-item-map-entry>")
            .unwrap()
            .0;
        for (key, n) in [
            ("PositionLeft", left),
            ("PositionTop", top),
            ("PositionRight", right),
            ("PositionBottom", bottom),
        ] {
            assert!(
                entry.contains(&format!("config:name=\"{key}\" config:type=\"int\">{n}<")),
                "{entry}"
            );
        }
    }
}

#[test]
fn clear_layout_and_edit_group_boundaries_without_expanding_padding() {
    use litchi_ops::Key;
    let rows = concat!(
        r#"<table:table-header-rows><table:table-row table:number-rows-repeated="2"><table:table-cell/></table:table-row></table:table-header-rows>"#,
        r#"<table:table-row-group><table:table-row table:number-rows-repeated="1048574"><table:table-cell/></table:table-row></table:table-row-group>"#
    );
    let mut file = layout_file("", rows);
    for (path, dimension) in [
        ("/Data/row[2]", "height"),
        ("/Data/row[1048576]", "height"),
        ("/Data/col[XFD]", "width"),
    ] {
        file = file
            .set(
                path,
                props! {Key::wire(dimension) => "20pt", Key::wire("style") => "ce1"},
            )
            .must();
        assert_eq!(prop(&file, path, dimension).as_deref(), Some("20pt"));
        assert_eq!(prop(&file, path, "style").as_deref(), Some("ce1"));
        file = file.set(path, props! {Key::wire("style")=>""}).must();
        assert_eq!(prop(&file, path, "style"), None);
    }
    assert_eq!(prop(&file, "/Data/row[1048575]", "height"), None);
    assert!(part(&file, "content.xml").len() < 8192);
    let original = file
        .set("/Data", props! {Key::wire("tabColor")=>"#ABCDEF"})
        .must();
    for value in ["none", ""] {
        let cleared = original
            .set("/Data", props! {Key::wire("tabColor")=>value})
            .must();
        assert_eq!(prop(&cleared, "/Data", "tabColor"), None);
    }
    let cleared = original
        .set(
            "/Data",
            props! {Key::wire("tabColor")=>litchi_ops::PropValue::Null},
        )
        .must();
    assert_eq!(prop(&cleared, "/Data", "tabColor"), None);
}

fn chart_book() -> File {
    litchi_ops::open(format!(
        "{}/../../test-data/odf/charts/shared-axis.ods",
        env!("CARGO_MANIFEST_DIR")
    ))
    .must()
}

#[test]
fn chart_edits_are_local_reversible_and_replayable() {
    use litchi_ops::{BatchMode, Key};
    let file = chart_book();
    let path = "/sheet[1]/chart[1]";
    let y = "/Sheet1/chart[1]/axis[@role=value]";
    let x = "/Sheet1/chart[1]/axis[1]";
    assert_eq!(prop(&file, x, "role").as_deref(), Some("category"));
    assert_eq!(prop(&file, y, "role").as_deref(), Some("value"));
    assert_eq!(file.query("axis").must().count(), 2);
    assert_eq!(file.get(path).must().view().child_count().must(), Some(2));
    assert_eq!(file.get(y).must().view().child_count().must(), Some(0));
    let commit = file
        .edit(|tx| {
            tx.set(
                path,
                props! {
                    Key::wire("title")=>"Sales & <units>",Key::wire("title.bold")=>true,
                    Key::wire("title.font")=>"Liberation Sans",Key::wire("title.size")=>"16pt",
                    Key::wire("title.color")=>"#2266AA",Key::wire("legend")=>"right",
                    Key::wire("catTitle")=>"Region",Key::wire("axisTitle")=>"Units",
                    Key::wire("axisMin")=>1, Key::wire("axisMax")=>50, Key::wire("majorUnit")=>10,
                    Key::wire("minorUnit")=>2,Key::wire("gapwidth")=>120,Key::wire("overlap")=>-25,
                    Key::wire("minorGridlines")=>true,Key::wire("axisOrientation")=>"maxMin"
                },
            )?;
            tx.set(y, props! {Key::wire("visible")=>false})?;
            Ok(())
        })
        .must();
    let after = reopen(commit.file(), true);
    for (key, value) in [
        ("title", "Sales & <units>"),
        ("legend", "right"),
        ("title.font", "Liberation Sans"),
        ("title.bold", "true"),
        ("title.color", "#2266AA"),
        ("gapWidth", "120"),
        ("overlap", "-25"),
        ("catTitle", "Region"),
    ] {
        assert_eq!(prop(&after, path, key).as_deref(), Some(value), "{key}");
    }
    for (key, value) in [
        ("title", "Units"),
        ("visible", "false"),
        ("min", "1"),
        ("max", "50"),
        ("majorUnit", "10"),
        ("minorUnit", "2"),
        ("minorGridlines", "true"),
        ("axisOrientation", "maxMin"),
    ] {
        assert_eq!(prop(&after, y, key).as_deref(), Some(value), "{key}");
    }
    assert_eq!(prop(&after, x, "visible").as_deref(), Some("true"));
    assert_eq!(prop(&after, x, "min"), None);
    let cleared = after
        .set(
            y,
            props! {Key::wire("majorGridlines") => false, Key::wire("minorGridlines") => false},
        )
        .must();
    assert_eq!(
        prop(&cleared, y, "majorGridlines").as_deref(),
        Some("false")
    );
    assert_eq!(
        prop(&cleared, y, "minorGridlines").as_deref(),
        Some("false")
    );
    let old = file.to_bytes().must();
    let new = after.to_bytes().must();
    let same = litchi_odf_common::package::edit::raw_identical_members(&old, &new).unwrap();
    let archive = zip::ZipArchive::new(std::io::Cursor::new(&old)).unwrap();
    for name in archive
        .file_names()
        .map(Result::unwrap)
        .filter(|n| !n.ends_with('/') && n != "Sales/content.xml")
    {
        assert!(same.contains(name.as_ref()), "{name}");
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .must()
            .to_bytes()
            .must(),
        old
    );
    let dump = after.dump().must();
    let replay = litchi_ops::create(FileFormat::Ods)
        .must()
        .batch(dump.items(), BatchMode::Atomic)
        .must()
        .into_file();
    assert_eq!(replay.text().must(), after.text().must());
}

#[test]
fn chart_rejects_lossy_properties() {
    use litchi_ops::Key;
    let file = chart_book();
    let path = "/Sheet1/chart[1]";
    for (key, value) in [
        ("logBase", "2"),
        ("minorUnit", "3"),
        ("legend.overlay", "true"),
        ("gapWidth", "501"),
        ("title.color", "accent1"),
    ] {
        let err = file.set(path, props! {Key::wire(key)=>value}).unwrap_err();
        assert!(
            matches!(
                err.code(),
                Code::UnsupportedCapability | Code::InvalidValue | Code::UnsupportedProperty
            ),
            "{key}: {err}"
        );
    }
    let file = file
        .set(
            path,
            props! {Key::wire("logBase")=>10,Key::wire("legend")=>"left"},
        )
        .must();
    assert_eq!(prop(&file, path, "logBase").as_deref(), Some("10"));
    let file = file
        .set(
            path,
            props! {Key::wire("legend")=>"none",Key::wire("logBase")=>"linear"},
        )
        .must();
    assert_eq!(prop(&file, path, "legend").as_deref(), Some("none"));
    assert_eq!(prop(&file, path, "logBase"), None);
}

mod chart {
    use super::*;
    use litchi_ops::Key;
    use std::io::{Cursor, Write};

    const ROOT: &str = "/Sheet1/chart[1]";
    const Y: &str = "/Sheet1/chart[1]/axis[@role=value]";
    const XML: &str = include_str!("../../../test-data/odf/charts/formatted-title.xml");
    const PART: &str = "Sales/content.xml";

    fn with_part(xml: &str, signed: bool) -> File {
        let mut input = zip::ZipArchive::new(Cursor::new(chart_book().to_bytes().must())).unwrap();
        let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for i in 0..input.len() {
            let entry = input.by_index(i).unwrap();
            if entry.name().unwrap() == PART {
                output
                    .start_file(PART, zip::write::SimpleFileOptions::default())
                    .unwrap();
                output.write_all(xml.as_bytes()).unwrap();
            } else {
                output.raw_copy_file(entry).unwrap();
            }
        }
        if signed {
            output
                .start_file(
                    "META-INF/documentsignatures.xml",
                    zip::write::SimpleFileOptions::default(),
                )
                .unwrap();
            output.write_all(b"<signatures/>").unwrap();
        }
        litchi_ops::open_bytes(output.finish().unwrap().into_inner()).must()
    }

    #[test]
    fn title_properties_resolve_the_span_over_the_chart_and_isolate_shared_styles() {
        let f = with_part(XML, false);
        for (k, v) in [
            ("title.size", "14pt"),
            ("title.font", "Calibri"),
            ("title.color", "#595959"),
            ("title.bold", "false"),
        ] {
            let value = f
                .get(ROOT)
                .must()
                .view()
                .format()
                .must()
                .find(|p| p.key() == k)
                .unwrap()
                .to_string();
            assert_eq!(value, v, "{k}");
        }
        let f = f
            .set(
                ROOT,
                props! {
                    Key::wire("title.size") => "30pt",
                    Key::wire("title.color") => "#FF0000",
                    Key::wire("title.font") => "Liberation Serif",
                    Key::wire("title.bold") => true,
                },
            )
            .must();
        let xml = part(&f, PART);
        let name = xml
            .split_once("<text:span text:style-name=\"")
            .unwrap()
            .1
            .split('"')
            .next()
            .unwrap();
        let style = xml
            .split_once(&format!("style:name=\"{name}\""))
            .unwrap()
            .1
            .split("</style:style>")
            .next()
            .unwrap();
        for attr in [
            "fo:font-size=\"30pt\"",
            "fo:color=\"#FF0000\"",
            "fo:font-family=\"Liberation Serif\"",
            "fo:font-weight=\"bold\"",
        ] {
            assert!(style.contains(attr), "{style}");
        }
        assert!(xml.contains("<text:span text:style-name=\"T1\">Region</text:span>"));
        assert!(xml.contains("fo:font-family=\"Calibri\""));
        assert_eq!(prop(&f, ROOT, "title.color").as_deref(), Some("#FF0000"));
    }

    #[test]
    fn same_style_runs_keep_their_boundaries_and_reuse_the_new_style() {
        let text = XML.replace(
            ">Sales</text:span>",
            ">North</text:span><text:span text:style-name=\"T1\">South</text:span>",
        );
        let file = with_part(&text, false);
        let xml = part(&file, PART);
        let count = xml.matches("<style:style ").count();
        let file = file
            .set(ROOT, props! {Key::wire("title.bold") => true})
            .must()
            .set(ROOT, props! {Key::wire("title.color") => "#112233"})
            .must();
        let xml = part(&file, PART);
        assert_eq!(xml.matches("<style:style ").count(), count + 1);
        assert_eq!(xml.matches("text:style-name=\"T1\"").count(), 1);
        assert!(xml.contains(">North</text:span>"));
        assert!(xml.contains(">South</text:span>"));
        assert_eq!(prop(&file, ROOT, "title").as_deref(), Some("NorthSouth"));
    }

    #[test]
    fn text_edits_keep_the_first_run_of_chart_and_axis_titles() {
        let xml = XML.replace(
            ">Sales</text:span>",
            ">First</text:span><text:span text:style-name=\"T2\">Second</text:span>",
        );
        let f = with_part(&xml, false)
            .set(
                ROOT,
                props! {
                    Key::wire("title") => "Total",
                    Key::wire("axisTitle") => "Units",
                    Key::wire("catTitle") => "Place",
                },
            )
            .must();
        let xml = part(&f, PART);
        for (style, text) in [("T1", "Total"), ("T1", "Place"), ("T2", "Units")] {
            assert!(xml.contains(&format!(
                "<text:span text:style-name=\"{style}\"><![CDATA[{text}]]></text:span>"
            )));
        }
        assert_eq!(prop(&f, ROOT, "title").as_deref(), Some("Total"));
        let f = f.set(Y, props! {Key::wire("title")=>"Count"}).must();
        assert!(part(&f, PART).contains("text:style-name=\"T2\"><![CDATA[Count]]>"));
    }

    #[test]
    fn alternating_edits_stop_adding_styles_after_separation() {
        let mut f = chart_book();
        let initial = part(&f, PART).matches("<style:style ").count();
        for i in 1..=6 {
            f = f
                .set(
                    ROOT,
                    props! {Key::wire("title.bold")=> i%2==1,Key::wire("axisMin")=>i},
                )
                .must();
            assert_eq!(part(&f, PART).matches("<style:style ").count(), initial + 1);
        }
    }

    #[test]
    fn reported_values_are_dropped_before_any_assignment() {
        let f = with_part(XML, false);
        let bytes = f.to_bytes().must();
        for path in [ROOT, Y] {
            let mut pairs: Vec<_> = f
                .get(path)
                .must()
                .view()
                .format()
                .must()
                .filter(|p| p.key() != "role")
                .map(|p| (p.key(), p.to_string()))
                .collect();
            let real = if path == ROOT { "gapWidth" } else { "max" };
            let expected = f
                .set(path, props! {Key::wire(real)=>50})
                .must()
                .to_bytes()
                .must();
            for first in [true, false] {
                let set = |pairs: Vec<_>| {
                    f.set(path, litchi_ops::Props::from_wire(pairs))
                        .must()
                        .to_bytes()
                        .must()
                };
                assert!(
                    set(pairs.clone()) == bytes,
                    "{path} rewrote identical values"
                );
                let mut mixed = pairs.clone();
                mixed.insert(
                    if first { 0 } else { mixed.len() },
                    (real, "50".to_string()),
                );
                assert!(
                    set(mixed) == expected,
                    "{path} also changed unrelated fields"
                );
                pairs.reverse();
            }
        }
    }

    #[test]
    fn major_unit_preserves_the_minor_interval_or_refuses() {
        let f = chart_book()
            .set(
                ROOT,
                props! {Key::wire("majorUnit")=>10,Key::wire("minorUnit")=>2},
            )
            .must();
        let updated = f.set(Y, props! {Key::wire("majorUnit")=>50}).must();
        assert_eq!(prop(&updated, ROOT, "minorUnit").as_deref(), Some("2"));
        for pairs in [
            [("majorUnit", 50), ("minorUnit", 2)],
            [("minorUnit", 2), ("majorUnit", 50)],
        ] {
            let same = f.set(ROOT, litchi_ops::Props::from_wire(pairs)).must();
            assert!(same.to_bytes().must() == updated.to_bytes().must());
        }
        let err = f
            .set(ROOT, props! {Key::wire("majorUnit")=>11})
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("majorUnit"));
        assert!(err.to_string().contains("minorUnit"));
    }

    #[test]
    fn refusals_explain_the_property() {
        for (xml, k, reason) in [
            (XML.to_owned(), "minorUnit", "majorUnit"),
            (XML.replace("chart:bar", "chart:line"), "gapWidth", "bar"),
            (
                XML.replace(
                    "Sales</text:span>",
                    "Sales</text:span></text:p><text:p>More",
                ),
                "title",
                "paragraph",
            ),
        ] {
            let err = with_part(&xml, false)
                .set(ROOT, props! {Key::wire(k)=>"3"})
                .unwrap_err();
            assert_eq!(err.property_wire(), Some(k));
            assert!(err.to_string().contains(reason), "{err}");
        }
        let err = chart_book()
            .set("/Sheet1/chart[1]/axis[1]", props! {Key::wire("min") => 3})
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("min"));
        assert!(err.to_string().contains("category"));
        let err = with_part(XML, false)
            .set(
                ROOT,
                props! {Key::wire("title")=>"",Key::wire("title.bold")=>true},
            )
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("title.bold"));
        assert!(err.to_string().contains("title"));
    }

    #[test]
    fn signed_package_refusal_mentions_the_signature() {
        let err = with_part(XML, true)
            .set(ROOT, props! {Key::wire("title")=>"New"})
            .unwrap_err();
        assert!(err.to_string().contains("sign"), "{err}");
    }

    #[test]
    fn query_propagates_a_malformed_chart() {
        let file = with_part("<bad", false);
        assert_eq!(file.get(ROOT).unwrap_err().code(), Code::CorruptFile);
        let err = file.query("chart").and_then(|m| m.first()).unwrap_err();
        assert_eq!(err.code(), Code::CorruptFile);
    }
}
