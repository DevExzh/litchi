//! Worksheet edits shared by Excel's two package formats.
#![cfg(all(feature = "xlsx", feature = "xlsb"))]

use litchi_core::FileFormat;
use litchi_ops::{File, Key, NewNode, OpenOptions, SourceMode, props};

const EXCEL: [FileFormat; 2] = [FileFormat::Xlsx, FileFormat::Xlsb];

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==";

fn reopen(file: &File, mode: SourceMode) -> File {
    litchi_ops::open_bytes_with(
        file.to_bytes().unwrap(),
        &OpenOptions::new().source_mode(mode),
    )
    .unwrap()
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|p| p.value().to_string())
}

#[test]
fn moving_a_note_by_its_anchor_preserves_its_body_and_rejects_collisions() {
    let path = "/Sheet1/comment[1]";
    for format in EXCEL {
        let mut file = litchi_ops::create(format).unwrap();
        for cell in ["B3", "D8"] {
            file = file
                .add(
                    "/Sheet1",
                    NewNode::wire("comment")
                        .prop(Key::wire("ref"), cell)
                        .prop(Key::wire("text"), "Review")
                        .prop(Key::wire("author"), "Taylor"),
                )
                .unwrap()
                .file;
        }
        let set = |f: &File, target: &str| f.set(path, props! {Key::wire("anchoredTo") => target});
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file = reopen(&file, mode);
            let before = file.to_bytes().unwrap();
            assert_eq!(
                set(&file, "/Sheet1/B3").unwrap().to_bytes().unwrap(),
                before
            );
            for invalid in ["/Other/B2", "/Sheet1/D8", "D1", "/Sheet1/A0"] {
                assert!(set(&file, invalid).is_err());
            }
            let moved = set(&file, "/Sheet1/C4").unwrap();
            let read = reopen(&moved, mode);
            assert_eq!(
                property(&read, path, "anchoredTo").as_deref(),
                Some("/Sheet1/C4")
            );
            assert_eq!(property(&read, path, "text").as_deref(), Some("Review"));
            assert_eq!(property(&read, path, "author").as_deref(), Some("Taylor"));
            assert_eq!(file.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn visibility_selects_all_three_native_states() {
    for format in EXCEL {
        let file = litchi_ops::create(format).unwrap();
        let mut book = file
            .add(
                "/",
                NewNode::wire("sheet").prop(Key::wire("name"), "Second"),
            )
            .unwrap()
            .file;
        for state in ["veryHidden", "hidden", "visible"] {
            book = book
                .set("/Second", props! {Key::wire("visibility") => state})
                .unwrap();
            let read = reopen(&book, SourceMode::Auto);
            assert_eq!(
                property(&read, "/Second", "visibility").as_deref(),
                (state != "visible").then_some(state)
            );
        }
        assert!(
            book.set(
                "/Second",
                props! {Key::wire("visibility") => "hidden", Key::wire("hidden")=>false}
            )
            .is_err()
        );
    }
}

fn style() -> litchi_ops::Props<'static> {
    litchi_ops::Props::new()
        .with(Key::wire("text"), "Net <budget> & sales")
        .with(Key::wire("geometry"), "ellipse")
        .with(Key::wire("fill"), "#347E6B")
        .with(Key::wire("line"), "#112233:1.5")
        .with(Key::wire("color"), "FFCC00")
        .with(Key::wire("font"), "Liberation Sans")
        .with(Key::wire("size"), "14pt")
        .with(Key::wire("bold"), true)
        .with(Key::wire("italic"), true)
        .with(Key::wire("underline"), "single")
        .with(Key::wire("align"), "center")
        .with(Key::wire("valign"), "middle")
        .with(Key::wire("margin"), "2,3,4,5")
}

#[test]
fn drawing_appearance_reopens_in_both_owners_and_edits_only_the_selected_object() {
    use litchi_ops::{BatchItem, BatchMode};
    for format in EXCEL {
        let mut file = litchi_ops::create(format).unwrap();
        for (name, anchor) in [("Left", "B2:E6"), ("Right", "G2:J6")] {
            file = file
                .add(
                    "/Sheet1",
                    NewNode::wire("shape")
                        .prop(Key::wire("name"), name)
                        .prop(Key::wire("anchor"), anchor)
                        .prop(Key::wire("text"), "original")
                        .prop(Key::wire("fill"), "accent1"),
                )
                .unwrap()
                .file;
        }
        let original = file.to_bytes().unwrap();
        let path = "/Sheet1/shape[2]";
        let changed = file.set(path, style()).unwrap();
        let tx = file.edit(|e| e.set(path, style())).unwrap();
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(style());
        let batch = file.batch(&[item], BatchMode::Atomic).unwrap();
        assert_eq!(tx.file().to_bytes().unwrap(), changed.to_bytes().unwrap());
        assert_eq!(
            batch.file().to_bytes().unwrap(),
            changed.to_bytes().unwrap()
        );
        for mode in [SourceMode::Eager, SourceMode::Auto] {
            let read = reopen(&changed, mode);
            for (key, expected) in [
                ("text", "Net <budget> & sales"),
                ("geometry", "ellipse"),
                ("fill", "#347E6B"),
                ("line", "#112233:1.5"),
                ("font", "Liberation Sans"),
                ("size", "14pt"),
                ("bold", "true"),
                ("italic", "true"),
                ("underline", "single"),
                ("align", "center"),
                ("valign", "middle"),
                ("margin", "2pt,3pt,4pt,5pt"),
            ] {
                assert_eq!(
                    property(&read, path, key).as_deref(),
                    Some(expected),
                    "{format:?} {key}"
                );
            }
            assert!(property(&read, path, "color").unwrap().contains("FFCC00"));
            assert_eq!(
                property(&read, "/Sheet1/shape[1]", "text").as_deref(),
                Some("original")
            );
            assert_eq!(
                read.set(path, style()).unwrap().to_bytes().unwrap(),
                read.to_bytes().unwrap()
            );
        }
        for (key, bad) in [
            ("fill", "#11223344"),
            ("line", "112233:5ptpt"),
            ("geometry", "badShape"),
            ("margin", "1,2"),
            ("size", "2e0pt"),
            ("align", "invalid"),
        ] {
            assert!(
                file.set(
                    path,
                    props! {Key::wire("text")=>"pending",Key::wire(key)=>bad}
                )
                .is_err(),
                "{key}"
            );
        }
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn real_excel_shapes_keep_their_anchor_and_neighboring_pictures() {
    for bytes in [
        include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsx")
            .as_slice(),
        include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb")
            .as_slice(),
    ] {
        let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let path = file
            .query("shape")
            .unwrap()
            .next()
            .unwrap()
            .unwrap()
            .positional_path()
            .to_string();
        let after = file.set(&path, style()).unwrap();
        let read = reopen(&after, SourceMode::Auto);
        assert_eq!(
            property(&read, &path, "text").as_deref(),
            Some("Net <budget> & sales")
        );
        for key in ["x", "y", "width", "height", "name"] {
            assert_eq!(property(&read, &path, key), property(&file, &path, key));
        }
        assert_eq!(
            read.query("picture").unwrap().count(),
            file.query("picture").unwrap().count()
        );
    }
}

#[test]
fn picture_titles_preserve_geometry_and_anchor_changes_are_refused() {
    let path = "/Sheet1/picture[1]";
    for format in EXCEL {
        let file = litchi_ops::create(format)
            .unwrap()
            .add(
                "/Sheet1",
                NewNode::wire("picture")
                    .prop(Key::wire("src"), PNG)
                    .prop(Key::wire("anchor"), "D2:G5"),
            )
            .unwrap()
            .file;
        // Spanning four columns requires real font and grid metrics. The
        // stored transform is not reliable, even with the default widths.
        assert!(
            file.set(path, props! {Key::wire("anchorMode")=>"oneCell"})
                .is_err()
        );
        if format == FileFormat::Xlsx {
            let wide = change_xml(&file, "/xl/worksheets/sheet1.xml", |xml| {
                xml.replacen(
                    "<sheetData",
                    r#"<cols><col min="1" max="3" width="50" customWidth="1"/></cols><sheetData"#,
                    1,
                )
            });
            assert!(
                wide.set(path, props! {Key::wire("anchorMode")=>"absolute"})
                    .is_err()
            );
        }
        let file = change_xml(&file, DRAWING, |xml| {
            let a = xml.find("<xdr:from>").unwrap();
            let b = xml.find("<xdr:pic>").unwrap();
            let mut changed = xml.to_owned();
            changed.replace_range(a..b,concat!(
                "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>36000</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>18000</xdr:rowOff></xdr:from>",
                "<xdr:to><xdr:col>0</xdr:col><xdr:colOff>396000</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>162000</xdr:rowOff></xdr:to>"));
            let a = changed.find("<a:xfrm>").unwrap();
            let b = changed.find("</a:xfrm>").unwrap();
            changed.replace_range(
                a..b,
                r#"<a:xfrm><a:off x="36000" y="18000"/><a:ext cx="360000" cy="144000"/>"#,
            );
            changed
        });
        for (old, bad) in [
            (r#"cx="360000""#, r#"cx="12700""#),
            (r#"x="36000""#, r#"x="0""#),
        ] {
            let inconsistent = change_xml(&file, DRAWING, |xml| xml.replace(old, bad));
            assert!(
                inconsistent
                    .set(path, props! {Key::wire("anchorMode")=>"oneCell"})
                    .is_err()
            );
        }
        // Even consistent offsets within A1 can exceed the effective width.
        // Hidden rows and custom heights also change the rendered geometry.
        let beyond = change_xml(&file, DRAWING, |xml| {
            xml.replace("396000", "1160000")
                .replace(">36000<", ">800000<")
                .replace("x=\"36000\"", "x=\"800000\"")
        });
        let mut cases = vec![file, beyond];
        if format == FileFormat::Xlsx {
            for row in [
                r#"<row r="1" hidden="1"/>"#,
                r#"<row r="1" ht="1" customHeight="1"/>"#,
            ] {
                cases.push(change_xml(&cases[0], "/xl/worksheets/sheet1.xml", |xml| {
                    xml.replace("<sheetData/>", &format!("<sheetData>{row}</sheetData>"))
                }));
            }
        }
        for source in cases {
            let before = source.to_bytes().unwrap();
            for mode in ["oneCell", "absolute"] {
                assert!(
                    source
                        .set(path, props! {Key::wire("anchorMode")=>mode})
                        .is_err()
                );
                assert!(
                    source
                        .set(
                            path,
                            props! {Key::wire("title")=>"Photo",Key::wire("anchorMode")=>mode}
                        )
                        .is_err()
                );
            }
            assert_eq!(source.to_bytes().unwrap(), before);
            let current = source
                .set(path, props! {Key::wire("title")=>"Photo"})
                .unwrap();
            let read = reopen(&current, SourceMode::Auto);
            assert_eq!(property(&read, path, "title").as_deref(), Some("Photo"));
            for key in ["anchorMode", "fileSize", "x", "y", "width", "height"] {
                assert_eq!(property(&read, path, key), property(&source, path, key));
            }
            let same = read
                .set(path, props! {Key::wire("title")=>"Photo"})
                .unwrap();
            assert_eq!(read.to_bytes().unwrap(), same.to_bytes().unwrap());
        }
    }
}

const LINE: &str = "/Line_013/chart[1]/series[1]";
const VALUE_AXIS: &str = "/Line_013/chart[1]/axis[@role=value]";

fn line_style() -> litchi_ops::Props<'static> {
    litchi_ops::Props::new()
        .with(Key::wire("marker"), "diamond")
        .with(Key::wire("markerSize"), 12)
        .with(Key::wire("markerColor"), "#D01C55")
        .with(Key::wire("lineWidth"), 3.5)
        .with(Key::wire("lineDash"), "dash")
}
fn axis_style() -> litchi_ops::Props<'static> {
    litchi_ops::Props::new()
        .with(Key::wire("majorUnit"), 10)
        .with(Key::wire("minorUnit"), 2)
        .with(Key::wire("majorGridlines"), false)
        .with(Key::wire("minorGridlines"), true)
        .with(Key::wire("visible"), true)
        .with(Key::wire("format"), "0.00")
}

#[test]
fn chart_edits_keep_the_series_references_and_unselected_charts() {
    for bytes in [
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsx")
            .as_slice(),
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsb")
            .as_slice(),
    ] {
        let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let before = file.to_bytes().unwrap();
        let after = file
            .set(LINE, line_style())
            .unwrap()
            .set(VALUE_AXIS, axis_style())
            .unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let read = reopen(&after, mode);
            for (key, expected) in [
                ("marker", "diamond"),
                ("markerSize", "12"),
                ("markerColor", "#D01C55"),
                ("lineWidth", "3.5"),
                ("lineDash", "dash"),
            ] {
                assert_eq!(
                    property(&read, LINE, key).as_deref(),
                    Some(expected),
                    "{key}"
                );
            }
            for (key, expected) in [
                ("majorUnit", "10"),
                ("minorUnit", "2"),
                ("majorGridlines", "false"),
                ("minorGridlines", "true"),
                ("visible", "true"),
                ("format", "0.00"),
            ] {
                assert_eq!(
                    property(&read, VALUE_AXIS, key).as_deref(),
                    Some(expected),
                    "{key}"
                );
            }
            for key in ["name", "values", "categories"] {
                assert_eq!(property(&read, LINE, key), property(&file, LINE, key));
            }
            assert_eq!(
                property(&read, "/Area_013/chart[1]", "title"),
                property(&file, "/Area_013/chart[1]", "title")
            );
            let unchanged = read
                .set(LINE, line_style())
                .unwrap()
                .set(VALUE_AXIS, axis_style())
                .unwrap();
            assert_eq!(unchanged.to_bytes().unwrap(), read.to_bytes().unwrap());
            let hidden = read
                .set(VALUE_AXIS, props! {Key::wire("visible")=>false})
                .unwrap();
            assert_eq!(
                property(&hidden, VALUE_AXIS, "visible").as_deref(),
                Some("false")
            );
        }
        for bad in [0, 1, 73] {
            assert!(
                file.set(
                    LINE,
                    props! {Key::wire("marker")=>"diamond",Key::wire("markerSize")=>bad}
                )
                .is_err()
            );
        }
        assert!(
            file.set("/Pie_013/chart[1]/series[1]", line_style())
                .is_err()
        );
        assert!(
            file.set(VALUE_AXIS, props! {Key::wire("majorUnit")=>-1})
                .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

#[cfg(feature = "conversion")]
#[test]
fn converted_notes_are_kept_and_dropped_drawings_are_reported() {
    for (from, to) in [
        (FileFormat::Xlsx, FileFormat::Xlsb),
        (FileFormat::Xlsb, FileFormat::Xlsx),
    ] {
        let source = litchi_ops::create(from)
            .unwrap()
            .add(
                "/Sheet1",
                NewNode::wire("comment")
                    .prop(Key::wire("ref"), "A1")
                    .prop(Key::wire("text"), "Marked")
                    .prop(Key::wire("author"), "Taylor"),
            )
            .unwrap()
            .file
            .set(
                "/Sheet1/comment[1]",
                props! {Key::wire("anchoredTo")=>"/Sheet1/F9"},
            )
            .unwrap()
            .add(
                "/Sheet1",
                NewNode::wire("shape").prop(Key::wire("text"), "Start"),
            )
            .unwrap()
            .file
            .set("/Sheet1/shape[1]", style())
            .unwrap();
        let converted = source.convert_to(to).unwrap();
        assert!(
            converted
                .report
                .findings()
                .iter()
                .any(|f| f.category == litchi_convert::Category::Shapes)
        );
        let read = litchi_ops::open_bytes(converted.output).unwrap();
        assert_eq!(
            property(&read, "/Sheet1/comment[1]", "anchoredTo").as_deref(),
            Some("/Sheet1/F9")
        );
        assert_eq!(
            property(&read, "/Sheet1/comment[1]", "text").as_deref(),
            Some("Marked")
        );
        let opts = litchi_convert::Options::new().on_loss(litchi_convert::OnLoss::Fail);
        assert!(matches!(
            litchi_convert::convert(&source.to_bytes().unwrap(), to, &opts),
            Err(litchi_convert::Error::LossRefused { .. })
        ));
    }
}

fn cf_source(format: FileFormat) -> File {
    let mut file = litchi_ops::create(format).unwrap();
    for (value, fill) in [("1", "BA1616"), ("3", "15B81D")] {
        file = file
            .add(
                "/Sheet1",
                NewNode::wire("cf")
                    .prop(Key::wire("type"), "cellIs")
                    .prop(Key::wire("ref"), "A1:A10")
                    .prop(Key::wire("operator"), "greaterThan")
                    .prop(Key::wire("value"), value)
                    .prop(Key::wire("fill"), fill),
            )
            .unwrap()
            .file;
    }
    file
}

#[test]
fn rule_priority_moves_competing_rules_without_reordering_their_addresses() {
    for format in EXCEL {
        let base = cf_source(format);
        let first = "/Sheet1/cf[1]";
        let second = "/Sheet1/cf[2]";
        let assign = |book: &File| {
            book.set(
                first,
                props! {Key::wire("priority")=>2,Key::wire("dxfId")=>1},
            )
        };
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let original = reopen(&base, mode);
            let before = original.to_bytes().unwrap();
            let file = assign(&original).unwrap();
            let after = reopen(&file, mode);
            assert_eq!(property(&after, first, "priority").as_deref(), Some("2"));
            assert_eq!(property(&after, second, "priority").as_deref(), Some("1"));
            assert_eq!(property(&after, first, "dxfId").as_deref(), Some("1"));
            assert_eq!(
                property(&after, first, "fill"),
                property(&original, second, "fill")
            );
            for path in [first, second] {
                for key in ["ref", "operator", "value"] {
                    assert_eq!(property(&after, path, key), property(&original, path, key));
                }
            }
            assert_eq!(
                assign(&after).unwrap().to_bytes().unwrap(),
                after.to_bytes().unwrap()
            );
            assert!(
                original
                    .set(
                        first,
                        props! {Key::wire("priority")=>2,Key::wire("dxfId")=>999}
                    )
                    .is_err()
            );
            for invalid in ["1.0", "-1", "+1", "0", " 2", "2147483648"] {
                assert!(
                    original
                        .set(first, props! {Key::wire("priority")=>invalid})
                        .is_err()
                );
            }
            assert_eq!(original.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn linked_data_bar_settings_are_bound_to_their_classic_rule() {
    for (bytes, xml) in [
        (
            include_bytes!(
                "../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsx"
            )
            .as_slice(),
            true,
        ),
        (
            include_bytes!(
                "../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb"
            )
            .as_slice(),
            false,
        ),
    ] {
        let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let path = file
            .query("cf")
            .unwrap()
            .map(|v| v.unwrap().positional_path().to_string())
            .find(|p| property(&file, p, "priority").as_deref() == Some("8"))
            .unwrap();
        assert_eq!(
            property(&file, &path, "negativeColor").as_deref(),
            Some("#FF0000")
        );
        assert_eq!(
            property(&file, &path, "axisColor").as_deref(),
            Some("#000000")
        );
        assert_eq!(
            property(&file, &path, "axisPosition").as_deref(),
            Some("automatic")
        );
        let change = |f: &File| {
            f.set(&path,props!{Key::wire("negativeColor")=>"#156AA3",Key::wire("axisColor")=>"#DD2211",Key::wire("axisPosition")=>"middle"})
        };
        if !xml {
            assert_eq!(
                change(&file).unwrap_err().code(),
                litchi_ops::Code::UnsupportedProperty
            );
            continue;
        }
        let after = change(&file).unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let read = reopen(&after, mode);
            for (key, expected) in [
                ("negativeColor", "#156AA3"),
                ("axisColor", "#DD2211"),
                ("axisPosition", "middle"),
            ] {
                assert_eq!(property(&read, &path, key).as_deref(), Some(expected));
            }
            assert_eq!(
                property(&read, &path, "color"),
                property(&file, &path, "color")
            );
            assert_eq!(
                change(&read).unwrap().to_bytes().unwrap(),
                read.to_bytes().unwrap()
            );
            assert!(
                read.set(
                    &path,
                    props! {Key::wire("axisPosition")=>"none",Key::wire("axisColor")=>"#DD2211"}
                )
                .is_err()
            );
        }
    }
}

#[test]
fn x14_list_source_edit_preserves_the_other_worksheet_and_core_validation() {
    let bytes = include_bytes!(
        "../../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/invalid_ext_data_validation.xlsx"
    );
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let target = "/sheet[2]/dataValidation[2]";
    let updated = file
        .set(target, props! {Key::wire("formula1")=>"=$B$1:$B$5"})
        .unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let read = reopen(&updated, mode);
        assert_eq!(
            property(&read, target, "formula1").as_deref(),
            Some("$B$1:$B$5")
        );
        for path in ["/sheet[1]/dataValidation[1]", "/sheet[2]/dataValidation[1]"] {
            assert_eq!(
                property(&read, path, "formula1"),
                property(&file, path, "formula1")
            );
        }
    }
}

#[cfg(feature = "conversion")]
#[test]
fn conversion_carries_rule_styles_and_reports_other_rules_and_chart_edits() {
    use litchi_convert::{Category, OnLoss, Options};
    let strict = Options::new().on_loss(OnLoss::Fail);
    for (from, to, bytes) in [
        (
            FileFormat::Xlsx,
            FileFormat::Xlsb,
            include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsx")
                .as_slice(),
        ),
        (
            FileFormat::Xlsb,
            FileFormat::Xlsx,
            include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsb")
                .as_slice(),
        ),
    ] {
        let chart = litchi_ops::open_bytes(bytes.to_vec())
            .unwrap()
            .set(LINE, line_style())
            .unwrap();
        let carried = cf_source(from)
            .set(
                "/Sheet1/cf[1]",
                props! {Key::wire("dxfId")=>1, Key::wire("priority")=>2},
            )
            .unwrap();
        // The second rule has the first priority, so it leads the new block.
        let converted = litchi_convert::convert(&carried.to_bytes().unwrap(), to, &strict).unwrap();
        let reopened = litchi_ops::open_bytes(converted.output).unwrap();
        for (key, value) in [("priority", "1"), ("value", "3"), ("fill", "#15B81D")] {
            assert_eq!(
                property(&reopened, "/Sheet1/cf[1]", key).as_deref(),
                Some(value)
            );
        }
        let rules = carried
            .add(
                "/Sheet1",
                NewNode::wire("cf")
                    .prop(Key::wire("type"), "duplicateValues")
                    .prop(Key::wire("ref"), "B1:B10")
                    .prop(Key::wire("fill"), "BA1616"),
            )
            .unwrap()
            .file;
        for (source, category) in [
            (chart, Category::Charts),
            (rules, Category::ConditionalFormatting),
        ] {
            let converted = source.convert_to(to).unwrap();
            assert!(
                converted
                    .report
                    .findings()
                    .iter()
                    .any(|f| f.category == category),
                "{:?}",
                converted.report.findings()
            );
            let reopened = litchi_ops::open_bytes(converted.output).unwrap();
            assert_eq!(reopened.format(), Some(to));
            assert!(matches!(
                litchi_convert::convert(&source.to_bytes().unwrap(), to, &strict),
                Err(litchi_convert::Error::LossRefused { .. })
            ));
        }
    }
}

#[test]
fn refusing_a_duplicate_drawing_identifier_is_atomic() {
    use litchi_opc::PackURI;
    let mut source = litchi_ops::create(FileFormat::Xlsx).unwrap();
    for label in ["North", "South"] {
        source = source
            .add(
                "/Sheet1",
                NewNode::wire("shape").prop(Key::wire("text"), label),
            )
            .unwrap()
            .file;
    }
    let mut opc = litchi_xlsx::Package::from_bytes(&source.to_bytes().unwrap())
        .unwrap()
        .into_plain_opc();
    let uri = PackURI::new("/xl/drawings/drawing1.xml").unwrap();
    let part = opc.get_part_mut(&uri).unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    let ids: Vec<_> = xml
        .split("cNvPr id=\"")
        .skip(1)
        .map(|s| s.split('"').next().unwrap())
        .collect();
    assert_eq!(ids.len(), 2);
    let xml = xml.replace(
        &format!("cNvPr id=\"{}\"", ids[1]),
        &format!("cNvPr id=\"{}\"", ids[0]),
    );
    part.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    let source = litchi_ops::open_bytes(bytes).unwrap();
    let before = source.to_bytes().unwrap();
    assert!(source.set("/Sheet1/shape[1]", style()).is_err());
    assert_eq!(source.to_bytes().unwrap(), before);
}

#[test]
fn binary_chart_axis_shortcuts_use_the_selected_chart_and_unique_roles() {
    let book = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsb")
            .to_vec(),
    )
    .unwrap();
    let chart = "/Line_013/chart[1]";
    let set = |file: &File| {
        file.set(
            chart,
            props! {
                Key::wire("catTitle")=>"Group",
                Key::wire("axisTitle")=>"Scores",
                Key::wire("axisMin")=>0,
                Key::wire("axisMax")=>100
            },
        )
        .unwrap()
    };
    let labeled = set(&book);
    let edited = labeled
        .set(chart, props! {Key::wire("majorUnit")=>20})
        .unwrap();
    for mode in [SourceMode::Eager, SourceMode::Auto] {
        let file = reopen(&edited, mode);
        for (k, v) in [
            ("axisTitle", "Scores"),
            ("catTitle", "Group"),
            ("axisMin", "0"),
            ("axisMax", "100"),
            ("majorUnit", "20"),
        ] {
            assert_eq!(property(&file, chart, k).as_deref(), Some(v));
        }
        assert_eq!(
            property(&file, VALUE_AXIS, "title").as_deref(),
            Some("Scores")
        );
        assert_eq!(file.to_bytes().unwrap(), set(&file).to_bytes().unwrap());
        assert!(
            file.set(
                chart,
                props! {Key::wire("axisTitle")=>"Other",Key::wire("axisMax")=>-1}
            )
            .is_err()
        );
        assert!(
            file.set(
                "/Pie_013/chart[1]",
                props! {Key::wire("catTitle")=>"No axis"}
            )
            .is_err()
        );
    }
}

fn chart_book(format: FileFormat) -> File {
    let bytes = if format == FileFormat::Xlsb {
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsb")
            .as_slice()
    } else {
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsx")
            .as_slice()
    };
    litchi_ops::open_bytes(bytes.to_vec()).unwrap()
}

fn limited<'a, const N: usize>(
    file: &File,
    path: &str,
    assignments: [(Key<'a>, litchi_ops::PropValue<'a>); N],
    cap: usize,
) {
    use litchi_ops::{Code, EditOptions, transaction::SemanticLimits};
    let options = EditOptions::new().semantic_limits(
        SemanticLimits::builder()
            .max_staged_bytes(cap)
            .unwrap()
            .build()
            .unwrap(),
    );
    let before = file.to_bytes().unwrap();
    let result = file.edit_with_options(options, |e| e.set(path, assignments));
    assert_eq!(
        result.expect_err("assignment over budget").code(),
        Code::LimitExceeded
    );
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn staged_size_includes_typed_values_and_the_entire_assignment() {
    use litchi_sheet::drawing::{Appearance, plot::Change};
    for format in EXCEL {
        let file = cf_source(format)
            .add(
                "/Sheet1",
                NewNode::wire("comment")
                    .prop(Key::wire("ref"), "A1")
                    .prop(Key::wire("text"), "Here"),
            )
            .unwrap()
            .file
            .add(
                "/Sheet1",
                NewNode::wire("shape")
                    .prop(Key::wire("anchor"), "C3:E5")
                    .prop(Key::wire("text"), "Here"),
            )
            .unwrap()
            .file;
        limited(
            &file,
            "/Sheet1/comment[1]",
            props! {Key::wire("anchoredTo")=>"/Sheet1/B2"},
            1,
        );
        limited(&file, "/Sheet1/cf[1]", props! {Key::wire("priority")=>2}, 1);
        limited(&file, "/Sheet1/cf[1]", props! {Key::wire("dxfId")=>1}, 1);
        for bold in [litchi_ops::PropValue::from(true), "true".into()] {
            limited(
                &file,
                "/Sheet1/shape[1]",
                props! {Key::wire("bold")=>bold},
                size_of::<Appearance>() + 3,
            );
        }
        limited(
            &file,
            "/Sheet1/shape[1]",
            props! {Key::wire("italic")=>true,Key::wire("bold")=>true},
            size_of::<Appearance>() + 7,
        );
        let chart = chart_book(format);
        limited(
            &chart,
            VALUE_AXIS,
            props! {Key::wire("minorGridlines")=>true},
            size_of::<Change>() + 3,
        );
        limited(
            &chart,
            LINE,
            props! {Key::wire("marker")=>"diamond",Key::wire("markerSize")=>21},
            size_of::<Change>() + 8,
        );
        limited(
            &file,
            "/Sheet1",
            props! {Key::wire("orientation")=>"landscape"},
            size_of::<litchi_sheet::print::Settings>() + 8,
        );
    }
    let book = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsx")
            .to_vec(),
    )
    .unwrap();
    let path = book
        .query("cf")
        .unwrap()
        .map(|v| v.unwrap().positional_path().to_string())
        .find(|p| property(&book, p, "priority").as_deref() == Some("8"))
        .unwrap();
    limited(
        &book,
        &path,
        props! {Key::wire("axisPosition")=>"middle"},
        1,
    );
}

#[test]
fn illegal_axis_title_is_refused_before_publication() {
    let book = chart_book(FileFormat::Xlsb);
    let before = book.to_bytes().unwrap();
    for field in ["catTitle", "axisTitle"] {
        for value in ["bad\u{ffff}", "bad\u{fffe}", "bad\u{0}"] {
            let result = book.set("/Line_013/chart[1]", props! {Key::wire(field)=>value});
            assert_eq!(result.unwrap_err().code(), litchi_ops::Code::InvalidValue);
            assert_eq!(book.to_bytes().unwrap(), before);
        }
    }
}

fn replace_blob(file: &File, part: &str, change: impl FnOnce(&[u8]) -> Vec<u8>) -> Vec<u8> {
    use litchi_opc::{OpcPackage, PackURI};
    let mut opc = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let name = PackURI::new(part).unwrap();
    let bytes = change(opc.get_part(&name).unwrap().blob());
    opc.replace_part_payloads(vec![(name, bytes)]).unwrap();
    let mut output = Vec::new();
    opc.write_to(&mut output).unwrap();
    output
}

#[cfg(feature = "conversion")]
#[test]
fn strict_conversion_detects_alternate_print_text() {
    use litchi_convert::{Category, OnLoss, Options};
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    let book = litchi_ops::create(FileFormat::Xlsb)
        .unwrap()
        .set(
            "/Sheet1",
            props! {Key::wire("header")=>"Invoice",Key::wire("footer")=>"Signed"},
        )
        .unwrap();
    let bytes = replace_blob(&book, "/xl/worksheets/sheet1.bin", |bytes| {
        let mut out = Vec::new();
        let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
        let mut wrapped = false;
        for record in Records::new(bytes, Limits::DEFAULT) {
            let record = record.unwrap();
            if record.kind() == kind::BEGIN_HEADER_FOOTER {
                writer
                    .write_record(kind::AC_BEGIN, &[1, 0, 2, 14, 0, 128])
                    .unwrap();
                wrapped = true;
            }
            writer
                .write_record(record.kind(), record.payload())
                .unwrap();
            if record.kind() == kind::END_HEADER_FOOTER {
                writer.write_record(kind::AC_END, &[]).unwrap();
            }
        }
        assert!(wrapped);
        out
    });
    let strict = Options::new().on_loss(OnLoss::Fail);
    assert!(matches!(
        litchi_convert::convert(&bytes, FileFormat::Xlsx, &strict),
        Err(litchi_convert::Error::LossRefused { .. })
    ));
    let output = litchi_convert::convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        output
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::HeadersFooters)
    );
    let read = litchi_ops::open_bytes(bytes).unwrap();
    assert!(
        read.set("/Sheet1", props! {Key::wire("footer")=>"replacement"})
            .is_err()
    );
}

#[test]
fn moving_a_note_requires_exclusive_comments_and_vml_parts() {
    use litchi_opc::{OpcPackage, PackURI};
    for format in EXCEL {
        let source = litchi_ops::create(format)
            .unwrap()
            .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Tab"))
            .unwrap()
            .file
            .add(
                "/Sheet1",
                NewNode::wire("comment")
                    .prop(Key::wire("ref"), "A1")
                    .prop(Key::wire("text"), "Keep"),
            )
            .unwrap()
            .file;
        let suffix = if format == FileFormat::Xlsb {
            "bin"
        } else {
            "xml"
        };
        for (comments, vml, alias) in [
            (true, true, false),
            (false, true, false),
            (true, false, false),
            (true, true, true),
            (false, true, true),
            (true, false, true),
        ] {
            let mut package =
                OpcPackage::from_bytes(&source.to_bytes().unwrap(), Default::default()).unwrap();
            let first = PackURI::new(format!("/xl/worksheets/sheet1.{suffix}")).unwrap();
            let second = PackURI::new(format!("/xl/worksheets/sheet2.{suffix}")).unwrap();
            let owner = package.get_part(&first).unwrap();
            let blob = owner.blob().to_vec();
            let links = owner
                .rels()
                .iter()
                .filter(|r| {
                    (comments && r.reltype().ends_with("/comments"))
                        || (vml && r.reltype().ends_with("/vmlDrawing"))
                })
                .cloned()
                .collect::<Vec<_>>();
            assert_eq!(links.len(), usize::from(comments) + usize::from(vml));
            let other = package.get_part_mut(&second).unwrap();
            for link in links {
                let target = if alias {
                    link.target_ref()
                        .replace("comments1", "Comments1")
                        .replace("vmlDrawing1", "VmlDrawing1")
                } else {
                    link.target_ref().to_owned()
                };
                other
                    .rels_mut()
                    .try_add_relationship(
                        link.reltype().to_owned(),
                        target,
                        link.r_id().to_owned(),
                        link.target_mode(),
                    )
                    .unwrap();
            }
            // Include the actual legacy-drawing reference as well as its relationship.
            if vml {
                other.set_blob(blob);
            }
            let mut bytes = Vec::new();
            package.write_to(&mut bytes).unwrap();
            for mode in [SourceMode::Auto, SourceMode::Eager] {
                let file = litchi_ops::open_bytes_with(
                    bytes.clone(),
                    &OpenOptions::new().source_mode(mode),
                )
                .unwrap();
                let path = "/Sheet1/comment[1]";
                assert_eq!(
                    property(&file, path, "anchoredTo").as_deref(),
                    Some("/Sheet1/A1")
                );
                let err = file
                    .set(path, props! {Key::wire("anchoredTo")=>"/Sheet1/B2"})
                    .unwrap_err();
                assert_eq!(
                    err.code(),
                    litchi_ops::Code::UnsupportedCapability,
                    "{format:?} {err}"
                );
                if comments && vml {
                    assert_eq!(
                        property(&file, "/Tab/comment[1]", "anchoredTo").as_deref(),
                        Some("/Tab/A1")
                    );
                    assert!(
                        file.set(
                            "/Tab/comment[1]",
                            props! {Key::wire("anchoredTo")=>"/Tab/B2"}
                        )
                        .is_err()
                    );
                }
                assert_eq!(file.to_bytes().unwrap(), bytes);
            }
        }
    }
}

#[test]
fn chart_intervals_require_whole_subdivisions_including_stored_values() {
    for format in EXCEL {
        let book = chart_book(format);
        let original = book.to_bytes().unwrap();
        let pair = |minor| {
            book.set(VALUE_AXIS,props!{Key::wire("majorUnit")=>10,Key::wire("minorUnit")=>minor,Key::wire("minorGridlines")=>true})
        };
        for minor in [3, 4, 11] {
            assert!(pair(minor).is_err());
        }
        let changed = pair(2).unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let read = reopen(&changed, mode);
            assert_eq!(
                property(&read, VALUE_AXIS, "minorUnit").as_deref(),
                Some("2")
            );
            assert!(
                read.set(VALUE_AXIS, props! {Key::wire("minorUnit")=>4})
                    .is_err()
            );
            assert!(
                read.set(VALUE_AXIS, props! {Key::wire("majorUnit")=>7})
                    .is_err()
            );
            if format == FileFormat::Xlsb {
                assert!(
                    read.set("/Line_013/chart[1]", props! {Key::wire("majorUnit")=>7})
                        .is_err()
                );
            }
        }
        assert_eq!(book.to_bytes().unwrap(), original);
    }
}

fn change_xml(file: &File, part: &str, update: impl FnOnce(&str) -> String) -> File {
    let bytes = replace_blob(file, part, |data| {
        let before = std::str::from_utf8(data).unwrap();
        let after = update(before);
        assert_ne!(before, after);
        after.into_bytes()
    });
    litchi_ops::open_bytes(bytes).unwrap()
}

fn plain_shape(format: FileFormat) -> File {
    litchi_ops::create(format)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("anchor"), "A1:C4")
                .prop(Key::wire("text"), "Test & 1")
                .prop(Key::wire("fill"), "123456"),
        )
        .unwrap()
        .file
}

const DRAWING: &str = "/xl/drawings/drawing1.xml";

#[test]
fn alternative_text_and_color_spellings_are_byte_identical_noops() {
    for format in EXCEL {
        let source = change_xml(&plain_shape(format), DRAWING, |xml| {
            xml.replace("Test &amp; 1", "Test &#38; 1")
                .replace("123456", "abcdef")
        });
        let path = "/Sheet1/shape[1]";
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let read = reopen(&source, mode);
            let before = read.to_bytes().unwrap();
            for assignment in [
                props! {Key::wire("text")=>"Test & 1"},
                props! {Key::wire("fill")=>"#ABCDEF"},
            ] {
                assert_eq!(
                    read.set(path, assignment).unwrap().to_bytes().unwrap(),
                    before
                );
            }
        }
    }
}

#[test]
fn drawing_aliases_never_produce_a_second_text_or_marker() {
    for format in EXCEL {
        let shape = plain_shape(format);
        let path = "/Sheet1/shape[1]";
        for ns in ["main", "m&#97;in"] {
            let file = change_xml(&shape, DRAWING, |xml| {
                xml.replace("<a:t>",&format!(r#"<alias:t xmlns:alias="http://schemas.openxmlformats.org/drawingml/2006/{ns}">"#)).replace("</a:t>","</alias:t>")
            });
            for mode in [SourceMode::Eager, SourceMode::Auto] {
                let read = reopen(&file, mode);
                let result = read.set(path, props! {Key::wire("text")=>"Updated"});
                match result {
                    Ok(changed) => assert_eq!(
                        property(&reopen(&changed, mode), path, "text").as_deref(),
                        Some("Updated")
                    ),
                    Err(e) => assert!(
                        matches!(
                            e.code(),
                            litchi_ops::Code::InvalidValue
                                | litchi_ops::Code::UnsupportedCapability
                        ),
                        "{e}"
                    ),
                }
            }
        }
        let chart = change_xml(&chart_book(format), "/xl/charts/chart1.xml", |xml| {
            xml.replacen("<c:marker>",r#"<alt:marker xmlns:alt="http://schemas.openxmlformats.org/drawingml/2006/chart">"#,1)
            .replacen("</c:marker>","</alt:marker>",1)
        });
        let before = chart.to_bytes().unwrap();
        assert!(
            chart
                .set(LINE, props! {Key::wire("marker")=>"diamond"})
                .is_err()
        );
        assert_eq!(chart.to_bytes().unwrap(), before);
        for update in [
            r#"<a:t xmlns:a="urn:misbound">Test &amp; 1</a:t>"#,
            r#"<alien:t xmlns:alien="urn:foreign">Test &amp; 1</alien:t>"#,
            r#"<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/200&#54;"><m:Choice xmlns:f="urn:future" Requires="f"><a:t>Other</a:t></m:Choice><m:Fallback><a:t>Test &amp; 1</a:t></m:Fallback></m:AlternateContent>"#,
        ] {
            let unsafe_shape = change_xml(&shape, DRAWING, |xml| {
                xml.replace("<a:t>Test &amp; 1</a:t>", update)
            });
            assert!(
                unsafe_shape
                    .set(path, props! {Key::wire("text")=>"Updated"})
                    .is_err()
            );
        }
    }
}

#[test]
fn worksheet_edits_check_bindings_and_alternate_rules() {
    let sheet = "/xl/worksheets/sheet1.xml";
    let shape = plain_shape(FileFormat::Xlsx);
    let mixed = change_xml(&shape, sheet, |xml| {
        xml.replacen("<drawing ", r#"<drawing xmlns="urn:foreign" "#, 1)
    });
    assert!(
        mixed
            .set("/Sheet1/shape[1]", props! {Key::wire("bold")=>true})
            .is_err()
    );
    let rule = cf_source(FileFormat::Xlsx);
    let mixed = change_xml(&rule, sheet, |xml| {
        xml.replacen("<cfRule ", r#"<cfRule xmlns="urn:foreign" "#, 1)
    });
    assert!(
        mixed
            .set("/Sheet1/cf[1]", props! {Key::wire("priority")=>2})
            .is_err()
    );
    let alternate = change_xml(&rule, sheet, |xml| {
        xml.replacen("<cfRule ", r#"<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice xmlns:f="urn:future" Requires="f"/><m:Fallback><cfRule "#,1).replacen("</cfRule>","</cfRule></m:Fallback></m:AlternateContent>",1)
    });
    assert!(
        alternate
            .set("/Sheet1/cf[1]", props! {Key::wire("priority")=>2})
            .is_err()
    );
    let print = change_xml(&shape, sheet, |xml| {
        xml.replace("</worksheet>",r#"<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice xmlns:f="urn:future" Requires="f"/><m:Fallback><headerFooter><oddHeader>Invoice</oddHeader></headerFooter></m:Fallback></m:AlternateContent></worksheet>"#)
    });
    assert!(
        print
            .set("/Sheet1", props! {Key::wire("header")=>"Replaced"})
            .is_err()
    );
}

#[test]
fn smoothing_one_of_three_lines_keeps_the_other_two() {
    for format in EXCEL {
        let chart = chart_book(format);
        let smoothed = change_xml(&chart, "/xl/charts/chart1.xml", |xml| {
            xml.replacen(r#"<c:smooth val="0"/>"#, r#"<c:smooth val="1"/>"#, 3)
        });
        for (source, old) in [(&chart, false), (&smoothed, true)] {
            for mode in [SourceMode::Auto, SourceMode::Eager] {
                let book = reopen(source, mode);
                let before = book.to_bytes().unwrap();
                let second = "/Line_013/chart[1]/series[2]";
                let changed = book
                    .set(
                        second,
                        props! {Key::wire("marker")=>"diamond",Key::wire("smooth")=>!old},
                    )
                    .unwrap();
                let changed = reopen(&changed, mode);
                for i in 1..=3 {
                    let path = format!("/Line_013/chart[1]/series[{i}]");
                    assert_eq!(
                        property(&changed, &path, "smooth"),
                        Some((if i == 2 { !old } else { old }).to_string())
                    );
                }
                assert_eq!(book.to_bytes().unwrap(), before);
            }
        }
    }
}

#[test]
fn equivalent_drawing_numbers_preserve_the_original_bytes() {
    for format in EXCEL {
        let path = "/Sheet1/shape[1]";
        let style = || props! {Key::wire("size")=>"12pt",Key::wire("line")=>"#ABCDEF:2.25",Key::wire("margin")=>"1pt"};
        let shape = plain_shape(format).set(path, style()).unwrap();
        let shape = change_xml(&shape, DRAWING, |xml| {
            let mut updated = xml.to_owned();
            for (name, value) in [
                ("sz", "1200"),
                ("w", "28575"),
                ("lIns", "12700"),
                ("tIns", "12700"),
                ("bIns", "12700"),
                ("rIns", "12700"),
            ] {
                let before = format!(r#"{name}="{value}""#);
                assert!(updated.contains(&before));
                updated = updated.replace(&before, &format!(r#"{name}="0{value}""#));
            }
            updated
        });
        let plot = change_xml(&chart_book(format), "/xl/charts/chart1.xml", |xml| {
            assert!(xml.contains(r#"w="28575""#));
            xml.replacen(r#"w="28575""#, r#"w="028575""#, 1).replacen(
                r#"<c:symbol val="none"/>"#,
                r#"<c:symbol val="circle"/><c:size val="007"/>"#,
                1,
            )
        });
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let shape = reopen(&shape, mode);
            let original = shape.to_bytes().unwrap();
            assert_eq!(
                shape.set(path, style()).unwrap().to_bytes().unwrap(),
                original
            );
            let plot = reopen(&plot, mode);
            let original = plot.to_bytes().unwrap();
            for assignment in [
                props! {Key::wire("markerSize")=>7},
                props! {Key::wire("lineWidth")=>2.25},
            ] {
                assert_eq!(
                    plot.set(LINE, assignment).unwrap().to_bytes().unwrap(),
                    original
                );
            }
            assert_ne!(
                plot.set(LINE, props! {Key::wire("markerSize")=>8})
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                original
            );
        }
    }
}

#[test]
fn note_move_splices_only_the_unqualified_ref_and_agrees_with_vml() {
    let input = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("comment")
                .prop(Key::wire("ref"), "A1")
                .prop(Key::wire("author"), "Taylor")
                .prop(Key::wire("text"), "Marked"),
        )
        .unwrap()
        .file;
    let comments = "/xl/comments1.xml";
    let blob = |book: &File, uri: &str| String::from_utf8(part_bytes(book, uri)).unwrap();
    for reference in ["ref='A1'", r#"ref = "A1""#, r#"ref="A1""#] {
        let extension = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:local="urn:custom" mc:Ignorable="local" local:note='old ref="A1"'"#;
        let link = format!("{extension} {reference}");
        let input = change_xml(&input, comments, |xml| xml.replace(r#"ref="A1""#, &link));
        let expected = blob(&input, comments).replace(
            &link,
            &format!("{extension} {}", reference.replace("A1", "B2")),
        );
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file = reopen(&input, mode);
            let path = "/Sheet1/comment[1]";
            let moved = file
                .set(path, props! {Key::wire("anchoredTo")=>"/Sheet1/B2"})
                .unwrap();
            let read = reopen(&moved, mode);
            assert_eq!(
                property(&read, path, "anchoredTo").as_deref(),
                Some("/Sheet1/B2")
            );
            assert_eq!(property(&read, path, "text").as_deref(), Some("Marked"));
            assert_eq!(blob(&read, comments), expected);
            let vml = blob(&read, "/xl/drawings/vmlDrawing1.vml");
            assert!(vml.contains("<x:Row>1</x:Row>") && vml.contains("<x:Column>1</x:Column>"));
            assert_eq!(file.to_bytes().unwrap(), input.to_bytes().unwrap());
        }
    }
}

fn chart_with_extra_relationship(format: FileFormat) -> File {
    add_chart_relationship(&chart_book(format).to_bytes().unwrap(), "rId2")
}

fn add_chart_relationship(input: &[u8], id: &str) -> File {
    use litchi_opc::{
        BlobPart, OpcPackage, PackURI, TargetMode, constants::relationship_type as rt,
    };
    let mut pkg = OpcPackage::from_bytes(input, Default::default()).unwrap();
    let chart = pkg
        .get_part(&PackURI::new("/xl/charts/chart1.xml").unwrap())
        .unwrap();
    let hidden = BlobPart::new(
        PackURI::new("/xl/charts/hidden.xml").unwrap(),
        chart.content_type().to_owned(),
        std::str::from_utf8(chart.blob())
            .unwrap()
            .replace("SERIES_A_013", "SERIES_DECOY")
            .into_bytes(),
    );
    pkg.try_add_part(Box::new(hidden)).unwrap();
    pkg.get_part_mut(&PackURI::new(DRAWING).unwrap())
        .unwrap()
        .rels_mut()
        .try_add_relationship(
            rt::CHART.to_owned(),
            "../charts/hidden.xml".to_owned(),
            id.to_owned(),
            TargetMode::Internal,
        )
        .unwrap();
    let mut bytes = Vec::new();
    pkg.write_to(&mut bytes).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

#[test]
fn chart_writes_require_the_real_graphic_data_relationship() {
    for format in EXCEL {
        let control = chart_with_extra_relationship(format);
        let updated = control
            .set(VALUE_AXIS, props! {Key::wire("majorUnit")=>20})
            .unwrap();
        assert_eq!(
            property(&reopen(&updated, SourceMode::Auto), VALUE_AXIS, "majorUnit").as_deref(),
            Some("20")
        );
        let hidden_before = part_bytes(&control, "/xl/charts/hidden.xml");
        assert_eq!(part_bytes(&updated, "/xl/charts/hidden.xml"), hidden_before);
        let extension = change_xml(&control, DRAWING, |xml| {
            xml.replacen("</a:extLst>",
            r#"<a:ext uri="{91BE5CF5-F6C1-4E24-831C-929A39629629}"><r:extra xmlns:r="urn:other" r:id="rId2"/></a:ext></a:extLst>"#,1)
        });
        let shadow = change_xml(&control, DRAWING, |xml| {
            xml.replacen(
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1""#,
            r#"xmlns:r="urn:other" xmlns:link="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId2" link:id="rId1""#,1)
        });
        for source in [extension, shadow] {
            for mode in [SourceMode::Auto, SourceMode::Eager] {
                let file = reopen(&source, mode);
                let original = file.to_bytes().unwrap();
                assert!(
                    file.set(VALUE_AXIS, props! {Key::wire("majorUnit")=>20})
                        .is_err()
                );
                assert!(
                    file.set(LINE, props! {Key::wire("marker")=>"diamond"})
                        .is_err()
                );
                if format == FileFormat::Xlsb {
                    for key in ["axisMin", "title"] {
                        assert!(
                            file.set("/Line_013/chart[1]", props! {Key::wire(key)=>"123"})
                                .is_err()
                        );
                    }
                }
                assert_eq!(file.to_bytes().unwrap(), original);
            }
        }
    }
}

fn part_bytes(book: &File, uri: &str) -> Vec<u8> {
    let opc =
        litchi_opc::OpcPackage::from_bytes(&book.to_bytes().unwrap(), Default::default()).unwrap();
    opc.get_part(&litchi_opc::PackURI::new(uri).unwrap())
        .unwrap()
        .blob()
        .to_vec()
}

#[cfg(feature = "conversion")]
#[test]
fn strict_binary_export_checks_print_branches_and_first_page_numbers() {
    use litchi_convert::{Category, OnLoss, Options};
    let base = litchi_ops::create(FileFormat::Xlsx).unwrap();
    let input = |body: &str| {
        change_xml(&base, "/xl/worksheets/sheet1.xml", |xml| {
            xml.replace(
                "<sheetData/>",
                &format!(
                    r#"<sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>{body}"#
                ),
            )
        })
    };
    let strict = Options::new().on_loss(OnLoss::Fail);
    let check = |body: &str, category| {
        let bytes = input(body).to_bytes().unwrap();
        assert!(
            matches!(litchi_convert::convert(&bytes,FileFormat::Xlsb,&strict),
            Err(litchi_convert::Error::LossRefused{finding,..}) if finding.category==category)
        );
        let result = litchi_convert::convert(&bytes, FileFormat::Xlsb, &Options::new()).unwrap();
        assert!(
            result
                .report
                .findings()
                .iter()
                .any(|f| f.category == category)
        );
        litchi_ops::open_bytes(result.output).unwrap();
    };
    let header = "<headerFooter><oddHeader>&amp;CInvoice &amp;P</oddHeader><oddFooter>&amp;CSigned</oddFooter></headerFooter>";
    let numbered = input(&format!(
        r#"<pageSetup firstPageNumber="12" useFirstPageNumber="1" orientation="portrait"/>{header}"#
    ));
    let binary =
        litchi_convert::convert(&numbered.to_bytes().unwrap(), FileFormat::Xlsb, &strict).unwrap();
    let package = litchi_xlsb::Package::from_bytes(&binary.output).unwrap();
    let settings = package
        .workbook()
        .unwrap()
        .sheet_features(0, litchi_xlsb::sheet::FeatureSet::PAGE_SETUP)
        .unwrap();
    assert_eq!(settings.starting_page_number, Some(12));
    let read = litchi_ops::open_bytes(binary.output).unwrap();
    assert_eq!(
        property(&read, "/Sheet1", "header").as_deref(),
        Some("&CInvoice &P")
    );
    let alternate = |choice: &str, fallback: &str| {
        format!(
            r#"<compat:AlternateContent xmlns:compat="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><compat:Choice Requires="x">{choice}</compat:Choice><compat:Fallback>{fallback}</compat:Fallback></compat:AlternateContent>"#
        )
    };
    check(
        &alternate(
            "<headerFooter><oddHeader>&amp;CChoice</oddHeader></headerFooter>",
            "<headerFooter><oddHeader>&amp;CFallback</oddHeader></headerFooter>",
        ),
        Category::HeadersFooters,
    );
    check(
        &alternate(
            "<headerFooter><oddFooter>Choice</oddFooter></headerFooter>",
            "<headerFooter><oddFooter>Fallback</oddFooter></headerFooter>",
        ),
        Category::HeadersFooters,
    );
    check(
        &alternate(
            r#"<pageSetup orientation="portrait"/>"#,
            r#"<pageSetup orientation="landscape"/>"#,
        ),
        Category::PrintSettings,
    );
    let control = input(header);
    let out =
        litchi_convert::convert(&control.to_bytes().unwrap(), FileFormat::Xlsb, &strict).unwrap();
    let read = litchi_ops::open_bytes(out.output).unwrap();
    assert_eq!(
        property(&read, "/Sheet1", "header").as_deref(),
        Some("&CInvoice &P")
    );
}

fn aliased_drawing(format: FileFormat, target: &str, shared: bool) -> Vec<u8> {
    use litchi_opc::{OpcPackage, PackURI};
    let book = plain_shape(format)
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("anchor"), "D2:G5"),
        )
        .unwrap()
        .file
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Tab"))
        .unwrap()
        .file;
    let mut pkg = OpcPackage::from_bytes(&book.to_bytes().unwrap(), Default::default()).unwrap();
    let ext = if format == FileFormat::Xlsb {
        "bin"
    } else {
        "xml"
    };
    let first = PackURI::new(format!("/xl/worksheets/sheet1.{ext}")).unwrap();
    let part = pkg.get_part(&first).unwrap();
    let link = part
        .rels()
        .iter()
        .find(|r| r.reltype().ends_with("/drawing"))
        .unwrap()
        .clone();
    if shared {
        let blob = part.blob().to_vec();
        let second = PackURI::new(format!("/xl/worksheets/sheet2.{ext}")).unwrap();
        let other = pkg.get_part_mut(&second).unwrap();
        other
            .rels_mut()
            .try_add_relationship(
                link.reltype().to_owned(),
                target.to_owned(),
                link.r_id().to_owned(),
                link.target_mode(),
            )
            .unwrap();
        other.set_blob(blob);
    } else {
        pkg.get_part_mut(&first)
            .unwrap()
            .rels_mut()
            .retarget(link.r_id(), target.to_owned())
            .unwrap();
    }
    let mut bytes = Vec::new();
    pkg.write_to(&mut bytes).unwrap();
    bytes
}

#[test]
fn case_and_path_aliases_cannot_hide_a_second_drawing_owner() {
    for format in EXCEL {
        for target in [
            "../drawings/DRAWING1.xml",
            "../Drawings/./unused/../drawing1.xml",
            "/XL/drawings/Drawing1.xml",
        ] {
            let bytes = aliased_drawing(format, target, true);
            for mode in [SourceMode::Auto, SourceMode::Eager] {
                let book = litchi_ops::open_bytes_with(
                    bytes.clone(),
                    &OpenOptions::new().source_mode(mode),
                )
                .unwrap();
                for sheet in ["Sheet1", "Tab"] {
                    for (child, key, value) in
                        [("shape", "fill", "#777700"), ("picture", "title", "Third")]
                    {
                        let path = format!("/{sheet}/{child}[1]");
                        book.get(path.as_str()).unwrap();
                        let error = book
                            .set(path.as_str(), props! {Key::wire(key)=>value})
                            .unwrap_err();
                        assert_eq!(
                            error.code(),
                            litchi_ops::Code::UnsupportedCapability,
                            "{format:?} {target} {path} {error}"
                        );
                    }
                }
                assert_eq!(book.to_bytes().unwrap(), bytes);
            }
        }
    }
}

#[test]
fn single_owner_edits_replay_with_the_stored_member_name() {
    for format in EXCEL {
        let bytes = aliased_drawing(format, "../drawings/DRAWING1.xml", false);
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let book =
                litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                    .unwrap();
            let path = "/Sheet1/shape[1]";
            let tx = book
                .edit(|edit| edit.set(path, props! {Key::wire("fill")=>"#777700"}))
                .unwrap();
            let read = reopen(tx.file(), mode);
            assert_eq!(property(&read, path, "fill").as_deref(), Some("#777700"));
            let restored = tx.patch().inverse().apply(tx.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn chart_relationship_case_aliases_are_shared_for_series_and_axis_edits() {
    use litchi_opc::{OpcPackage, PackURI};
    for format in EXCEL {
        let source = chart_book(format).to_bytes().unwrap();
        for target in [
            "../charts/CHART1.xml",
            "../Charts/chart1.xml",
            "../charts/./unused/../Chart1.xml",
        ] {
            let mut pkg = OpcPackage::from_bytes(&source, Default::default()).unwrap();
            let drawing = PackURI::new("/xl/drawings/drawing2.xml").unwrap();
            let links = pkg.get_part_mut(&drawing).unwrap().rels_mut();
            let id = links
                .iter()
                .find(|r| r.reltype().ends_with("/chart"))
                .unwrap()
                .r_id()
                .to_owned();
            links.retarget(&id, target.to_owned()).unwrap();
            let mut bytes = Vec::new();
            pkg.write_to(&mut bytes).unwrap();
            for mode in [SourceMode::Auto, SourceMode::Eager] {
                let book = litchi_ops::open_bytes_with(
                    bytes.clone(),
                    &OpenOptions::new().source_mode(mode),
                )
                .unwrap();
                for sheet in ["Line_013", "Area_013"] {
                    let chart = format!("/{sheet}/chart[1]");
                    assert_eq!(
                        property(&book, &chart, "chartType").as_deref(),
                        Some("line")
                    );
                    for (child, key, value) in [
                        ("series[1]", "marker", "diamond"),
                        ("series[1]", "smooth", "true"),
                        ("axis[@role=value]", "format", "0%"),
                    ] {
                        let path = format!("{chart}/{child}");
                        let error = book
                            .set(path.as_str(), props! {Key::wire(key)=>value})
                            .unwrap_err();
                        assert_eq!(
                            error.code(),
                            litchi_ops::Code::UnsupportedCapability,
                            "{format:?} {target} {path} {error}"
                        );
                    }
                }
                assert_eq!(book.to_bytes().unwrap(), bytes);
            }
        }
    }
}

#[test]
fn run_flags_compare_decoded_xml_booleans_before_editing() {
    use litchi_ops::Code;
    let path = "/Sheet1/shape[1]";
    for format in EXCEL {
        let shape = plain_shape(format);
        for (attr, key) in [("b", "bold"), ("i", "italic")] {
            for (lexical, requested) in [
                (" 1 ", Some(true)),
                ("&#x9;true&#xA;", Some(true)),
                ("&#49;", Some(true)),
                (" 0 ", Some(false)),
                ("&#xD;false ", Some(false)),
                ("01", None),
                ("+1", None),
            ] {
                let bytes = replace_blob(&shape, DRAWING, |xml| {
                    let xml = std::str::from_utf8(xml).unwrap();
                    assert!(xml.contains("<a:rPr "));
                    xml.replacen("<a:rPr ", &format!(r#"<a:rPr {attr}="{lexical}" "#), 1)
                        .into_bytes()
                });
                for mode in [SourceMode::Auto, SourceMode::Eager] {
                    let opened = litchi_ops::open_bytes_with(
                        bytes.clone(),
                        &OpenOptions::new().source_mode(mode),
                    );
                    if let Some(flag) = requested {
                        let file = opened.unwrap();
                        let patch = file
                            .edit(|e| e.set(path, props! {Key::wire(key)=>flag}))
                            .unwrap();
                        assert_eq!(
                            patch.file().to_bytes().unwrap(),
                            bytes,
                            "{format:?} {key} {lexical:?}"
                        );
                        let changed = file.set(path, props! {Key::wire(key)=>!flag}).unwrap();
                        assert_eq!(
                            property(&reopen(&changed, mode), path, key),
                            Some((!flag).to_string())
                        );
                    } else {
                        let error = opened
                            .unwrap()
                            .set(path, props! {Key::wire(key)=>true})
                            .unwrap_err();
                        assert!(
                            matches!(
                                error.code(),
                                Code::InvalidValue | Code::UnsupportedCapability
                            ),
                            "{format:?} {error}"
                        );
                    }
                }
            }
        }
    }
}

#[test]
fn an_edit_cannot_rely_on_an_object_link_that_calc_does_not_render() {
    use litchi_opc::{OpcPackage, PackURI};
    for format in EXCEL {
        for target in ["../DRAWINGS/drawing1.xml", "../drawings/./drawing1.xml"] {
            let bytes = aliased_drawing(format, target, false);
            let book = litchi_ops::open_bytes(bytes).unwrap();
            book.get("/Sheet1/shape[1]").unwrap();
            let result = book.set("/Sheet1/shape[1]", props! {Key::wire("fill")=>"#123478"});
            assert_eq!(
                result.unwrap_err().code(),
                litchi_ops::Code::UnsupportedCapability
            );
        }
        let mut package =
            OpcPackage::from_bytes(&chart_book(format).to_bytes().unwrap(), Default::default())
                .unwrap();
        let drawing = PackURI::new(DRAWING).unwrap();
        package
            .get_part_mut(&drawing)
            .unwrap()
            .rels_mut()
            .retarget("rId1", "../Charts/chart1.xml".into())
            .unwrap();
        let mut bytes = Vec::new();
        package.write_to(&mut bytes).unwrap();
        let book = litchi_ops::open_bytes(bytes).unwrap();
        assert!(
            book.set(LINE, props! {Key::wire("marker")=>"diamond"})
                .is_err()
        );
    }
    let book = litchi_ops::create(FileFormat::Xlsb)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("comment")
                .prop(Key::wire("ref"), "A1")
                .prop(Key::wire("text"), "Keep"),
        )
        .unwrap()
        .file;
    let mut package =
        OpcPackage::from_bytes(&book.to_bytes().unwrap(), Default::default()).unwrap();
    let links = package
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.bin").unwrap())
        .unwrap()
        .rels_mut();
    let id = links
        .iter()
        .find(|r| r.reltype().ends_with("/comments"))
        .unwrap()
        .r_id()
        .to_owned();
    links.retarget(&id, "../Comments1.bin".to_owned()).unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    let book = litchi_ops::open_bytes(bytes).unwrap();
    assert!(
        book.set(
            "/Sheet1/comment[1]",
            props! {Key::wire("anchoredTo")=>"/Sheet1/B2"}
        )
        .is_err()
    );
}

#[test]
fn existing_binary_chart_edits_follow_single_owner_opc_aliases() {
    use litchi_opc::{OpcPackage, PackURI};
    let chart = "/Line_013/chart[1]";
    let xml = "/xl/charts/chart1.xml";
    let original = chart_book(FileFormat::Xlsb);
    let reference = original
        .set(chart, props! {Key::wire("legend")=>"none"})
        .unwrap();
    let without_legend = part_bytes(&reference, xml);
    assert_ne!(part_bytes(&original, xml), without_legend);
    for target in [
        "../Charts/chart1.xml",
        "../charts/./chart1.xml",
        "/XL/CHARTS/chart1.xml",
    ] {
        let mut package =
            OpcPackage::from_bytes(&original.to_bytes().unwrap(), Default::default()).unwrap();
        package
            .get_part_mut(&PackURI::new(DRAWING).unwrap())
            .unwrap()
            .rels_mut()
            .retarget("rId1", target.to_owned())
            .unwrap();
        let mut bytes = Vec::new();
        package.write_to(&mut bytes).unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let book =
                litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                    .unwrap();
            let tx = book
                .edit(|e| e.set(chart, props! {Key::wire("legend")=>"none"}))
                .unwrap();
            let read = reopen(tx.file(), mode);
            assert_eq!(part_bytes(&read, xml), without_legend);
            assert_eq!(part_bytes(&read, DRAWING), part_bytes(&book, DRAWING));
            let repeat = read
                .set(chart, props! {Key::wire("legend")=>"none"})
                .unwrap();
            assert_eq!(repeat.to_bytes().unwrap(), read.to_bytes().unwrap());
            assert_eq!(
                tx.patch()
                    .inverse()
                    .apply(tx.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
            let ranged = book
                .set(
                    VALUE_AXIS,
                    props! {Key::wire("min")=>0,Key::wire("max")=>100},
                )
                .unwrap();
            assert_eq!(
                property(&reopen(&ranged, mode), VALUE_AXIS, "max").as_deref(),
                Some("100")
            );
            assert!(
                book.set(LINE, props! {Key::wire("marker")=>"diamond"})
                    .is_err()
            );
        }
    }
}

#[test]
fn an_invalid_stored_flag_does_not_block_other_run_edits() {
    let path = "/Sheet1/shape[1]";
    for format in EXCEL {
        let shape = plain_shape(format);
        for (attr, key, other) in [("b", "bold", "italic"), ("i", "italic", "bold")] {
            for spelling in ["01", "+1", "TRUE", "00", "-0", "2", ""] {
                let raw = format!(r#"{attr}="{spelling}""#);
                let bytes = replace_blob(&shape, DRAWING, |xml| {
                    std::str::from_utf8(xml)
                        .unwrap()
                        .replacen("<a:rPr ", &format!("<a:rPr {raw} "), 1)
                        .into_bytes()
                });
                if format == FileFormat::Xlsb {
                    assert!(litchi_xlsb::Package::from_bytes(&bytes).is_err());
                }
                for mode in [SourceMode::Auto, SourceMode::Eager] {
                    let book = litchi_ops::open_bytes_with(
                        bytes.clone(),
                        &OpenOptions::new().source_mode(mode),
                    )
                    .unwrap();
                    assert!(book.set(path, props! {Key::wire(key)=>true}).is_err());
                    let tx = book
                        .edit(|e| {
                            e.set(
                                path,
                                props! {Key::wire(other)=>true, Key::wire("text")=>"New"},
                            )
                        })
                        .unwrap();
                    let read = reopen(tx.file(), mode);
                    assert_eq!(property(&read, path, "text").as_deref(), Some("New"));
                    assert_eq!(property(&read, path, other).as_deref(), Some("true"));
                    let stored = String::from_utf8(part_bytes(&read, DRAWING)).unwrap();
                    assert!(stored.contains(&raw), "{raw}");
                    assert!(read.set(path, props! {Key::wire(key)=>false}).is_err());
                    assert_eq!(
                        tx.patch()
                            .inverse()
                            .apply(tx.file())
                            .unwrap()
                            .to_bytes()
                            .unwrap(),
                        bytes
                    );
                    assert_eq!(book.to_bytes().unwrap(), bytes);
                }
            }
        }
    }
}

#[test]
fn ignoring_an_invalid_run_flag_keeps_other_drawing_checks() {
    let shape = plain_shape(FileFormat::Xlsb);
    let bytes = replace_blob(&shape, DRAWING, |xml| {
        std::str::from_utf8(xml)
            .unwrap()
            .replacen("<a:rPr ", r#"<a:rPr b="01" sz="bad" "#, 1)
            .into_bytes()
    });
    assert!(
        litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(SourceMode::Eager))
            .is_err()
    );
}

#[test]
fn existing_binary_chart_titles_accept_single_owner_aliases() {
    use litchi_opc::{OpcPackage, PackURI};
    let input = include_bytes!("../../../test-data/poi/test-data/spreadsheet/testVarious.xlsb");
    for target in [
        "../Charts/chart1.xml",
        "../charts/./chart1.xml",
        "/XL/CHARTS/chart1.xml",
    ] {
        let mut package = OpcPackage::from_bytes(input, Default::default()).unwrap();
        package
            .get_part_mut(&PackURI::new(DRAWING).unwrap())
            .unwrap()
            .rels_mut()
            .retarget("rId2", target.to_owned())
            .unwrap();
        let mut bytes = Vec::new();
        package.write_to(&mut bytes).unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let book =
                litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                    .unwrap();
            let path = "/sheet[1]/chart[1]";
            let titled = book
                .set(path, props! {Key::wire("title")=>"Forecast"})
                .unwrap();
            assert_eq!(
                property(&reopen(&titled, mode), path, "title").as_deref(),
                Some("Forecast")
            );
            assert_eq!(book.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn reading_chart_links_through_aliases_keeps_drawing_markup_untouched() {
    let original = chart_book(FileFormat::Xlsb);
    let path = "/Line_013/chart[1]";
    let canonical = original
        .set(path, props! {Key::wire("legend")=>"none"})
        .unwrap();
    for prefix in ["c", "a", "xdr"] {
        let alias = change_xml(&original, DRAWING, |xml| {
            xml.replace(&format!("xmlns:{prefix}="), "xmlns:alias=")
                .replace(&format!("<{prefix}:"), "<alias:")
                .replace(&format!("</{prefix}:"), "</alias:")
        });
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file = reopen(&alias, mode);
            let result = file
                .set(path, props! {Key::wire("legend")=>"none"})
                .unwrap();
            assert_eq!(part_bytes(&result, DRAWING), part_bytes(&alias, DRAWING));
            assert_eq!(
                part_bytes(&result, "/xl/charts/chart1.xml"),
                part_bytes(&canonical, "/xl/charts/chart1.xml")
            );
        }
    }
}

#[test]
fn a_single_chart_target_inside_compatibility_markup_still_supports_legend_edits() {
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    let source = chart_book(FileFormat::Xlsb);
    let by_xml = change_xml(&source, DRAWING, |xml| {
        xml.replacen(
        "<a:graphicData ",r#"<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice xmlns:f="urn:future" Requires="f"/><m:Fallback><a:graphicData "#,1)
        .replacen("</a:graphicData>","</a:graphicData></m:Fallback></m:AlternateContent>",1)
    });
    let by_record = replace_blob(&source, "/xl/worksheets/sheet1.bin", |bytes| {
        let mut out = Vec::new();
        let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
        let mut found = false;
        for record in Records::new(bytes, Limits::DEFAULT) {
            let record = record.unwrap();
            if record.kind() == kind::DRAWING {
                writer
                    .write_record(kind::AC_BEGIN, &[1, 0, 2, 14, 0, 128])
                    .unwrap();
                found = true;
            }
            writer
                .write_record(record.kind(), record.payload())
                .unwrap();
            if record.kind() == kind::DRAWING {
                writer.write_record(kind::AC_END, &[]).unwrap();
            }
        }
        assert!(found);
        out
    });
    let hide = |book: &File| {
        book.set("/Line_013/chart[1]", props! {Key::wire("legend")=>"none"})
            .unwrap()
    };
    let expected = part_bytes(&hide(&source), "/xl/charts/chart1.xml");
    for file in [by_xml, litchi_ops::open_bytes(by_record).unwrap()] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let input = reopen(&file, mode);
            let output = hide(&input);
            assert_eq!(part_bytes(&output, "/xl/charts/chart1.xml"), expected);
            assert_eq!(part_bytes(&output, DRAWING), part_bytes(&input, DRAWING));
        }
    }
}

#[test]
fn existing_binary_chart_edits_index_only_direct_frames() {
    let base = chart_with_extra_relationship(FileFormat::Xlsb);
    let title_book = add_chart_relationship(
        include_bytes!("../../../test-data/poi/test-data/spreadsheet/testVarious.xlsb"),
        "rId9",
    );
    let path = "/Line_013/chart[1]";
    let target = "/xl/charts/chart1.xml";
    let hidden = "/xl/charts/hidden.xml";
    let hide = |book: &File| {
        book.set(path, props! {Key::wire("legend")=>"none"})
            .unwrap()
    };
    let expected = part_bytes(&hide(&base), target);
    let original = String::from_utf8(part_bytes(&base, DRAWING)).unwrap();
    let anchor = &original
        [original.find("<xdr:twoCellAnchor>").unwrap()..original.find("</xdr:wsDr>").unwrap()];
    let second = anchor
        .replace(r#"r:id="rId1""#, r#"r:id="rId2""#)
        .replace(r#"id="2" name="Chart 1""#, r#"id="21" name="Other""#);
    let grouped = second
        .replace("<xdr:graphicFrame ", r#"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="20" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/><xdr:graphicFrame "#)
        .replace("</xdr:graphicFrame>", "</xdr:graphicFrame></xdr:grpSp>");
    let wrapped = format!(
        r#"<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">{second}</m:Choice><m:Fallback/></m:AlternateContent>"#
    );
    for extra in [grouped, wrapped] {
        // Put the nested frame first so counting it would select the wrong chart.
        let input = change_xml(&base, DRAWING, |xml| {
            xml.replace(anchor, &format!("{extra}{anchor}"))
        });
        let with_title = change_xml(&title_book, DRAWING, |xml| {
            let sibling = extra.replace("rId2", "rId9");
            xml.replace("</xdr:wsDr>", &format!("{sibling}</xdr:wsDr>"))
        });
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let book = reopen(&input, mode);
            let tx = book
                .edit(|e| e.set(path, props! {Key::wire("legend")=>"none"}))
                .unwrap();
            let result = reopen(tx.file(), mode);
            assert_eq!(part_bytes(&result, target), expected);
            assert_eq!(part_bytes(&result, DRAWING), part_bytes(&book, DRAWING));
            assert_eq!(part_bytes(&result, hidden), part_bytes(&book, hidden));
            assert_eq!(
                hide(&result).to_bytes().unwrap(),
                result.to_bytes().unwrap()
            );
            assert_eq!(
                tx.patch()
                    .inverse()
                    .apply(tx.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                book.to_bytes().unwrap()
            );
            let ranged = book
                .set(VALUE_AXIS, props! {Key::wire("max")=>100})
                .unwrap();
            assert_eq!(
                property(&reopen(&ranged, mode), VALUE_AXIS, "max").as_deref(),
                Some("100")
            );
            assert_eq!(part_bytes(&ranged, hidden), part_bytes(&book, hidden));
            let titled = reopen(&with_title, mode)
                .set(
                    "/sheet[1]/chart[1]",
                    props! {Key::wire("title")=>"Forecast"},
                )
                .unwrap();
            assert_eq!(
                property(&reopen(&titled, mode), "/sheet[1]/chart[1]", "title").as_deref(),
                Some("Forecast")
            );
            assert_eq!(part_bytes(&titled, hidden), part_bytes(&with_title, hidden));
            assert!(
                book.set(LINE, props! {Key::wire("marker")=>"diamond"})
                    .is_err()
            );
        }
    }
}

#[test]
fn unrelated_edits_preserve_invalid_paragraph_and_underline_values() {
    let path = "/Sheet1/shape[1]";
    for format in EXCEL {
        let shape = plain_shape(format);
        for (before, after, raw) in [
            (
                "</a:p>",
                r#"<a:endParaRPr lang="en-US" b="01"/></a:p>"#,
                r#"b="01""#,
            ),
            (
                "<a:p>",
                r#"<a:p><a:pPr><a:defRPr b="01"/></a:pPr>"#,
                r#"b="01""#,
            ),
            ("<a:rPr ", r#"<a:rPr u="bogus" "#, r#"u="bogus""#),
        ] {
            let input = change_xml(&shape, DRAWING, |xml| xml.replacen(before, after, 1));
            let bytes = input.to_bytes().unwrap();
            if format == FileFormat::Xlsb {
                assert!(litchi_xlsb::Package::from_bytes(&bytes).is_err());
            }
            for mode in [SourceMode::Auto, SourceMode::Eager] {
                let book = reopen(&input, mode);
                for (key, value) in [("italic", "true"), ("text", "New"), ("name", "Renamed")] {
                    let edited = book.set(path, props! {Key::wire(key)=>value}).unwrap();
                    let read = reopen(&edited, mode);
                    assert_eq!(property(&read, path, key).as_deref(), Some(value));
                    let stored = String::from_utf8(part_bytes(&read, DRAWING)).unwrap();
                    assert!(stored.contains(raw), "{stored}");
                }
                assert_eq!(book.to_bytes().unwrap(), bytes);
            }
        }
    }
}

#[test]
fn real_excel_series_accept_individual_marker_properties() {
    for format in EXCEL {
        let file = chart_book(format);
        for (key, input, expected) in [
            ("markerSize", "9", "9"),
            ("markerColor", "22CC33", "#22CC33"),
            ("marker", "triangle", "triangle"),
            ("lineWidth", "3", "3"),
            ("lineDash", "lgDash", "lgDash"),
        ] {
            let changed = file.set(LINE, props! {Key::wire(key)=>input}).unwrap();
            assert_eq!(
                property(&reopen(&changed, SourceMode::Auto), LINE, key).as_deref(),
                Some(expected),
                "{format:?} {key}"
            );
        }
        assert_eq!(
            file.set(LINE, props! {Key::wire("markerSize")=>2.7})
                .unwrap_err()
                .code(),
            litchi_ops::Code::InvalidValue
        );
    }
}
