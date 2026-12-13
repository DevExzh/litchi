//! Worksheet edits shared by Excel's two package formats.
#![cfg(all(feature = "xlsx", feature = "xlsb"))]

use litchi_core::FileFormat;
use litchi_ops::{File, Key, NewNode, OpenOptions, SourceMode, props};

const EXCEL: [FileFormat; 2] = [FileFormat::Xlsx, FileFormat::Xlsb];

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
fn picture_title_and_anchor_keep_the_original_image() {
    const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==";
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
        let mut current = file.clone();
        for mode in ["oneCell", "absolute"] {
            current = current
                .set(
                    path,
                    props! {Key::wire("title")=>"Photo",Key::wire("anchorMode")=>mode},
                )
                .unwrap();
            let read = reopen(&current, SourceMode::Auto);
            assert_eq!(property(&read, path, "title").as_deref(), Some("Photo"));
            assert_eq!(property(&read, path, "anchorMode").as_deref(), Some(mode));
            assert_eq!(
                property(&read, path, "fileSize"),
                property(&file, path, "fileSize")
            );
            let same = read
                .set(path, props! {Key::wire("anchorMode")=>mode})
                .unwrap();
            assert_eq!(read.to_bytes().unwrap(), same.to_bytes().unwrap());
        }
        assert!(
            current
                .set(path, props! {Key::wire("anchorMode")=>"twoCell"})
                .is_err()
        );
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
        .with(Key::wire("smooth"), true)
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
                ("smooth", "true"),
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
                    props! {Key::wire("smooth")=>true,Key::wire("markerSize")=>bad}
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
