//! Office selects the chart, while older readers display its fallback picture.
use super::*;
use litchi_ops::Overwrite;

fn value(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("{path} {key}"))
        .value()
        .to_string()
}

fn word() -> File {
    wrapped_word("funnel", "10/21")
}

fn wrapped_word(kind: &'static str, date: &str) -> File {
    let file = create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Income"),
        )
        .unwrap()
        .file
        .add(
            "/body/p[1]",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("data"), "Sales:5,4,3")
                .prop(Key::wire("title"), "Original"),
        )
        .unwrap()
        .file;
    source::alter(&file, "/word/document.xml", |s| {
        let start = s.find("<w:drawing>").unwrap();
        let end = s.find("</w:drawing>").unwrap() + "</w:drawing>".len();
        format!(
            r#"{}<w:t>Before</w:t><m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice Requires="chart" xmlns:chart="http://schemas.microsoft.com/office/drawing/2015/{date}/chartex"> <!--chart--> {} </m:Choice><m:Fallback><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="1" name="Preview"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"/></a:graphicData></a:graphic></wp:inline></w:drawing></m:Fallback></m:AlternateContent><w:t>After</w:t>{}"#,
            &s[..start],
            &s[start..end],
            &s[end..]
        )
    })
}

fn slides() -> File {
    litchi_ops::open("../../test-data/microsoft-office/powerpoint/powerpoint-modern-media.pptx")
        .unwrap()
}

#[test]
fn office_frames_edit_extract_and_undo() {
    for (file, path, kind) in [
        (word(), "/body/p[1]/chart[1]", "funnel"),
        (slides(), "/slide[7]/chart[1]", "waterfall"),
        (slides(), "/slide[8]/chart[1]", "sunburst"),
    ] {
        let bytes = file.to_bytes().unwrap();
        assert_eq!(value(&file, path, "chartType"), kind);
        let dir = tempfile::tempdir().unwrap();
        let out = dir.path().join("chart.xml");
        file.extract(path, &out, Overwrite::Refuse).unwrap();
        let part = std::fs::read_to_string(out).unwrap();
        assert!(part.contains("<cx:chartSpace"));
        let mut change = set(Props::from_wire([
            ("title", "Cash & flow"),
            ("chartFill", "112233"),
        ]));
        change.path = Some(path.into());
        let result = file.apply(&change).unwrap();
        assert_eq!(result.value().warnings[0].code(), Code::StalePreview);
        assert_eq!(result.value().warnings[0].format(), file.format());
        assert_eq!(value(result.file(), path, "title"), "Cash & flow");
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let saved = result.file().to_bytes().unwrap();
        let again = open_bytes(saved.clone()).unwrap();
        let same = again.apply(&change).unwrap();
        assert!(same.value().warnings.is_empty());
        assert_eq!(same.file().to_bytes().unwrap(), saved);
        let mut remove = BatchItem::new("remove");
        remove.path = Some(path.into());
        let removed = file.apply(&remove).unwrap();
        assert!(removed.file().get(path).is_err());
        assert_eq!(
            removed
                .patch()
                .inverse()
                .apply(removed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        if kind == "funnel" {
            let xml = litchi_opc::OpcPackage::from_bytes(
                &removed.file().to_bytes().unwrap(),
                Default::default(),
            )
            .unwrap();
            let text = std::str::from_utf8(xml.main_document_part().unwrap().blob()).unwrap();
            assert!(
                text.contains("Before")
                    && text.contains("After")
                    && !text.contains("AlternateContent")
            );
        }
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(file.format().unwrap())
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(value(replay.file(), path, "chartType"), kind);
            let batch = file.batch([&change, &remove], mode).unwrap();
            assert!(batch.file().get(path).is_err());
        }
    }
}

#[test]
fn picture_after_a_chart_is_not_the_fallback() {
    let original = word()
        .add(
            "/body/p[1]",
            NewNode::wire("picture")
                .prop(
                    Key::wire("src"),
                    "../../test-data/microsoft-office/assets/svg-blue-yellow-007.svg",
                )
                .prop(Key::wire("width"), "3cm")
                .prop(Key::wire("height"), "2cm"),
        )
        .unwrap()
        .file;
    let file = source::alter(&original, "/word/document.xml", |xml| {
        let start = xml.rfind("<w:drawing>").unwrap();
        let end = xml.rfind("</w:drawing>").unwrap() + "</w:drawing>".len();
        let before = xml.find("<m:Fallback>").unwrap() + "<m:Fallback>".len();
        let after = xml.find("</m:Fallback>").unwrap();
        format!("{}{}{}", &xml[..before], &xml[start..end], &xml[after..])
    });
    #[cfg(feature = "markdown")]
    {
        use litchi_markdown::ToMarkdown;
        let alone = source::alter(&file, "/word/document.xml", |xml| {
            xml.replace("<w:t>Before</w:t>", "")
                .replace("<w:t>After</w:t>", "")
        });
        let text = alone.to_markdown().unwrap();
        assert_eq!(text.matches("](<data:image/").count(), 2, "{text}");
    }
    let picture = "/body/p[1]/picture[1]";
    let changed = file
        .set(picture, Props::from_wire([("width", "4cm")]))
        .unwrap();
    assert_eq!(value(&changed, picture, "width"), "4cm");
    assert_eq!(
        value(&changed, "/body/p[1]/chart[1]", "chartType"),
        "funnel"
    );
    let removed = changed.remove(picture).unwrap();
    assert!(removed.get(picture).is_err());
    let package =
        litchi_opc::OpcPackage::from_bytes(&removed.to_bytes().unwrap(), Default::default())
            .unwrap();
    assert!(
        std::str::from_utf8(package.main_document_part().unwrap().blob())
            .unwrap()
            .contains("<m:Fallback><w:drawing>")
    );
}

#[cfg(feature = "markdown")]
#[test]
fn markdown_shows_the_picture_of_each_slide_chart() {
    let text = slides()
        .export_markdown(&Default::default(), &Default::default())
        .unwrap()
        .text;
    let (_, charts) = text.split_once("WATERFALL").unwrap();
    let (waterfall, sunburst) = charts.split_once("SUNBURST").unwrap();
    for slide in [waterfall, sunburst] {
        assert_eq!(slide.matches("](<data:image/png").count(), 1);
    }
}

#[test]
fn dump_names_the_totals_and_levels_it_cannot_add() {
    let file = slides();
    let dump = file.dump().unwrap();
    for (slide, loss) in [(7, "waterfall subtotals"), (8, "parent categories")] {
        let named = dump
            .warnings()
            .iter()
            .filter(|w| w.message().contains(&format!("/slide[{slide}] ")))
            .filter(|w| w.message().contains(loss))
            .count();
        assert_eq!(named, 1, "{loss}");
    }
}

#[test]
fn an_automatic_title_takes_its_text_and_font_together() {
    let path = "/slide[7]/chart[1]";
    let file = slides()
        .set(
            path,
            Props::from_wire([("title.size", "20"), ("title", "Flow")]),
        )
        .unwrap();
    assert_eq!(value(&file, path, "title"), "Flow");
    assert_eq!(value(&file, path, "title.size"), "20pt");
}

#[test]
fn removing_a_shared_choice_leaves_sibling_content_alone() {
    let shared = source::alter(&word(), "/word/document.xml", |s| {
        s.replace("</m:Choice>", "<w:t>More</w:t></m:Choice>")
    });
    let error = shared.remove("/body/p[1]/chart[1]").unwrap_err();
    assert_ne!(error.code(), Code::CorruptFile);
}

#[test]
fn wrapped_charts_keep_display_units_and_style_tick_labels() {
    for (file, part, path) in [
        (
            wrapped_word("waterfall", "9/8"),
            "/word/charts/chartEx1.xml",
            "/body/p[1]/chart[1]",
        ),
        (slides(), "/ppt/charts/chartEx1.xml", "/slide[7]/chart[1]"),
    ] {
        let file = source::alter(&file, part, |s| {
            let start = s.find("<cx:valScaling").unwrap();
            let end = s[start..].find("/>").unwrap() + start + 2;
            format!(
                r#"{}<cx:valScaling max="9000"/><cx:units unit="thousands"/>{}"#,
                &s[..start],
                &s[end..]
            )
        });
        let axis = format!("{path}/axis[2]");
        assert_eq!(value(&file, &axis, "max"), "9000");
        let mut update = set(Props::from_wire([
            ("axisFont", "12:112233:Arial"),
            ("axisTitle", "Profit"),
        ]));
        update.path = Some(path.into());
        let result = file.apply(&update).unwrap();
        assert_eq!(value(result.file(), &axis, "title"), "Profit");
        assert_eq!(value(result.file(), path, "axisFont"), "12:112233:Arial");
        assert!(!result.file().apply(&update).unwrap().value().changed);
        let bytes = result.file().to_bytes().unwrap();
        let pkg = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let xml = std::str::from_utf8(
            pkg.get_part(&litchi_opc::PackURI::new(part).unwrap())
                .unwrap()
                .blob(),
        )
        .unwrap();
        assert!(xml.contains(r#"<cx:units unit="thousands"/>"#));
        assert_eq!(xml.matches(r#"<a:endParaRPr sz="1200">"#).count(), 2);
    }
}

#[test]
fn skipped_series_changes_name_the_assignment_and_keep_the_title() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = slides();
    let path = "/slide[7]/chart[1]";
    let options = Options::new().unsupported(Unsupported::Warn);
    for rejected in [
        ("Series1", "Other:1,2,3,4,5,6,7,8"),
        ("Series1.Name", "Other"),
        ("Series1.Values", "1,2,3,4,5,6,7,8"),
        ("Series1.Color", "112233"),
    ] {
        let title = ("title", "Totals");
        for props in [[rejected, title], [title, rejected]] {
            let mut item = set(Props::from_wire(props));
            item.path = Some(path.into());
            let result = file.apply_with(item, &options).unwrap();
            assert_eq!(result.value().warnings[0].property_wire(), Some(rejected.0));
            assert_eq!(value(result.file(), path, "title"), "Totals");
        }
    }
}
