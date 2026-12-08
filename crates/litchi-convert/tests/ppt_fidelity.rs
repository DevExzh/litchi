#![cfg(feature = "slide")]

use litchi_convert::{Category, FileFormat, Options, Report, convert};
use litchi_opc::{OpcPackage, PackURI, constants::relationship_type as rt};

const CHART: &[u8] = include_bytes!("../../../test-data/ole/ppt/graph-freeform.ppt");
const OLE: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/ppt_with_embeded.ppt");
const FOOTERS: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/headers_footers.ppt");
const MODERN_FOOTER: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/bug58144-headers-footers-2007.ppt");

fn reopen(input: &[u8]) -> (litchi_pptx::Package, Report) {
    let converted = convert(input, FileFormat::Pptx, &Options::new()).unwrap();
    for category in [
        Category::Metadata,
        Category::Handouts,
        Category::HeadersFooters,
        Category::EmbeddedObjects,
    ] {
        assert_eq!(
            converted.report.findings_in(category).count(),
            0,
            "{:?}",
            converted.report.findings()
        );
    }
    (
        litchi_pptx::Package::from_bytes(&converted.output).unwrap(),
        converted.report,
    )
}

fn xml<'a>(opc: &'a OpcPackage, part: &str) -> &'a str {
    std::str::from_utf8(opc.get_part(&PackURI::new(part).unwrap()).unwrap().blob()).unwrap()
}

#[test]
fn core_extended_and_typed_custom_properties_survive_together() {
    let (package, _) = reopen(CHART);
    let meta = package.metadata().unwrap();
    assert_eq!(meta.title.as_deref(), Some("Sales review"));
    assert_eq!(meta.author.as_deref(), Some("Planning"));
    assert_eq!(meta.category.as_deref(), Some("Reports"));
    let app = package.app_props().unwrap().unwrap();
    assert_eq!(app.company.as_deref(), Some("Quarterly Planning"));
    assert_eq!(app.manager.as_deref(), Some("Editor"));
    assert_eq!(
        (app.slides, app.notes, app.hidden_slides),
        (Some(1), Some(0), Some(0))
    );
    let edit = package.edit_metadata().unwrap();
    let props = edit.custom_props();
    use litchi_ooxml_common::custom::Value;
    assert_eq!(props.get("Approved"), Some(&Value::Bool(true)));
    assert_eq!(props.get("Edition"), Some(&Value::I32(7)));
    assert_eq!(props.get("Forecast"), Some(&Value::F64(6.25)));
    assert_eq!(
        props.get("Department"),
        Some(&Value::Text("R&D".to_owned()))
    );
    assert!(props.contains("OLE Code Page"));
}

#[test]
fn graph_chart_keeps_its_series_categories_caches_and_editable_data() {
    let (pkg, report) = reopen(CHART);
    assert_eq!(report.converted(Category::Charts), 1);
    let presentation = pkg.presentation().unwrap();
    let slide = presentation.slide(0).unwrap().unwrap();
    let charts = slide.charts().unwrap();
    assert_eq!(charts.len(), 1);
    assert_eq!(
        charts[0].chart_info().unwrap().title.as_deref(),
        Some("Territory sales")
    );
    let part = charts[0].part();
    assert!(
        part.rels()
            .iter()
            .any(|r| r.reltype() == rt::PACKAGE && !r.is_external())
    );
    let chart = std::str::from_utf8(part.blob()).unwrap();
    assert!(chart.contains("<c:barDir val=\"bar\""));
    assert_eq!(chart.matches("<c:ser>").count(), 2);
    for value in ["Actual", "Budget", "North", "South", "West", "5.5", "7.25"] {
        assert!(chart.contains(&format!("<c:v>{value}</c:v>")), "{value}");
    }
    assert!(chart.contains("<c:externalData"));
}

#[test]
fn freeform_keeps_the_path_origin_cubic_and_separate_unfilled_path() {
    let (pkg, report) = reopen(CHART);
    assert_eq!(report.findings_in(Category::Shapes).count(), 0);
    let slide = xml(pkg.opc().unwrap(), "/ppt/slides/slide1.xml");
    assert!(slide.contains("<a:custGeom>"));
    assert_eq!(slide.matches("<a:path w=\"200\" h=\"100\"").count(), 2);
    assert!(slide.contains("<a:moveTo><a:pt x=\"0\" y=\"0\"/>"));
    assert!(slide.contains("<a:cubicBezTo><a:pt x=\"130\" y=\"30\"/><a:pt x=\"165\" y=\"70\"/><a:pt x=\"175\" y=\"50\"/></a:cubicBezTo>"));
    assert!(slide.contains("<a:close/>"));
    assert!(slide.contains("h=\"100\" fill=\"none\">"));
}

#[test]
fn word_and_excel_frames_keep_the_exact_compound_files_and_previews() {
    let source = litchi_ppt::Package::from_bytes(OLE)
        .unwrap()
        .presentation()
        .unwrap();
    let objects = source.ole_objects().unwrap().unwrap();
    let mut payloads = Vec::new();
    for object in objects.objects {
        if let litchi_ppt::embedded::object::ExternalObject::Object(def) = object {
            let storage = source.ole_storage(def.object.persist_id).unwrap().unwrap();
            payloads.push(
                storage
                    .decompressed_bytes(source.source_limits().max_entry_bytes())
                    .unwrap(),
            );
        }
    }
    let (pkg, report) = reopen(OLE);
    assert_eq!(
        report.converted(Category::EmbeddedObjects) as usize,
        payloads.len()
    );
    let opc = pkg.opc().unwrap();
    let mut frames = String::new();
    for slide in pkg.presentation().unwrap().slides().unwrap() {
        frames.push_str(std::str::from_utf8(slide.part().part().blob()).unwrap());
    }
    assert!(frames.contains("progId=\"Word.Document.8\""));
    assert!(frames.contains("progId=\"Excel.Sheet.8\""));
    for frame in frames.split("<p:oleObj ").skip(1) {
        let object = frame.split("</p:oleObj>").next().unwrap();
        assert!(object.contains("<p:embed/>") && object.contains("<a:blip r:embed="));
    }
    for part in opc.try_iter_parts() {
        let part = part.unwrap();
        if part.partname().as_str().starts_with("/ppt/embeddings/") {
            let index = payloads
                .iter()
                .position(|p| p == part.blob())
                .expect("original storage");
            payloads.swap_remove(index);
        }
    }
    assert!(payloads.is_empty());
}

#[test]
fn print_masters_and_slide_specific_footer_text_and_fields_are_reachable() {
    let (pkg, _) = reopen(FOOTERS);
    let opc = pkg.opc().unwrap();
    let pres = opc.main_document_part().unwrap();
    for (rel, path, root) in [
        (
            rt::HANDOUT_MASTER,
            "/ppt/handoutMasters/handoutMaster1.xml",
            "<p:handoutMaster ",
        ),
        (
            rt::NOTES_MASTER,
            "/ppt/notesMasters/notesMaster1.xml",
            "<p:notesMaster ",
        ),
    ] {
        assert!(
            pres.rels()
                .iter()
                .any(|r| r.reltype() == rel && !r.is_external())
        );
        let master = opc.get_part(&PackURI::new(path).unwrap()).unwrap();
        assert!(master.rels().iter().any(|r| r.reltype() == rt::THEME));
        let content = xml(opc, path);
        assert!(content.contains(root) && content.contains("<p:hf "));
    }
    let global = xml(opc, "/ppt/slides/slide1.xml");
    let local = xml(opc, "/ppt/slides/slide2.xml");
    assert!(global.contains("Global Slide Footer") && global.contains("type=\"datetime1\""));
    assert!(local.contains("per-slide footer") && local.contains("custom date format"));
    assert!(!local.contains("Global Slide Footer"));
    assert!(global.contains("type=\"slidenum\"") && local.contains("type=\"slidenum\""));
    let (pkg, _) = reopen(MODERN_FOOTER);
    let local = xml(pkg.opc().unwrap(), "/ppt/slides/slide1.xml");
    assert!(local.contains("<p:ph type=\"ftr\"") && local.contains("Slide footer"));
}
