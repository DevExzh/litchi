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
    assert_eq!(props.iter().count(), 4);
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
    assert!(chart.contains("<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>"));
    assert!(chart.contains("<c:tx><c:strRef><c:f>Sheet1!$C$1</c:f><c:strCache>"));
    assert!(chart.contains("<c:externalData"));
}

#[test]
fn freeform_keeps_the_path_origin_cubic_and_separate_unfilled_path() {
    let (pkg, report) = reopen(CHART);
    assert_eq!(report.findings_in(Category::Shapes).count(), 0);
    let slide = xml(pkg.opc().unwrap(), "/ppt/slides/slide1.xml");
    assert!(slide.contains("showMasterSp=\"0\""));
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
    assert!(global.contains("<a:t>08/03/08</a:t>"));
    assert!(global.contains("Global Slide Footer") && global.contains("type=\"datetime1\""));
    assert!(local.contains("per-slide footer") && local.contains("custom date format"));
    assert!(!local.contains("Global Slide Footer"));
    assert!(global.contains("type=\"slidenum\"") && local.contains("type=\"slidenum\""));
    let (pkg, _) = reopen(MODERN_FOOTER);
    let opc = pkg.opc().unwrap();
    let print = xml(opc, "/ppt/handoutMasters/handoutMaster1.xml");
    assert!(print.contains(r#"<p:hf dt="0" hdr="1" ftr="1" sldNum="1"/>"#));
    let local = xml(opc, "/ppt/slides/slide1.xml");
    assert!(local.contains("<p:ph type=\"ftr\"") && local.contains("Slide footer"));
    let footer = local
        .split("<p:sp>")
        .find(|shape| {
            shape
                .split("</p:sp>")
                .next()
                .is_some_and(|xml| xml.contains("Slide footer"))
        })
        .unwrap();
    assert!(
        !footer
            .split("</p:sp>")
            .next()
            .unwrap()
            .contains("hidden=\"1\"")
    );
}

/// `FOOTERS` with the footer flag of the second slide's own
/// HeadersFootersAtom cleared, so that slide stores a footer it does not show.
fn footer_switched_off_on_the_second_slide() -> Vec<u8> {
    let mut bytes = FOOTERS.to_vec();
    let text: Vec<u8> = "per-slide footer"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect();
    let text_at = bytes.windows(text.len()).position(|w| w == text).unwrap();
    // The atom header: version/instance 0, type 0x0FDA, length 4.
    let header = [0, 0, 0xDA, 0x0F, 4, 0, 0, 0];
    let atom = bytes[..text_at]
        .windows(header.len())
        .rposition(|w| w == header)
        .unwrap();
    let flags = atom + header.len() + 2;
    assert_ne!(bytes[flags] & 0x20, 0, "fHasFooter");
    bytes[flags] &= !0x20;
    bytes
}

#[test]
fn a_footer_switched_off_on_a_slide_leaves_no_placeholder_there() {
    let (pkg, _) = reopen(&footer_switched_off_on_the_second_slide());
    let opc = pkg.opc().unwrap();
    let off = xml(opc, "/ppt/slides/slide2.xml");
    assert!(!off.contains("<p:ph type=\"ftr\""), "{off}");
    assert!(!off.contains("per-slide footer"));
    assert!(off.contains("type=\"slidenum\""));
    let on = xml(opc, "/ppt/slides/slide1.xml");
    let (reference, _) = reopen(FOOTERS);
    assert_eq!(on, xml(reference.opc().unwrap(), "/ppt/slides/slide1.xml"));
    for part in [
        "/ppt/slideMasters/slideMaster1.xml",
        "/ppt/slideLayouts/slideLayout1.xml",
    ] {
        assert!(xml(opc, part).contains("<p:ph type=\"ftr\""), "{part}");
        assert_eq!(
            xml(opc, part),
            xml(reference.opc().unwrap(), part),
            "{part}"
        );
    }
}

#[test]
fn literal_footer_survives_global_and_local_footer_settings() {
    let (pkg, _) = reopen(include_bytes!(
        "../../../test-data/ole/ppt/literal-footer.ppt"
    ));
    let deck = litchi_pptx::authoring::read(&pkg).unwrap();
    let master = &deck.masters[0];
    for shapes in std::iter::once(&master.shapes)
        .chain(master.layouts.iter().map(|layout| &layout.shapes))
        .chain(deck.slides.iter().map(|slide| &slide.shapes))
    {
        let footer = shapes
            .iter()
            .find(|shape| {
                shape
                    .placeholder
                    .is_some_and(|p| p.kind == litchi_pptx::authoring::PlaceholderKind::Footer)
            })
            .unwrap();
        assert_eq!(
            footer.text.as_ref().unwrap().text(),
            "Conference * program\nMarch 11, 2008"
        );
    }
}

#[test]
fn marked_master_text_resolves_at_its_position_for_each_slide() {
    let (pkg, _) = reopen(include_bytes!(
        "../../../test-data/ole/ppt/marked-footer.ppt"
    ));
    let opc = pkg.opc().unwrap();
    for (part, prefix) in [
        ("/ppt/slideMasters/slideMaster1.xml", "Global Slide Footer"),
        ("/ppt/slideLayouts/slideLayout1.xml", "Global Slide Footer"),
        ("/ppt/slides/slide1.xml", "Global Slide Footer"),
        ("/ppt/slides/slide2.xml", "per-slide footer"),
    ] {
        let text = xml(opc, part);
        for value in [
            prefix,
            "Naval Research Laboratory",
            "Martin Marcus",
            "May 17, 2001",
        ] {
            assert!(text.contains(value), "{part}: {value}");
        }
        assert!(!text.contains("*Naval") && !text.contains("*May") && !text.contains(">*<"));
    }
    for part in [
        "/ppt/notesMasters/notesMaster1.xml",
        "/ppt/handoutMasters/handoutMaster1.xml",
    ] {
        assert!(xml(opc, part).contains("<a:t>Notes Header</a:t>"), "{part}");
    }
    assert!(xml(opc, "/ppt/slides/slide1.xml").contains("type=\"datetime1\""));
}

#[test]
fn embedded_graph_with_an_ole_presentation_stream_preserves_the_plotted_data() {
    let input = include_bytes!("../../../test-data/poi/test-data/slideshow/bug61881.ppt");
    let (package, report) = reopen(input);
    assert_eq!(report.converted(Category::Charts), 1);
    let opc = package.opc().unwrap();
    let plot = xml(opc, "/ppt/charts/chart1.xml");
    for label in [
        "RUCAM",
        "RUCAM + DLST",
        "Unrelated",
        "Highly Probable",
        "170",
    ] {
        assert!(plot.contains(&format!("<c:v>{label}</c:v>")), "{label}");
    }
}

#[test]
fn a_title_master_can_suppress_the_main_master_graphics_on_its_layout() {
    let bytes = include_bytes!("../../../test-data/poi/test-data/slideshow/slide_master.ppt");
    let result = convert(bytes, FileFormat::Pptx, &Options::new()).unwrap();
    let pkg = litchi_pptx::Package::from_bytes(&result.output).unwrap();
    let layout = xml(pkg.opc().unwrap(), "/ppt/slideLayouts/slideLayout2.xml");
    assert!(layout.contains("<p:sldLayout ") && layout.contains("showMasterSp=\"0\""));
}

#[test]
fn an_unsupported_custom_value_keeps_other_properties_and_reports_loss() {
    use litchi_ole_common::property_set::Value;
    let source = litchi_ppt::Package::from_bytes(CHART).unwrap();
    let mut edit = source.edit_metadata().unwrap();
    let props = edit.properties_mut().unwrap();
    props
        .edit_summary_information(|e| e.set_app_name("Source presentation editor"))
        .unwrap();
    props
        .set_user_defined("Opaque value", Value::Blob(vec![1, 2, 3]))
        .unwrap();
    props
        .set_user_defined("Filed at", Value::Filetime(133_485_408_000_000_000))
        .unwrap();
    props
        .set_user_defined("OLE Code Page", Value::Lpstr("user value".into()))
        .unwrap();
    let source = edit.commit().unwrap().into_package();
    let converted = litchi_convert::slide::ppt_to_pptx(&source, &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings_in(Category::Metadata)
            .next()
            .is_some()
    );
    let pkg = litchi_pptx::Package::from_bytes(&converted.output.to_bytes().unwrap()).unwrap();
    assert_eq!(
        pkg.metadata().unwrap().company.as_deref(),
        Some("Quarterly Planning")
    );
    assert_eq!(
        pkg.app_props().unwrap().unwrap().application.as_deref(),
        Some("Source presentation editor")
    );
    let edit = pkg.edit_metadata().unwrap();
    assert!(matches!(
        edit.custom_props().get("Filed at"),
        Some(litchi_ooxml_common::custom::Value::Time(_))
    ));
    assert_eq!(
        edit.custom_props().get("OLE Code Page"),
        Some(&litchi_ooxml_common::custom::Value::Text(
            "user value".into()
        ))
    );
    assert!(!edit.custom_props().contains("OLE Code Page (2)"));
}

#[test]
fn generated_slides_obey_the_selected_xml_attribute_limit() {
    let options = Options::new().limits(litchi_convert::Limits::new().max_xml_attributes(2));
    assert!(convert(CHART, FileFormat::Pptx, &options).is_err());
}

#[test]
fn geometric_text_keeps_its_drawingml_text_warp_and_unicode_content() {
    let input = include_bytes!(
        "../../../test-data/libreoffice-core/sd/qa/unit/data/ppt/tdf143315-WordartWithoutBullet.ppt"
    );
    let (pkg, report) = reopen(input);
    assert_eq!(report.findings_in(Category::Shapes).count(), 0);
    let slide = xml(pkg.opc().unwrap(), "/ppt/slides/slide1.xml");
    assert!(slide.contains(r#"<p:cNvSpPr txBox="1"/>"#));
    assert!(slide.contains("<a:prstTxWarp prst=\"textPlain\"") && slide.contains("בדיקה"));
}

#[test]
fn a_graph_without_a_native_chart_mapping_keeps_its_embedding_and_preview() {
    use litchi_ppt::embedded::object::{ExternalObject, ObjectSubtype};

    let input = include_bytes!("../../../test-data/poi/test-data/slideshow/42520.ppt");
    let source = litchi_ppt::Package::from_bytes(input).unwrap();
    let presentation = source.presentation().unwrap();
    let graph = presentation
        .ole_objects()
        .unwrap()
        .unwrap()
        .objects
        .into_iter()
        .find_map(|obj| match obj {
            ExternalObject::Object(d) if d.object.subtype == ObjectSubtype::Graph => Some(d),
            _ => None,
        })
        .unwrap();
    let expected = presentation
        .ole_storage(graph.object.persist_id)
        .unwrap()
        .unwrap()
        .decompressed_bytes(presentation.source_limits().max_entry_bytes())
        .unwrap();
    let converted = convert(input, FileFormat::Pptx, &Options::new()).unwrap();
    assert_eq!(converted.report.converted(Category::Charts), 1);
    assert_eq!(converted.report.findings_in(Category::Charts).count(), 0);
    let pkg = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let opc = pkg.opc().unwrap();
    for slide in pkg.presentation().unwrap().slides().unwrap() {
        let part = slide.part().part();
        for rel in part.rels().iter().filter(|r| r.reltype() == rt::OLE_OBJECT) {
            let embedding = opc.get_part(&rel.target_partname().unwrap()).unwrap();
            if embedding.blob() == expected {
                let xml = std::str::from_utf8(part.blob()).unwrap();
                let frame = xml
                    .split_once(&format!(r#"<p:oleObj r:id="{}""#, rel.r_id()))
                    .unwrap()
                    .1
                    .split_once("</p:oleObj>")
                    .unwrap()
                    .0;
                assert!(frame.contains(graph.program_id.as_deref().unwrap()));
                assert!(frame.contains("<p:embed/>"));
                assert!(frame.contains("<a:blip r:embed="));
                return;
            }
        }
    }
    panic!("the PPTX slide must reference the original Graph compound file");
}

#[test]
fn an_unreadable_graph_uses_its_frame_preview_and_a_chart_finding() {
    use litchi_ppt::embedded::{
        object::{ExternalObject, ObjectSubtype},
        storage::{Kind, Storage},
    };
    let source = litchi_ppt::Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/slideshow/bug61881.ppt"
    ))
    .unwrap();
    let id = source
        .presentation()
        .unwrap()
        .ole_objects()
        .unwrap()
        .unwrap()
        .objects
        .into_iter()
        .find_map(|object| match object {
            ExternalObject::Object(d)
                if d.object.subtype == ObjectSubtype::Graph
                    || d.program_id
                        .as_deref()
                        .is_some_and(|p| p.starts_with("MSGraph")) =>
            {
                Some(d.object.persist_id)
            },
            _ => None,
        })
        .unwrap();
    let mut edit = source.edit_objects().unwrap();
    edit.replace_storage(
        id,
        Storage::uncompressed(Kind::OleObject, vec![1, 2, 3]).unwrap(),
    )
    .unwrap();
    let input = edit.commit().unwrap().into_package();
    let converted = litchi_convert::slide::ppt_to_pptx(&input, &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings_in(Category::Charts)
            .any(|f| f.reason == litchi_convert::Reason::ReplacedByPicture)
    );
    assert_eq!(converted.report.converted(Category::Charts), 0);
}

#[test]
fn a_native_blank_layout_has_only_header_footer_slots() {
    let (package, _) = reopen(FOOTERS);
    let layout = xml(package.opc().unwrap(), "/ppt/slideLayouts/slideLayout1.xml");
    assert!(layout.contains("type=\"blank\""));
    assert!(!layout.contains("<p:ph type=\"title\""));
    assert!(!layout.contains("<p:ph type=\"body\""));
    assert!(layout.contains("<p:ph type=\"ftr\""));
}

#[test]
fn a_title_slide_without_a_title_master_keeps_both_placeholder_roles() {
    let bytes =
        include_bytes!("../../../test-data/poi/test-data/slideshow/basic_test_ppt_file.ppt");
    let converted = convert(bytes, FileFormat::Pptx, &Options::new()).unwrap();
    let package = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let opc = package.opc().unwrap();
    let title = xml(opc, "/ppt/slideLayouts/slideLayout1.xml");
    let slide = xml(opc, "/ppt/slides/slide1.xml");
    for part in [title, slide] {
        assert!(part.contains("<p:ph type=\"ctrTitle\""));
        assert!(part.contains("<p:ph type=\"subTitle\" idx=\"1\""));
    }
    assert!(!title.contains("This is a test subtitle"));
    assert!(slide.contains("This is a test subtitle"));
    assert!(xml(opc, "/ppt/slideLayouts/slideLayout2.xml").contains("<p:ph type=\"body\""));
    assert!(
        converted
            .report
            .findings_in(Category::MastersLayouts)
            .next()
            .is_some()
    );
    assert!(
        convert(
            bytes,
            FileFormat::Pptx,
            &Options::new().on_loss(litchi_convert::OnLoss::Fail)
        )
        .is_err()
    );
}

#[test]
fn click_entrance_and_exit_keep_their_target_timing_and_behavior() {
    use litchi_pptx::animations::{Duration, Effect, EffectInstance, Sequence};
    use litchi_pptx::authoring::{self, Deck, Shape, ShapeKind, Slide, TextBody, Xfrm};
    for (entrance, id, filter) in [
        (Effect::Appear, 1, None),
        (Effect::Custom("entr:9".into()), 9, Some("dissolve")),
        (Effect::Fade, 10, Some("fade")),
        (Effect::Wipe, 22, Some("wipe(right)")),
    ] {
        let mut shape = Shape::new(7, ShapeKind::Shape { text_box: true });
        shape.text = Some(TextBody::plain("Click twice"));
        shape.xfrm = Some(Xfrm {
            cx: 2_500_000,
            cy: 1_000_000,
            ..Default::default()
        });
        let mut slide = Slide::new(vec![shape]);
        let mut timing = Sequence::new();
        for (effect, ms, delay) in [
            (entrance, 700, 75),
            (Effect::Custom(format!("exit:{id}")), 850, 125),
        ] {
            timing.add(
                EffectInstance::new(7, effect)
                    .with_duration_ms(ms)
                    .with_delay(delay),
            );
        }
        slide.timing = Some(timing);
        let deck = Deck {
            width: 9_144_000,
            height: 6_858_000,
            slides: vec![slide],
            ..Default::default()
        };
        let source = authoring::write(&deck).unwrap();
        let binary = litchi_convert::slide::pptx_to_ppt(&source, &Options::new())
            .unwrap()
            .output;
        let result = litchi_convert::slide::ppt_to_pptx(&binary, &Options::new()).unwrap();
        let reopened =
            litchi_pptx::Package::from_bytes(&result.output.to_bytes().unwrap()).unwrap();
        let model = authoring::read(&reopened).unwrap();
        let slide = &model.slides[0];
        let effects = &slide.timing.as_ref().unwrap().animations;
        assert_eq!(effects.len(), 2);
        for (i, (class, ms, delay)) in [("entr", 700, 75), ("exit", 850, 125)]
            .into_iter()
            .enumerate()
        {
            assert_eq!(effects[i].shape_id, slide.shapes[0].id);
            assert_eq!(effects[i].effect.preset_class(), class);
            assert_eq!(effects[i].effect.preset_id(), id);
            assert_eq!(effects[i].duration, Duration::Finite(ms));
            assert_eq!(effects[i].delay, delay);
        }
        let data = xml(reopened.opc().unwrap(), "/ppt/slides/slide1.xml");
        if let Some(filter) = filter {
            for transition in ["in", "out"] {
                assert!(data.contains(&format!(
                    "<p:animEffect transition=\"{transition}\" filter=\"{filter}\""
                )));
            }
        } else {
            for ms in [700, 850] {
                assert!(data.split("<p:set>").skip(1).any(|part| {
                    part.split("</p:set>")
                        .next()
                        .unwrap()
                        .contains(&format!("dur=\"{ms}\""))
                }));
            }
            assert!(data.contains("val=\"hidden\""));
        }
        assert!(
            result
                .report
                .findings_in(Category::Animations)
                .next()
                .is_some()
        );
        assert!(
            litchi_convert::slide::ppt_to_pptx(
                &binary,
                &Options::new().on_loss(litchi_convert::OnLoss::Fail)
            )
            .is_err()
        );
    }
}

#[test]
fn a_legacy_preset_substitution_is_a_loss_even_without_extended_timing() {
    use litchi_ppt::animation::{
        AnimationInfo, LegacyAnimationAtom, LegacyAnimationBuild, LegacyAnimationEffect,
    };
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 20, 100, 40, "Build").unwrap();
    let mut effect = AnimationInfo::new();
    effect.legacy_atom = Some(LegacyAnimationAtom {
        build_type: LegacyAnimationBuild::OneBuild,
        effect: LegacyAnimationEffect::Blinds,
        play: true,
        ..Default::default()
    });
    writer.set_shape_animation(slide, 0, effect).unwrap();
    let bytes = writer.build().unwrap().to_bytes().unwrap();
    let converted = convert(&bytes, FileFormat::Pptx, &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings_in(Category::Animations)
            .any(|f| f.reason == litchi_convert::Reason::Approximated)
    );
    assert!(
        convert(
            &bytes,
            FileFormat::Pptx,
            &Options::new().on_loss(litchi_convert::OnLoss::Fail)
        )
        .is_err()
    );
}

#[test]
fn inserted_timing_and_a_native_merged_table_survive_conversion() {
    use litchi_ppt::slide_order::{Position, SlideAdvance, SlideTransitionVisual, TableChange};
    use litchi_ppt::{TransitionDirection, TransitionSpeed, TransitionType};
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    let mut table = litchi_ppt::writer::Table::new(3, 3).unwrap();
    table.set_cell_text(1, 1, "Combined").unwrap();
    writer.add_table(slide, 50, 50, table).unwrap();
    let source = writer.build().unwrap();
    let pos = Position::new(0);
    let mut edit = source.edit().unwrap();
    edit.change_table(
        litchi_ppt::text_edit::Target::new(pos, pos),
        TableChange::Merge {
            row: Position::new(1),
            column: Position::new(1),
            rows: 2,
            columns: 2,
        },
    )
    .unwrap();
    let visual = SlideTransitionVisual::new(
        TransitionType::Wipe,
        TransitionDirection::FromLeft,
        TransitionSpeed::Fast,
    )
    .unwrap();
    edit.insert_slide_timing(
        pos,
        SlideAdvance::automatic(5000).unwrap(),
        Some(visual),
        false,
    )
    .unwrap();
    let binary = edit.commit().unwrap().into_package();
    let converted = convert(
        &binary.to_bytes().unwrap(),
        FileFormat::Pptx,
        &Options::new(),
    )
    .unwrap();
    let package = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let deck = litchi_pptx::authoring::read(&package).unwrap();
    let slide = &deck.slides[0];
    let transition = slide.transition.as_ref().unwrap();
    assert_eq!(transition.after_ms, Some(5000));
    assert!(!transition.on_click);
    let litchi_pptx::authoring::ShapeKind::Table(table) = &slide.shapes[0].kind else {
        panic!("expected an editable table")
    };
    assert_eq!((table.rows.len(), table.columns.len()), (3, 3));
    let cell = &table.rows[1].1[1];
    assert_eq!(cell.text.text(), "Combined");
    assert_eq!((cell.grid_span, cell.row_span), (2, 2));
}

#[test]
fn a_new_notes_page_converts_on_the_selected_slide_only() {
    use litchi_ppt::slide_order::Position;
    let original = include_bytes!("../../../test-data/govdocs1/ppt/213579.ppt");
    let package = litchi_ppt::Package::from_bytes(original).unwrap();
    let mut edit = package.edit().unwrap();
    edit.add_notes_page(Position::new(0), "Speaker 123")
        .unwrap();
    let binary = edit.commit().unwrap().into_package();
    let result = convert(
        &binary.to_bytes().unwrap(),
        FileFormat::Pptx,
        &Options::new(),
    )
    .unwrap();
    let package = litchi_pptx::Package::from_bytes(&result.output).unwrap();
    let model = litchi_pptx::authoring::read(&package).unwrap();
    assert_eq!(
        model.slides[0].notes.as_ref().unwrap().text(),
        "Speaker 123"
    );
    assert!(model.slides[1].notes.is_none());
}

#[test]
fn strict_conversion_reports_unmatched_layout_slots_and_cover_direction() {
    use litchi_ppt::slide_order::{Position, SlideAdvance, SlideTransitionVisual};
    use litchi_ppt::{
        TransitionDirection, TransitionSpeed, TransitionType, writer::spec::SlideLayoutType,
    };
    let bytes = include_bytes!("../../../test-data/ole/ppt/text_shapes.ppt");
    for category in [Category::MastersLayouts, Category::Transitions] {
        let source = litchi_ppt::Package::from_bytes(bytes).unwrap();
        let mut edit = source.edit().unwrap();
        let pos = Position::new(0);
        if category == Category::MastersLayouts {
            edit.set_slide_layout(pos, Some(SlideLayoutType::TwoColumnsRow), None)
                .unwrap();
        } else {
            let cover = SlideTransitionVisual::new(
                TransitionType::Cover,
                TransitionDirection::FromLeft,
                TransitionSpeed::Medium,
            )
            .unwrap();
            edit.insert_slide_timing(pos, SlideAdvance::on_click(), Some(cover), false)
                .unwrap();
        }
        let data = edit.commit().unwrap().into_package().to_bytes().unwrap();
        let output = convert(&data, FileFormat::Pptx, &Options::new()).unwrap();
        assert!(
            output
                .report
                .findings_in(category)
                .any(|f| f.reason == litchi_convert::Reason::Approximated)
        );
        let strict = Options::new().on_loss(litchi_convert::OnLoss::Fail);
        assert!(
            matches!(convert(&data,FileFormat::Pptx,&strict),Err(litchi_convert::Error::LossRefused{finding}) if finding.category==category)
        );
    }
}

#[test]
fn moving_a_drawing_object_changes_the_pptx_shape_tree_order() {
    use litchi_ppt::{slide_order::Position, text_edit::Target};
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    for text in ["First box", "Second box"] {
        writer.add_textbox(slide, 10, 20, 100, 40, text).unwrap();
    }
    let source = writer.build().unwrap();
    let mut edit = source.edit().unwrap();
    let first = Position::new(0);
    edit.set_shape_order(Target::new(first, first), Position::new(1))
        .unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let converted = convert(&bytes, FileFormat::Pptx, &Options::new()).unwrap();
    let package = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let slide = xml(package.opc().unwrap(), "/ppt/slides/slide1.xml");
    assert!(slide.find("Second box").unwrap() < slide.find("First box").unwrap());
}

#[test]
fn a_local_background_survives_the_pptx_master_assignment() {
    let source = litchi_ppt::Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/slideshow/slide_master.ppt"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_slide_background(
        litchi_ppt::slide_order::Position::new(0),
        [0x12, 0x34, 0x56],
    )
    .unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let converted = convert(&bytes, FileFormat::Pptx, &Options::new()).unwrap();
    let package = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let slide = xml(package.opc().unwrap(), "/ppt/slides/slide1.xml");
    let bg = slide
        .split_once("<p:bg>")
        .unwrap()
        .1
        .split_once("</p:bg>")
        .unwrap()
        .0;
    assert!(bg.contains("<a:srgbClr val=\"123456\""), "{bg}");
    let other = xml(package.opc().unwrap(), "/ppt/slides/slide2.xml");
    assert!(!other.contains("123456"));
}

#[test]
fn title_edit_converts_as_a_title_placeholder() {
    use litchi_ppt::{slide_order::Position, text_edit::Target};
    let source = litchi_ppt::Package::from_bytes(include_bytes!(
        "../../../test-data/ole/ppt/text_shapes.ppt"
    ))
    .unwrap();
    let reader = source.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let (title, _) = slide.title_placeholder().unwrap().unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_shape_text(
        Target::new(Position::new(0), Position::new(title)),
        "Annual review",
    )
    .unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let converted = convert(&bytes, FileFormat::Pptx, &Options::new()).unwrap();
    let package = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let slide = xml(package.opc().unwrap(), "/ppt/slides/slide1.xml");
    let title = slide
        .split("</p:sp>")
        .find(|shape| shape.contains("Annual review"))
        .unwrap();
    assert!(title.contains("type=\"title\""), "{title}");
}

#[test]
fn master_direction_and_script_font_reach_the_same_pptx_level() {
    use litchi_convert::{Error, Location, OnLoss, Reason};
    let bytes = include_bytes!("../../../test-data/poi/test-data/slideshow/41246-1.ppt");
    let source = litchi_ppt::Package::from_bytes(bytes).unwrap();
    let ppt = source.presentation().unwrap();
    let masters = ppt.masters().unwrap();
    let styles = masters.main()[0].text_styles().unwrap();
    let level = &styles.iter().find(|s| s.text_type == 1).unwrap().levels[0];
    assert_eq!(level.paragraph.get_value("textDirection"), Some(1));
    assert_eq!(level.paragraph.get_value("defaultTabSize"), Some(283));
    let index = usize::try_from(level.character.get_value("asian.font.index").unwrap()).unwrap();
    let fonts = ppt.fonts().unwrap();
    let expected = &fonts.collection(litchi_ppt::FontScope::Base).unwrap().fonts[index].name;
    let converted = convert(bytes, FileFormat::Pptx, &Options::new()).unwrap();
    let output = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let deck = litchi_pptx::authoring::read(&output).unwrap();
    let (para, run) = &deck.masters[0].body_style.levels[0];
    assert_eq!(para.right_to_left, Some(true));
    assert_eq!(run.east_asian.as_ref(), Some(expected));
    for field in ["wrapFlags", "defaultTabSize"] {
        let key = format!("TxMasterStyleAtom.{field}");
        assert!(
            converted
                .report
                .findings_in(Category::ParagraphFormatting)
                .any(|f| f.location == Location::Master { index: 0 }
                    && matches!(&f.reason, Reason::UnmappedSourceItem{name} if name==&key))
        );
    }
    assert!(matches!(
        convert(
            bytes,
            FileFormat::Pptx,
            &Options::new().on_loss(OnLoss::Fail)
        ),
        Err(Error::LossRefused { .. })
    ));
}

#[test]
fn master_bullet_uses_the_source_scheme_and_reports_unmapped_shadow() {
    use litchi_pptx::authoring::{Bullet, Color, SchemeSlot};
    let bytes = include_bytes!("../../../test-data/govdocs1/ppt/213579.ppt");
    let source = litchi_ppt::Package::from_bytes(bytes).unwrap();
    let ppt = source.presentation().unwrap();
    let masters = ppt.masters().unwrap();
    let styles = masters.main()[0].text_styles().unwrap();
    let body = styles.iter().find(|s| s.text_type == 1).unwrap();
    assert_eq!(
        body.levels[0].paragraph.get_value("bullet.color"),
        Some(0x0500_0000)
    );
    let converted = convert(bytes, FileFormat::Pptx, &Options::new()).unwrap();
    let output = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let deck = litchi_pptx::authoring::read(&output).unwrap();
    let para = &deck.masters[0].body_style.levels[0].0;
    assert!(
        matches!(
            para.bullet,
            Bullet::Char {
                color: Some(Color::Scheme(SchemeSlot::Accent(1), _)),
                ..
            }
        ),
        "{:?}",
        para.bullet
    );
    assert!(converted.report.findings_in(Category::CharacterFormatting).any(|f|
        matches!(&f.reason, litchi_convert::Reason::UnmappedSourceItem{name} if name.ends_with(".shadow"))));
}

// Change fields inside fixed-length TextPFException and TextCFException
// records. Offsets are in the fixture's PowerPoint Document stream.
fn with_text_fields(source: &[u8], edits: &[(usize, &[u8])]) -> Vec<u8> {
    use litchi_cfb::{SameLengthStreamSplice, SharedOleFile};
    use std::sync::Arc;
    let file = SharedOleFile::open(
        Arc::new(litchi_core::OwnedSource::new(source.to_vec())),
        Default::default(),
    )
    .unwrap();
    let stream = "PowerPoint Document";
    let data = file.open_stream(&[stream]).unwrap();
    let splices = edits
        .iter()
        .map(|&(start, replacement)| {
            SameLengthStreamSplice::new(
                vec![stream.to_owned()],
                start as u64,
                Arc::from(&data[start..start + replacement.len()]),
                Arc::from(replacement),
            )
        })
        .collect();
    let mut output = Vec::new();
    file.plan_same_length_stream_splices(splices, Default::default())
        .unwrap()
        .write_to(&mut output)
        .unwrap();
    output
}

#[test]
fn slide_bullet_colour_overrides_the_master_without_enabling_bullets_again() {
    let bytes = bullet_slide(0x24, 4, &0xfe00ff00u32.to_le_bytes());
    let (pkg, _) = reopen(&bytes);
    let opc = pkg.opc().unwrap();
    let slide = xml(opc, "/ppt/slides/slide3.xml");
    assert!(
        slide.contains(r#"<a:buClr><a:srgbClr val="00FF00""#),
        "{slide}"
    );
    assert!(
        xml(opc, "/ppt/slideMasters/slideMaster1.xml")
            .contains(r#"<a:buClr><a:srgbClr val="FF0000""#)
    );
}

#[test]
fn explicit_slide_baseline_and_strike_resets_cancel_master_values() {
    let src = include_bytes!("../../../test-data/poi/test-data/slideshow/41246-1.ppt");
    for (master_at, value, mask, attribute) in [
        (19612, 30u16, 0x80000u32, "baseline=\"0\""),
        (19596, 256, 0x100, "strike=\"noStrike\""),
    ] {
        let style = [
            93u32.to_le_bytes().as_slice(),
            &0u16.to_le_bytes(),
            &0x200000u32.to_le_bytes(),
            &0u16.to_le_bytes(),
            &93u32.to_le_bytes(),
            &mask.to_le_bytes(),
            &0u16.to_le_bytes(),
        ]
        .concat();
        let bytes = with_text_fields(src, &[(4727, &style), (master_at, &value.to_le_bytes())]);
        let (pkg, report) = reopen(&bytes);
        let slide = xml(pkg.opc().unwrap(), "/ppt/slides/slide2.xml");
        assert!(slide.contains(attribute), "{attribute}: {slide}");
        let deck = litchi_pptx::authoring::read(&pkg).unwrap();
        let run = &deck.masters[0].body_style.levels[0].1;
        if mask == 0x100 {
            assert_eq!(run.strike, Some(true));
        } else {
            assert_eq!(run.baseline, Some(0));
            assert!(report.findings_in(Category::CharacterFormatting).any(|f| matches!(
                &f.reason, litchi_convert::Reason::UnmappedSourceItem{name} if name=="TxMasterStyleAtom.baselineInheritance"
            )));
            // The preceding slide has no reset. Its text retains the raised baseline.
            assert!(
                xml(pkg.opc().unwrap(), "/ppt/slides/slide1.xml").contains("baseline=\"30000\"")
            );
        }
    }
}

#[test]
fn subtitle_direction_uses_its_own_master_exception() {
    let src = include_bytes!("../../../test-data/poi/test-data/slideshow/41246-1.ppt");
    for rtl in [0u16, 1] {
        let bytes = with_text_fields(
            src,
            &[
                (19954, &0x200d01u32.to_le_bytes()),
                (19966, &rtl.to_le_bytes()),
            ],
        );
        let (pkg, _) = reopen(&bytes);
        let slide = xml(pkg.opc().unwrap(), "/ppt/slides/slide1.xml");
        let subtitle = slide
            .split("type=\"subTitle\"")
            .nth(1)
            .unwrap()
            .split("</p:sp>")
            .next()
            .unwrap();
        assert!(subtitle.contains(&format!("rtl=\"{rtl}\"")), "{subtitle}");
    }
}

#[test]
fn wrap_flags_only_report_masked_departures_from_office_defaults() {
    use litchi_convert::{OnLoss, Reason};
    let src = include_bytes!(
        "../../../test-data/microsoft-office/powerpoint/powerpoint-fonts-math-handout.ppt"
    );
    for (mask, value, loss) in [
        (0x20000, 1u16, false),
        (0x20000, 0, true),
        (0xe0000, 7, false),
        (0xe0000, 0, true),
    ] {
        let mask = (0x31fdffu32 | mask).to_le_bytes();
        let value = value.to_le_bytes();
        let mut edits = Vec::new();
        for offset in [3461, 3531, 3775] {
            edits.push((offset + 10, mask.as_slice()));
            edits.push((offset + 44, value.as_slice()));
        }
        let bytes = with_text_fields(src, &edits);
        let result = convert(&bytes, FileFormat::Pptx, &Options::new()).unwrap();
        litchi_pptx::Package::from_bytes(&result.output).unwrap();
        assert_eq!(result.report.findings_in(Category::ParagraphFormatting).any(|f| matches!(&f.reason,Reason::UnmappedSourceItem{name} if name=="TxMasterStyleAtom.wrapFlags")),loss);
        assert_eq!(
            convert(
                &bytes,
                FileFormat::Pptx,
                &Options::new().on_loss(OnLoss::Fail)
            )
            .is_err(),
            loss,
            "{:?}",
            result.report
        );
    }
}

#[test]
fn print_master_shapes_have_distinct_source_locations() {
    use litchi_convert::{Location, Reason, ShapeContainer};
    let source = include_bytes!("../../../test-data/govdocs1/ppt/213579.ppt");
    let result = convert(source, FileFormat::Pptx, &Options::new()).unwrap();
    let pkg = litchi_pptx::Package::from_bytes(&result.output).unwrap();
    let opc = pkg.opc().unwrap();
    assert!(xml(opc, "/ppt/notesMasters/notesMaster1.xml").contains("<p:notesMaster"));
    assert!(xml(opc, "/ppt/handoutMasters/handoutMaster1.xml").contains("<p:handoutMaster"));
    let locations: Vec<_>=result.report.findings_in(Category::ParagraphFormatting)
        .filter(|f|matches!(&f.reason, Reason::UnmappedSourceItem{name} if name=="TextPFRun.wrapFlags"))
        .map(|f|f.location).collect();
    for container in [ShapeContainer::NotesMaster, ShapeContainer::HandoutMaster] {
        for index in [0, 3] {
            let location = Location::Shape { container, index };
            assert_eq!(
                locations.iter().filter(|&&l| l == location).count(),
                1,
                "{locations:?}"
            );
        }
    }
}

#[test]
fn sparse_master_levels_inherit_enablement_but_supply_their_own_values() {
    use litchi_pptx::authoring::Bullet;

    let tracked = include_bytes!("../../../test-data/poi/test-data/slideshow/41246-1.ppt");
    let result = convert(tracked, FileFormat::Pptx, &Options::new()).unwrap();
    let pkg = litchi_pptx::Package::from_bytes(&result.output).unwrap();
    let deck = litchi_pptx::authoring::read(&pkg).unwrap();
    let levels = &deck.masters[0].body_style.levels;
    for (level, expected) in [45000, 75000, 45000, 75000, 45000].into_iter().enumerate() {
        assert!(
            matches!(levels[level].0.bullet, Bullet::Char {size: Some(value), ..} if value == expected)
        );
    }

    // The first body level enables all three fields. The second either
    // supplies just their values or explicitly cancels them.
    let source = include_bytes!(
        "../../../test-data/microsoft-office/powerpoint/powerpoint-fonts-math-handout.ppt"
    );
    for cancel in [false, true] {
        let level = if cancel {
            [
                0x50eu32.to_le_bytes().as_slice(),
                &0u16.to_le_bytes(),
                &432u16.to_le_bytes(),
                &288u16.to_le_bytes(),
                &0x20000u32.to_le_bytes(),
                &24u16.to_le_bytes(),
            ]
            .concat()
        } else {
            [
                0x70u32.to_le_bytes().as_slice(),
                &0u16.to_le_bytes(),
                &120u16.to_le_bytes(),
                &0xfe00ff00u32.to_le_bytes(),
                &0u32.to_le_bytes(),
            ]
            .concat()
        };
        let input = with_text_fields(source, &[(3545, &15u16.to_le_bytes()), (3601, &level)]);
        let (pkg, _) = reopen(&input);
        let master = xml(pkg.opc().unwrap(), "/ppt/slideMasters/slideMaster1.xml");
        let second = master
            .split("<p:bodyStyle>")
            .nth(1)
            .unwrap()
            .split("<a:lvl2pPr")
            .nth(1)
            .unwrap()
            .split("</a:lvl2pPr>")
            .next()
            .unwrap();
        if cancel {
            for field in ["buFont", "buSzPct", "buClr"] {
                assert!(!second.contains(field), "{second}");
            }
        } else {
            for value in [
                r#"buFont typeface="Aptos""#,
                r#"buSzPct val="120000""#,
                r#"srgbClr val="00FF00""#,
            ] {
                assert!(second.contains(value), "{second}");
            }
        }
    }
}

#[test]
fn inherited_bullet_sizes_keep_their_units_and_range() {
    use litchi_convert::{Error, OnLoss, Reason};
    use litchi_pptx::authoring::Bullet;
    let source = include_bytes!(
        "../../../test-data/microsoft-office/powerpoint/powerpoint-fonts-math-handout.ppt"
    );
    for size in [-4001i16, -4000, -24, -15, -1, 0, 24, 25, 80, 400, 401] {
        // The second body level sets a size and inherits hasBullet from level one.
        let level = [
            0x148u32.to_le_bytes().as_slice(),
            &8u16.to_le_bytes(),
            &size.to_le_bytes(),
            &432u16.to_le_bytes(),
            &0x20000u32.to_le_bytes(),
            &24u16.to_le_bytes(),
        ]
        .concat();
        let input = with_text_fields(source, &[(3601, &level)]);
        let output = convert(&input, FileFormat::Pptx, &Options::new()).unwrap();
        let reopened = litchi_pptx::Package::from_bytes(&output.output).unwrap();
        let deck = litchi_pptx::authoring::read(&reopened).unwrap();
        let strict = convert(
            &input,
            FileFormat::Pptx,
            &Options::new().on_loss(OnLoss::Fail),
        );
        if !matches!(size,-4000..=-1|25..=400) {
            assert!(
                matches!(strict,Err(Error::LossRefused{finding})
                if matches!(&finding.reason,Reason::UnmappedSourceItem{name} if name=="TxMasterStyleAtom.bullet.size")),
                "{size}"
            );
            continue;
        }
        assert!(strict.is_ok(), "{size}: {:?}", output.report);
        let bullet = &deck.masters[0].body_style.levels[1].0.bullet;
        let master = xml(
            reopened.opc().unwrap(),
            "/ppt/slideMasters/slideMaster1.xml",
        );
        let props = master
            .split("<p:bodyStyle>")
            .nth(1)
            .unwrap()
            .split("<a:lvl2pPr")
            .nth(1)
            .unwrap()
            .split("</a:lvl2pPr>")
            .next()
            .unwrap();
        if size < 0 {
            let value = u32::from(size.unsigned_abs()) * 100;
            assert!(matches!(bullet,Bullet::CharPoints{size,..} if *size==value));
            assert!(props.contains(&format!(r#"<a:buSzPts val="{value}"/>"#)));
        } else {
            let value = u32::from(size.unsigned_abs()) * 1000;
            assert!(matches!(bullet,Bullet::Char{size:Some(v),..} if *v==value));
            assert!(props.contains(&format!(r#"<a:buSzPct val="{value}"/>"#)));
        }
    }
}

// Replace the paragraph exception in the third slide and pad the character
// runs to the same atom size, keeping all 601 source positions covered.
fn bullet_slide(mask: u32, flags: u16, payload: &[u8]) -> Vec<u8> {
    let src = include_bytes!("../../../test-data/govdocs1/ppt/213579.ppt");
    let mut style = [
        601u32.to_le_bytes().as_slice(),
        &0u16.to_le_bytes(),
        &mask.to_le_bytes(),
        &flags.to_le_bytes(),
        payload,
    ]
    .concat();
    for _ in 0..4 {
        style.extend(100u32.to_le_bytes());
        style.extend(0x20000u32.to_le_bytes());
        style.extend(20u16.to_le_bytes());
    }
    if payload.len() == 2 {
        for n in [100u32, 101] {
            style.extend(n.to_le_bytes());
            style.extend(0u32.to_le_bytes());
        }
    } else {
        style.extend(201u32.to_le_bytes());
        style.extend(0x60000u32.to_le_bytes());
        style.extend(20u16.to_le_bytes());
        style.extend(0x01000000u32.to_le_bytes());
    }
    assert_eq!(style.len(), 70);
    with_text_fields(src, &[(3581, &style), (7037, &0xfe0000ffu32.to_le_bytes())])
}

#[test]
fn masked_payloads_cannot_override_valid_master_bullet_properties() {
    for (mask, flags, payload) in [
        (0x41, 1, 120i16.to_le_bytes().to_vec()),
        (0x41, 9, 120i16.to_le_bytes().to_vec()),
        (0x11, 3, 1u16.to_le_bytes().to_vec()),
        (0x21, 5, 0xfe00ff00u32.to_le_bytes().to_vec()),
    ] {
        let (pkg, _) = reopen(&bullet_slide(mask, flags, &payload));
        let deck = litchi_pptx::authoring::read(&pkg).unwrap();
        let reference = &deck.masters[0].body_style.levels[0].0.bullet;
        let body = deck.slides[2]
            .shapes
            .iter()
            .filter_map(|s| s.text.as_ref())
            .find(|b| b.paragraphs.len() > 1)
            .unwrap();
        for p in &body.paragraphs {
            assert_eq!(&p.props.bullet, reference, "{mask:#x} flags={flags}");
        }
        let slide = xml(pkg.opc().unwrap(), "/ppt/slides/slide3.xml");
        assert!(slide.contains(r#"<a:buSzPct val="80000"/>"#));
    }
}

#[test]
fn slide_absolute_bullet_size_survives_both_formats() {
    let input = bullet_slide(0x48, 8, &(-15i16).to_le_bytes());
    let first = convert(&input, FileFormat::Pptx, &Options::new()).unwrap();
    let back = convert(&first.output, FileFormat::Ppt, &Options::new()).unwrap();
    litchi_ppt::Package::from_bytes(&back.output).unwrap();
    let second = convert(&back.output, FileFormat::Pptx, &Options::new()).unwrap();
    for bytes in [first.output, second.output] {
        let package = litchi_pptx::Package::from_bytes(&bytes).unwrap();
        let slide = xml(package.opc().unwrap(), "/ppt/slides/slide3.xml");
        assert!(slide.contains(r#"<a:buSzPts val="1500"/>"#), "{slide}");
    }
}

#[test]
fn sibling_groups_do_not_restart_the_slide_shape_indices() {
    use litchi_convert::{Location, Reason, ShapeContainer};
    let source = include_bytes!("../../../test-data/poi/test-data/slideshow/42485.ppt");
    let result = convert(source, FileFormat::Pptx, &Options::new()).unwrap();
    let output = litchi_pptx::Package::from_bytes(&result.output).unwrap();
    assert_eq!(
        xml(output.opc().unwrap(), "/ppt/slides/slide1.xml")
            .matches("<p:grpSp>")
            .count(),
        2
    );
    let indices: Vec<_> = result
        .report
        .findings_in(Category::ParagraphFormatting)
        .filter_map(|finding| match (&finding.location, &finding.reason) {
            (
                Location::Shape {
                    container: ShapeContainer::Slide(0),
                    index,
                },
                Reason::UnmappedSourceItem { name },
            ) if name == "TextPFRun.wrapFlags" => Some(*index),
            _ => None,
        })
        .collect();
    assert_eq!(indices.len(), 9);
    assert!(indices.windows(2).all(|w| w[0] < w[1]), "{indices:?}");
}
