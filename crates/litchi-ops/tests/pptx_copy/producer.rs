//! Copying drawings and whole slides from producer decks.
use super::{File, Key, NewNode, open_bytes, property};
use std::io::{Cursor, Read};

fn fixture(path: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(path);
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn office(name: &str) -> File {
    fixture(&format!(
        "microsoft-office/powerpoint/powerpoint-{name}.pptx"
    ))
}

fn member(file: &File, part: &str) -> String {
    let mut z = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut text = String::new();
    z.by_name(part).unwrap().read_to_string(&mut text).unwrap();
    text
}

#[test]
fn alternate_content_keeps_model_chart_and_fallback() {
    let deck = office("modern-media");
    for (from, kind) in [(6, "model3d"), (8, "chartEx")] {
        let copy = deck
            .add(
                "/slide[1]",
                NewNode::copy_from(&format!("/slide[{from}]/picture[1]")),
            )
            .unwrap();
        let xml = member(&copy, "ppt/slides/slide1.xml");
        assert!(
            xml.contains("<mc:Choice") && xml.contains("<mc:Fallback"),
            "{kind}"
        );
        let rels = member(&copy, "ppt/slides/_rels/slide1.xml.rels");
        assert!(rels.contains(kind) && rels.contains("/image"), "{kind}");
    }
}

#[cfg(feature = "equation")]
#[test]
fn equation_box_keeps_math_and_preview() {
    let deck = super::deck()
        .add(
            "/slide[1]",
            NewNode::wire("equation").prop(Key::wire("formula"), "x^2"),
        )
        .unwrap();
    let copy = deck
        .add("/slide[2]", NewNode::copy_from("/slide[1]/shape[2]"))
        .unwrap();
    let xml = member(&copy, "ppt/slides/slide2.xml");
    assert!(xml.contains("oMath") && xml.contains("Fallback"));
}

fn rewrite(deck: &File, part: &str, replace: impl Fn(String) -> String) -> File {
    use std::io::Write;
    let mut zip = zip::ZipArchive::new(Cursor::new(deck.to_bytes().unwrap())).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..zip.len() {
        let mut m = zip.by_index(i).unwrap();
        let name = m.name().unwrap().into_owned();
        let mut data = Vec::new();
        m.read_to_end(&mut data).unwrap();
        if name == part {
            data = replace(String::from_utf8(data).unwrap()).into_bytes();
        }
        out.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        out.write_all(&data).unwrap();
    }
    open_bytes(out.finish().unwrap().into_inner()).unwrap()
}

#[cfg(feature = "equation")]
#[test]
fn grouped_equation_keeps_both_branches() {
    let deck = super::deck()
        .add(
            "/slide[1]",
            NewNode::wire("equation").prop(Key::wire("formula"), "x^2"),
        )
        .unwrap();
    let grouped = rewrite(&deck, "ppt/slides/slide1.xml", |s| {
        s.replace("<mc:AlternateContent ",r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="90" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><mc:AlternateContent "#).replace("</mc:AlternateContent>","</mc:AlternateContent></p:grpSp>")
    });
    let copy = grouped
        .add("/slide[2]", NewNode::copy_from("/slide[1]/group[1]"))
        .unwrap();
    let xml = member(&copy, "ppt/slides/slide2.xml");
    assert!(xml.contains("oMath") && xml.contains("Fallback"));
}

#[test]
fn copied_slide_keeps_comment_target_and_changes_slide_creation_id() {
    let deck = office("navigation-review");
    let copy = deck.add("/", NewNode::copy_from("/slide[4]")).unwrap();
    let src = member(&deck, "ppt/slides/slide4.xml");
    let mut zip = zip::ZipArchive::new(Cursor::new(copy.to_bytes().unwrap())).unwrap();
    let mut cloned = String::new();
    let name = zip
        .file_names()
        .map(Result::unwrap)
        .find(|n| n.starts_with("ppt/slides/slide") && n.contains("copy"))
        .unwrap()
        .to_string();
    zip.by_name(&name)
        .unwrap()
        .read_to_string(&mut cloned)
        .unwrap();
    assert!(src.contains("F67C6603-5192-0FA9-21C1-5021739A0453"));
    let id = |s: &str| {
        s.split("p14:creationId")
            .nth(1)
            .unwrap()
            .split("val=\"")
            .nth(1)
            .unwrap()
            .split('"')
            .next()
            .unwrap()
            .to_owned()
    };
    assert_ne!(id(&src), id(&cloned));
    assert_eq!(src, cloned.replace(&id(&cloned), &id(&src)));
}

#[test]
fn empty_relationship_ids_on_actions_are_inert() {
    for (name, from) in [
        ("media-objects", "/slide[2]/picture[1]"),
        ("media-objects", "/slide[3]/picture[1]"),
        ("navigation-review", "/slide[2]/shape[2]"),
    ] {
        let copy = office(name)
            .add("/slide[1]", NewNode::copy_from(from))
            .unwrap_or_else(|e| panic!("{name} {from} {e} {}", e.message()));
        let xml = member(&copy, "ppt/slides/slide1.xml");
        assert!(xml.contains("r:id=\"\""));
        if name == "media-objects" {
            assert!(xml.contains("cMediaNode"));
            assert!(xml.contains("playFrom") || xml.contains("togglePause"));
        }
    }
}

#[test]
fn offset_ignores_other_branches_and_accepts_aliases() {
    let deck = fixture("libreoffice-core/oox/qa/unit/data/import-mce.pptx");
    deck.add("/slide[1]", NewNode::copy_from("/slide[1]/shape[1]"))
        .unwrap();
    let lines = fixture("poi/test-data/slideshow/45545_Comment.pptx");
    lines
        .add("/slide[8]", NewNode::copy_from("/slide[8]/shape[1]"))
        .unwrap();
    let copy = super::deck()
        .add(
            "/slide[1]",
            NewNode::copy_from("/slide[1]/shape[1]")
                .prop(Key::wire("left"), "5cm")
                .prop(Key::wire("top"), "2cm"),
        )
        .unwrap();
    assert_eq!(property(&copy, "/slide[1]/shape[2]", "x"), "5cm");
    assert_eq!(property(&copy, "/slide[1]/shape[2]", "y"), "2cm");
}

#[test]
fn body_placeholder_has_local_bounds_on_a_blank_slide() {
    let deck = litchi_ops::create(litchi_core::FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide")
                .prop(Key::wire("layout"), "Title and Content")
                .prop(Key::wire("text"), "Body"),
        )
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap();
    let node = NewNode::copy_from("/slide[1]/shape[2]");
    let copy = deck.add("/slide[2]", node.clone()).unwrap();
    assert!(member(&copy, "ppt/slides/slide2.xml").contains("<a:xfrm"));
    let custom = deck
        .add(
            "/slide[2]",
            node.prop(Key::wire("x"), "1cm")
                .prop(Key::wire("y"), "2cm")
                .prop(Key::wire("width"), "3cm")
                .prop(Key::wire("height"), "4cm"),
        )
        .unwrap();
    for (k, v) in [
        ("x", "1cm"),
        ("y", "2cm"),
        ("width", "3cm"),
        ("height", "4cm"),
    ] {
        assert_eq!(property(&custom, "/slide[2]/shape[1]", k), v);
    }
}

#[test]
fn drawing_refusals_identify_the_selected_kind() {
    for (deck, from, kind) in [
        (office("media-objects"), "/slide[4]/ole[1]", "ole"),
        (
            fixture("ooxml/pptx/SmartArt.pptx"),
            "/slide[1]/smartart[1]",
            "smartart",
        ),
    ] {
        let err = deck.add("/slide[1]", NewNode::copy_from(from)).unwrap_err();
        assert!(err.message().to_ascii_lowercase().contains(kind), "{err}");
    }
}

#[test]
fn copying_with_embedded_fonts_never_reports_removal() {
    let deck = office("fonts-math-handout");
    if let Err(err) = deck.add("/", NewNode::copy_from("/slide[1]")) {
        assert!(!err.message().contains("removal"), "{err}");
        assert!(err.message().contains("cop"), "{err}");
    }
}

#[test]
fn successive_copies_reserve_short_private_part_names() {
    let mut deck = super::deck()
        .add(
            "/slide[1]",
            NewNode::wire("chart").prop(Key::wire("data"), "S:1,2"),
        )
        .unwrap()
        .file;
    for i in [1, 3, 4] {
        deck = deck
            .add("/", NewNode::copy_from(&format!("/slide[{i}]")))
            .unwrap()
            .file;
    }
    let zip = zip::ZipArchive::new(Cursor::new(deck.to_bytes().unwrap())).unwrap();
    for name in zip.file_names().map(Result::unwrap) {
        assert!(name.matches("-copy").count() <= 1, "{name}");
    }
}

#[test]
fn private_office_relationships_survive_slide_copies() {
    for (path, index) in [
        ("ooxml/pptx/SmartArt.pptx", 1),
        (
            "microsoft-office/powerpoint/powerpoint-visual-objects.pptx",
            3,
        ),
        (
            "microsoft-office/powerpoint/powerpoint-visual-objects.pptx",
            4,
        ),
        ("libreoffice-core/sd/qa/unit/data/pptx/tdf114821.pptx", 1),
    ] {
        let src = fixture(path);
        let copy = src
            .add("/", NewNode::copy_from(&format!("/slide[{index}]")))
            .unwrap();
        let zip = zip::ZipArchive::new(Cursor::new(copy.to_bytes().unwrap())).unwrap();
        assert!(
            zip.file_names()
                .map(Result::unwrap)
                .any(|n| n.contains("copy") && (n.contains("drawing") || n.contains("style"))),
            "{path}"
        );
    }
}

#[test]
fn private_graph_is_not_limited_to_recognized_types() {
    let deck = super::deck()
        .add(
            "/slide[1]",
            NewNode::wire("chart").prop(Key::wire("data"), "S:1,2"),
        )
        .unwrap();
    let deck = rewrite(&deck, "ppt/charts/_rels/chart1.xml.rels", |s| {
        s.replace(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
            "urn:custom:workbook",
        )
    });
    let copy = deck.add("/", NewNode::copy_from("/slide[1]")).unwrap();
    let zip = zip::ZipArchive::new(Cursor::new(copy.to_bytes().unwrap())).unwrap();
    assert_eq!(
        zip.file_names()
            .map(Result::unwrap)
            .filter(|p| p.ends_with(".xlsx"))
            .count(),
        2
    );
}

#[test]
fn insertion_and_duplication_share_id_reservation() {
    let file = rewrite(&super::deck(), "ppt/presentation.xml", |s| {
        s.replacen("id=\"256\"", "id=\"2147483647\"", 1)
    });
    let copied = file.add("/", NewNode::copy_from("/slide[1]")).unwrap();
    let inserted = file
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap();
    assert_eq!(
        member(&copied, "ppt/presentation.xml"),
        member(&inserted, "ppt/presentation.xml")
    );
}

#[test]
fn direct_copy_and_set_pairs_share_one_edit() {
    let deck = super::deck();
    let items = super::commands(
        r#"[
        {"command":"add","parent":"/","from":"/slide[1]"},
        {"command":"set","path":"/slide[3]/shape[1]","props":{"text":"Third"}},
        {"command":"add","parent":"/","from":"/slide[1]"},
        {"command":"set","path":"/slide[4]/shape[1]","props":{"text":"Fourth"}}
    ]"#,
    );
    for mode in [
        litchi_ops::BatchMode::Atomic,
        litchi_ops::BatchMode::BestEffort,
    ] {
        let copy = deck.batch(items.clone(), mode).unwrap();
        assert_eq!(copy.diagnostics().commits(), 1);
        for (slide, text) in [(1, "Hello"), (3, "Third"), (4, "Fourth")] {
            let path = format!("/slide[{slide}]/shape[1]");
            assert_eq!(
                copy.file()
                    .get(&path)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .unwrap(),
                text
            );
        }
        assert_eq!(
            copy.patch()
                .inverse()
                .apply(copy.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            deck.to_bytes().unwrap()
        );
    }
}

#[test]
fn single_copies_keep_the_source_backed_package() {
    let deck = super::deck();
    for (parent, from) in [("/", "/slide[1]"), ("/slide[2]", "/slide[1]/shape[1]")] {
        let copy = deck.add(parent, NewNode::copy_from(from)).unwrap();
        assert!(
            matches!(&copy.file,File::Pptx(owner) if owner.is_source_backed()),
            "{from}"
        );
    }
}

#[test]
fn missing_smartart_render_cache_does_not_lose_the_data_model() {
    let deck = fixture("ooxml/pptx/smartart-autoTxRot.pptx");
    for n in 1..=3 {
        let copy = deck
            .add("/", NewNode::copy_from(&format!("/slide[{n}]")))
            .unwrap();
        let z = zip::ZipArchive::new(Cursor::new(copy.to_bytes().unwrap())).unwrap();
        let name = z
            .file_names()
            .map(Result::unwrap)
            .find(|n| n.starts_with("ppt/diagrams/data") && n.contains("-copy"))
            .unwrap()
            .into_owned();
        let model = member(&copy, &name);
        assert!(model.contains("dgm:ptLst") && !model.contains("dataModelExt"));
        assert!(member(&copy, &format!("ppt/diagrams/data{n}.xml")).contains("dataModelExt"));
    }
}

#[test]
fn dangling_private_reference_names_its_part_and_type() {
    let deck = super::deck()
        .add(
            "/slide[1]",
            NewNode::wire("chart").prop(Key::wire("data"), "S:1,2"),
        )
        .unwrap();
    let deck = rewrite(&deck, "ppt/charts/_rels/chart1.xml.rels", |s| {
        s.replace("Microsoft_Excel_Worksheet1.xlsx", "absent.xlsx")
            .replace(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
                "urn:custom:workbook",
            )
    });
    let e = deck.add("/", NewNode::copy_from("/slide[1]")).unwrap_err();
    assert!(
        e.message().contains("absent.xlsx") && e.message().contains("urn:custom:workbook"),
        "{e} {}",
        e.message()
    );
}

#[test]
fn unrelated_preview_and_repeated_ids_do_not_block_a_copy() {
    let deck = fixture("libreoffice-core/sd/qa/unit/data/pptx/tdf103477.pptx");
    deck.add("/slide[1]", NewNode::copy_from("/slide[1]/shape[1]"))
        .unwrap();
    let deck = fixture("unified-ops/acceptance-fixtures/modern-comments.pptx");
    deck.add("/slide[3]", NewNode::copy_from("/slide[2]/shape[3]"))
        .unwrap();
}

#[test]
fn an_unrelated_ole_preview_does_not_block_a_pasted_sound() {
    let deck = office("media-objects");
    let copy = deck
        .add("/slide[4]", NewNode::copy_from("/slide[3]/picture[1]"))
        .unwrap();
    let xml = member(&copy, "ppt/slides/slide4.xml");
    assert!(xml.contains("p:audio") && xml.contains("playFrom"));
}

#[test]
fn readback_compares_only_the_selected_occurrence() {
    let deck = fixture("unified-ops/acceptance-fixtures/modern-comments.pptx");
    for n in 1..=2 {
        let from = format!("/slide[2]/shape[{n}]");
        let copy = deck.add("/slide[3]", NewNode::copy_from(&from)).unwrap();
        assert_eq!(
            deck.get(&from).unwrap().view().text().unwrap(),
            copy.get(&copy.path).unwrap().view().text().unwrap()
        );
    }
}

#[test]
fn rezipped_decks_keep_folders_when_copying_slides() {
    use litchi_ops::{BatchMode, ItemResult};
    fn folders(bytes: &[u8]) -> Vec<String> {
        let zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        zip.file_names()
            .map(Result::unwrap)
            .filter(|name| name.ends_with('/'))
            .map(|name| name.into_owned())
            .collect()
    }
    for (path, next) in [
        (
            "libreoffice-core/sd/qa/unit/data/pptx/slide-sections.pptx",
            8,
        ),
        ("ooxml/pptx/smartart-tdf134221.pptx", 2),
    ] {
        let deck = fixture(path);
        let source = deck.to_bytes().unwrap();
        let dirs = folders(&source);
        assert!(!dirs.is_empty());
        let add = r#"{"command":"add","parent":"/","from":"/slide[1]"}"#;
        let set =
            format!(r#"{{"command":"set","path":"/slide[{next}]","props":{{"hidden":true}}}}"#);
        let again = format!(r#"{{"command":"add","parent":"/","from":"/slide[{next}]"}}"#);
        for json in [
            format!("[{add},{add}]"),
            format!("[{add},{again}]"),
            format!("[{add},{set},{again}]"),
            r#"[{"command":"add","parent":"/","from":"/slide[1]","props":{"name":"Named"}}]"#
                .into(),
            r#"[{"command":"add","parent":"/","from":"/slide[1]",
                 "props":{"name":"Named","title":"Heading","hidden":true}}]"#
                .into(),
        ] {
            let items = super::commands(&json);
            let mut single = deck.clone();
            for item in &items {
                let c = single.batch([item.clone()], BatchMode::Atomic).unwrap();
                single = open_bytes(c.file().to_bytes().unwrap()).unwrap();
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = deck.batch(items.clone(), mode).unwrap();
                assert!(
                    result
                        .value()
                        .iter()
                        .all(|v| matches!(v, ItemResult::Applied(_)))
                );
                let bytes = result.file().to_bytes().unwrap();
                assert_eq!(folders(&bytes), dirs);
                let reopened = open_bytes(bytes).unwrap();
                for i in next..next + items.iter().filter(|i| i.from.is_some()).count() {
                    let path = format!("/slide[{i}]");
                    let a = single.get(&path).unwrap();
                    let b = reopened.get(&path).unwrap();
                    assert_eq!(a.view().preview().unwrap(), b.view().preview().unwrap());
                    assert!(a.view().format().unwrap().eq(b.view().format().unwrap()));
                }
                let restored = result.patch().inverse().apply(result.file()).unwrap();
                assert_eq!(restored.to_bytes().unwrap(), source);
            }
        }
    }
}

#[test]
fn repeated_insertions_at_one_index_assign_ids_in_command_order() {
    let deck = super::deck();
    let items = super::commands(
        r#"[
        {"command":"add","parent":"/","from":"/slide[1]","index":0,"props":{"name":"First"}},
        {"command":"add","parent":"/","from":"/slide[3]","index":0,"props":{"name":"Second"}}
    ]"#,
    );
    for mode in [super::BatchMode::Atomic, super::BatchMode::BestEffort] {
        let mut singles = deck.clone();
        for item in &items {
            singles = singles.batch([item.clone()], mode).unwrap().file().clone();
        }
        let batch = deck.batch(items.clone(), mode).unwrap();
        assert_eq!(
            member(batch.file(), "ppt/presentation.xml"),
            member(&singles, "ppt/presentation.xml")
        );
        assert_eq!(property(batch.file(), "/slide[1]", "name"), "Second");
        assert_eq!(property(batch.file(), "/slide[2]", "name"), "First");
    }
}

#[test]
fn restricted_presentation_lists_name_the_cause() {
    for (deck, reason) in [
        (office("fonts-math-handout"), "embedded fonts"),
        (
            fixture("libreoffice-core/oox/qa/unit/data/tdf131082.pptx"),
            "custom data",
        ),
    ] {
        let error = deck.add("/", NewNode::copy_from("/slide[1]")).unwrap_err();
        assert!(error.message().contains(reason), "{error}");
    }
}

#[test]
fn cross_deck_copy_compacts_the_destination_relationships() {
    use litchi_pptx::{Package, builder::Builder};
    let mut builder = Builder::new().unwrap();
    builder.presentation().unwrap().add_slide().unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = Package::from_reader(bytes.as_slice()).unwrap();
    let name = "ppt/_rels/presentation.xml.rels";
    let renamed = open_bytes(bytes)
        .unwrap()
        .set(
            "/slide[1]",
            litchi_ops::Props::new().with(Key::wire("name"), "Destination"),
        )
        .unwrap();
    let deck = rewrite(&renamed, name, |links| {
        links.replace("</Relationships>", "<!--retain--></Relationships>")
    });
    let opc =
        litchi_opc::OpcPackage::from_bytes(&deck.to_bytes().unwrap(), Default::default()).unwrap();
    let input = litchi_opc::PackageWriter::to_bytes(&opc).unwrap();
    let destination = Package::from_reader(input.as_slice()).unwrap();
    let plan = destination
        .opened_presentation()
        .unwrap()
        .plan_cross_slide_copy(&source.opened_presentation().unwrap(), 0, 0, 1)
        .unwrap();
    let copied = destination
        .apply_cross_slide_copy(&source, plan.patch())
        .unwrap();
    let after = open_bytes(copied.package().to_bytes().unwrap()).unwrap();
    let links = member(&after, name);
    assert!(!links.contains("<!--retain-->"));
    assert_eq!(links.matches("Target=\"slides/").count(), 2);
    let restored = copied
        .package()
        .apply_cross_slide_copy(&source, &plan.patch().inverse())
        .unwrap();
    assert!(restored.package().to_bytes().unwrap() == input);
}

#[test]
fn copy_names_the_first_missing_dependency_by_relationship_id() {
    let source = rewrite(&super::deck(), "ppt/slides/_rels/slide1.xml.rels", |xml| {
        let edge = |id, name| {
            format!(
                r#"<Relationship Id="rId{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/absent{name}.xml"/>"#
            )
        };
        xml.replace(
            "</Relationships>",
            &format!("{}{}</Relationships>", edge(111, "A"), edge(109, "Z")),
        )
    });
    let bytes = source.to_bytes().unwrap();
    for _ in 0..24 {
        let file = open_bytes(bytes.clone()).unwrap();
        for named in [false, true] {
            let mut copy = NewNode::copy_from("/slide[1]");
            if named {
                copy = copy.prop(Key::wire("name"), "Review");
            }
            let err = file.add("/", copy).unwrap_err();
            assert!(
                err.message().contains("absentZ.xml"),
                "{err} {}",
                err.message()
            );
        }
        let items = super::commands(r#"[{"command":"add","parent":"/","from":"/slide[1]"}]"#);
        let err = file.batch(items, super::BatchMode::Atomic).unwrap_err();
        assert!(err.message().contains("absentZ.xml"), "{}", err.message());
    }
}

#[test]
fn source_copy_uses_the_first_layout_in_file_order() {
    use litchi_core::OwnedSource;
    let source = rewrite(&super::deck(), "ppt/slides/_rels/slide1.xml.rels", |xml| {
        let extra = r#"<Relationship Id="a" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/absent.xml"/>"#;
        xml.replace("</Relationships>", &format!("{extra}</Relationships>"))
    });
    let bytes = source.to_bytes().unwrap();
    for _ in 0..16 {
        let deck = litchi_pptx::source::Package::from_read_at(std::sync::Arc::new(
            OwnedSource::new(bytes.clone()),
        ))
        .unwrap();
        // The first link selects the registered layout. Publication must
        // still report the dangling target of the second link.
        assert!(matches!(
            deck.copy_selected(0, 1, None, 64 << 20),
            Err(litchi_pptx::Error::Opc(litchi_opc::OpcError::PartNotFound(name))) if name.contains("absent.xml")
        ));
    }
}
