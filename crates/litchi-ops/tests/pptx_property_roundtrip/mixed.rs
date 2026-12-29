//! Editing direct drawings must leave both representations of a neighbour alone.
use super::*;
use litchi_ops::{BatchItem, BatchMode, Props};

const SECOND: &str = "/slide[1]/shape[2]";
const THIRD: &str = "/slide[1]/shape[3]";

fn deck() -> (Vec<u8>, String) {
    let mut block = String::new();
    let bytes = edit_part(
        &fixture("ooxml/pptx/connectorConnection.pptx"),
        SLIDE,
        |xml| {
            let shape = &xml[xml.find("<p:sp>").unwrap()..xml.find("</p:sp>").unwrap() + 7];
            let other = shape.replacen("id=\"8\"", "id=\"700\"", 1);
            block = format!(
                r#"<compat:AlternateContent xmlns:compat="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <compat:Choice Requires="a">{shape}</compat:Choice>
  <compat:Fallback> <!-- unknown --> {other} </compat:Fallback>
<!--preserved--></compat:AlternateContent>"#
            );
            replace(xml, shape, &block)
        },
    );
    (bytes, block)
}

#[test]
fn direct_edits_use_source_spans_and_reserve_both_branch_ids() {
    let (bytes, block) = deck();
    for file in owners(&bytes) {
        assert_eq!(value(&file, SECOND, "id").as_deref(), Some("9"));
        let edit = file
            .edit(|e| {
                e.set(SECOND, Props::from_wire([("fill", "112233"), ("x", "1in")]))?;
                e.add(
                    "/slide[1]",
                    NewNode::wire("shape")
                        .prop(Key::wire("width"), "2in")
                        .prop(Key::wire("height"), "1in")
                        .prop(Key::wire("text"), "after"),
                )?;
                Ok(())
            })
            .unwrap();
        let after = edit.file();
        assert_eq!(value(after, THIRD, "id").as_deref(), Some("701"));
        assert_eq!(value(after, SECOND, "fill").as_deref(), Some("#112233"));
        assert!(slide_xml(after).contains(&block));
        assert_reapply(&after.to_bytes().unwrap(), SECOND, "fill");
        let trimmed = after.remove(THIRD).unwrap();
        assert!(slide_xml(&trimmed).contains(&block));
        assert!(trimmed.get(THIRD).is_err());
        let detached = trimmed.remove(SECOND).unwrap();
        assert!(slide_xml(&detached).contains(&block));
        assert!(!slide_xml(&detached).contains("endCxn"));
        assert!(slide_xml(&detached).contains("stCxn"));
        assert!(
            edit.patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn a_branch_shape_cannot_receive_an_ordinary_property_edit() {
    let (bytes, _) = deck();
    for file in owners(&bytes) {
        for key in ["fill", "x", "name"] {
            let value = if key == "x" { "1in" } else { "112233" };
            let err = file
                .set(SHAPE, Props::from_wire([(key, value)]))
                .unwrap_err();
            assert!(err.to_string().contains("AlternateContent"), "{err}");
        }
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn grouped_adds_and_removals_use_the_same_paths_as_single_commands() {
    let (bytes, block) = deck();
    let mut add = BatchItem::new("add");
    add.parent = Some("/slide[1]".into());
    add.kind = Some("shape".into());
    add.props = Some(Props::from_wire([
        ("width", "2in"),
        ("height", "1in"),
        ("fill", "445566"),
    ]));
    let mut remove = BatchItem::new("remove");
    remove.path = Some(THIRD.into());
    let items = [add.clone(), add.clone(), add, remove.clone(), remove];
    for file in owners(&bytes) {
        let mut single = file.clone();
        for item in &items {
            single = single.apply(item).unwrap().file().clone();
        }
        assert_eq!(value(&single, THIRD, "id").as_deref(), Some("703"));
        assert!(slide_xml(&single).contains(&block));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch(&items, mode).unwrap();
            assert_eq!(slide_xml(batch.file()), slide_xml(&single));
        }
    }
}

#[test]
fn warning_mode_can_move_a_block_but_never_paint_one_branch() {
    let (bytes, block) = deck();
    let warn = litchi_ops::batch::Options::new().unsupported(litchi_ops::batch::Unsupported::Warn);
    for file in owners(&bytes) {
        for (key, value) in [("FiLL", "334455"), ("X", "2in"), ("Name", "New")] {
            let fields = [(key, value), ("zorder", "front")];
            for pair in [fields, [fields[1], fields[0]]] {
                let mut item = BatchItem::new("set");
                item.path = Some(SHAPE.into());
                item.props = Some(Props::from_wire(pair));
                let refused = file.apply(&item).unwrap_err();
                assert_eq!(refused.code(), Code::UnsupportedProperty, "{refused}");
                assert_eq!(refused.property_wire(), Some(key));
                let applied = file.apply_with(&item, &warn).unwrap();
                assert_eq!(applied.value().warnings[0].property_wire(), Some(key));
                let after = applied.file();
                assert_eq!(super::value(after, SECOND, "id").as_deref(), Some("8"));
                assert!(slide_xml(after).contains(&block));
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let batch = file
                        .batch_with(std::slice::from_ref(&item), &warn.mode(mode))
                        .unwrap();
                    assert_eq!(slide_xml(batch.file()), slide_xml(after));
                }
            }
        }
    }
}

#[test]
fn alternate_text_does_not_block_fill_and_a_literal_word_is_not_a_branch() {
    let (bytes, _) = deck();
    let literal = "<a:r><a:t>AlternateContent</a:t></a:r>";
    let branch = format!(
        r#"<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice Requires="a">{literal}</m:Choice><m:Fallback/></m:AlternateContent>"#
    );
    let warn = litchi_ops::batch::Options::new().unsupported(litchi_ops::batch::Unsupported::Warn);
    for run in [literal, &branch] {
        let bytes = edit_part(&bytes, SLIDE, |xml| {
            let mut xml = xml.to_owned();
            xml.insert_str(xml.rfind("<a:endParaRPr").unwrap(), run);
            xml
        });
        for file in owners(&bytes) {
            let fields = [("FiLL", "883322"), ("BoLD", "true")];
            for pair in [fields, [fields[1], fields[0]]] {
                let mut item = BatchItem::new("set");
                item.path = Some(SECOND.into());
                item.props = Some(Props::from_wire(pair));
                let applied = file.apply_with(&item, &warn).unwrap();
                assert_eq!(
                    value(applied.file(), SECOND, "fill").as_deref(),
                    Some("#883322")
                );
                if run == literal {
                    assert!(applied.value().warnings.is_empty());
                    assert_eq!(
                        value(applied.file(), SECOND, "bold").as_deref(),
                        Some("true")
                    );
                } else {
                    assert_eq!(applied.value().warnings[0].property_wire(), Some("BoLD"));
                    assert!(slide_xml(applied.file()).contains(&branch));
                }
            }
        }
    }
}

#[test]
fn an_alternate_group_does_not_prevent_reordering_other_group_members() {
    let extra = r#"<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice Requires="a"><p:grpSp><p:nvGrpSpPr><p:cNvPr id="111" name="Alternate"/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="112" name="Child"/></p:nvSpPr><p:spPr/></p:sp></p:grpSp></m:Choice><m:Fallback/></m:AlternateContent>"#;
    let bytes = edit_part(
        &fixture("microsoft-office/powerpoint/powerpoint-visual-objects.pptx"),
        "/ppt/slides/slide5.xml",
        |xml| replace(xml, "</p:spTree>", &format!("{extra}</p:spTree>")),
    );
    let child = "/slide[5]/group[1]/shape[1]";
    for file in owners(&bytes) {
        let moved = file.set(child, props! {Key::wire("zorder")=>3}).unwrap();
        assert_eq!(value(&moved, child, "id").as_deref(), Some("5"));
    }
}

#[test]
fn a_deferred_refusal_names_its_item_and_warn_keeps_both_neighbours() {
    let (bytes, block) = deck();
    let warn = litchi_ops::batch::Options::new().unsupported(litchi_ops::batch::Unsupported::Warn);
    for file in owners(&bytes) {
        for field in [("BoLD", "true"), ("FiLL", "334455"), ("X", "2in")] {
            let items = [
                (SECOND, ("fill", "123456")),
                (SHAPE, field),
                (SECOND, ("fill", "654321")),
            ]
            .map(|(path, pair)| {
                let mut item = BatchItem::new("set");
                item.path = Some(path.into());
                item.props = Some(Props::from_wire([pair]));
                item
            });
            let err = file.batch(&items, BatchMode::Atomic).unwrap_err();
            assert_eq!(err.item(), Some(1));
            assert_eq!(err.property_wire(), Some(field.0));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch_with(&items, &warn.mode(mode)).unwrap();
                assert!(
                    matches!(&batch.value()[1], litchi_ops::ItemResult::Applied(done)
                    if done.warnings.len() == 1 && done.warnings[0].property_wire() == Some(field.0))
                );
                assert_eq!(
                    value(batch.file(), SECOND, "fill").as_deref(),
                    Some("#654321")
                );
                assert!(slide_xml(batch.file()).contains(&block));
            }
        }
    }
}

fn remove(path: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    item
}

fn set(path: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([(key, value)]));
    item
}

// Reopen between commands using the same ownership mode as the batch.
// On a plain slide the eager writer compacts XML and the source editor splices it.
fn check_commands(bytes: &[u8], items: &[BatchItem<'_>]) -> File {
    use litchi_ops::{OpenOptions, SourceMode, open_bytes_with};
    let mut result = None;
    for source in [SourceMode::Auto, SourceMode::Eager] {
        let options = OpenOptions::new().source_mode(source);
        let file = open_bytes_with(bytes.to_vec(), &options).unwrap();
        let mut single = file.clone();
        for item in items {
            let edit = single.apply(item).unwrap();
            let restored = edit.patch().inverse().apply(edit.file()).unwrap();
            assert!(restored.to_bytes().unwrap() == single.to_bytes().unwrap());
            single = open_bytes_with(edit.file().to_bytes().unwrap(), &options).unwrap();
        }
        let expected = single.to_bytes().unwrap();
        result.get_or_insert(single);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch(items, mode).unwrap();
            assert!(
                batch
                    .value()
                    .iter()
                    .all(|item| matches!(item, litchi_ops::ItemResult::Applied(_)))
            );
            assert!(
                batch.file().to_bytes().unwrap() == expected,
                "{source:?} {mode:?} {items:?}"
            );
            let restored = batch.patch().inverse().apply(batch.file()).unwrap();
            assert!(restored.to_bytes().unwrap() == bytes);
            let redone = batch.patch().apply(&restored).unwrap();
            assert!(redone.to_bytes().unwrap() == expected);
        }
    }
    result.unwrap()
}

#[test]
fn a_mixed_slide_releases_only_the_removed_drawings_parts() {
    let (bytes, block) = deck();
    let members = |bytes: &[u8]| {
        let archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        archive
            .file_names()
            .map(|name| name.unwrap().into_owned())
            .collect::<std::collections::BTreeSet<_>>()
    };
    let original = members(&bytes);
    let file = open_bytes(bytes).unwrap();
    for (path, drawing) in [
        (
            "/slide[1]/picture[1]",
            NewNode::wire("picture").prop(Key::wire("src"), "data:image/png;base64,iVBORw0KGgo="),
        ),
        (
            "/slide[1]/chart[1]",
            NewNode::wire("chart").prop(Key::wire("data"), "Series:1,2"),
        ),
        (
            "/slide[1]/smartart[1]",
            NewNode::wire("smartart").prop(Key::wire("text"), "One\nTwo"),
        ),
    ] {
        let added = file.add("/slide[1]", drawing).unwrap().file;
        let input = added.to_bytes().unwrap();
        let removed = check_commands(&input, &[remove(path)]);
        assert!(removed.get(path).is_err());
        assert_eq!(members(&removed.to_bytes().unwrap()), original, "{path}");
        assert!(slide_xml(&removed).contains(&block));
        let edited = check_commands(&input, &[set(SECOND, "text", "Kept"), remove(path)]);
        assert!(slide_xml(&edited).contains(&block));
        assert!(slide_xml(&edited).contains("Kept"));
    }
}

fn add_before_removal(slide: &'static str) -> [BatchItem<'static>; 3] {
    [
        ("chart", "data", "Series:1,2"),
        ("smartart", "text", "One\nTwo"),
        ("ole", "path", "data:text/plain;base64,aGVsbG8="),
    ]
    .map(|(kind, key, value)| {
        let mut add = BatchItem::new("add");
        add.parent = Some(slide.into());
        add.kind = Some(kind.into());
        add.props = Some(Props::from_wire([(key, value)]));
        add
    })
}

#[test]
fn removing_a_shared_picture_after_an_add_keeps_the_other_slides_image() {
    const PNG: &str = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/equations/x-squared.png"
    );
    let file = litchi_ops::create(litchi_core::FileFormat::Pptx)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("picture").prop(Key::wire("src"), PNG),
        )
        .unwrap()
        .file
        .add("/", NewNode::copy_from("/slide[1]"))
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("zoom").prop(Key::wire("target"), 2),
        )
        .unwrap()
        .file;
    let size = value(&file, PICTURE, "fileSize").unwrap();
    let input = file.to_bytes().unwrap();
    for add in add_before_removal("/slide[1]") {
        let after = check_commands(&input, &[add, remove(PICTURE)]);
        assert_eq!(
            value(&after, "/slide[2]/picture[1]", "fileSize").unwrap(),
            size
        );
        assert!(after.get("/slide[1]/zoom[1]").is_ok());
        assert!(after.get("/slide[1]/picture[2]").is_err());
    }
}

#[test]
fn removing_a_linked_table_after_an_add_keeps_the_target_slide() {
    let file = open_bytes(fixture(
        "office-interop/libreoffice-resaved/shapes-litchi.pptx",
    ))
    .unwrap()
    .add(
        "/slide[5]",
        NewNode::wire("zoom").prop(Key::wire("target"), 6),
    )
    .unwrap()
    .file;
    let input = file.to_bytes().unwrap();
    for add in add_before_removal("/slide[5]") {
        let after = check_commands(&input, &[add, remove("/slide[5]/table[1]")]);
        assert!(after.get("/slide[5]/table[1]").is_err());
        assert!(after.get("/slide[5]/zoom[1]").is_ok());
        assert!(after.get("/slide[2]").is_ok());
    }
}

#[test]
fn removing_the_last_ole_frame_keeps_the_slide_bytes_around_it() {
    let input = fixture("libreoffice-core/sd/qa/unit/data/pptx/ole.pptx");
    let ole = remove("/slide[1]/ole[1]");
    let after = check_commands(&input, &[set(SHAPE, "text", "Kept"), ole.clone()]);
    let xml = slide_xml(&after);
    assert!(!xml.contains("AlternateContent"));
    assert!(xml.contains("Kept"));
    assert!(xml.contains("?>\r\n<p:sld"));
    check_commands(&input, &[ole.clone(), set(SHAPE, "fill", "112233")]);
    check_commands(
        &input,
        &[
            set(SHAPE, "text", "Kept"),
            ole,
            set(SHAPE, "fill", "112233"),
        ],
    );
    let mut picture = BatchItem::new("add");
    picture.parent = Some("/slide[1]".into());
    picture.kind = Some("picture".into());
    picture.props = Some(Props::from_wire([(
        "src",
        "data:image/png;base64,iVBORw0KGgo=",
    )]));
    check_commands(
        &input,
        &[
            picture,
            remove("/slide[1]/ole[1]"),
            set(SHAPE, "fill", "112233"),
        ],
    );
}

#[test]
fn an_activex_preview_is_not_a_reference_to_the_new_drawing() {
    let input = fixture("ooxml/pptx/activex/activex_checkbox.pptx");
    let before = open_bytes(input).unwrap();
    let added = before
        .add(
            "/slide[1]",
            NewNode::wire("shape")
                .prop(Key::wire("width"), "2in")
                .prop(Key::wire("height"), "1in"),
        )
        .unwrap();
    let after = check_commands(
        &added.file.to_bytes().unwrap(),
        &[set(SHAPE, "fill", "112233"), remove(SHAPE)],
    );
    assert_eq!(slide_xml(&before), slide_xml(&after));
}

#[test]
fn a_mixed_text_edit_keeps_the_callers_patch_limit() {
    let (bytes, _) = deck();
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(1)
        .unwrap()
        .build()
        .unwrap();
    let options = litchi_ops::EditOptions::new().semantic_limits(limits);
    for file in owners(&bytes) {
        let refused = file
            .edit_with_options(options, |edit| {
                edit.set(SECOND, Props::from_wire([("text", "Too large")]))
            })
            .unwrap_err();
        assert_eq!(refused.code(), Code::LimitExceeded);
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn a_control_without_a_shape_id_outside_a_fallback_is_ambiguous() {
    let (bytes, _) = deck();
    let bytes = edit_part(&bytes, SLIDE, |xml| {
        replace(
            xml,
            "</p:spTree>",
            r#"</p:spTree><p:controls><p:control name="Unresolved"/></p:controls>"#,
        )
    });
    for file in owners(&bytes) {
        let error = file.remove("/slide[1]/connector[1]").unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains("ActiveX"), "{error}");
    }
}

#[test]
fn unsupported_drawing_ids_do_not_mean_a_corrupt_presentation() {
    let (bytes, _) = deck();
    for id in ["", r#"id="8""#, r#"id="4294967295""#] {
        let input = edit_part(&bytes, SLIDE, |xml| {
            replace(xml, r#"<p:cNvPr id="9""#, &format!("<p:cNvPr {id}"))
        });
        for file in owners(&input) {
            let error = if id.contains("4294967295") {
                file.add(
                    "/slide[1]",
                    NewNode::wire("shape")
                        .prop(Key::wire("width"), "2in")
                        .prop(Key::wire("height"), "1in"),
                )
                .err()
                .unwrap()
            } else {
                file.remove(SECOND).unwrap_err()
            };
            assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
            assert!(error.message().contains("ID"), "{error:?} {id}");
            assert!(file.to_bytes().unwrap() == input);
        }
    }
}

#[test]
fn a_picture_used_only_by_the_fallback_keeps_its_image() {
    let mut block = String::new();
    let bytes = edit_part(&shared_image("rId2", "rId&#50;"), SLIDE, |xml| {
        let picture = &xml[xml.rfind("<p:pic>").unwrap()..xml.rfind("</p:pic>").unwrap() + 8];
        block = format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a"/><mc:Fallback>{picture}</mc:Fallback></mc:AlternateContent>"#
        );
        replace(xml, picture, &block)
    });
    let after = check_commands(&bytes, &[remove(PICTURE)]);
    assert!(slide_xml(&after).contains(&block));
    assert!(image_bytes(&after.to_bytes().unwrap(), "rId2") == image_bytes(&bytes, "rId2"));
}

#[cfg(feature = "pptx-math")]
#[test]
fn removing_an_equation_shape_removes_both_representations() {
    let bytes = fixture("microsoft-office/powerpoint/powerpoint-fonts-math-handout.pptx");
    let after = check_commands(
        &bytes,
        &[
            set("/slide[3]/shape[1]", "text", "Kept"),
            remove("/slide[3]/shape[2]"),
        ],
    );
    assert!(after.get("/slide[3]/shape[2]").is_err());
    assert!(after.get("/slide[3]/equation[1]").is_err());
    let mut add = BatchItem::new("add");
    add.parent = Some("/slide[3]".into());
    add.kind = Some("shape".into());
    add.props = Some(Props::from_wire([("width", "2in"), ("height", "1in")]));
    check_commands(&bytes, &[remove("/slide[3]/equation[1]"), add]);
}

#[cfg(feature = "pptx-math")]
#[test]
fn deleting_the_just_added_equation_shape_cancels_the_add() {
    let deck = litchi_ops::create(litchi_core::FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("picture").prop(Key::wire("src"), "data:image/png;base64,iVBORw0KGgo="),
        )
        .unwrap()
        .file;
    let bytes = deck.to_bytes().unwrap();
    let file = open_bytes(bytes.clone()).unwrap();
    let mut add = BatchItem::new("add");
    add.parent = Some("/slide[1]".into());
    add.kind = Some("equation".into());
    add.props = Some(Props::from_wire([("formula", "x^2")]));
    for path in [SHAPE, "/slide[1]/equation[1]"] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch(&[add.clone(), remove(path)], mode).unwrap();
            assert!(batch.file().to_bytes().unwrap() == bytes);
            assert!(batch.patch().is_noop(), "{path} {mode:?}");
            assert!(!batch.diagnostics().changed());
        }
    }
}

#[test]
fn a_followup_after_the_last_zoom_keeps_the_same_slide_bytes() {
    let input = fixture("microsoft-office/powerpoint/powerpoint-master-motion.pptx");
    let file = check_commands(
        &input,
        &[
            remove("/slide[2]/zoom[1]"),
            set("/slide[2]/shape[1]", "fill", "112233"),
        ],
    );
    assert!(file.get("/slide[2]/zoom[1]").is_err());
}

fn deck_with_zooms_and_pictures() -> Vec<u8> {
    let mut file = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    for _ in 0..4 {
        file = file
            .add(
                "/",
                NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
            )
            .unwrap()
            .file;
    }
    for slide in ["/slide[1]", "/slide[2]", "/slide[3]"] {
        file = file
            .add(slide, NewNode::wire("zoom").prop(Key::wire("target"), 4))
            .unwrap()
            .file;
    }
    for _ in 0..4 {
        file = file
            .add(
                "/slide[1]",
                NewNode::wire("picture")
                    .prop(Key::wire("src"), "data:image/png;base64,iVBORw0KGgo="),
            )
            .unwrap()
            .file;
    }
    file.to_bytes().unwrap()
}

#[test]
fn removing_a_zoom_keeps_the_native_patch_and_editor() {
    let bytes = fixture("microsoft-office/powerpoint/powerpoint-master-motion.pptx");
    let mut files = owners(&bytes);
    let auto = files.next().unwrap();
    let eager = files.next().unwrap();
    let item = remove("/slide[2]/zoom[1]");
    let direct = eager.apply(&item).unwrap();
    let result = auto.apply(&item).unwrap();
    assert_eq!(
        result.diagnostics().snapshot_bytes(),
        direct.diagnostics().snapshot_bytes()
    );
    assert!(matches!(result.file(), File::Pptx(p) if !p.is_source_backed()));
    assert!(result.file().to_bytes().unwrap() == direct.file().to_bytes().unwrap());
    assert!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
}

#[test]
fn zoom_removals_leave_the_history_budget_for_pictures_and_slides() {
    let bytes = deck_with_zooms_and_pictures();
    let mut files = owners(&bytes);
    let auto = files.next().unwrap();
    let eager = files.next().unwrap();
    for last in [
        vec![
            remove("/slide[1]/picture[5]"),
            remove("/slide[1]/picture[4]"),
        ],
        vec![remove("/slide[1]")],
    ] {
        let mut items = vec![remove("/slide[2]/zoom[1]"), remove("/slide[3]/zoom[1]")];
        items.extend(last);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let reference = eager.batch(&items, mode).unwrap();
            let charge = reference.diagnostics().snapshot_bytes();
            let limits = litchi_ops::transaction::SemanticLimits::builder()
                .max_snapshot_bytes(charge.max(bytes.len() + 1024))
                .unwrap()
                .build()
                .unwrap();
            let options = litchi_ops::EditOptions::new().semantic_limits(limits);
            let result = auto.batch_with_options(&items, mode, options).unwrap();
            assert_eq!(result.diagnostics().snapshot_bytes(), charge);
            assert!(
                result
                    .value()
                    .iter()
                    .all(|r| matches!(r, litchi_ops::ItemResult::Applied(_)))
            );
            assert!(result.file().to_bytes().unwrap() == reference.file().to_bytes().unwrap());
            let undo = result.patch().inverse().apply(result.file()).unwrap();
            assert!(undo.to_bytes().unwrap() == bytes);
            assert!(
                result.patch().apply(&undo).unwrap().to_bytes().unwrap()
                    == reference.file().to_bytes().unwrap()
            );
            if mode == BatchMode::BestEffort {
                let mut partial = items.clone();
                partial.insert(2, remove("/slide[1]/picture[99]"));
                let kept = auto.batch_with_options(&partial, mode, options).unwrap();
                assert!(
                    kept.value()
                        .iter()
                        .enumerate()
                        .all(|(index, r)| matches!(r, litchi_ops::ItemResult::Applied(_))
                            == (index != 2))
                );
                assert!(kept.file().to_bytes().unwrap() == reference.file().to_bytes().unwrap());
                assert!(
                    kept.patch()
                        .inverse()
                        .apply(kept.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == bytes
                );
            }
        }
    }
}

fn slide_with_highest_id(id: u32) -> Vec<u8> {
    let bytes = fixture("microsoft-office/powerpoint/powerpoint-master-motion.pptx");
    edit_part(&bytes, SLIDE, |xml| {
        replace(xml, r#"<p:cNvPr id="1""#, &format!(r#"<p:cNvPr id="{id}""#))
    })
}

fn check_id_refusal(id: u32, kind: &'static str, key: &'static str, value: &'static str) {
    let input = slide_with_highest_id(id);
    let mut add = BatchItem::new("add");
    add.kind = Some(kind.into());
    add.parent = Some("/slide[1]".into());
    add.props = Some(Props::from_wire([(key, value), ("name", "Drawing")]));
    let warn = litchi_ops::batch::Options::new().unsupported(litchi_ops::batch::Unsupported::Warn);
    for file in owners(&input) {
        let error = file.apply_with(&add, &warn).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{kind} {error}");
        assert!(error.message().contains("drawing ID"), "{kind} {error:?}");
        assert!(error.property_wire().is_none());
        assert!(file.to_bytes().unwrap() == input);
    }
}

#[test]
fn zoom_reports_exhausted_ids() {
    check_id_refusal(u32::MAX, "zoom", "target", "2");
}

#[test]
fn embedded_file_reports_exhausted_ids() {
    // Both the new frame and its preview need a drawing ID.
    for id in [u32::MAX, u32::MAX - 1] {
        check_id_refusal(id, "embed", "path", "data:text/plain;base64,aGVsbG8=");
    }
}

#[test]
fn copying_a_drawing_reports_exhausted_ids() {
    let input = slide_with_highest_id(u32::MAX);
    for file in owners(&input) {
        let err = file
            .add("/slide[1]", NewNode::copy_from("/slide[2]/shape[1]"))
            .err()
            .unwrap();
        assert_eq!(err.code(), Code::UnsupportedCapability, "{err}");
        assert!(err.message().contains("drawing ID"), "{err:?}");
        assert!(file.to_bytes().unwrap() == input);
    }
}
