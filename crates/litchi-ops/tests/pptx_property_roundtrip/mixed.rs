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
