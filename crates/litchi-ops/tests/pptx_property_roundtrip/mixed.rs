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
        assert!(trimmed.remove(SECOND).is_err(), "connector endpoint");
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
