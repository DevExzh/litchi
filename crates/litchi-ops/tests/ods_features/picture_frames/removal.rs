//! Removing a line discards each drawing anchored on its first logical copy.
use super::{Must, anchored, modify, part};
use litchi_ops::{BatchItem, BatchMode, ItemResult};

#[test]
fn warnings_identify_removed_groups_by_cell_and_keep_picture_paths() {
    for with_picture in [false, true] {
        let file = modify(&anchored(), |xml| {
            let start = xml.find("<draw:frame ").unwrap();
            let end = xml.find("</draw:frame>").unwrap() + "</draw:frame>".len();
            let picture = if with_picture { &xml[start..end] } else { "" };
            let group = format!(
                r#"<draw:g xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" draw:name="Logo &amp; text"><draw:rect/><draw:ellipse/>{picture}</draw:g>"#
            );
            xml.replace(&xml[start..end], &group)
        });
        for path in ["/Sheet1/row[3]", "/Sheet1/col[C]"] {
            let mut item = BatchItem::new("remove");
            item.path = Some(path.into());
            let single = file.apply(item.clone()).must();
            assert!(!part(single.file(), "content.xml").contains("Logo"));
            let warnings = &single.value().warnings;
            assert_eq!(warnings.len(), 1 + usize::from(with_picture));
            assert!(warnings.iter().any(|w| {
                let message = w.message();
                message.contains("group")
                    && message.contains("Logo & text")
                    && message.contains("C3")
            }));
            if with_picture {
                assert!(
                    warnings
                        .iter()
                        .any(|w| w.message().contains("/sheet[1]/picture[1]"))
                );
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let mut before = BatchItem::new("remove");
                before.path = Some("/Sheet1/row[1]".into());
                let mut second = item.clone();
                if path.ends_with("row[3]") {
                    second.path = Some("/Sheet1/row[2]".into());
                }
                let batch = file.batch([before, second], mode).must();
                let [ItemResult::Applied(a), ItemResult::Applied(b)] = batch.value().as_ref()
                else {
                    panic!("both removals must apply")
                };
                assert!(a.warnings.is_empty());
                assert!(
                    b.warnings
                        .iter()
                        .any(|w| w.item() == Some(1) && w.message().contains("C2"))
                );
                assert_eq!(
                    batch
                        .patch()
                        .inverse()
                        .apply(batch.file())
                        .must()
                        .to_bytes()
                        .must(),
                    file.to_bytes().must()
                );
            }
        }
    }
}

#[test]
fn a_linked_shape_without_a_path_still_gets_a_warning() {
    let file = modify(&anchored(), |xml| {
        let start = xml.find("<draw:frame ").unwrap();
        let end = xml.find("</draw:frame>").unwrap() + "</draw:frame>".len();
        xml.replace(&xml[start..end],r#"<draw:a xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"><draw:rect draw:name="Sign"/></draw:a>"#)
    });
    let mut item = BatchItem::new("remove");
    item.path = Some("/Sheet1/row[3]".into());
    let edit = file.apply(item).must();
    let warnings = &edit.value().warnings;
    assert_eq!(warnings.len(), 1);
    assert!(warnings[0].message().contains("Sign") && warnings[0].message().contains("C3"));
}

#[test]
fn previews_do_not_hide_the_object_that_owns_them() {
    let file = modify(&anchored(), |xml| {
        let start = xml.find("<draw:frame ").unwrap();
        let end = xml.find("</draw:frame>").unwrap() + "</draw:frame>".len();
        let objects = r#"<draw:frame draw:name="Chart"><draw:object/><draw:image/></draw:frame><draw:frame draw:name="Attachment"><draw:object-ole/></draw:frame><draw:control draw:name="List"/>"#;
        xml.replace(&xml[start..end],&format!(r#"<draw:a xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0">{objects}</draw:a>"#))
    });
    let mut names = Vec::new();
    litchi_ods::advanced::sheet_features::drawing::visit_line_drawings(
        &part(&file, "content.xml"),
        "Sheet1",
        true,
        2,
        &mut |_, name, index, cell| {
            assert_eq!(cell, (2, 2));
            assert_eq!(index, None);
            names.push(name.to_owned());
        },
    )
    .unwrap();
    assert_eq!(names, ["Chart", "Attachment", "List"]);
    // The diagnostic inventory does not grant permission to remove these objects.
    assert!(file.remove("/Sheet1/row[3]").is_err());
}
