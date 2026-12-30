//! Internal navigation targets.
use super::{BatchItem, FLAT, exercise, presentations, xml};
use litchi_ops::Props;
const SHAPE: &str = "/slide[1]/shape[1]";

#[test]
fn a_drawing_name_cannot_steal_a_slide_link() {
    let source = FLAT
        .replace(
            "<d:frame p:class=\"title\"",
            r#"<d:frame d:name="Two" p:class="title""#,
        )
        .replace("Body", r##"<text:a xlink:href="#Two">jump</text:a>"##);
    for file in presentations(&source) {
        for command in ["remove", "set"] {
            let mut item = BatchItem::new(command);
            item.path = Some(SHAPE.into());
            if command == "set" {
                item.props = Some(Props::from_wire([("name", "Renamed")]));
            }
            let after = exercise(&file, &[item]);
            assert!(xml(&after).contains("xlink:href=\"#Two\""));
        }
    }
}

#[test]
fn last_slide_removal_reports_the_lost_custom_show() {
    let source=FLAT.replace("</office:presentation>",r#"<p:settings p:show="Solo"><p:show p:name="Solo" p:pages="Two"/></p:settings></office:presentation>"#);
    for file in presentations(&source) {
        let mut item = BatchItem::new("remove");
        item.path = Some("/slide[2]".into());
        let after = file.apply(&item).unwrap();
        assert!(
            after
                .value()
                .warnings
                .iter()
                .any(|w| w.message().contains("empty custom show"))
        );
        assert!(!xml(after.file()).contains("Solo"));
    }
}

#[test]
fn mixed_target_errors_describe_supported_kinds() {
    for file in presentations(FLAT) {
        let err = file.swap(SHAPE, "/slide[1]").unwrap_err();
        assert!(err.message().contains("paragraph") && err.message().contains("cell"));
    }
}
