//! Warnings identify the rule being changed even when other rules are Calc-only.
use super::{Key, Must, props, workbook, xml};
use litchi_ops::{BatchItem, BatchMode, ItemResult, Props};

#[test]
fn only_the_unprojected_rule_gets_a_warning() {
    for kind in ["dataBar", "colorScale", "iconSet"] {
        let mut graphic = BatchItem::new("add");
        graphic.kind = Some(kind.into());
        graphic.parent = Some("/Sheet1".into());
        graphic.props = Some(Props::from_props(props! {Key::wire("ref")=>"A1:A3"}).must());
        let mut ordinary = graphic.clone();
        ordinary.kind = Some("cellIs".into());
        ordinary.props =
            Some(Props::from_props(props! {Key::wire("ref")=>"B1",Key::wire("value")=>"9"}).must());
        let items = [graphic, ordinary.clone(), ordinary];
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = workbook().batch(&items, mode).must();
            for (i, item) in result.value().iter().enumerate() {
                let ItemResult::Applied(done) = item else {
                    panic!("failed to add rule")
                };
                assert_eq!(done.warnings.len(), usize::from(i == 0), "{kind} {i}");
            }
            assert_eq!(xml(result.file()).matches("<style:map ").count(), 2);
            let mut edit = BatchItem::new("set");
            edit.path = Some("/Sheet1/cf[2]".into());
            edit.props = Some(Props::from_props(props! {Key::wire("value")=>"6"}).must());
            assert!(
                result
                    .file()
                    .apply(&edit)
                    .must()
                    .value()
                    .warnings
                    .is_empty()
            );
            let mut remove = BatchItem::new("remove");
            remove.path = edit.path;
            assert!(
                result
                    .file()
                    .apply(&remove)
                    .must()
                    .value()
                    .warnings
                    .is_empty()
            );
        }
    }
}
