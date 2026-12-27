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

#[test]
fn grouped_comparisons_match_sequential_style_names_and_package_bytes() {
    use super::comparison;
    let seed = workbook();
    let existing = seed
        .add(
            "/Sheet1",
            comparison("A1:A3", "greaterThan", "8", "#FF0000"),
        )
        .must()
        .file;
    for file in [&seed, &existing] {
        for refs in [
            &["A1", "A1"][..],
            &["B1", "A1"],
            &["A1:B2", "B1:C3", "A2:B3"],
            &["D6:E8", "F6:G8", "A5:D9"],
        ] {
            let mut seq = file.clone();
            let mut items = Vec::new();
            for (i, area) in refs.iter().enumerate() {
                let mut item = BatchItem::new("add");
                item.kind = Some("cellIs".into());
                item.parent = Some("/Sheet1".into());
                item.props=Some(Props::from_props(props!{Key::wire("ref")=>*area,Key::wire("operator")=>"gt",Key::wire("value")=>(i+1).to_string(),Key::wire("fill")=>"#0000FF"}).must());
                seq = seq.apply(&item).must().file().clone();
                items.push(item);
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch(&items, mode).must();
                assert_eq!(xml(batch.file()), xml(&seq), "{refs:?}");
                assert!(
                    batch.file().to_bytes().must() == seq.to_bytes().must(),
                    "{refs:?}"
                );
            }
        }
    }
}
