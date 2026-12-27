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
fn expanding_a_rule_reports_the_displaced_map_on_the_responsible_item() {
    use super::{comparison, prop};
    let file = workbook()
        .add(
            "/Sheet1",
            comparison("A1:A2", "greaterThan", "1", "#FF0000"),
        )
        .must()
        .file
        .add(
            "/Sheet1",
            comparison("D1:D1048576", "greaterThan", "2", "#0000FF"),
        )
        .must()
        .file;
    let set = |path: &'static str, key: &'static str, value: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_props(props! {Key::wire(key)=>value}).must());
        item
    };
    let change = set("/Sheet1/cf[1]", "ref", "A1:C1048576");
    let check = |done: &litchi_ops::batch::Applied, idx| {
        assert_eq!(done.warnings.len(), 1);
        let warning = &done.warnings[0];
        assert_eq!(warning.item(), Some(idx));
        for token in ["Excel", "cf[2]", "D1:D1048576"] {
            assert!(warning.message().contains(token), "{}", warning.message());
        }
    };
    let changed = file.apply(&change).must();
    check(changed.value(), 0);
    assert_eq!(
        prop(changed.file(), "/Sheet1/cf[2]", "ref").as_deref(),
        Some("D1:D1048576")
    );
    let unrelated = changed
        .file()
        .apply(set("/Sheet1/cf[1]", "value", "3"))
        .must();
    assert!(unrelated.value().warnings.is_empty());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file
            .batch(
                [
                    set("/Sheet1/B2", "value", "51"),
                    change.clone(),
                    set("/Sheet1/A1", "value", "42"),
                ],
                mode,
            )
            .must();
        for (i, item) in result.value().iter().enumerate() {
            let ItemResult::Applied(done) = item else {
                panic!("failed edit")
            };
            if i == 1 {
                check(done, i);
            } else {
                assert!(done.warnings.is_empty());
            }
        }
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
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

#[test]
fn identical_calc_only_occurrences_do_not_own_surviving_maps() {
    let add = |area: &str| super::comparison(area, "greaterThan", "1", "#FF0000");
    for count in 1..=2 {
        let mut file = workbook();
        for _ in 0..count {
            file = file.add("/Sheet1", add("A1:A2")).must().file;
        }
        file = file.add("/Sheet1", add("A1:D1048576")).must().file;
        let mut bold = BatchItem::new("set");
        bold.path = Some("/Sheet1/B2".into());
        bold.props = Some(Props::from_props(props! {Key::wire("font.bold")=>true}).must());
        let mut value = BatchItem::new("set");
        value.path = Some("/Sheet1/Z4".into());
        value.props = Some(Props::from_props(props! {Key::wire("value")=>"8"}).must());
        for item in [&bold, &value] {
            let result = file.apply(item).must();
            assert!(result.value().warnings.is_empty());
            assert_eq!(xml(result.file()).matches("<style:map ").count(), count);
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file.batch([bold.clone(), value.clone()], mode).must();
            for item in result.value().iter() {
                assert!(matches!(item, ItemResult::Applied(done) if done.warnings.is_empty()));
            }
        }
    }
}

#[test]
fn editing_the_projected_twin_does_not_displace_a_skipped_rule() {
    let mut file = workbook();
    for area in ["A1:A2", "A1:D1048576"] {
        file = file
            .add(
                "/Sheet1",
                super::comparison(area, "greaterThan", "1", "#FF0000"),
            )
            .must()
            .file;
    }
    let mut edit = BatchItem::new("set");
    edit.path = Some("/Sheet1/cf[1]".into());
    edit.props = Some(Props::from_props(props! {Key::wire("value")=>"3"}).must());
    let mut remove = BatchItem::new("remove");
    remove.path = edit.path.clone();
    for item in [edit, remove] {
        let result = file.apply(item).must();
        assert!(result.value().warnings.is_empty());
    }
}

#[test]
fn only_the_previously_mapped_duplicate_loses_coverage() {
    let mut file = workbook();
    for (area, value) in [
        ("A1:A2", "1"),
        ("F1:F4", "2"),
        ("A1:D1000000", "1"),
        ("A1:D1048576", "1"),
    ] {
        file = file
            .add(
                "/Sheet1",
                super::comparison(area, "greaterThan", value, "#FF0000"),
            )
            .must()
            .file;
    }
    let mut edit = BatchItem::new("set");
    edit.path = Some("/Sheet1/cf[2]".into());
    edit.props = Some(Props::from_props(props! {Key::wire("ref")=>"F1:F1048576"}).must());
    let result = file.apply(edit).must();
    let warnings = &result.value().warnings;
    assert_eq!(warnings.len(), 1);
    let message = warnings[0].message();
    assert!(message.contains("cf[3] (A1:D1000000)"), "{message}");
    assert!(!message.contains("cf[4]"), "{message}");
}
