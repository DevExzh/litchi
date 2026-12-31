use super::{names, open_owner, reopen, test_data};
use litchi_ops::Props;

#[test]
fn chart_and_macro_tab_toggles_rename_and_removal_use_the_catalog_position() {
    for (file, name) in [
        ("excel-values-formulas-chart.xls", "Sales chart"),
        ("excel-legacy-sheets.xls", "Macro_016"),
    ] {
        let before = test_data(&format!("../../microsoft-office/excel/{file}"));
        for eager in [true, false] {
            let file = open_owner(&before, eager);
            let count = names(&file).len();
            let commit = file
                .edit(|tx| {
                    tx.set(
                        "/sheet[1]",
                        Props::from_wire([("visibility", "veryHidden")]),
                    )?;
                    tx.set("/sheet[1]", Props::from_wire([("name", "Renamed")]))?;
                    Ok::<_, litchi_ops::Error>(())
                })
                .unwrap();
            let renamed = reopen(commit.file());
            for pair in [
                [("name", "Renamed"), ("visibility", "veryHidden")],
                [("visibility", "veryHidden"), ("name", "Renamed")],
            ] {
                let both = file.set("/sheet[1]", Props::from_wire(pair)).unwrap();
                assert_eq!(names(&both)[0], "Renamed");
                assert_eq!(
                    both.query("sheet[visibility=veryHidden]").unwrap().count(),
                    1
                );
                for fields in [vec![("hidden", "true")], pair.to_vec()] {
                    assert_eq!(
                        both.set("/sheet[1]", Props::from_wire(fields))
                            .unwrap()
                            .to_bytes()
                            .unwrap(),
                        both.to_bytes().unwrap()
                    );
                }
            }

            assert_eq!(names(&renamed)[0], "Renamed");
            assert_eq!(
                renamed
                    .query("sheet[visibility=veryHidden]")
                    .unwrap()
                    .count(),
                1
            );
            let visible = renamed
                .set("/Renamed", Props::from_wire([("hidden", false)]))
                .unwrap();
            assert_eq!(visible.query("sheet[hidden=true]").unwrap().count(), 0);
            assert_eq!(
                names(&reopen(&visible.remove("/Renamed").unwrap())).len(),
                count - 1
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(&renamed)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
            assert_eq!(
                file.set("/sheet[1]", Props::from_wire([("name", name)]))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
        }
    }
}

#[test]
fn warning_about_the_last_visible_macro_tab_keeps_the_rename() {
    use litchi_ops::batch::{ItemResult, Options, Unsupported};
    use litchi_ops::{BatchItem, BatchMode, Code};
    let book = open_owner(
        &test_data("../../microsoft-office/excel/excel-legacy-sheets.xls"),
        false,
    )
    .set("/Sheet1", Props::from_wire([("hidden", true)]))
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for mut props in [
            [("nAme", "Budget"), ("hIdDen", "true")],
            [("vIsibility", "hidden"), ("name", "Budget")],
            [("taBColor", "FF0000"), ("name", "Budget")],
        ] {
            let key = props
                .iter()
                .find(|(k, _)| !k.eq_ignore_ascii_case("name"))
                .unwrap()
                .0;
            for _ in 0..2 {
                let mut item = BatchItem::new("set");
                item.path = Some("/Macro_016".into());
                item.props = Some(Props::from_wire(props));
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let commit = book.batch_with(&[item], &options).unwrap();
                let ItemResult::Applied(a) = &commit.value()[0] else {
                    panic!("expected a rename")
                };
                assert_eq!(a.warnings.len(), 1);
                assert_eq!(a.warnings[0].code(), Code::UnsupportedProperty);
                assert_eq!(a.warnings[0].property_wire(), Some(key));
                assert_eq!(names(commit.file())[0], "Budget");
                props.reverse();
            }
        }
    }
}

#[test]
fn an_xlm_tab_without_vba_allows_adding_and_copying_a_worksheet() {
    let source = open_owner(
        &test_data("../../microsoft-office/excel/excel-legacy-sheets.xls"),
        true,
    );
    for node in [
        super::NewNode::wire("sheet"),
        super::NewNode::copy_from("/Sheet1"),
    ] {
        let added = source
            .add("/", node.prop(litchi_ops::Key::wire("name"), "Extra"))
            .unwrap();
        assert_eq!(
            names(&reopen(&added.file)),
            ["Macro_016", "Sheet1", "Extra"]
        );
        let mut remove = super::BatchItem::new("remove");
        remove.path = Some("/Extra".into());
        let step = added.file.apply(remove).unwrap();
        assert_eq!(names(&reopen(step.file())), ["Macro_016", "Sheet1"]);
        let restored = step.patch().inverse().apply(step.file()).unwrap();
        assert!(restored.to_bytes().unwrap() == added.file.to_bytes().unwrap());
    }
}

#[test]
fn non_grid_tab_color_reports_the_callers_key_and_remedy() {
    for name in ["excel-legacy-sheets.xls", "excel-values-formulas-chart.xls"] {
        let source = open_owner(
            &test_data(&format!("../../microsoft-office/excel/{name}")),
            true,
        );
        let error = source
            .set("/sheet[1]", Props::from_wire([("taBColor", "123456")]))
            .unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("taBColor"));
        assert!(error.message().contains("Excel"));
    }
}
