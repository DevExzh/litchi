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
