use std::path::{Path, PathBuf};

use crate::{File, Key, NewNode, open_bytes, props};
use litchi_core::sheet::Cell as _;
use litchi_xls::raw::Reader;

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(name)
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

#[test]
fn a_scalar_set_preserves_every_other_stored_cell_and_its_format() {
    for name in [
        "libreoffice-core/sc/qa/extras/testdocuments/tdf78897.xls",
        "libreoffice-core/sc/qa/unit/data/xls/formats.xls",
        "libreoffice-core/sc/qa/unit/data/xls/cellformat.xls",
        "poi/test-data/spreadsheet/unicodeNameRecord.xls",
        "govdocs1/xls/510875.xls",
        "biff8/inline-rich.xls",
        "biff8/surrogate-sst.xls",
        "libreoffice-core/sc/qa/unit/data/xls/external-ref.xls",
    ] {
        let bytes = std::fs::read(fixture(name)).unwrap();
        let src = Reader::new(std::io::Cursor::new(&bytes)).unwrap();
        for file in [
            open_bytes(bytes.clone()).unwrap(),
            crate::open(fixture(name)).unwrap(),
        ] {
            let result = file
                .set("/sheet[1]/A1", props! {Key::wire("value") => "New value"})
                .unwrap_or_else(|error| panic!("{name}: {error}"));
            let saved = result.to_bytes().unwrap();
            let dst = Reader::new(std::io::Cursor::new(&saved)).unwrap();
            for (tab, meta) in src.sheets().iter().enumerate() {
                let Some(i) = meta.parsed_worksheet_index() else {
                    continue;
                };
                let left = src.xls_worksheet(i).unwrap();
                let right = dst.xls_worksheet(i).unwrap();
                assert_eq!(
                    left.stored_cells().count(),
                    right.stored_cells().count(),
                    "{name}"
                );
                for cell in left.stored_cells() {
                    let other = right.get_cell(cell.row(), cell.column()).unwrap();
                    assert_eq!(cell.xf_index(), other.xf_index(), "{name}");
                    if (tab, cell.row(), cell.column()) != (0, 0, 0) {
                        assert_eq!(
                            cell.value(),
                            other.value(),
                            "{name} {tab} {:?}",
                            (cell.row(), cell.column())
                        );
                        assert_eq!(cell.formula_bytes(), other.formula_bytes(), "{name}");
                        assert_eq!(
                            cell.shared_string_index(),
                            other.shared_string_index(),
                            "{name}"
                        );
                    }
                }
            }
            assert_eq!(
                open_bytes(saved)
                    .unwrap()
                    .get("/sheet[1]/A1")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("New value")
            );
        }
    }
}

#[test]
fn merged_ranges_and_chart_children_have_workbook_paths() {
    let merged = crate::open(fixture(
        "libreoffice-core/sc/qa/extras/testdocuments/tdf78897.xls",
    ))
    .unwrap();
    assert!(
        property(&merged, "/sheet[1]/mergeCell[1]", "ref")
            .unwrap()
            .contains(':')
    );
    let file = crate::open(fixture("ole/xls/WithThreeCharts.xls")).unwrap();
    let charts = file
        .query("chart")
        .unwrap()
        .collect::<crate::Result<Vec<_>>>()
        .unwrap();
    assert_eq!(charts.len(), 3);
    let path = charts[0].path().to_string();
    assert!(property(&file, &path, "chartType").is_some());
    let series = format!("{path}/series[1]");
    assert_eq!(
        file.get(series.as_str()).unwrap().path().to_string(),
        series
    );
    let axes = file
        .query("axis")
        .unwrap()
        .collect::<crate::Result<Vec<_>>>()
        .unwrap();
    assert!(!axes.is_empty());
    let axis = axes[0].path().to_string();
    let parent = axis.rsplit_once('/').unwrap().0;
    let role = property(&file, &axis, "role").unwrap();
    assert_eq!(
        file.get(format!("{parent}/axis[@role={role}]").as_str())
            .unwrap()
            .path()
            .to_string(),
        axis
    );
}

#[test]
fn names_and_tab_state_round_trip_through_the_facade() {
    let mut w = litchi_xls::Builder::new();
    w.add_worksheet("Data").unwrap();
    w.add_worksheet("Other").unwrap();
    let source = open_bytes(w.build().unwrap().to_bytes().unwrap()).unwrap();
    let hidden = source
        .set("/Other", props! {Key::wire("visibility") => "veryHidden"})
        .unwrap();
    assert_eq!(
        property(&hidden, "/Other", "visibility").as_deref(),
        Some("veryHidden")
    );
    let visible = hidden
        .set("/Other", props! {Key::wire("hidden") => false})
        .unwrap();
    assert!(property(&visible, "/Other", "visibility").is_none());
    let added = visible
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Totals")
                .prop(Key::wire("ref"), "Data!$A$1:$B$4"),
        )
        .unwrap();
    assert!(
        property(&added, "/namedrange[1]", "ref")
            .unwrap()
            .contains("$B$4")
    );
    let renamed = added
        .set(
            "/namedrange[1]",
            props! {Key::wire("name") => "Revenue", Key::wire("ref") => "2+3"},
        )
        .unwrap();
    let reopened = open_bytes(renamed.to_bytes().unwrap()).unwrap();
    assert_eq!(
        property(&reopened, "/namedrange[1]", "name").as_deref(),
        Some("Revenue")
    );
    assert!(
        property(&reopened, "/namedrange[1]", "ref")
            .unwrap()
            .contains("2+3")
    );
}
