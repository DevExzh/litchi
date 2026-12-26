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
        "govdocs1/xls/719570.xls",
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
                if tab == 0
                    && (left.row_block_index().is_ok_and(|idx| idx.is_some())
                        || name == "govdocs1/xls/510875.xls")
                {
                    assert!(
                        right
                            .row_block_index()
                            .expect("valid INDEX/DBCELL references")
                            .is_some(),
                        "{name}"
                    );
                }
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
            "/namedrange[@name=Totals]",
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

#[test]
fn frozen_protected_grid_exposes_its_table_and_pivot_summaries() {
    use litchi_xls::writer::{Column, FrozenPanes, Row};
    use litchi_xls::{
        ListColumnId, ListObject, ListObjectColumn, ListObjectId, ListObjectRange,
        ListObjectStyleOptions,
    };
    let mut w = litchi_xls::Builder::new();
    let tab = w.add_worksheet("Data").unwrap();
    w.add_list_object(
        tab,
        ListObject::try_new(
            ListObjectId::try_new(1).unwrap(),
            "Sales",
            ListObjectRange::try_new(0, 4, 0, 0).unwrap(),
            vec![ListObjectColumn::try_new(ListColumnId::try_new(1).unwrap(), "Units").unwrap()],
            ListObjectStyleOptions::try_new("TableStyleMedium2").unwrap(),
        )
        .unwrap(),
    )
    .unwrap();
    w.freeze_panes(
        tab,
        FrozenPanes::new(Row::new(2).unwrap(), Column::new(1).unwrap()),
    )
    .unwrap();
    w.protect_sheet(tab, None, true, true).unwrap();
    let file = open_bytes(w.build().unwrap().to_bytes().unwrap()).unwrap();
    assert_eq!(property(&file, "/Data", "freeze").as_deref(), Some("B3"));
    assert_eq!(property(&file, "/Data", "protect").as_deref(), Some("true"));
    assert_eq!(
        property(&file, "/Data/table[1]", "ref").as_deref(),
        Some("A1:A5")
    );
    assert_eq!(
        property(&file, "/table[@name=Sales]", "columns").as_deref(),
        Some("Units")
    );
    let file = crate::open(fixture(
        "libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls",
    ))
    .unwrap();
    let p = file.query("pivottable").unwrap().next().unwrap().unwrap();
    assert!(
        property(&file, p.path().to_string().as_str(), "ref")
            .unwrap()
            .contains(':')
    );
}

#[test]
fn array_owners_and_members_refuse_replacement_before_publication() {
    let mut w = litchi_xls::Builder::new();
    let tab = w.add_worksheet("Data").unwrap();
    w.write_array_formula(
        tab,
        litchi_xls::formula_metadata::Range::try_new(0, 0, 1, 0).unwrap(),
        "B1+1",
    )
    .unwrap();
    let bytes = w.build().unwrap().to_bytes().unwrap();
    let f = open_bytes(bytes.clone()).unwrap();
    for path in ["/Data/A1", "/Data/A2"] {
        assert!(f.set(path, props! {Key::wire("value")=> "x"}).is_err());
        assert!(f.set(path, props! {Key::wire("formula")=> "B2"}).is_err());
    }
    assert_eq!(f.to_bytes().unwrap(), bytes);
}

#[test]
fn renaming_a_name_updates_its_comment_and_keeps_builtin_slots() {
    let mut writer = litchi_xls::Builder::new();
    writer.add_worksheet("Data").unwrap();
    writer
        .define_name_with_comment("Sales", "A1:B3", "Regional totals")
        .unwrap();
    let package = writer.build().unwrap();
    let mut features = package.edit_sheet_features().unwrap();
    features
        .set_auto_filter(0, Some(litchi_xls::sheet_features::Area::new(0, 0, 2, 1)))
        .unwrap();
    let package = features.commit().unwrap().into_package();
    let symbols = package.reader_ref().unwrap().defined_names();
    let sales = symbols.iter().find(|n| n.name == "Sales").unwrap();
    let builtin = symbols
        .iter()
        .find(|n| matches!(n.kind, litchi_xls::DefinedNameKind::BuiltIn(_)))
        .unwrap();
    let mut edit = package.edit_sheet_features().unwrap();
    assert!(
        edit.set_defined_name(builtin.record_index, Some("Renamed"), None)
            .is_err()
    );
    edit.set_defined_name(sales.record_index, Some("総計"), None)
        .unwrap();
    let target = edit.commit().unwrap().into_package();
    let symbols = target.reader_ref().unwrap().defined_names();
    let renamed = symbols.iter().find(|n| n.name == "総計").unwrap();
    assert_eq!(renamed.comment.as_deref(), Some("Regional totals"));
    assert_eq!(renamed.formula_tokens, sales.formula_tokens);
    assert_eq!(
        symbols
            .iter()
            .find(|n| n.record_index == builtin.record_index),
        Some(builtin)
    );
}

#[test]
fn cell_protection_round_trips_through_the_facade() {
    let mut builder = litchi_xls::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    builder.write_number(sheet, 0, 0, 1.0).unwrap();
    builder.write_number(sheet, 0, 1, 2.0).unwrap();
    let source = open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let target = "/sheet[1]/A1";
    let protection = || {
        props! {
            Key::wire("protection.locked") => false,
            Key::wire("protection.hidden") => true
        }
    };
    let saved = source
        .set(target, protection())
        .unwrap()
        .to_bytes()
        .unwrap();
    let transaction = source.edit(|edit| edit.set(target, protection())).unwrap();
    assert_eq!(transaction.file().to_bytes().unwrap(), saved);
    let mut item = crate::BatchItem::new("set");
    item.path = Some(target.into());
    item.props = Some(crate::Props::from_props(protection()).unwrap());
    let batch = source.batch([item], crate::BatchMode::Atomic).unwrap();
    assert_eq!(batch.file().to_bytes().unwrap(), saved);
    let reopened = open_bytes(saved.clone()).unwrap();
    assert_eq!(
        property(&reopened, "/sheet[1]/A1", "protection.locked").as_deref(),
        Some("false")
    );
    assert_eq!(
        property(&reopened, "/sheet[1]/A1", "protection.hidden").as_deref(),
        Some("true")
    );
    assert_eq!(
        property(&reopened, "/sheet[1]/B1", "protection.hidden"),
        None
    );
    let invalid = reopened.set(
        "/sheet[1]/A1",
        props! {
            Key::wire("protection.locked") => true,
            Key::wire("protection.hidden") => "invalid"
        },
    );
    assert!(invalid.is_err());
    assert_eq!(reopened.to_bytes().unwrap(), saved);
}

#[test]
fn chart_title_sets_use_the_selected_object_on_both_owners() {
    let path = fixture("poi/test-data/spreadsheet/external_name.xls");
    let bytes = std::fs::read(&path).unwrap();
    for file in [
        crate::open(&path).unwrap(),
        open_bytes(bytes.clone()).unwrap(),
    ] {
        let first = "/sheet[2]/chart[1]";
        let second = "/sheet[2]/chart[2]";
        let title = property(&file, second, "title").unwrap();
        let noop = file
            .set(second, props! {Key::wire("title") => title.clone()})
            .unwrap();
        assert_eq!(noop.to_bytes().unwrap(), bytes);
        assert!(
            file.set(
                second,
                props! {Key::wire("title") => "New", Key::wire("seriesCount") => 4}
            )
            .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), bytes);
        let edited = file
            .set(second, props! {Key::wire("title") => "Growth"})
            .unwrap();
        let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
        assert_eq!(
            property(&reopened, second, "title").as_deref(),
            Some("Growth")
        );
        assert_eq!(
            property(&reopened, first, "title"),
            property(&file, first, "title")
        );
        assert_eq!(property(&file, second, "title"), Some(title));
    }
}

#[test]
fn picture_anchor_mode_does_not_snap_the_picture_to_the_grid() {
    use litchi_xls::{AnchorBehavior, Package, sheet_features::FeatureSet};
    let path = fixture("ole/xls/SimpleWithImages.xls");
    let bytes = std::fs::read(&path).unwrap();
    let read = |input: &[u8]| {
        Package::from_bytes(input)
            .unwrap()
            .sheet_features(0, FeatureSet::DRAWINGS)
            .unwrap()
            .drawings
    };
    let before = read(&bytes);
    let from = before[1].anchor.unwrap();
    assert_ne!(from.top_left().x(), 0);
    let path_to_pic = "/sheet[1]/picture[2]";
    for file in [
        crate::open(&path).unwrap(),
        open_bytes(bytes.clone()).unwrap(),
    ] {
        let set =
            |f: &File, value: &str| f.set(path_to_pic, props! {Key::wire("anchorMode") => value});
        let noop = set(&file, "oneCell").unwrap();
        assert_eq!(noop.to_bytes().unwrap(), bytes);
        assert_eq!(
            set(&file, "absolute ").unwrap_err().code(),
            crate::Code::InvalidValue
        );
        assert!(
            file.set(
                path_to_pic,
                props! {Key::wire("anchorMode") => "absolute", Key::wire("name") => "Other"}
            )
            .is_err()
        );
        let absolute = set(&file, "absolute").unwrap();
        let reopened = open_bytes(absolute.to_bytes().unwrap()).unwrap();
        assert_eq!(
            property(&reopened, path_to_pic, "anchorMode").as_deref(),
            Some("absolute")
        );
        for (mode, behavior) in [
            ("ABSOLUTE", AnchorBehavior::Absolute),
            ("tWoCeLl", AnchorBehavior::MoveAndResize),
            ("onecell", AnchorBehavior::MoveWithoutResize),
            ("absolute", AnchorBehavior::Absolute),
            ("twoCell", AnchorBehavior::MoveAndResize),
            ("oneCell", AnchorBehavior::MoveWithoutResize),
        ] {
            let result = set(&reopened, mode).unwrap();
            let mut expected = before.clone();
            expected[1].anchor = Some(
                litchi_xls::SheetAnchor::new(from.top_left(), from.bottom_right(), behavior)
                    .unwrap(),
            );
            assert_eq!(read(&result.to_bytes().unwrap()), expected);
        }
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn note_anchor_uses_the_original_object_even_when_the_cell_order_changes() {
    let path = fixture("ole/xls/SimpleWithComments.xls");
    let bytes = std::fs::read(&path).unwrap();
    for file in [
        crate::open(&path).unwrap(),
        open_bytes(bytes.clone()).unwrap(),
    ] {
        let source = "/sheet[1]/comment[2]";
        let set = |value: &str| file.set(source, props! {Key::wire("anchoredTo") => value});
        assert_eq!(set("/Sheet1/B2").unwrap().to_bytes().unwrap(), bytes);
        for invalid in [
            "/Sheet1/B1",
            "/Sheet2/A1",
            "/Sheet1/AAA3",
            "/Sheet1/A1:A2",
            "/Sheet1/C$8",
        ] {
            assert!(set(invalid).is_err());
        }
        assert!(
            file.set(
                source,
                props! {Key::wire("anchoredTo") => "/Sheet1/C8", Key::wire("text") => "Other"}
            )
            .is_err()
        );
        let moved = open_bytes(set("/Sheet1/C8").unwrap().to_bytes().unwrap()).unwrap();
        let third = "/sheet[1]/comment[3]";
        assert_eq!(
            property(&moved, third, "anchoredTo").as_deref(),
            Some("/Sheet1/C8")
        );
        assert_eq!(property(&moved, source, "ref").as_deref(), Some("B3"));
        for key in ["author", "text"] {
            assert_eq!(property(&file, source, key), property(&moved, third, key));
            assert_eq!(property(&file, third, key), property(&moved, source, key));
        }
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn a_note_with_only_an_author_caption_cannot_be_reanchored() {
    let source = crate::open(fixture("ole/xls/SimpleWithComments.xls")).unwrap();
    let path = "/sheet[1]/comment[1]";
    let empty = source
        .set(
            path,
            props! {Key::wire("author") => "Alex", Key::wire("text") => "Alex:\n"},
        )
        .unwrap();
    let before = empty.to_bytes().unwrap();
    assert!(
        empty
            .set(path, props! {Key::wire("anchoredTo") => "/Sheet1/G28"})
            .is_err()
    );
    assert_eq!(empty.to_bytes().unwrap(), before);
}

fn exercise_set<'a>(original: &File, path: &str, input: impl crate::IntoProps<'a>) {
    let props = crate::Props::from_props(input).unwrap();
    use crate::{BatchItem, BatchMode};
    let before = original.to_bytes().unwrap();
    let expected = original
        .set(path, props.clone())
        .unwrap()
        .to_bytes()
        .unwrap();
    assert_ne!(expected, before);
    let commit = original
        .edit(|transaction| {
            transaction.set(path, props.clone())?;
            Ok::<_, crate::Error>(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().operations(), 1);
    assert_eq!(commit.file().to_bytes().unwrap(), expected);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );

    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    let result = original.batch([item.clone()], BatchMode::Atomic).unwrap();
    assert_eq!(
        result.file().to_bytes().unwrap(),
        commit.file().to_bytes().unwrap()
    );

    let mut bad = item.clone();
    bad.props = Some(crate::Props::new().with(Key::wire("unknown"), "bad"));
    let error = original.batch([item, bad], BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(original.to_bytes().unwrap(), before);
}

#[test]
fn feature_sets_are_reversible_and_fail_atomically_in_batches() {
    for (name, path, key, value) in [
        (
            "poi/test-data/spreadsheet/50939.xls",
            "/sheet[2]/chart[1]",
            "title",
            "Forecast",
        ),
        (
            "ole/xls/SimpleWithImages.xls",
            "/sheet[1]/picture[2]",
            "anchorMode",
            "absolute",
        ),
        (
            "ole/xls/SimpleWithComments.xls",
            "/sheet[1]/comment[2]",
            "anchoredTo",
            "/Sheet1/C2",
        ),
    ] {
        let original = crate::open(fixture(name)).unwrap();
        let props = crate::Props::new().with(Key::wire(key), value);
        let expected = original.set(path, props.clone()).unwrap();
        assert_eq!(property(&expected, path, key).as_deref(), Some(value));
        exercise_set(&original, path, props);
    }
}

#[test]
fn cell_links_and_tooltips_preserve_values_and_refuse_ambiguous_edits() {
    let source = crate::create(litchi_core::FileFormat::Xls)
        .unwrap()
        .set("/Sheet1/C4", props! {Key::wire("value") => "Follow"})
        .unwrap();
    let original = source.to_bytes().unwrap();
    for eager in [false, true] {
        let file = crate::open_bytes_with(
            original.clone(),
            &crate::OpenOptions::new().source_mode(if eager {
                crate::SourceMode::Eager
            } else {
                crate::SourceMode::Auto
            }),
        )
        .unwrap();
        let path = "/Sheet1/C4";
        let external = "https://example.org/path";
        exercise_set(
            &file,
            path,
            props! {Key::wire("link")=>external, Key::wire("tooltip")=>"More"},
        );
        let added = file
            .set(
                path,
                props! {Key::wire("link") => external, Key::wire("tooltip") => "More"},
            )
            .unwrap();
        let added = open_bytes(added.to_bytes().unwrap()).unwrap();
        assert_eq!(property(&added, path, "link").as_deref(), Some(external));
        assert_eq!(property(&added, path, "tooltip").as_deref(), Some("More"));
        assert_eq!(
            property(&added, "/Sheet1/hyperlink[1]", "ref").as_deref(),
            Some("C4")
        );
        let before = added.to_bytes().unwrap();
        let same = added
            .set(path, props! {Key::wire("link") => external})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), before);
        for bad in [
            "file:///example/item",
            "javascript:run()",
            "#",
            " https://example.org",
            "https://",
        ] {
            assert!(added.set(path, props! {Key::wire("link")=>bad}).is_err());
        }
        assert!(
            added
                .set(
                    path,
                    props! {Key::wire("link")=>"#Sheet1!A2",Key::wire("tooltip")=>"x".repeat(256)}
                )
                .is_err()
        );
        assert_eq!(added.to_bytes().unwrap(), before);
        let changed = added
            .edit(|tx| {
                tx.set(path, props! {Key::wire("link") => "#Sheet1!A2"})?;
                tx.set(path, props! {Key::wire("tooltip") => "Jump"})?;
                Ok::<_, crate::Error>(())
            })
            .unwrap();
        let moved = open_bytes(changed.file().to_bytes().unwrap()).unwrap();
        assert_eq!(
            property(&moved, path, "link").as_deref(),
            Some("#Sheet1!A2")
        );
        assert_eq!(property(&moved, path, "tooltip").as_deref(), Some("Jump"));
        assert_eq!(
            moved.get(path).unwrap().view().text().unwrap().as_deref(),
            Some("Follow")
        );
        assert_eq!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let removed = moved.set(path, props! {Key::wire("link") => ""}).unwrap();
        assert_eq!(removed.query("hyperlink").unwrap().count(), 0);
        assert_eq!(property(&removed, path, "tooltip"), None);
        let range = file
            .add(
                "/Sheet1",
                NewNode::wire("hyperlink")
                    .prop(Key::wire("ref"), "B3:D6")
                    .prop(Key::wire("url"), external),
            )
            .unwrap()
            .file;
        assert_eq!(property(&range, path, "link").as_deref(), Some(external));
        assert!(range.set(path, props! {Key::wire("link") => ""}).is_err());
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn numeric_chart_scale_preserves_other_objects_and_checks_all_limits_together() {
    for (name, sheet) in [
        ("ole/xls/WithThreeCharts.xls", 2),
        ("microsoft-office/excel/excel-values-formulas-chart.xls", 1),
    ] {
        let path = fixture(name);
        let bytes = std::fs::read(&path).unwrap();
        for file in [
            crate::open(&path).unwrap(),
            open_bytes(bytes.clone()).unwrap(),
        ] {
            let axis = format!("/sheet[{sheet}]/chart[1]/axis[@role=value]");
            let category = format!("/sheet[{sheet}]/chart[1]/axis[@role=category]");
            let props = props! {Key::wire("min") => -20,Key::wire("max") => 140,Key::wire("majorUnit") => 20,Key::wire("minorUnit")=>5};
            exercise_set(&file, &axis, props.clone());
            assert!(file.set(&category, props.clone()).is_err());
            assert!(
                file.set(&axis, props! {Key::wire("min")=>12,Key::wire("max")=>10})
                    .is_err()
            );
            assert!(
                file.set(&axis, props! {Key::wire("majorUnit")=> -1})
                    .is_err()
            );
            assert!(
                file.set(
                    &axis,
                    props! {Key::wire("majorUnit")=>4,Key::wire("minorUnit")=>8}
                )
                .is_err()
            );
            assert_eq!(file.to_bytes().unwrap(), bytes);
            let after = file.set(&axis, props.clone()).unwrap().to_bytes().unwrap();
            let reopened = open_bytes(after.clone()).unwrap();
            for (key, value) in [
                ("min", "-20"),
                ("max", "140"),
                ("majorUnit", "20"),
                ("minorUnit", "5"),
            ] {
                assert_eq!(property(&reopened, &axis, key).as_deref(), Some(value));
            }
            assert_eq!(
                reopened.set(&axis, props).unwrap().to_bytes().unwrap(),
                after
            );
            let read = |b: &[u8]| {
                litchi_xls::Package::from_bytes(b)
                    .unwrap()
                    .sheet_charts(sheet - 1)
                    .unwrap()
            };
            let mut expected = read(&bytes);
            let actual = read(&after);
            expected[0].chart.axes = actual[0].chart.axes.clone();
            assert_eq!(expected, actual);
        }
    }
}

#[test]
fn changing_classic_cf_priority_moves_the_header_with_its_formula_and_fill() {
    let mut file = crate::create(litchi_core::FileFormat::Xls).unwrap();
    for (threshold, color) in [(0, "FF0000"), (1, "FFFF00"), (2, "00FF00")] {
        file = file
            .add(
                "/Sheet1",
                NewNode::wire("cf")
                    .prop(Key::wire("ref"), "A1:A3")
                    .prop(Key::wire("type"), "cellIs")
                    .prop(Key::wire("operator"), "greaterThan")
                    .prop(Key::wire("value"), threshold)
                    .prop(Key::wire("fill"), color),
            )
            .unwrap()
            .file;
    }
    let before = file.to_bytes().unwrap();
    let path = "/Sheet1/cf[3]";
    exercise_set(&file, path, props! {Key::wire("priority")=>1});
    let set = |p| file.set(path, props! {Key::wire("priority")=>p});
    assert_eq!(set(3).unwrap().to_bytes().unwrap(), before);
    for invalid in [0, 4, -1] {
        assert!(set(invalid).is_err());
    }
    assert!(
        file.set(
            path,
            props! {Key::wire("priority")=>1,Key::wire("value")=>5}
        )
        .is_err()
    );
    let changed = open_bytes(set(1).unwrap().to_bytes().unwrap()).unwrap();
    for (i, (v, fill)) in [("2", "#00FF00"), ("0", "#FF0000"), ("1", "#FFFF00")]
        .iter()
        .enumerate()
    {
        let path = format!("/Sheet1/cf[{}]", i + 1);
        assert_eq!(
            property(&changed, &path, "priority"),
            Some((i + 1).to_string())
        );
        assert_eq!(property(&changed, &path, "value").as_deref(), Some(*v));
        assert_eq!(property(&changed, &path, "fill").as_deref(), Some(*fill));
    }
    assert_eq!(file.to_bytes().unwrap(), before);
    let multiple = crate::open(fixture("biff8/shared-conditional-range.xls")).unwrap();
    assert!(
        multiple
            .set("/sheet[1]/cf[1]", props! {Key::wire("priority")=>1})
            .is_err()
    );
}

#[test]
fn inline_choices_use_biff_separators_without_changing_validation_prompts() {
    let src = crate::create(litchi_core::FileFormat::Xls)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("validation")
                .prop(Key::wire("type"), "list")
                .prop(Key::wire("ref"), "A1:A3")
                .prop(Key::wire("formula1"), "Draft,Review")
                .prop(Key::wire("prompt"), "Choose one"),
        )
        .unwrap()
        .file;
    let path = "/Sheet1/validation[1]";
    exercise_set(
        &src,
        path,
        props! {Key::wire("choices")=>vec!["X,Y","青","A1"]},
    );
    let bytes = src.to_bytes().unwrap();
    let set = |items: Vec<&str>| src.set(path, props! {Key::wire("choices")=>items});
    assert_eq!(
        property(&src, path, "choices").as_deref(),
        Some("Draft, Review")
    );
    assert_eq!(
        set(vec!["Draft", "Review"]).unwrap().to_bytes().unwrap(),
        bytes
    );
    let output = set(vec!["X,Y", "青", "A1"]).unwrap().to_bytes().unwrap();
    let raw = Reader::new(std::io::Cursor::new(&output)).unwrap();
    let dv = &raw.xls_worksheet(0).unwrap().data_validations()[0];
    assert_eq!(dv.list_choices().unwrap(), ["X,Y", "青", "A1"]);
    assert_eq!(dv.prompt(), Some("Choose one"));
    let reopened = open_bytes(output).unwrap();
    assert_eq!(
        property(&reopened, path, "choices").as_deref(),
        Some("X,Y, 青, A1")
    );
    for items in [vec![], vec!["A", ""], vec!["A\0B"], vec![&"😀".repeat(128)]] {
        assert!(set(items).is_err());
    }
    assert!(
        src.set(
            path,
            props! {Key::wire("choices")=>vec!["One"], Key::wire("prompt")=>"Changed"}
        )
        .is_err()
    );
    assert_eq!(src.to_bytes().unwrap(), bytes);
}

#[test]
fn replace_one_picture_without_changing_other_shapes_or_shared_data() {
    let source = fixture("ole/xls/SimpleWithImages.xls");
    let png = fixture("iwork/keynote/media-replacement-assets/poster.png");
    let src = png.to_str().unwrap();
    let path = "/sheet[1]/picture[2]";
    for file in [
        crate::open(&source).unwrap(),
        open_bytes(std::fs::read(&source).unwrap()).unwrap(),
    ] {
        let before = file.to_bytes().unwrap();
        exercise_set(&file, path, props! {Key::wire("src")=>src});
        let set = |f: &File| f.set(path, props! {Key::wire("src")=>src}).unwrap();
        let after = set(&file).to_bytes().unwrap();
        let reopened = open_bytes(after.clone()).unwrap();
        assert_eq!(set(&reopened).to_bytes().unwrap(), after);
        assert_ne!(
            property(&file, path, "fileSize"),
            property(&reopened, path, "fileSize")
        );
        assert_eq!(
            property(&reopened, path, "contentType").as_deref(),
            Some("image/png")
        );
        for key in ["anchorMode", "name", "width", "height", "x", "y"] {
            assert_eq!(property(&file, path, key), property(&reopened, path, key));
        }
        for id in [1, 3, 4] {
            let other = format!("/sheet[1]/picture[{id}]");
            assert_eq!(
                property(&file, &other, "fileSize"),
                property(&reopened, &other, "fileSize")
            );
        }
        assert!(
            file.set(
                path,
                props! {Key::wire("src")=>"data:image/png;base64,iVBORw0KGgo="}
            )
            .is_err()
        );
        assert!(
            file.set(
                path,
                props! {Key::wire("src")=>src,Key::wire("name")=>"renamed"}
            )
            .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

#[test]
fn comment_visibility_changes_only_the_requested_note_and_can_be_reversed() {
    let source = std::fs::read(fixture("ole/xls/SimpleWithComments.xls")).unwrap();
    let file = open_bytes(source.clone()).unwrap();
    let path = "/sheet[1]/comment[2]";
    exercise_set(&file, path, props! {Key::wire("visible")=>true});
    let show = |f: &File, visible: bool| {
        f.set(path, props! {Key::wire("visible")=>visible})
            .unwrap()
            .to_bytes()
            .unwrap()
    };
    assert_eq!(show(&file, false), source);
    let changed = show(&file, true);
    let reopened = open_bytes(changed.clone()).unwrap();
    assert_eq!(
        property(&reopened, path, "visible").as_deref(),
        Some("true")
    );
    assert_eq!(
        property(&reopened, "/sheet[1]/comment[1]", "visible").as_deref(),
        Some("false")
    );
    assert_eq!(
        property(&reopened, path, "text"),
        property(&file, path, "text")
    );
    assert_eq!(show(&reopened, true), changed);
    let reverse = open_bytes(show(&reopened, false)).unwrap();
    assert_eq!(
        property(&reverse, path, "visible"),
        property(&file, path, "visible")
    );
    assert!(
        file.set(
            path,
            props! {Key::wire("visible")=>true,Key::wire("text")=>"different"}
        )
        .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), source);
}

#[test]
fn pivot_view_reads_its_linked_cache_and_local_source() {
    let input = fixture("libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls");
    for file in [
        crate::open(&input).unwrap(),
        open_bytes(std::fs::read(&input).unwrap()).unwrap(),
    ] {
        let path = "/sheet[1]/pivottable[1]";
        for (key, expected) in [
            ("name", "PivotTable1"),
            ("ref", "A3:B6"),
            ("sourceSheet", "Sheet1"),
            ("sourceRange", "C1:D4"),
            ("cacheFields", "Category, Amount"),
            ("cacheRecordCount", "3"),
            ("cacheSaved", "true"),
        ] {
            assert_eq!(
                property(&file, path, key).as_deref(),
                Some(expected),
                "{key}"
            );
        }
        assert!(property(&file, path, "sourceName").is_none());
        assert!(
            file.set(path, props! {Key::wire("cacheRecordCount")=>0})
                .is_err()
        );
    }
    let file = crate::open(fixture("microsoft-office/excel/excel-pivot-controls.xls")).unwrap();
    assert_eq!(
        property(&file, "/sheet[2]/pivottable[1]", "cacheRecordCount").as_deref(),
        Some("8")
    );
    assert!(property(&file, "/sheet[2]/pivottable[1]", "sourceName").is_some());
}

#[test]
fn invalid_link_target_precedes_a_noncanonical_existing_moniker() {
    let bytes = std::fs::read(fixture("ole/xls/HyperlinksOnManySheets.xls")).unwrap();
    let file = open_bytes(bytes.clone()).unwrap();
    let change = |url: &str| {
        file.set("/sheet[1]/A5", props! {Key::wire("link")=>url})
            .unwrap_err()
    };
    assert_eq!(
        change("ftp://example.org").code(),
        crate::Code::InvalidValue
    );
    assert!(change("https://example.org").message().contains("moniker"));
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn chart_and_axis_edits_reopen_and_undo_on_both_hosts() {
    for (name, path, expected) in [
        (
            "poi/test-data/spreadsheet/50939.xls",
            "/sheet[2]/chart[1]",
            &[
                ("catTitle", "Jobs"),
                ("axisTitle", "Total Σ"),
                ("gapWidth", "70"),
            ][..],
        ),
        (
            "poi/test-data/spreadsheet/44010-TwoCharts.xls",
            "/sheet[3]/chart[1]",
            &[
                ("title", "Chart Σ"),
                ("axisMin", "-1"),
                ("axisMax", "80"),
                ("majorUnit", "8"),
                ("minorUnit", "4"),
            ],
        ),
        (
            "poi/test-data/spreadsheet/50939.xls",
            "/sheet[2]/chart[1]/axis[@role=category]",
            &[("title", "Measurements"), ("axisOrientation", "maxMin")],
        ),
        (
            "ole/xls/SimpleChart.xls",
            "/sheet[1]/chart[1]/axis[@role=value]",
            &[
                ("majorGridlines", "false"),
                ("minorGridlines", "true"),
                ("min", "-5"),
            ],
        ),
        (
            "ole/xls/SimpleChart.xls",
            "/sheet[1]/chart[1]",
            &[
                ("varyColors", "true"),
                ("gridlines", "none"),
                ("minorGridlines", "true"),
                ("axisOrientation", "maxMin"),
            ],
        ),
    ] {
        let file = crate::open(fixture(name)).unwrap();
        let mut props = crate::Props::new();
        for &(key, value) in expected {
            props = props.with(Key::wire(key), value);
        }
        exercise_set(&file, path, props.clone());
        let bytes = file.set(path, props.clone()).unwrap().to_bytes().unwrap();
        let reopened = open_bytes(bytes.clone()).unwrap();
        if path.ends_with("axis[@role=category]") {
            assert_eq!(
                property(&reopened, path, "axisTitle").as_deref(),
                Some("Measurements")
            );
        }
        if path.ends_with("axis[@role=value]") {
            assert_eq!(property(&reopened, path, "axisMin").as_deref(), Some("-5"));
        }
        if name.ends_with("/SimpleChart.xls") {
            let dump = reopened.dump().unwrap();
            crate::create(litchi_core::FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), crate::BatchMode::Atomic)
                .unwrap();
        }
        for &(key, value) in expected {
            assert_eq!(
                property(&reopened, path, key).as_deref(),
                Some(value),
                "{name} {key}"
            );
        }
        assert_eq!(
            reopened.set(path, props).unwrap().to_bytes().unwrap(),
            bytes
        );
    }
}

#[test]
fn none_removes_only_an_axis_path_title() {
    let file = crate::open(fixture("poi/test-data/spreadsheet/50939.xls")).unwrap();
    let chart = "/sheet[2]/chart[1]";
    let axis = "/sheet[2]/chart[1]/axis[@role=value]";
    let named = file
        .set(
            chart,
            props! {
                Key::wire("title") => "none",
                Key::wire("catTitle") => "none",
                Key::wire("axisTitle") => "none"
            },
        )
        .unwrap();
    for key in ["title", "catTitle", "axisTitle"] {
        assert_eq!(property(&named, chart, key).as_deref(), Some("none"));
    }
    let clear = crate::Props::new().with(Key::wire("title"), "NoNe");
    exercise_set(&named, axis, &clear);
    let bytes = named.set(axis, &clear).unwrap().to_bytes().unwrap();
    let reopened = open_bytes(bytes.clone()).unwrap();
    assert!(property(&reopened, axis, "title").is_none());
    assert!(property(&reopened, chart, "axisTitle").is_none());
    assert_eq!(
        property(&reopened, chart, "catTitle").as_deref(),
        Some("none")
    );
    assert_eq!(property(&reopened, chart, "title").as_deref(), Some("none"));
    assert_eq!(
        reopened.set(axis, clear).unwrap().to_bytes().unwrap(),
        bytes
    );
}

#[test]
fn deleted_axis_caption_is_retained_but_hidden_from_both_paths() {
    let mut bytes = std::fs::read(fixture("poi/test-data/spreadsheet/50939.xls")).unwrap();
    // The value title is the only Text record rotated by 90 degrees.
    let at = bytes
        .windows(36)
        .position(|r| r.starts_with(&[0x25, 0x10, 32, 0]) && r.ends_with(&90u16.to_le_bytes()))
        .unwrap();
    bytes[at + 4 + 24] |= 0x40;
    let details = litchi_xls::Package::from_bytes(&bytes)
        .unwrap()
        .sheet_charts_with_details(1)
        .unwrap();
    assert!(details[0].1.axis_titles[1].is_some());
    let file = open_bytes(bytes).unwrap();
    let chart = "/sheet[2]/chart[1]";
    let axis = "/sheet[2]/chart[1]/axis[@role=value]";
    assert!(property(&file, chart, "axisTitle").is_none());
    assert!(property(&file, axis, "title").is_none());
    assert!(property(&file, axis, "axisTitle").is_none());
    assert!(property(&file, chart, "catTitle").is_some());
    assert!(property(&file, chart, "title").is_some());
}

#[test]
fn extended_gridlines_accept_identity_and_can_be_removed() {
    let file = crate::open(fixture("microsoft-office/excel/excel-chart-families.xls")).unwrap();
    let before = file.to_bytes().unwrap();
    for (path, key) in [
        ("/sheet[1]/chart[1]", "gridlines"),
        ("/sheet[1]/chart[1]", "minorGridlines"),
        ("/sheet[1]/chart[1]/axis[@role=value]", "majorGridlines"),
        ("/sheet[1]/chart[1]/axis[@role=category]", "minorGridlines"),
    ] {
        let value = property(&file, path, key).unwrap();
        let same = file.set(path, props! { Key::wire(key) => value }).unwrap();
        assert_eq!(same.to_bytes().unwrap(), before);
    }
    let path = "/sheet[1]/chart[1]";
    let hidden = file
        .set(path, props! { Key::wire("gridlines") => "hide" })
        .unwrap();
    let hidden = open_bytes(hidden.to_bytes().unwrap()).unwrap();
    assert_eq!(
        property(&hidden, path, "gridlines").as_deref(),
        Some("none")
    );
}

#[test]
fn three_dimensional_bars_have_gap_width_but_no_overlap() {
    let file = crate::open(fixture("microsoft-office/excel/excel-chart-families.xls")).unwrap();
    let path = "/sheet[10]/chart[1]";
    assert!(property(&file, path, "overlap").is_none());
    let error = file
        .set(path, props! { Key::wire("overlap") => 50 })
        .unwrap_err();
    assert_eq!(error.code(), crate::Code::UnsupportedType);
    let edited = file
        .set(path, props! { Key::wire("gapWidth") => 125 })
        .unwrap();
    assert_eq!(property(&edited, path, "gapWidth").as_deref(), Some("125"));
}

#[test]
fn chart_plot_fields_follow_excel_overlap_sign_and_leave_extensions_intact() {
    let path = "/sheet[1]/chart[1]";
    let file = crate::open(fixture(
        "microsoft-office/excel/excel-values-formulas-chart.xls",
    ))
    .unwrap();
    assert_eq!(property(&file, path, "overlap").as_deref(), Some("-27"));
    let before = file.to_bytes().unwrap();
    for props in [
        props! { Key::wire("gapWidth") => 501 }.to_vec(),
        props! { Key::wire("overlap") => -101 }.to_vec(),
        props! { Key::wire("varyColors") => true }.to_vec(),
        props! { Key::wire("axisOrientation") => "backwards" }.to_vec(),
        props! { Key::wire("overlap") => 50, Key::wire("crosses") => "min" }.to_vec(),
    ] {
        assert!(file.set(path, props).is_err());
    }
    assert_eq!(file.to_bytes().unwrap(), before);
    let after = file
        .set(
            path,
            props! { Key::wire("overlap") => 50, Key::wire("gapWidth") => 125 },
        )
        .unwrap()
        .to_bytes()
        .unwrap();
    let workbook = |bytes: &[u8]| {
        litchi_cfb::OleFile::open(
            std::io::Cursor::new(bytes),
            litchi_cfb::OleFileLimits::default(),
        )
        .unwrap()
        .open_stream(&["Workbook"])
        .unwrap()
    };
    let mut expected = workbook(&before);
    let bar = [0x17, 0x10, 6, 0, 27, 0, 219, 0, 0, 0];
    let at = expected.windows(bar.len()).position(|r| r == bar).unwrap();
    expected[at + 4..at + 8].copy_from_slice(&[206, 255, 125, 0]);
    assert_eq!(workbook(&after), expected);
    let reopened = open_bytes(after).unwrap();
    assert_eq!(property(&reopened, path, "overlap").as_deref(), Some("50"));
}
