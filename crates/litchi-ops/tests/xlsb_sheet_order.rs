//! Unified XLSB complete-catalog tab ordering through the public facade.
#![cfg(feature = "xlsb")]

use std::io::Cursor;

use litchi_core::Position;
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{BatchItem, BatchMode, Code, File, OpenOptions, Placement, Props, SourceMode};

const CHART: &str = "/sheet[1]";
const DATA: &str = "/sheet[2]";
const TAIL: &str = "/sheet[3]";

fn fixture() -> Vec<u8> {
    use litchi_xlsb::builder::chart::{Anchor, Chart};
    use litchi_xlsb::builder::{self, Builder};

    let chart = Chart::bar_chart_with_cache(
        "Sales",
        "Data!$A$1:$A$2",
        &["North", "South"],
        "Data!$B$1:$B$2",
        &[42.0, 55.0],
        Anchor::new(0, 0, 10, 20),
    )
    .expect("build chart fixture");
    let mut builder = Builder::new();
    builder
        .add_chart_sheet(builder::ChartSheet::new("Sales Chart", chart))
        .expect("add chart tab");
    let mut data = builder::Worksheet::new("Data");
    data.set_cell(0, 0, "data");
    builder.add_worksheet(data);
    let mut tail = builder::Worksheet::new("Tail");
    tail.set_cell(0, 0, "tail");
    builder.add_worksheet(tail);

    let mut output = Cursor::new(Vec::new());
    builder
        .build()
        .expect("build mixed XLSB fixture")
        .write_to(&mut output)
        .expect("serialize mixed XLSB fixture");
    output.into_inner()
}

fn many_tab_fixture(count: usize) -> Vec<u8> {
    use litchi_xlsb::builder::{self, Builder};

    let mut builder = Builder::new();
    for index in 1..=count {
        let mut sheet = builder::Worksheet::new(format!("Tab {index}"));
        sheet.set_cell(0, 0, index.to_string());
        builder.add_worksheet(sheet);
    }

    let mut output = Cursor::new(Vec::new());
    builder
        .build()
        .expect("build many-tab XLSB fixture")
        .write_to(&mut output)
        .expect("serialize many-tab XLSB fixture");
    output.into_inner()
}

fn open_owner(bytes: &[u8], eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .expect("open XLSB owner")
}

fn sheet_name(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .format()
        .unwrap_or_else(|error| panic!("read {path} properties: {error}"))
        .find(|property| property.key() == "name")
        .map(|property| property.value().to_string())
        .unwrap_or_else(|| panic!("missing sheet name at {path}"))
}

fn order(file: &File) -> [String; 3] {
    [
        sheet_name(file, "/sheet[1]"),
        sheet_name(file, "/sheet[2]"),
        sheet_name(file, "/sheet[3]"),
    ]
}

fn active_tab_name(bytes: &[u8]) -> String {
    let workbook = litchi_xlsb::Workbook::new(Cursor::new(bytes)).expect("open native workbook");
    let position = workbook
        .active_catalog_position()
        .expect("workbook has an active tab");
    workbook
        .sheets()
        .nth(position)
        .expect("active tab position")
        .name()
        .to_owned()
}

fn move_batch(path: &'static str, anchor: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("move");
    item.path = Some(path.into());
    item.before = Some(anchor.into());
    item
}

fn swap_batch(left: &'static str, right: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("swap");
    item.path = Some(left.into());
    item.path2 = Some(right.into());
    item
}

#[test]
fn complete_catalog_move_supports_every_placement_for_source_and_eager_owners() {
    for eager in [false, true] {
        let source = open_owner(&fixture(), eager);
        assert_eq!(order(&source), ["Sales Chart", "Data", "Tail"]);

        let start = source
            .move_to(TAIL, Placement::Start)
            .expect("move to start");
        assert_eq!(order(&start), ["Tail", "Sales Chart", "Data"]);

        let end = source.move_to(CHART, Placement::End).expect("move to end");
        assert_eq!(order(&end), ["Data", "Tail", "Sales Chart"]);

        let position = source
            .move_to(CHART, Position::new(2))
            .expect("move to position");
        assert_eq!(order(&position), ["Data", "Tail", "Sales Chart"]);

        let before = source
            .move_to(CHART, Placement::before(TAIL).expect("before placement"))
            .expect("move before anchor");
        assert_eq!(order(&before), ["Data", "Sales Chart", "Tail"]);

        let after = source
            .move_to(CHART, Placement::after(DATA).expect("after placement"))
            .expect("move after anchor");
        assert_eq!(order(&after), ["Data", "Sales Chart", "Tail"]);

        let inside = source
            .move_to(
                CHART,
                Placement::inside_at("/", Position::new(1)).expect("inside"),
            )
            .expect("move into workbook");
        assert_eq!(order(&inside), ["Data", "Sales Chart", "Tail"]);
    }
}

#[test]
fn complete_catalog_swap_preserves_tab_identity_and_supports_noop() {
    for eager in [false, true] {
        let source = open_owner(&fixture(), eager);
        let active = active_tab_name(&source.to_bytes().expect("publish source"));
        let swapped = source.swap(CHART, TAIL).expect("swap tabs");
        assert_eq!(order(&swapped), ["Tail", "Data", "Sales Chart"]);
        assert_eq!(
            active_tab_name(&swapped.to_bytes().expect("publish swap")),
            active,
            "active tab follows its identity"
        );

        let noop = source.swap(CHART, CHART).expect("same-tab swap is a no-op");
        assert_eq!(order(&noop), order(&source));
        assert_eq!(
            noop.to_bytes().expect("publish no-op"),
            source.to_bytes().expect("publish source")
        );

        let reopened = open_owner(&swapped.to_bytes().expect("publish swap"), eager);
        assert_eq!(order(&reopened), ["Tail", "Data", "Sales Chart"]);
    }
}

#[test]
fn ordering_is_atomic_across_set_move_and_swap_batches() {
    for eager in [false, true] {
        let source = open_owner(&fixture(), eager);
        let before = source.to_bytes().expect("publish source");
        let mut rename = BatchItem::new("set");
        rename.path = Some(DATA.into());
        rename.props = Some(Props::new().with(litchi_ops::Key::wire("name"), "Input"));

        let result = source
            .batch(
                [
                    rename,
                    move_batch(CHART, "/sheet[3]"),
                    swap_batch("/sheet[1]", "/sheet[99]"),
                ],
                BatchMode::Atomic,
            )
            .expect_err("atomic ordering batch must roll back a missing tab");
        assert_eq!(result.item(), Some(2));
        assert_eq!(result.code(), Code::PathNotFound);
        assert_eq!(source.to_bytes().expect("atomic source unchanged"), before);

        let best_effort = source
            .batch(
                [
                    move_batch(CHART, "/sheet[3]"),
                    swap_batch("/sheet[1]", "/sheet[99]"),
                ],
                BatchMode::BestEffort,
            )
            .expect("best-effort ordering batch");
        assert!(matches!(
            &best_effort.value()[0],
            litchi_ops::ItemResult::Applied(applied) if applied.changed
        ));
        assert!(matches!(
            &best_effort.value()[1],
            litchi_ops::ItemResult::Failed(error)
                if error.item() == Some(1) && error.code() == Code::PathNotFound
        ));
        assert_eq!(order(best_effort.file()), ["Data", "Sales Chart", "Tail"]);
    }
}

#[test]
fn ordering_honors_selected_limits_and_rejects_non_workbook_destinations() {
    let source = open_owner(&fixture(), false);
    let limits = SemanticLimits::builder()
        .max_staged_bytes(1)
        .expect("staged limit")
        .build()
        .expect("limits");
    let error = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| edit.move_to(CHART, Placement::End),
        )
        .expect_err("staged target limit");
    assert_eq!(error.code(), Code::LimitExceeded);

    let error = source
        .move_to(CHART, Placement::inside(DATA).expect("inside worksheet"))
        .expect_err("worksheet is not a workbook parent");
    assert_eq!(error.code(), Code::UnsupportedType);
}

#[test]
fn ordering_charges_catalog_storage_separately_from_selected_targets() {
    let source = open_owner(&many_tab_fixture(32), false);
    let limits = SemanticLimits::builder()
        .max_expanded_targets(1)
        .expect("one selected target")
        .max_staged_bytes(4096)
        .expect("catalog storage budget")
        .build()
        .expect("limits");
    let moved = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| edit.move_to("/sheet[1]", Placement::End),
        )
        .expect("one move fits the selected-target quota")
        .into_file();
    assert_eq!(sheet_name(&moved, "/sheet[32]"), "Tab 1");

    let low_staged = SemanticLimits::builder()
        .max_expanded_targets(1)
        .expect("one selected target")
        .max_staged_bytes(64)
        .expect("small staged budget")
        .build()
        .expect("limits");
    let error = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(low_staged),
            |edit| edit.move_to("/sheet[1]", Placement::End),
        )
        .expect_err("complete catalog storage must be admitted before allocation");
    assert_eq!(error.code(), Code::LimitExceeded);
}

#[test]
fn crossing_adjacent_endpoints_preserves_only_the_stationary_tab() {
    use litchi_core::sheet::CellValue;
    use litchi_xlsb::builder::{Builder, Worksheet};

    let mut builder = Builder::new();
    for (name, value) in [("Alpha", 1.0), ("Beta", 10.0)] {
        let mut sheet = Worksheet::new(name);
        sheet.set_cell(0, 0, value);
        builder.add_worksheet(sheet);
    }
    let mut calc = Worksheet::new("Calc");
    calc.set_cell(
        0,
        0,
        CellValue::Formula {
            formula: "SUM(Alpha:Beta!$A$1)".into(),
            cached_value: Some(Box::new(CellValue::Float(11.0))),
            is_array: false,
            array_range: None,
        },
    );
    builder.add_worksheet(calc);
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let first = "/sheet[1]";
    let second = "/sheet[2]";
    let mut forward = BatchItem::new("move");
    forward.path = Some(first.into());
    forward.after = Some(second.into());
    for eager in [false, true] {
        let file = open_owner(&bytes, eager);
        for (item, formula) in [
            (&forward, "SUM(Beta!$A$1)"),
            (&move_batch(second, first), "SUM(Alpha!$A$1)"),
            (&swap_batch(first, second), "SUM('Beta:Alpha'!$A$1)"),
        ] {
            let single = file.apply(item.clone()).unwrap();
            let after = single.file().to_bytes().unwrap();
            let reopened = open_owner(&after, eager);
            let cell = reopened.get("Calc!A1").unwrap();
            let shown = cell
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "formula")
                .unwrap();
            assert_eq!(shown.to_string(), formula);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file.batch([item], mode).unwrap();
                assert_eq!(commit.file().to_bytes().unwrap(), after);
                let undo = commit.patch().inverse().apply(commit.file()).unwrap();
                assert_eq!(undo.to_bytes().unwrap(), bytes);
                assert_eq!(
                    commit.patch().apply(&undo).unwrap().to_bytes().unwrap(),
                    after
                );
            }
        }
    }
}

#[test]
fn hidden_endpoints_update_names_rules_and_print_scopes() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    use litchi_xlsb::conditional_formatting::{Formatting, Rule, RuleType};
    use litchi_xlsb::named_ranges::Definition;
    use litchi_xlsb::sheet::{FeatureSet, State};

    for (last, index, left, right) in [
        ("/Beta", 2, "Beta", "Alpha"),
        ("/Gamma", 3, "'Beta:Gamma'", "'Alpha:Beta'"),
        ("/Delta", 4, "'Beta:Delta'", "'Alpha:Gamma'"),
    ] {
        let formula = format!("SUM(Alpha:{}!$A$1)", &last[1..]);
        let mut builder = Builder::new();
        let mut calc = Worksheet::new("Calc");
        let mut validation = litchi_xlsb::Validation::new(7, "B1".into());
        validation.formula1 = Some(formula.clone());
        calc.add_data_validation(validation);
        let mut group = Formatting::new(vec!["C1".into()]);
        let mut rule = Rule::new(RuleType::Expression, 1);
        rule.formula_texts.push(formula);
        group.rules.push(rule);
        calc.add_conditional_formatting(group);
        builder.add_worksheet(calc);
        for name in ["Alpha", "Beta", "Gamma", "Delta"] {
            builder.add_worksheet(Worksheet::new(name));
        }
        // The builder puts the first multi-sheet link just after the five single tabs.
        builder.add_named_range(
            Definition::new("Span".into(), None)
                .with_formula(Definition::area3d_formula(5, 0, 1, 0, 1).unwrap()),
        );
        builder.add_builtin_named_range(
            Definition::new("Print_Area".into(), Some(1))
                .with_formula(Definition::area3d_formula(1, 0, 1, 0, 1).unwrap()),
        );
        let mut edit = builder.build().unwrap().edit().unwrap();
        edit.set_sheet_state("Alpha", State::Hidden).unwrap();
        let bytes = edit.commit().unwrap().package().to_bytes().unwrap();
        let file = open_owner(&bytes, false);
        for (tab, anchor, kept, hidden) in [
            ("/Alpha", Placement::after(last).unwrap(), left, index),
            (last, Placement::before("/Alpha").unwrap(), right, 2),
        ] {
            let changed = file.move_to(tab, anchor).unwrap().to_bytes().unwrap();
            let package = litchi_xlsb::Package::from_bytes(&changed).unwrap();
            let book = package.workbook().unwrap();
            assert_eq!(book.sheets().nth(hidden).unwrap().state(), State::Hidden);
            let names = book.defined_name_entries().unwrap();
            assert_eq!(names[0].formula, Some(format!("{kept}!$A$1:$B$2")));
            assert_eq!(names[1].scope, Some(hidden));
            assert_eq!(names[1].formula.as_deref(), Some("Alpha!$A$1:$B$2"));
            let features = book
                .sheet_features(0, FeatureSet::VALIDATIONS | FeatureSet::FORMATS)
                .unwrap();
            let expected = format!("SUM({kept}!$A$1)");
            assert_eq!(features.validations[0].formula1.as_ref(), Some(&expected));
            assert_eq!(features.formats[0].rules[0].formula_texts, [expected]);
        }
    }
}
