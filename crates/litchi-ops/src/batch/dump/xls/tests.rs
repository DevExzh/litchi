//! Workbook commands yield to the original replay when its limits are tight.

use super::{Out, Props, Sheet};
use crate::{Key, transaction::SemanticLimits};
use litchi_core::FileFormat;

fn plan(
    out: &mut Out,
    source: usize,
    settings: Props<'static>,
    metadata: Props<'static>,
    sheets: Vec<Sheet>,
) {
    super::plan(
        out,
        source,
        settings,
        metadata,
        sheets,
        &mut super::XlsLayout::default(),
        None,
    );
}

fn with_values(count: usize) -> Out {
    let mut out = Out::new(FileFormat::Xls);
    for row in 1..=count {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("value"), 1),
        );
    }
    out
}

fn lock() -> Props<'static> {
    Props::new().with(Key::wire("workbook.lockStructure"), true)
}

fn print_settings(protect: bool) -> Props<'static> {
    let mut properties = Props::new()
        .with(Key::wire("printArea"), "A1:C3")
        .with(Key::wire("zoom"), 120);
    if protect {
        properties.push(Key::wire("protect"), true);
    }
    properties
}

fn for_print(protect: bool) -> Vec<Sheet> {
    vec![("/sheet[1]".to_owned(), print_settings(protect))]
}

#[test]
fn item_limit_accounts_for_only_the_required_splits() {
    let limit = SemanticLimits::default().max_operations();
    let mut out = with_values(limit - 2);
    plan(&mut out, 0, lock(), Props::new(), for_print(false));
    assert_eq!(out.items.len(), limit);
    assert!(out.warnings.is_empty());

    out.items.truncate(limit - 2);
    plan(&mut out, 0, lock(), Props::new(), for_print(true));
    assert_eq!(out.items.len(), limit - 1);
    assert_eq!(out.warnings.len(), 1);
    let last = out.items.last().unwrap().props.as_ref().unwrap();
    for key in ["printArea", "zoom", "protect"] {
        assert!(last.get(Key::wire(key)).is_some());
    }
}

#[test]
fn document_properties_charge_each_key_and_fallback_keeps_existing_fields() {
    let limit = SemanticLimits::default().max_operations();
    let mut out = with_values(limit - 4);
    let settings = Props::new().with(Key::wire("workbook.date1904"), true);
    let metadata = Props::new()
        .with(Key::wire("author"), "A")
        .with(Key::wire("title"), "Book")
        .with(Key::wire("extended.company"), "Company");
    plan(&mut out, 0, settings, metadata, Vec::new());
    assert_eq!(out.warnings.len(), 1);
    let last = out.items.last().unwrap().props.as_ref().unwrap();
    assert_eq!(last.len(), 2);
    assert!(last.get(Key::wire("title")).is_some());
    assert!(last.get(Key::wire("author")).is_some());
    assert!(
        out.items[limit - 4]
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("workbook.date1904"))
            .is_some()
    );
}

#[test]
fn workbook_lock_cannot_displace_columns_prefixes_or_merges() {
    let limit = SemanticLimits::default().max_operations();
    let mut out = with_values(limit - 3);
    out.set(
        "/sheet[1]/col[B]",
        Props::new().with(Key::wire("numberformat"), "0.00"),
    );
    out.set(
        "/sheet[1]/A1",
        Props::new().with(Key::wire("quotePrefix"), true),
    );
    out.set("/sheet[1]", Props::new().with(Key::wire("merge"), "B1:C1"));
    let expected = out.items[limit - 3..].to_vec();
    plan(&mut out, 0, lock(), Props::new(), Vec::new());
    assert_eq!(out.items[limit - 3..], expected);
    assert_eq!(out.warnings.len(), 1);
}

#[test]
fn long_formulas_leave_no_history_for_an_iteration_change() {
    let mut out = Out::new(FileFormat::Xls);
    let formula = (1..=30)
        .map(|n| n.to_string())
        .collect::<Vec<_>>()
        .join("+");
    for row in 1..=1300 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("formula"), formula.clone()),
        );
    }
    let settings = Props::new().with(Key::wire("calc.iterateCount"), 42);
    plan(&mut out, 198_656, settings, Props::new(), Vec::new());
    assert_eq!(out.items.len(), 1300);
    assert_eq!(out.warnings.len(), 1);
    assert!(out.warnings[0].message().contains("replay history"));
}

#[test]
fn split_print_settings_cannot_displace_layout_at_the_history_limit() {
    let mut out = Out::new(FileFormat::Xls);
    let mut sheets = Vec::new();
    for i in 1..=52 {
        let path = format!("/sheet[{i}]");
        if i > 1 {
            out.add(
                "/",
                crate::ElementKind::Sheet,
                Props::new().with(Key::wire("name"), format!("S{i}")),
            );
        }
        out.set(
            &format!("{path}/row[1]"),
            Props::new().with(Key::wire("height"), "20pt"),
        );
        for col in ['A', 'B', 'C'] {
            out.set(
                &format!("{path}/{col}1"),
                Props::new().with(Key::wire("value"), "x".repeat(4000)),
            );
        }
        sheets.push((path, print_settings(true)));
    }
    out.set(
        "/sheet[1]/col[D]",
        Props::new().with(Key::wire("numberformat"), "0.00"),
    );
    out.set("/sheet[1]", Props::new().with(Key::wire("merge"), "E1:F1"));
    let original = out.items.len();
    plan(&mut out, 0, lock(), Props::new(), sheets);
    assert_eq!(out.items.len(), original + 52);
    assert!(super::super::replay_cost::exceeded(&out.items, 0, 0, &mut None).is_none());
    assert_eq!(out.warnings.len(), 1);
    assert!(out.warnings[0].message().contains("replay history"));
}

#[test]
fn runs_yield_to_print_names_protection_and_workbook_properties() {
    use super::super::replay_cost::{assigns, exceeded};
    let mut out = Out::new(FileFormat::Xls);
    let mut sheets = Vec::new();
    let runs = format!("[{}]", vec![r#"{"text":"x","bold":true}"#; 132].join(","));
    for i in 1..=100 {
        let path = format!("/sheet[{i}]");
        if i > 1 {
            out.add(
                "/",
                crate::ElementKind::Sheet,
                Props::new().with(Key::wire("name"), format!("S{i}")),
            );
        }
        let mut cell = Props::new().with(Key::wire("runs"), runs.clone());
        if i == 1 {
            cell.push(Key::wire("font.bold"), true);
        }
        out.set(&format!("{path}/A1"), cell);
        sheets.push((path, print_settings(true)));
    }
    out.xls_runs.present = true;
    out.set(
        "/sheet[1]/col[D]",
        Props::new().with(Key::wire("numberformat"), "0.00"),
    );
    out.set("/sheet[1]", Props::new().with(Key::wire("merge"), "E1:F1"));
    assert!(exceeded(&out.items, 0, 0, &mut None).is_none());
    let metadata = Props::new().with(Key::wire("extended.company"), "Company");
    let (trailing, keys) = super::plan(
        &mut out,
        0,
        lock(),
        metadata,
        sheets,
        &mut super::XlsLayout::default(),
        None,
    )
    .unwrap();
    assert_eq!((trailing, keys), (202, 1));
    assert_eq!(out.warnings.len(), 1);
    assert_eq!(out.warnings[0].property_wire(), Some("runs"));
    assert!(exceeded(&out.items, 0, keys, &mut None).is_none());
    let count = |key| out.items.iter().filter(|item| assigns(item, key)).count();
    assert_eq!(count("runs"), 0);
    for key in ["value", "printArea", "protect"] {
        assert_eq!(count(key), 100, "{key}");
    }
    for key in [
        "workbook.lockStructure",
        "extended.company",
        "merge",
        "numberformat",
        "font.bold",
    ] {
        assert_eq!(count(key), 1, "{key}");
    }
    assert_eq!(
        out.items[0]
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("value"))
            .unwrap()
            .as_text(),
        Some("x".repeat(132).as_str())
    );
}

#[test]
fn without_optional_workbook_keys_the_sheet_settings_still_count() {
    let mut out = Out::new(FileFormat::Xls);
    let mut sheets = Vec::new();
    for i in 1..=100 {
        let path = format!("/sheet[{i}]");
        out.add(
            "/",
            crate::ElementKind::Sheet,
            Props::new().with(Key::wire("name"), format!("S{i}")),
        );
        out.set(
            &format!("{path}/A1"),
            Props::new().with(
                Key::wire("runs"),
                format!(r#"[{{"text":"{}","italic":true}}]"#, "y".repeat(3100)),
            ),
        );
        sheets.push((path, print_settings(true)));
    }
    out.xls_runs.present = true;
    plan(&mut out, 0, Props::new(), Props::new(), sheets);
    assert_eq!(out.warnings.len(), 1);
    assert_eq!(out.warnings[0].property_wire(), Some("runs"));
}

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";

#[test]
fn runs_yield_to_pictures_before_sheet_protection() {
    use super::super::replay_cost::assigns;
    use crate::{File, NewNode};

    let mut file = crate::create(FileFormat::Xls).unwrap();
    for anchor in ["D1", "D2"] {
        file = file
            .add(
                "/Sheet1",
                NewNode::wire("picture")
                    .prop(Key::wire("src"), PNG)
                    .prop(Key::wire("anchor"), anchor),
            )
            .unwrap()
            .file;
    }
    let File::Xls(book) = &file else { panic!() };
    let runs = format!("[{}]", vec![r#"{"text":"x","bold":true}"#; 100].join(","));
    // With 275 individually formatted cells only the first picture fits
    // alongside the runs. Its command must not survive the retry.
    for (rows, fallback) in [(1, false), (275, true)] {
        let mut out = Out::new(FileFormat::Xls);
        for row in 1..=rows {
            out.set(
                &format!("/sheet[1]/A{row}"),
                Props::new()
                    .with(Key::wire("runs"), runs.clone())
                    .with(Key::wire("font.italic"), true),
            );
        }
        out.xls_runs.present = true;
        super::workbook(
            &mut out,
            &file.root().unwrap(),
            for_print(true),
            0,
            super::XlsLayout::default(),
            book,
            1,
        )
        .unwrap();
        assert_eq!(out.warnings.len(), usize::from(fallback));
        if fallback {
            assert_eq!(out.warnings[0].property_wire(), Some("runs"));
        }
        let count = |key| out.items.iter().filter(|item| assigns(item, key)).count();
        assert_eq!(count(if fallback { "value" } else { "runs" }), rows);
        assert_eq!(count("font.italic"), rows);
        assert_eq!(count("src"), 2);
        let end = out.items.len();
        assert!(assigns(&out.items[end - 1], "protect"));
        assert!(assigns(&out.items[end - 2], "src"));
        assert!(assigns(&out.items[end - 3], "src"));
    }
}

#[test]
fn oversized_picture_does_not_displace_runs() {
    use base64::{Engine, engine::general_purpose::STANDARD};
    let mut png = STANDARD.decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==").unwrap();
    png.resize(3 * 1024 * 1024, 0);
    let file = crate::create(FileFormat::Xls)
        .unwrap()
        .add(
            "/Sheet1",
            crate::NewNode::wire("picture")
                .prop(
                    Key::wire("src"),
                    format!("data:image/png;base64,{}", STANDARD.encode(png)),
                )
                .prop(Key::wire("anchor"), "C2"),
        )
        .unwrap()
        .file;
    let crate::File::Xls(book) = &file else {
        panic!()
    };
    let mut out = Out::new(FileFormat::Xls);
    out.xls_runs.present = true;
    assert!(!super::super::xls_pictures::emit(
        &mut out, book, 1, 0, 0, 0
    ));
    assert_eq!(out.warnings.len(), 1);
    assert!(
        out.warnings[0]
            .message()
            .contains("pictures beyond replay limits")
    );
}

#[test]
fn retrying_pictures_without_cell_runs_warns_once_per_chart_sheet() {
    use super::super::xls_pictures;
    use crate::{File, NewNode};

    let file = crate::open(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ole/xls/SimpleChart.xls"),
    )
    .unwrap();
    let File::Xls(book) = file
        .add(
            "/Sheet1",
            NewNode::wire("picture").prop(Key::wire("src"), PNG),
        )
        .unwrap()
        .file
    else {
        panic!()
    };
    let mut out = Out::new(FileFormat::Xls);
    // Reserve all command slots so the picture forces a plain-cell retry.
    let slots = SemanticLimits::default().max_operations();
    out.xls_runs.present = true;
    assert!(xls_pictures::emit(&mut out, &book, 1, 0, 0, slots));
    assert!(out.warnings.is_empty());
    out.xls_runs.present = false;
    assert!(!xls_pictures::emit(&mut out, &book, 1, 0, 0, slots));
    assert_eq!(
        out.warnings
            .iter()
            .filter(|w| w.message() == "dump skipped charts on /sheet[1]")
            .count(),
        1
    );
}

#[test]
fn one_table_after_formatted_cells_needs_no_trial_replay() {
    use super::super::trial::REPLAYS;
    use litchi_xls::writer::formatting::ExtendedFormat;
    let mut writer = litchi_xls::Builder::new();
    let sheet = writer.add_worksheet("Data").unwrap();
    writer
        .set_column_width(sheet, litchi_xls::writer::Column::new(0).unwrap(), 23.)
        .unwrap();
    let xf = writer
        .add_cell_format(ExtendedFormat {
            format_index: 2,
            ..ExtendedFormat::default()
        })
        .unwrap();
    for row in 1..=1600 {
        writer
            .write_number_with_format(sheet, row, 0, row.into(), xf)
            .unwrap();
    }
    let source = crate::open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    let array = source
        .set(
            "/Data/B2:B3",
            crate::props! {Key::wire("arrayformula")=>"A2:A3*2"},
        )
        .unwrap();
    REPLAYS.set(0);
    let dump = array.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert!(dump.items().iter().any(|item| {
        super::super::replay_cost::assigns(item, "arrayformula")
            || super::super::replay_cost::assigns(item, "formula")
    }));
    let file = source
        .add(
            "/Data",
            crate::NewNode::wire("table").prop(Key::wire("ref"), "A1:A1601"),
        )
        .unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("table"))
            || dump
                .warnings()
                .iter()
                .any(|e| e.message().contains("XLS tables at the replay limit"))
    );
}

#[test]
fn optional_page_settings_yield_to_existing_commands() {
    let limit = SemanticLimits::default().max_operations();
    let mut out = with_values(limit - 1);
    let mut sheets = for_print(false);
    sheets.push((
        "/sheet[2]".to_owned(),
        Props::new().with(Key::wire("evenHeader"), "&LReport"),
    ));
    plan(&mut out, 0, Props::new(), Props::new(), sheets);
    assert_eq!(out.items.len(), limit);
    assert!(
        out.items
            .last()
            .unwrap()
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("printArea"))
            .is_some()
    );
    assert_eq!(out.warnings.len(), 1);
}

#[cfg(feature = "xlsx")]
#[test]
fn page_text_does_not_trial_replay_formatted_cells() {
    use super::super::trial::REPLAYS;
    let values = with_values(1600);
    let cells = crate::create(FileFormat::Xls)
        .unwrap()
        .batch(&values.items, crate::BatchMode::Atomic)
        .unwrap();
    let file = cells
        .file()
        .set(
            "/sheet[1]/A1:A1600",
            Props::new().with(Key::wire("font.bold"), true),
        )
        .unwrap()
        .set(
            "/sheet[1]/A2",
            Props::new().with(Key::wire("font.color"), "#123456"),
        )
        .unwrap()
        .set(
            "/sheet[1]",
            Props::new().with(Key::wire("firstHeader.left"), "Test"),
        )
        .unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert!(dump.items().len() >= 1600);
    assert_eq!(REPLAYS.get(), 0);
}

#[test]
fn separate_value_saves_leave_no_room_for_an_extra_sheet_command() {
    let mut out = Out::new(FileFormat::Xls);
    let body = "x".repeat(24_995);
    for row in 1..=100 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("value"), format!("{row:05}{body}")),
        );
    }
    let settings = Props::new().with(Key::wire("defaultRowHeight"), "21pt");
    plan(
        &mut out,
        2_531_328,
        Props::new(),
        Props::new(),
        vec![("/sheet[1]".to_owned(), settings)],
    );
    assert_eq!(out.items.len(), 100);
    assert_eq!(out.warnings.len(), 1);
}
