//! Loss notices belong to the successful command and its original input.
use super::*;
use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, EditOptions, ItemResult, Key};

fn set(path: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    item
}

fn merge(path: &'static str, value: bool) -> BatchItem<'static> {
    set(path, Props::new().with(Key::wire("mErGe"), value))
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap_or_default()
        .into_owned()
}

#[test]
fn merge_clears_only_follower_payloads_and_reports_their_addresses() {
    let real = include_bytes!("../../../../test-data/poi/test-data/spreadsheet/chart_sheet.xlsx");
    for input in [&follower_fixture()[..], &real[..]] {
        for eager in [false, true] {
            let original = open_owner(input, eager);
            let file = original
                .set(CELL_B1, props! {Key::wire("font.italic") => true})
                .unwrap()
                .set("/sheet[1]/B2", props! {Key::wire("formula") => "1+2"})
                .unwrap();
            let item = merge(RANGE_A1_B2, true);
            let change = file.apply(&item).unwrap();
            let [notice] = &*change.value().warnings else {
                panic!("missing merge notice")
            };
            assert_eq!(notice.property_wire(), Some("mErGe"));
            for part in ["Sheet1", "A1:B2", "B1", "B2"] {
                assert!(notice.message().contains(part), "{notice}");
            }
            assert!(!notice.message().contains("follower"));
            let merged = change.file();
            assert_eq!(text(merged, CELL_A1), text(&file, CELL_A1));
            assert_eq!(text(merged, CELL_D1), text(&file, CELL_D1));
            let again = merged.apply(&item).unwrap();
            assert!(again.value().warnings.is_empty());
            assert_eq!(again.file().to_bytes().unwrap(), merged.to_bytes().unwrap());
            let restored = change.patch().inverse().apply(merged).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());

            let reopened = open_owner(&merged.to_bytes().unwrap(), eager);
            let unmerged = reopened.apply(merge(RANGE_A1_B2, false)).unwrap();
            assert_eq!(text(unmerged.file(), CELL_B1), "");
            assert_eq!(
                cell_property(unmerged.file(), "/sheet[1]/B2", "formula"),
                None
            );
            assert_eq!(
                cell_property(unmerged.file(), CELL_B1, "font.italic").as_deref(),
                Some("true")
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let dump = reopened.dump().unwrap();
                let replay = litchi_ops::create(FileFormat::Xlsx)
                    .unwrap()
                    .batch(dump.items(), mode)
                    .unwrap();
                assert!(
                    replay
                        .value()
                        .iter()
                        .all(|v| matches!(v, ItemResult::Applied(_)))
                );
                assert_eq!(
                    cell_property(replay.file(), CELL_A1, "merge").as_deref(),
                    Some("A1:B2")
                );
                assert_eq!(text(replay.file(), CELL_A1), text(&file, CELL_A1));
            }
        }
    }
}

#[test]
fn staged_values_are_cleared_once_and_undo_restores_the_exact_package() {
    let file = open_owner(&fixture(), false);
    let add = set(CELL_B1, Props::new().with(Key::wire("value"), "staged"));
    let join = merge(RANGE_A1_B2, true);
    let split = merge(CELL_B1, false);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let done = file
            .batch_with(
                &[add.clone(), join.clone(), join.clone(), split.clone()],
                &options,
            )
            .unwrap();
        for (index, item) in done.value().iter().enumerate() {
            let ItemResult::Applied(result) = item else {
                panic!("failed at {index}")
            };
            assert_eq!(result.changed, index != 2);
            assert_eq!(result.warnings.len(), usize::from(index == 1));
            if index == 1 {
                assert_eq!(result.warnings[0].item(), Some(index));
                assert!(result.warnings[0].message().contains("B1"));
            }
        }
        assert_eq!(text(done.file(), CELL_B1), "");
        assert_eq!(cell_property(done.file(), CELL_A1, "merge"), None);
        let undo = done.patch().inverse().apply(done.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}

#[test]
fn partial_unmerge_and_overlap_name_the_merge_and_keep_other_settings_in_warn_mode() {
    let file = open_owner(&fixture(), false)
        .apply(merge("/sheet[1]/B2:C3", true))
        .unwrap()
        .into_file();
    for enabled in [true, false] {
        for props in [
            Props::new()
                .with(Key::wire("mErGe"), enabled)
                .with(Key::wire("font.bold"), true),
            Props::new()
                .with(Key::wire("font.bold"), true)
                .with(Key::wire("mErGe"), enabled),
        ] {
            let item = set(RANGE_A1_B2, props);
            let error = file.apply(&item).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert!(error.message().contains("B2:C3"), "{error}");
            let opts = Options::new().unsupported(Unsupported::Warn);
            let single = file.apply_with(&item, &opts).unwrap();
            let check = |after: &File, applied: &litchi_ops::Applied| {
                assert_eq!(applied.warnings.len(), 1);
                assert_eq!(applied.warnings[0].property_wire(), Some("mErGe"));
                assert_eq!(
                    cell_property(after, "/sheet[1]/B2", "merge").as_deref(),
                    Some("B2:C3")
                );
                assert_eq!(
                    cell_property(after, CELL_A1, "font.bold").as_deref(),
                    Some("true")
                );
            };
            check(single.file(), single.value());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let done = file.batch_with([&item], &opts.mode(mode)).unwrap();
                let ItemResult::Applied(result) = &done.value()[0] else {
                    panic!("failed")
                };
                check(done.file(), result);
            }
        }
    }
}

#[test]
fn only_stored_payloads_consume_extra_merge_targets() {
    let original = open_owner(&follower_fixture(), false);
    let limits = SemanticLimits::builder()
        .max_expanded_targets(1)
        .unwrap()
        .build()
        .unwrap();
    let opts = Options::new().edit_options(EditOptions::new().semantic_limits(limits));
    let failure = original
        .apply_with(merge(RANGE_A1_B2, true), &opts)
        .unwrap_err();
    assert_eq!(failure.code(), Code::LimitExceeded);
    assert_eq!(text(&original, CELL_B1), "follower");
    open_owner(&sparse_fixture(), false)
        .apply_with(merge("/sheet[1]/A1:XFD1048576", true), &opts)
        .unwrap();
}

#[test]
fn refusal_names_the_assignment_that_touches_the_unknown_cell() {
    let options = Options::new().unsupported(Unsupported::Warn);
    for (unknown, refused) in [("A1", "VaLuE"), ("B1", "MeRgE")] {
        let mut package = litchi_xlsx::Package::from_bytes(&follower_fixture())
            .unwrap()
            .into_plain_opc();
        let sheet = package
            .get_part_mut(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
            .unwrap();
        let xml = std::str::from_utf8(sheet.blob()).unwrap();
        let start = xml.find(&format!(r#"<c r="{unknown}""#)).unwrap();
        let end = start + xml[start..].find("</c>").unwrap() + 4;
        let mut xml = xml.to_string();
        xml.replace_range(
            start..end,
            &format!(r#"<c r="{unknown}" t="future"><v>42</v></c>"#),
        );
        sheet.set_blob(xml.into_bytes());
        let mut bytes = Vec::new();
        package.write_to(&mut bytes).unwrap();
        let file = open_owner(&bytes, false);
        let item = set(
            CELL_A1,
            Props::new()
                .with(Key::wire("MeRgE"), "A1:B1")
                .with(Key::wire("VaLuE"), "new"),
        );
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.property_wire(), Some(refused), "{error}");
        let changed = file.apply_with(&item, &options).unwrap();
        assert_eq!(changed.value().warnings[0].property_wire(), Some(refused));
        if unknown == "B1" {
            assert_eq!(text(changed.file(), CELL_A1), "new");
            assert_eq!(cell_property(changed.file(), CELL_A1, "merge"), None);
        } else {
            assert_eq!(
                cell_property(changed.file(), CELL_A1, "merge").as_deref(),
                Some("A1:B1")
            );
            assert_eq!(changed.value().warnings.len(), 2);
        }
    }
}

#[test]
fn a_blocked_merge_preserves_headings_and_allows_an_independent_tab_rename() {
    let book = open_owner(&follower_fixture(), false);
    let mut table = BatchItem::new("add");
    table.parent = Some(SHEET.into());
    table.kind = Some("table".into());
    table.props = Some(Props::new().with(Key::wire("ref"), "A1:B2"));
    let command = set(
        SHEET,
        Props::new()
            .with(Key::wire("mErGe"), "A1:B1")
            .with(Key::wire("name"), "Data"),
    );
    let file = book.apply(table).unwrap().into_file();
    let protected = file
        .set(SHEET, props! {Key::wire("protect") => true})
        .unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    assert_eq!(
        protected.apply_with(&command, &options).unwrap_err().code(),
        Code::DocumentProtected
    );

    let result = file
        .apply_with(&command, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(result.value().warnings.len(), 1);
    assert_eq!(result.value().warnings[0].property_wire(), Some("mErGe"));
    assert_eq!(text(result.file(), "/Data/B1"), "follower");
}

#[test]
fn protected_merge_and_unmerge_fail_even_in_warning_mode() {
    let book = open_owner(&follower_fixture(), false)
        .apply(merge(RANGE_D1_E2, true))
        .unwrap()
        .into_file()
        .set(SHEET, props! {Key::wire("protect") => true})
        .unwrap();
    let before = book.to_bytes().unwrap();
    for item in [
        merge(RANGE_A1_B2, true),
        merge(RANGE_D1_E2, false),
        merge("/Sheet1/D1:D2", false),
        set(
            RANGE_F1_G2,
            Props::new()
                .with(Key::wire("font.bold"), true)
                .with(Key::wire("merge"), true),
        ),
        set(
            SHEET,
            Props::new()
                .with(Key::wire("merge"), "A1:B1")
                .with(Key::wire("name"), "Data"),
        ),
    ] {
        assert_eq!(
            book.apply(&item).unwrap_err().code(),
            Code::DocumentProtected
        );
        let options = Options::new().unsupported(Unsupported::Warn);
        assert_eq!(
            book.apply_with(&item, &options).unwrap_err().code(),
            Code::DocumentProtected
        );
        assert_eq!(
            book.batch_with([&item], &options).unwrap_err().code(),
            Code::DocumentProtected
        );
        assert_eq!(
            book.batch_with([&item], &options.mode(BatchMode::BestEffort))
                .unwrap_err()
                .code(),
            Code::DocumentProtected
        );
        assert_eq!(book.to_bytes().unwrap(), before);
    }
}

#[test]
fn empty_anchor_preserves_the_first_filled_cell_in_row_order() {
    let sparse = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/C2", props! {Key::wire("value") => "only"})
        .unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    let item = set(
        "/Sheet1/A1:C2",
        Props::new()
            .with(Key::wire("MeRgE"), true)
            .with(Key::wire("font.bold"), true),
    );
    let result = sparse.apply_with(item, &options).unwrap();
    let [warning] = &*result.value().warnings else {
        panic!("expected a merge refusal")
    };
    assert_eq!(warning.property_wire(), Some("MeRgE"));
    assert!(warning.message().contains("C2"));
    assert_eq!(text(result.file(), "/Sheet1/C2"), "only");
    assert_eq!(
        cell_property(result.file(), CELL_A1, "font.bold").as_deref(),
        Some("true")
    );
    assert_eq!(cell_property(result.file(), CELL_A1, "merge"), None);
    let book = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .set(CELL_A1, props! {Key::wire("font.bold") => true})
        .unwrap()
        .set("/Sheet1/A2", props! {Key::wire("value") => "later"})
        .unwrap()
        .set(CELL_B1, props! {Key::wire("formula") => "D1*2"})
        .unwrap()
        .set(CELL_D1, props! {Key::wire("value") => 4})
        .unwrap();
    let before = book.to_bytes().unwrap();
    for item in [
        merge(RANGE_A1_B2, true),
        set(SHEET, Props::new().with(Key::wire("MeRgE"), "D1:E1,A1:B2")),
        set(
            CELL_D1,
            Props::new()
                .with(Key::wire("merge"), "A1:B2")
                .with(Key::wire("value"), "other"),
        ),
    ] {
        let error = book.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert!(
            error.message().contains("B1") && error.message().contains("A1"),
            "{error}"
        );
    }
    assert_eq!(book.to_bytes().unwrap(), before);
    for props in [
        Props::new()
            .with(Key::wire("merge"), "A1:B2")
            .with(Key::wire("value"), "title"),
        Props::new()
            .with(Key::wire("value"), "title")
            .with(Key::wire("merge"), "A1:B2"),
    ] {
        let changed = book.apply(set(CELL_A1, props)).unwrap();
        assert_eq!(text(changed.file(), CELL_A1), "title");
        assert_eq!(
            cell_property(changed.file(), CELL_A1, "merge").as_deref(),
            Some("A1:B2")
        );
    }
    let filled = book
        .set(CELL_A1, props! {Key::wire("value") => "title"})
        .unwrap();
    let clear = set(
        CELL_A1,
        Props::new()
            .with(Key::wire("merge"), "A1:B2")
            .with(Key::wire("clear"), true),
    );
    assert_eq!(
        filled.apply(clear).unwrap_err().code(),
        Code::UnsupportedProperty
    );
}

#[test]
fn merge_loss_notice_has_one_budget_for_all_ranges() {
    let book = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A1:B100", props! {Key::wire("value") => 1})
        .unwrap();
    let ranges = (1..=100)
        .map(|r| format!("A{r}:B{r}"))
        .collect::<Vec<_>>()
        .join(",");
    let changed = book
        .apply(set(SHEET, Props::new().with(Key::wire("merge"), ranges)))
        .unwrap();
    let [warning] = &*changed.value().warnings else {
        panic!("expected one warning")
    };
    let message = warning.message();
    assert!(message.len() < 1024, "{message}");
    assert!(
        message.contains("100 cells")
            && message.contains("96 more")
            && message.contains("B1")
            && !message.contains("B100"),
        "{message}"
    );
    assert_eq!(
        cell_property(changed.file(), "/Sheet1/A100", "merge").as_deref(),
        Some("A100:B100")
    );
}
