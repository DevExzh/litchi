//! A dump that comes near a limit still replays, and says what it left out.
use super::*;
use litchi_ops::{BatchMode, Key, NewNode};
use std::fmt::Write as _;

fn source(body: &str) -> File {
    let xml = format!(r#"<worksheet xmlns="{MAIN}">{body}</worksheet>"#);
    with_names(xml, "")
}

fn with_names(sheet: String, names: &str) -> File {
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let bytes = settings::modify(&blank, |parts| {
        parts.insert("xl/worksheets/sheet1.xml".into(), sheet);
        let book = parts.get_mut("xl/workbook.xml").unwrap();
        *book = book.replace("</sheets>", &format!("</sheets>{names}"));
    });
    open_bytes_owner(bytes, false)
}

/// Replay in the given mode, and return the worksheet and the warnings.
fn replay(file: &File, mode: BatchMode) -> (String, Vec<String>) {
    let dump = file.dump().unwrap();
    let blank = create(FileFormat::Xlsx).unwrap();
    let result = blank.batch(dump.items(), mode).unwrap();
    let bytes = result.file().to_bytes().unwrap();
    let sheet = String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    let warnings = dump.warnings().iter().map(|w| w.message().to_owned());
    (sheet, warnings.collect())
}

/// The number that a warning gives for `what`.
fn omitted(warnings: &[String], what: &str) -> usize {
    let start = format!("dump skipped XLSX {what} on /sheet[1] (");
    let found = warnings.iter().find_map(|w| w.strip_prefix(&start));
    found.map_or(0, |rest| rest.split_once(',').unwrap().0.parse().unwrap())
}

#[test]
fn notes_with_many_text_runs_are_left_out_as_far_as_needed() {
    const NOTES: usize = 60;
    let runs: Vec<_> = (0..10)
        .map(|i| serde_json::json!({"text": "a".repeat(5000), "bold": i % 2 == 1}))
        .collect();
    let runs = serde_json::Value::from(runs).to_string();
    let note = NewNode::wire("comment")
        .prop(Key::wire("ref"), "A1")
        .prop(Key::wire("author"), "A")
        .prop(Key::wire("runs"), runs);
    let file = create(FileFormat::Xlsx).unwrap();
    let bytes = file.add("/Sheet1", note).unwrap().file.to_bytes().unwrap();
    let bytes = settings::modify(&bytes, |parts| {
        let is_notes = |part: &&mut String| part.contains("<commentList>");
        let part = parts.values_mut().find(is_notes).unwrap();
        let start = part.find("<comment ").unwrap();
        let end = part.find("</commentList>").unwrap();
        let note = part[start..end].to_owned();
        let more = (2..=NOTES).map(|row| note.replace("\"A1\"", &format!("\"A{row}\"")));
        part.insert_str(end, &more.collect::<String>());
    });
    let file = open_bytes_owner(bytes, false);
    let dump = file.dump().unwrap();
    let kept = dump.items().iter().filter(|i| i.kind.is_some()).count();
    assert!((NOTES / 2..NOTES).contains(&kept), "{kept}");
    let warnings: Vec<_> = dump.warnings().iter().map(|w| w.message().into()).collect();
    assert_eq!(omitted(&warnings, "notes"), NOTES - kept);
    assert!(warnings.iter().any(|w| w.contains("first at /sheet[1]/A")));
    let blank = create(FileFormat::Xlsx).unwrap();
    let result = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    result.file().to_bytes().unwrap();
}

#[test]
fn row_bands_keep_what_can_be_published() {
    const ROWS: usize = 83_335;
    let mut xml = String::from(
        r#"<cols><col min="2" max="3" width="20" customWidth="1"/></cols><sheetData>"#,
    );
    for row in 1..=ROWS {
        write!(xml, r#"<row r="{row}" ht="18"/>"#).unwrap();
    }
    xml.push_str(r#"</sheetData><sheetProtection sheet="1"/>"#);
    let (sheet, warnings) = replay(&source(&xml), BatchMode::Atomic);
    let kept = sheet.matches(" ht=").count();
    assert!((82_900..ROWS).contains(&kept), "{kept}");
    assert_eq!(omitted(&warnings, "row layout"), ROWS - kept);
    assert!(warnings[0].contains(&format!("first at /sheet[1]/row[{}]", kept + 1)));
    assert!(sheet.contains("width=\"20\"") && sheet.contains("<sheetProtection"));
}

#[test]
fn names_that_formulas_need_are_kept_before_layout_at_the_item_limit() {
    for (cells, names) in [(9_995, 3), (9_997, 2), (9_998, 1)] {
        let mut xml = String::from(r#"<cols><col min="1" max="1" width="31"/></cols><sheetData>"#);
        for row in 1..=cells {
            let formula = if row == 1 { "<f>Tax_1+Tax_2</f>" } else { "" };
            write!(
                xml,
                r#"<row r="{row}"><c r="A{row}">{formula}<v>3</v></c></row>"#
            )
            .unwrap();
        }
        xml.push_str("</sheetData>");
        let xml = format!(r#"<worksheet xmlns="{MAIN}">{xml}</worksheet>"#);
        let file = with_names(
            xml,
            r#"<definedNames><definedName name="Free">0</definedName><definedName name="Tax_1">1</definedName><definedName name="Tax_2">2</definedName></definedNames>"#,
        );
        let dump = file.dump().unwrap();
        assert_eq!(dump.items().len(), 10_000);
        let kept = dump.items().iter().filter(|i| i.kind.is_some()).count();
        assert_eq!(kept, names, "{cells}");
        let (sheet, warnings) = replay(&file, BatchMode::Atomic);
        assert_eq!(sheet.matches("<c ").count(), cells);
        assert_eq!(sheet.contains("width=\"31\""), cells == 9_995);
        let gap = |w: &String| w.contains("A1 depends on omitted name Tax_2");
        assert_eq!(warnings.iter().any(gap), names == 1, "{warnings:?}");
    }
}

#[test]
fn cells_over_the_item_limit_are_counted() {
    let mut xml = String::from("<sheetData>");
    for row in 1..=10_002 {
        write!(xml, r#"<row r="{row}"><c r="A{row}"><v>3</v></c></row>"#).unwrap();
    }
    xml.push_str("</sheetData>");
    let (sheet, warnings) = replay(&source(&xml), BatchMode::Atomic);
    assert_eq!(sheet.matches("<c ").count(), 9_999);
    assert_eq!(
        warnings,
        ["dump skipped XLSX cells on /sheet[1] (3, first at /sheet[1]/A10000)"]
    );
}

#[test]
fn page_breaks_that_cannot_be_read_are_still_reported() {
    let mut xml = String::from(r#"<sheetData/><rowBreaks count="1023" manualBreakCount="1023">"#);
    for row in 1..=1023 {
        write!(xml, r#"<brk id="{row}" max="16383" man="1"/>"#).unwrap();
    }
    xml.push_str("</rowBreaks>");
    let (_, warnings) = replay(&source(&xml), BatchMode::Atomic);
    assert_eq!(warnings, ["dump skipped XLSX page breaks on /sheet[1]"]);
    let setup = r#"<sheetData/><pageSetup orientation="landscape"/>"#;
    let xml = xml.replace("<sheetData/>", setup);
    let (_, warnings) = replay(&source(&xml), BatchMode::Atomic);
    assert_eq!(warnings.len(), 2, "{warnings:?}");
    assert!(warnings[1].contains("page setup"));
}

#[test]
fn cached_errors_of_external_formulas_stay_errors() {
    let xml = r##"<sheetData><row r="1"><c r="A1" t="e"><f>[1]Sheet1!A1</f><v>#NAME?</v></c><c r="B1" t="str"><f>[1]Sheet1!A2</f><v>#NAME?</v></c></row></sheetData>"##;
    let (sheet, _) = replay(&source(xml), BatchMode::Atomic);
    assert_eq!(sheet.matches(r#"t="e""#).count(), 1, "{sheet}");
    assert!(!sheet.contains("<f"));
}

#[test]
fn a_new_sheet_name_keeps_its_place_before_the_layout() {
    let file = create(FileFormat::Xlsx).unwrap();
    let file = file
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Later"))
        .unwrap()
        .file;
    let width = props! {Key::wire("width")=>20};
    let file = file.set("/Later/col[B]", width).unwrap();
    let dump = file.dump().unwrap();
    let paths: Vec<_> = dump.items().iter().map(|i| i.path.as_deref()).collect();
    assert_eq!(paths[2..], [None, Some("/sheet[2]/col[B]")]);
}

#[test]
fn best_effort_takes_many_plain_cells_and_fails_only_the_invalid_one() {
    let mut items: Vec<_> = (1..=3000)
        .map(|row| {
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some(format!("/Sheet1/A{row}").into());
            item.props = Some(litchi_ops::Props::new().with(Key::wire("value"), row));
            item
        })
        .collect();
    items[1500].path = Some("/Missing/A1".into());
    let blank = create(FileFormat::Xlsx).unwrap();
    let result = blank.batch(&items, BatchMode::BestEffort).unwrap();
    let failed = |item: &litchi_ops::ItemResult| matches!(item, litchi_ops::ItemResult::Failed(_));
    let at: Vec<_> = (0..items.len())
        .filter(|&i| failed(&result.value()[i]))
        .collect();
    assert_eq!(at, [1500]);
    let bytes = result.file().to_bytes().unwrap();
    let sheet = String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert_eq!(sheet.matches("<c ").count(), 2999);
}
