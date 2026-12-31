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
fn wide_column_bands_count_by_their_columns() {
    // Each full width of bands costs about 4.9 MB. A run of individual
    // columns releases the preceding sheet's superseded snapshots.
    for (cases, columns) in [
        (
            [(51, true), (52, true)],
            &[
                (1, 1, 30),
                (2, 2, 12),
                (3, 3, 14),
                (4, 4, 9),
                (5, 16_384, 0),
            ][..],
        ),
        (
            [(51, true), (52, false)],
            &[
                (1, 2, 30),
                (3, 4, 12),
                (5, 6, 14),
                (7, 8, 9),
                (9, 16_384, 0),
            ],
        ),
        ([(54, true), (55, false)], &[(1, 2, 12), (3, 16_384, 20)]),
        ([(55, true), (56, false)], &[(1, 16_384, 20)]),
    ] {
        let mut xml = format!(r#"<worksheet xmlns="{MAIN}"><cols>"#);
        for (min, max, width) in columns {
            let hidden = if *width == 0 { r#" hidden="1""# } else { "" };
            write!(
                xml,
                r#"<col min="{min}" max="{max}" width="{width}"{hidden} customWidth="1"/>"#
            )
            .unwrap();
        }
        xml.push_str(
            r#"</cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#,
        );
        for (sheets, complete) in cases {
            let blank = create(FileFormat::Xlsx).unwrap();
            let more = (1..sheets).map(|_| {
                let mut item = litchi_ops::BatchItem::new("add");
                item.parent = Some("/".into());
                item.kind = Some("sheet".into());
                item
            });
            let book = blank.batch(more, BatchMode::Atomic).unwrap();
            let bytes = settings::modify(&book.file().to_bytes().unwrap(), |parts| {
                let sheets = parts.iter_mut();
                for (_, part) in sheets.filter(|(name, _)| name.starts_with("xl/worksheets/")) {
                    part.clone_from(&xml);
                }
            });
            let dump = open_bytes_owner(bytes, false).dump().unwrap();
            let props = dump.items().iter().filter_map(|item| item.props.as_ref());
            let widths = props.filter(|props| props.get(Key::wire("width")).is_some());
            let kept = widths.count();
            let all = sheets * columns.len();
            if complete {
                assert_eq!((kept, dump.warnings().len()), (all, 0), "{sheets}");
            } else {
                assert!((all * 4 / 5..all).contains(&kept), "{sheets}: {kept}");
                let warnings = dump.warnings().iter();
                let text = |w: &litchi_ops::Error| w.message().contains("column layout on /sheet[");
                assert!(warnings.clone().count() > 0 && warnings.clone().all(text));
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = blank.batch(dump.items(), mode).unwrap();
                let failed =
                    |r: &litchi_ops::ItemResult| matches!(r, litchi_ops::ItemResult::Failed(_));
                assert!(!result.value().iter().any(failed), "{sheets} {mode:?}");
                result.file().to_bytes().unwrap();
            }
        }
    }
}

#[test]
fn notes_that_do_not_fit_are_the_last_by_row() {
    let text = "n".repeat(32_000);
    let blank = create(FileFormat::Xlsx).unwrap();
    let note = NewNode::wire("comment")
        .prop(Key::wire("ref"), "A1")
        .prop(Key::wire("author"), "A")
        .prop(Key::wire("text"), text);
    let bytes = blank.add("/Sheet1", note).unwrap().file.to_bytes().unwrap();
    let bytes = settings::modify(&bytes, |parts| {
        let is_notes = |part: &&mut String| part.contains("<commentList>");
        let part = parts.values_mut().find(is_notes).unwrap();
        let start = part.find("<comment ").unwrap();
        let end = part.find("</commentList>").unwrap();
        let note = part[start..end].to_owned();
        let more = (2..=121).map(|row| note.replace("\"A1\"", &format!("\"A{row}\"")));
        part.insert_str(end, &more.collect::<String>());
    });
    let dump = open_bytes_owner(bytes, false).dump().unwrap();
    let refs = dump
        .items()
        .iter()
        .filter(|i| i.kind.as_deref() == Some("comment"));
    let refs = refs.filter_map(|i| i.props.as_ref()?.get(Key::wire("ref"))?.as_text());
    let refs: Vec<_> = refs.map(str::to_owned).collect();
    assert!((30..121).contains(&refs.len()), "{}", refs.len());
    assert!((1..).zip(&refs).all(|(row, at)| *at == format!("A{row}")));
    let first = format!(
        "({}, first at /sheet[1]/A{})",
        121 - refs.len(),
        refs.len() + 1
    );
    let mut warnings = dump.warnings().iter();
    assert!(
        warnings.any(|w| w.message().contains("XLSX notes on") && w.message().contains(&first))
    );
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
    for cells in [9_995, 9_997, 9_998] {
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
        assert!(dump.items().len() <= 10_000);
        let kept = dump
            .items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("namedrange"))
            .count();
        assert_eq!(kept, 3, "{cells}");
        let (sheet, warnings) = replay(&file, BatchMode::Atomic);
        assert_eq!(sheet.matches("<c ").count(), cells);
        assert!(sheet.contains("width=\"31\""));
        let gap = |w: &String| w.contains("A1 depends on omitted name Tax_2");
        assert!(!warnings.iter().any(gap), "{warnings:?}");
    }
}

#[test]
fn cells_over_the_item_limit_are_packed_without_loss() {
    let mut xml = String::from("<sheetData>");
    for row in 1..=10_002 {
        write!(xml, r#"<row r="{row}"><c r="A{row}"><v>3</v></c></row>"#).unwrap();
    }
    xml.push_str("</sheetData>");
    let (sheet, warnings) = replay(&source(&xml), BatchMode::Atomic);
    assert_eq!(sheet.matches("<c ").count(), 10_002);
    assert!(warnings.is_empty(), "{warnings:?}");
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

fn many_tabs(count: usize, sheet: impl Fn(usize) -> String) -> File {
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let data = settings::modify(&blank, |parts| {
        let styles = parts.get_mut("xl/styles.xml").unwrap();
        *styles=styles.replace(r#"<cellXfs count="1">"#,r#"<cellXfs count="2">"#).replace("</cellXfs>",r#"<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>"#);
        for i in 1..=count {
            let body = sheet(i);
            parts.insert(
                format!("xl/worksheets/sheet{i}.xml"),
                format!(r#"<worksheet xmlns="{MAIN}">{body}</worksheet>"#),
            );
            if i == 1 {
                continue;
            }
            for (path, end, tag) in [
                (
                    "xl/workbook.xml",
                    "</sheets>",
                    format!(
                        r#"<sheet name="T{i}" sheetId="{i}" r:id="rId{}"/>"#,
                        100 + i
                    ),
                ),
                (
                    "xl/_rels/workbook.xml.rels",
                    "</Relationships>",
                    format!(
                        r#"<Relationship Id="rId{}" Type="{REL}/worksheet" Target="worksheets/sheet{i}.xml"/>"#,
                        100 + i
                    ),
                ),
                (
                    "[Content_Types].xml",
                    "</Types>",
                    format!(
                        r#"<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
                    ),
                ),
            ] {
                let text = parts.get_mut(path).unwrap();
                text.insert_str(text.find(end).unwrap(), &tag);
            }
        }
    });
    open_bytes_owner(data, false)
}

#[test]
fn atomic_scalar_replay_keeps_every_sheets_number_format() {
    let file = many_tabs(180, |i| {
        let mut xml = String::new();
        if i % 20 == 0 {
            xml.push_str("<cols>");
            for j in 1..=5 {
                write!(
                    xml,
                    r#"<col min="{j}" max="{j}" width="{}" customWidth="1"/>"#,
                    j + 9
                )
                .unwrap();
            }
            xml.push_str("</cols>");
        }
        xml.push_str("<sheetData>");
        for j in 1..=30 {
            let style = if j == 1 { r#" s="1""# } else { "" };
            write!(
                xml,
                r#"<row r="{j}"><c r="A{j}"{style}><v>{}</v></c></row>"#,
                i * j
            )
            .unwrap();
        }
        xml.push_str("</sheetData>");
        if i % 2 == 0 {
            xml.push_str(r#"<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="A1"><formula1>0</formula1></dataValidation></dataValidations>"#);
        }
        xml
    });
    let dump = file.dump().unwrap();
    let result = create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let bytes = result.file().to_bytes().unwrap();
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    for i in 1..=180 {
        let mut text = String::new();
        archive
            .by_name(&format!("xl/worksheets/sheet{i}.xml"))
            .unwrap()
            .read_to_string(&mut text)
            .unwrap();
        assert_eq!(text.matches("<c ").count(), 30, "sheet {i}");
        assert!(text.contains(r#"r="A1" s=""#), "missing style on sheet {i}");
    }
}

#[test]
fn hyperlink_pressure_never_empties_the_grid() {
    let book = many_tabs(250, |i| {
        let mut xml = String::from("<sheetData>");
        for j in 1..=3 {
            write!(xml, r#"<row r="{j}"><c r="A{j}"><v>{i}</v></c></row>"#).unwrap();
        }
        xml.push_str("</sheetData>");
        if i % 30 == 0 {
            xml.push_str("<hyperlinks>");
            for j in 1..=60 {
                write!(
                    xml,
                    r#"<hyperlink ref="H{j}" location="Sheet1!A{j}" display="d"/>"#
                )
                .unwrap();
            }
            xml.push_str("</hyperlinks>");
        }
        xml
    });
    let dump = book.dump().unwrap();
    let links = dump
        .items()
        .iter()
        .filter(|i| i.kind.as_deref() == Some("hyperlink"))
        .count();
    let dropped: usize = dump
        .warnings()
        .iter()
        .filter(|w| w.message().contains("XLSX hyperlinks on"))
        .map(|w| {
            w.message()
                .split_once(" (")
                .unwrap()
                .1
                .split_once(',')
                .unwrap()
                .0
                .parse::<usize>()
                .unwrap()
        })
        .sum();
    assert_eq!(links + dropped, 8 * 60);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(
            result
                .value()
                .iter()
                .all(|i| !matches!(i, litchi_ops::ItemResult::Failed(_)))
        );
        let xml = String::from_utf8(member(
            &result.file().to_bytes().unwrap(),
            "xl/worksheets/sheet1.xml",
        ))
        .unwrap();
        assert!(xml.contains("<v>1</v>"));
    }
}
