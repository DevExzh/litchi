//! Snapshots of XLS, XLSX and XLSB workbooks, read with each format's own
//! leaf crate.
//!
//! [`book`] extracts a [`Book`]: sheet names, visibility, cell values and
//! normalized formula text, merged ranges and defined names. [`snapshot`]
//! flattens it into the shared [`Snapshot`] blocks (sheet names and cell
//! values). [`Book::differences`] lists disagreements as text, so oracle
//! tests can keep per-fixture tables of expected differences.

use std::collections::{BTreeMap, BTreeSet};

use litchi_convert::FileFormat;
use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait as _, Worksheet as _};

use super::{Block, Snapshot};

/// One cell of a [`Book`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct CellSnap {
    /// The value (for a formula, its cached result) as text, `""` blank.
    pub(crate) value: String,
    /// The normalized formula text, for a formula cell.
    pub(crate) formula: Option<String>,
}

/// One sheet of a [`Book`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct SheetSnap {
    pub(crate) name: String,
    pub(crate) visibility: &'static str,
    pub(crate) cells: BTreeMap<(u32, u32), CellSnap>,
    pub(crate) merges: BTreeSet<(u32, u32, u32, u32)>,
}

/// The comparable content of a workbook.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct Book {
    pub(crate) sheets: Vec<SheetSnap>,
    /// `(name, scope sheet, normalized formula)`.
    pub(crate) names: BTreeSet<(String, Option<usize>, String)>,
    pub(crate) date1904: bool,
}

impl Book {
    /// Every disagreement between `self` (left) and `other` (right), one
    /// line each.
    pub(crate) fn differences(&self, other: &Self) -> Vec<String> {
        let mut out = Vec::new();
        if self.date1904 != other.date1904 {
            out.push(format!("date1904: {} != {}", self.date1904, other.date1904));
        }
        let left: Vec<&str> = self
            .sheets
            .iter()
            .map(|sheet| sheet.name.as_str())
            .collect();
        let right: Vec<&str> = other
            .sheets
            .iter()
            .map(|sheet| sheet.name.as_str())
            .collect();
        if left != right {
            out.push(format!("sheets: {left:?} != {right:?}"));
        }
        for sheet in &self.sheets {
            let Some(twin) = other.sheets.iter().find(|twin| twin.name == sheet.name) else {
                continue;
            };
            let name = &sheet.name;
            if sheet.visibility != twin.visibility {
                out.push(format!(
                    "{name}: visibility {} != {}",
                    sheet.visibility, twin.visibility
                ));
            }
            for (key, cell) in &sheet.cells {
                match twin.cells.get(key) {
                    None => out.push(format!("{name}!{}: only left {cell:?}", a1(*key))),
                    Some(right) if right != cell => {
                        if right.value != cell.value {
                            out.push(format!(
                                "{name}!{}: value {:?} != {:?}",
                                a1(*key),
                                cell.value,
                                right.value
                            ));
                        }
                        if right.formula != cell.formula {
                            out.push(format!(
                                "{name}!{}: formula {:?} != {:?}",
                                a1(*key),
                                cell.formula,
                                right.formula
                            ));
                        }
                    },
                    Some(_) => {},
                }
            }
            for (key, cell) in &twin.cells {
                if !sheet.cells.contains_key(key) {
                    out.push(format!("{name}!{}: only right {cell:?}", a1(*key)));
                }
            }
            for merge in sheet.merges.symmetric_difference(&twin.merges) {
                let side = if sheet.merges.contains(merge) {
                    "left"
                } else {
                    "right"
                };
                out.push(format!("{name}: merge {merge:?} only {side}"));
            }
        }
        for name in self.names.symmetric_difference(&other.names) {
            let side = if self.names.contains(name) {
                "left"
            } else {
                "right"
            };
            out.push(format!("name {name:?} only {side}"));
        }
        out
    }

    /// Panics listing the differences not matched by any of `expected`
    /// (substrings of the difference lines).
    #[track_caller]
    pub(crate) fn assert_matches(&self, other: &Self, expected: &[&str], context: &str) {
        let unexpected: Vec<String> = self
            .differences(other)
            .into_iter()
            .filter(|line| !expected.iter().any(|pattern| line.contains(pattern)))
            .collect();
        assert!(
            unexpected.is_empty(),
            "{context}: {} unexpected difference(s)\n{}",
            unexpected.len(),
            unexpected.join("\n")
        );
    }
}

fn a1((row, column): (u32, u32)) -> String {
    let mut letters = Vec::new();
    let mut value = column + 1;
    while value > 0 {
        letters.push(char::from(b'A' + u8::try_from((value - 1) % 26).unwrap()));
        value = (value - 1) / 26;
    }
    format!("{}{}", letters.iter().rev().collect::<String>(), row + 1)
}

/// Normalizes formula text for comparison: drops the leading `=`,
/// whitespace, sheet-name quotes and grouping parentheses (the BIFF
/// renderers add parentheses around every operation), and upper-cases
/// everything outside string literals.
pub(crate) fn normalize_formula(text: &str) -> String {
    let text = text.trim().strip_prefix('=').unwrap_or(text.trim());
    let mut out = String::new();
    let mut in_string = false;
    let mut parens: Vec<bool> = Vec::new();
    let mut previous: Option<char> = None;
    for c in text.chars() {
        if in_string {
            out.push(c);
            if c == '"' {
                in_string = false;
            }
            continue;
        }
        match c {
            '"' => {
                in_string = true;
                out.push(c);
            },
            '\'' => {},
            c if c.is_whitespace() => {},
            '(' => {
                let call = previous.is_some_and(|p| p.is_alphanumeric() || p == '.' || p == '_');
                parens.push(call);
                if call {
                    out.push(c);
                }
            },
            ')' => {
                if parens.pop().unwrap_or(true) {
                    out.push(c);
                }
            },
            c => out.extend(c.to_uppercase()),
        }
        previous = Some(c);
    }
    whole_lines(&out)
}

/// Rewrites references spanning every row (`$A$1:$A$65536`) or every
/// column (`$A$1:$IV$1`, `$A$1:$XFD$1`) of either grid as whole-column
/// (`$A:$A`) or whole-row (`$1:$1`) references.
fn whole_lines(text: &str) -> String {
    let chars: Vec<char> = text.chars().collect();
    let mut out = String::new();
    let mut index = 0;
    while index < chars.len() {
        if let Some((replacement, length)) = area_at(&chars[index..])
            && (index == 0 || !chars[index - 1].is_alphanumeric())
        {
            out.push_str(&replacement);
            index += length;
        } else {
            out.push(chars[index]);
            index += 1;
        }
    }
    out
}

fn cell_at(chars: &[char]) -> Option<(String, String, String, String, usize)> {
    let mut index = 0;
    let column_dollar = if chars.first() == Some(&'$') {
        index += 1;
        "$"
    } else {
        ""
    };
    let start = index;
    while chars.get(index).is_some_and(char::is_ascii_uppercase) {
        index += 1;
    }
    if index == start || index - start > 3 {
        return None;
    }
    let column: String = chars[start..index].iter().collect();
    let row_dollar = if chars.get(index) == Some(&'$') {
        index += 1;
        "$"
    } else {
        ""
    };
    let start = index;
    while chars.get(index).is_some_and(char::is_ascii_digit) {
        index += 1;
    }
    if index == start {
        return None;
    }
    let row: String = chars[start..index].iter().collect();
    Some((
        column_dollar.to_owned(),
        column,
        row_dollar.to_owned(),
        row,
        index,
    ))
}

fn area_at(chars: &[char]) -> Option<(String, usize)> {
    let (first_cd, first_column, first_rd, first_row, first_length) = cell_at(chars)?;
    if chars.get(first_length) != Some(&':') {
        return None;
    }
    let (last_cd, last_column, last_rd, last_row, last_length) =
        cell_at(&chars[first_length + 1..])?;
    let length = first_length + 1 + last_length;
    if chars.get(length).is_some_and(|c| c.is_alphanumeric()) {
        return None;
    }
    if first_row == "1" && (last_row == "65536" || last_row == "1048576") {
        return Some((
            format!("{first_cd}{first_column}:{last_cd}{last_column}"),
            length,
        ));
    }
    if first_column == "A" && (last_column == "IV" || last_column == "XFD") {
        return Some((format!("{first_rd}{first_row}:{last_rd}{last_row}"), length));
    }
    None
}

fn number(value: f64) -> String {
    format!("{value}")
}

fn core_value(value: &CellValue) -> String {
    match value {
        CellValue::Empty => String::new(),
        CellValue::Bool(flag) => if *flag { "TRUE" } else { "FALSE" }.to_owned(),
        CellValue::Int(integer) => number(*integer as f64),
        CellValue::Float(value) | CellValue::DateTime(value) => number(*value),
        CellValue::String(text) => format!("s:{text}"),
        CellValue::Error(error) => error.clone(),
        CellValue::Formula { cached_value, .. } => {
            cached_value.as_deref().map(core_value).unwrap_or_default()
        },
    }
}

/// The comparable content of an XLS, XLSX or XLSB workbook.
pub(crate) fn book(bytes: &[u8], format: FileFormat) -> Book {
    match format {
        FileFormat::Xls => xls(bytes),
        FileFormat::Xlsx => xlsx(bytes),
        FileFormat::Xlsb => xlsb(bytes),
        other => panic!("{other:?} is not a spreadsheet format"),
    }
}

/// The snapshot of an XLS, XLSX or XLSB workbook.
pub(crate) fn snapshot(bytes: &[u8], format: FileFormat) -> Snapshot {
    let book = book(bytes, format);
    let mut blocks = Vec::new();
    for sheet in book.sheets {
        blocks.push(Block::Sheet(sheet.name));
        for ((row, column), cell) in sheet.cells {
            if cell.value.is_empty() {
                continue;
            }
            blocks.push(Block::Cell {
                row,
                column,
                value: cell.value,
            });
        }
    }
    Snapshot { blocks }
}

/// The displayed form of a cell value shared by every spreadsheet format;
/// `None` for an empty cell.
pub(crate) fn display(value: &CellValue) -> Option<String> {
    let text = core_value(value);
    (!text.is_empty()).then_some(text)
}

fn xls(bytes: &[u8]) -> Book {
    let package = litchi_xls::Package::from_bytes(bytes).expect("XLS opens");
    let reader = package.reader_ref().expect("XLS reader");
    let mut book = Book {
        date1904: matches!(reader.date_system(), litchi_xls::DateSystem::Excel1904),
        ..Book::default()
    };
    for tab in reader.sheets() {
        let mut sheet = SheetSnap {
            name: tab.name().to_owned(),
            visibility: match tab.visibility() {
                litchi_xls::SheetVisibility::Visible => "visible",
                litchi_xls::SheetVisibility::Hidden => "hidden",
                litchi_xls::SheetVisibility::VeryHidden => "veryHidden",
            },
            ..SheetSnap::default()
        };
        if let Some(index) = tab.parsed_worksheet_index()
            && let Ok(worksheet) = reader.xls_worksheet(index)
        {
            for cell in worksheet.stored_cells() {
                let anchor = cell.array_formula().map(|array| {
                    let first = array.range().first();
                    (u32::from(first.row()), u32::from(first.col()))
                });
                let formula = match anchor {
                    Some(anchor) if anchor != (cell.row(), cell.column()) => None,
                    _ => cell.formula().map(normalize_formula),
                };
                let value = core_value(cell.value());
                if value.is_empty() && formula.is_none() {
                    continue;
                }
                sheet
                    .cells
                    .insert((cell.row(), cell.column()), CellSnap { value, formula });
            }
            for merge in worksheet.merged_cells() {
                sheet.merges.insert((
                    u32::from(merge.first_row),
                    u32::from(merge.first_col),
                    u32::from(merge.last_row),
                    u32::from(merge.last_col),
                ));
            }
        }
        book.sheets.push(sheet);
    }
    for name in reader.defined_names() {
        let display = match name.kind {
            litchi_xls::DefinedNameKind::BuiltIn(builtin) => format!("{builtin:?}"),
            litchi_xls::DefinedNameKind::User => name.name.clone(),
        };
        if display.starts_with("_xlfn.") {
            continue;
        }
        let scope = match name.scope {
            litchi_xls::NameScope::Workbook => None,
            litchi_xls::NameScope::Worksheet(sheet) => Some(sheet),
        };
        book.names.insert((
            canonical_name(&display),
            scope,
            name.formula
                .as_deref()
                .map(normalize_formula)
                .unwrap_or_default(),
        ));
    }
    book
}

/// Built-in names compare by their bare name.
fn canonical_name(name: &str) -> String {
    let bare = name.strip_prefix("_xlnm.").unwrap_or(name);
    match bare.to_ascii_lowercase().replace('_', "").as_str() {
        "printarea" => "PrintArea".to_owned(),
        "printtitles" => "PrintTitles".to_owned(),
        "filterdatabase" => "FilterDatabase".to_owned(),
        "criteria" => "Criteria".to_owned(),
        "extract" => "Extract".to_owned(),
        "database" => "Database".to_owned(),
        "consolidatearea" => "ConsolidateArea".to_owned(),
        "sheettitle" => "SheetTitle".to_owned(),
        _ => bare.to_owned(),
    }
}

fn xlsx_value(value: &litchi_xlsx::Value) -> String {
    match value {
        litchi_xlsx::Value::Bool(flag) => if *flag { "TRUE" } else { "FALSE" }.to_owned(),
        litchi_xlsx::Value::Number(number) => number.as_f64().map(self::number).unwrap_or_default(),
        litchi_xlsx::Value::Text(text) => format!("s:{}", text.as_str()),
        litchi_xlsx::Value::Date(date) => format!("d:{}", date.as_str()),
        litchi_xlsx::Value::Error(error) => xlsx_error(error),
        other => format!("{other:?}"),
    }
}

fn xlsx_error(error: &litchi_xlsx::ErrorValue) -> String {
    use litchi_xlsx::ErrorValue as E;
    match error {
        E::Null => "#NULL!",
        E::DivZero => "#DIV/0!",
        E::Value => "#VALUE!",
        E::Ref => "#REF!",
        E::Name => "#NAME?",
        E::Num => "#NUM!",
        E::NotAvailable => "#N/A",
        E::GettingData => "#GETTING_DATA",
        E::Spill => "#SPILL!",
        E::Calc => "#CALC!",
        other => return format!("{other:?}"),
    }
    .to_owned()
}

fn xlsx(bytes: &[u8]) -> Book {
    let package = litchi_xlsx::Package::from_bytes(bytes).expect("XLSX opens");
    let workbook = package.workbook();
    let mut book = Book {
        date1904: workbook.date_system() == litchi_xlsx::DateSystem::Excel1904,
        ..Book::default()
    };
    for worksheet in workbook.sheets() {
        let mut sheet = SheetSnap {
            name: worksheet.name().to_owned(),
            visibility: match worksheet.visibility() {
                litchi_xlsx::Visibility::Hidden => "hidden",
                litchi_xlsx::Visibility::VeryHidden => "veryHidden",
                _ => "visible",
            },
            ..SheetSnap::default()
        };
        if let Ok(Some(extent)) = worksheet.stored_extent() {
            for (at, cell) in worksheet.cells(extent).expect("XLSX cells") {
                let key = (at.row().get(), at.column().get());
                let snap = match cell {
                    litchi_xlsx::Cell::Value(value) => CellSnap {
                        value: xlsx_value(value),
                        formula: None,
                    },
                    litchi_xlsx::Cell::Formula(formula) => CellSnap {
                        value: formula
                            .cached()
                            .map(|cache| xlsx_value(cache.value()))
                            .unwrap_or_default(),
                        formula: Some(normalize_formula(formula.text())),
                    },
                    _ => continue,
                };
                sheet.cells.insert(key, snap);
            }
        }
        if let Ok(merges) = worksheet.merges() {
            for merge in merges {
                let start = merge.start();
                let (end_row, end_column) = merge.end();
                sheet.merges.insert((
                    start.row().get(),
                    start.column().get(),
                    end_row - 1,
                    end_column - 1,
                ));
            }
        }
        book.sheets.push(sheet);
    }
    for name in workbook.defined_names() {
        if name.name.starts_with("_xlfn.") {
            continue;
        }
        book.names.insert((
            canonical_name(&name.name),
            name.local_sheet_id.map(|sheet| sheet as usize),
            normalize_formula(&name.reference),
        ));
    }
    book
}

fn xlsb(bytes: &[u8]) -> Book {
    let workbook = litchi_xlsb::workbook::Workbook::new(std::io::Cursor::new(bytes.to_vec()))
        .expect("XLSB opens");
    let mut book = Book {
        date1904: workbook.is_1904_date_system(),
        ..Book::default()
    };
    for tab in workbook.sheets() {
        let mut sheet = SheetSnap {
            name: tab.name().to_owned(),
            visibility: match tab.state() {
                litchi_xlsb::sheet::State::Hidden => "hidden",
                litchi_xlsb::sheet::State::VeryHidden => "veryHidden",
                _ => "visible",
            },
            ..SheetSnap::default()
        };
        let Some(grid) = tab
            .worksheet_position()
            .and_then(|_| workbook.grid(tab.position().get()).ok().flatten())
        else {
            book.sheets.push(sheet);
            continue;
        };
        let worksheet = grid.worksheet();
        for cell in worksheet.cells() {
            let Ok(cell) = cell else { continue };
            let (formula, value) = match cell.value() {
                CellValue::Formula {
                    formula,
                    cached_value,
                    is_array,
                    array_range,
                } => {
                    let anchor_only = !is_array
                        || array_range.as_deref().is_none_or(|range| {
                            range
                                .split(':')
                                .next()
                                .is_some_and(|first| first.eq_ignore_ascii_case(&cell.coordinate()))
                        });
                    (
                        anchor_only.then(|| normalize_formula(formula)),
                        cached_value.as_deref().map(core_value).unwrap_or_default(),
                    )
                },
                other => (None, core_value(other)),
            };
            if value.is_empty() && formula.is_none() {
                continue;
            }
            sheet.cells.insert(
                (cell.row() - 1, cell.column() - 1),
                CellSnap { value, formula },
            );
        }
        for merge in worksheet.merged_cells() {
            sheet.merges.insert((
                merge.row_first,
                merge.col_first,
                merge.row_last,
                merge.col_last,
            ));
        }
        book.sheets.push(sheet);
    }
    if let Ok(entries) = workbook.defined_name_entries() {
        for entry in entries {
            if entry.name.starts_with("_xlfn.") {
                continue;
            }
            book.names.insert((
                canonical_name(&entry.name),
                entry.scope,
                entry
                    .formula
                    .as_deref()
                    .map(normalize_formula)
                    .unwrap_or_default(),
            ));
        }
    }
    book
}
