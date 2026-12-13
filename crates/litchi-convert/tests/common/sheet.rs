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
    /// Non-default cell styles: number format, bold, italic, fill.
    pub(crate) styles: BTreeMap<(u32, u32), String>,
    /// Notes, hyperlinks, validations, conditional formats and the filter,
    /// one normalized line each.
    pub(crate) features: BTreeSet<String>,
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
            for (key, style) in &sheet.styles {
                let other = twin.styles.get(key).map_or("default", String::as_str);
                if other != style {
                    out.push(format!("{name}!{}: style {style:?} != {other:?}", a1(*key)));
                }
            }
            for (key, style) in &twin.styles {
                if !sheet.styles.contains_key(key) {
                    out.push(format!(
                        "{name}!{}: style \"default\" != {style:?}",
                        a1(*key)
                    ));
                }
            }
            for feature in sheet.features.symmetric_difference(&twin.features) {
                let side = if sheet.features.contains(feature) {
                    "left"
                } else {
                    "right"
                };
                out.push(format!("{name}: {feature} only {side}"));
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
            for cell in worksheet.stored_cells() {
                if !sheet.cells.contains_key(&(cell.row(), cell.column())) {
                    continue;
                }
                if let Some(xf) = reader.effective_extended_format(cell.xf_index()) {
                    let id = xf.number_format_id();
                    let code = reader
                        .formatting()
                        .number_format(id)
                        .map(|format| format.code().to_owned());
                    let font = reader.font(xf.font_index());
                    let fill = !matches!(xf.fill().pattern(), litchi_xls::FillPattern::None);
                    if let Some(signature) = style_signature(
                        &format_key(u32::from(id), code.as_deref()),
                        font.is_some_and(litchi_xls::Font::is_bold),
                        font.is_some_and(litchi_xls::Font::is_italic),
                        fill,
                    ) {
                        sheet.styles.insert((cell.row(), cell.column()), signature);
                    }
                }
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
        let formats = tab
            .parsed_worksheet_index()
            .and_then(|index| reader.xls_worksheet(index).ok())
            .map(|sheet| sheet.visual_rules(reader))
            .unwrap_or_default();
        xls_features(&package, book.sheets.len(), &mut sheet, formats);
        if let Some(worksheet) = tab
            .parsed_worksheet_index()
            .and_then(|index| reader.xls_worksheet(index).ok())
            && let Some(setup) = worksheet.page_setup()
        {
            page_lines(Some(setup.header()), Some(setup.footer()), &mut sheet);
        }
        book.sheets.push(sheet);
    }
    for name in reader.defined_names() {
        let display = match name.kind {
            litchi_xls::DefinedNameKind::BuiltIn(builtin) => format!("{builtin:?}"),
            litchi_xls::DefinedNameKind::User => name.name.clone(),
        };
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
        _ => name.to_owned(),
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
                if let Ok(Some(style)) = worksheet.style(at)
                    && let Ok(format) = style.format()
                {
                    let number = format.number_format();
                    let id = litchi_xlsx::style::cell_format::raw::number_format_id(&number);
                    let font = format.font();
                    let fill = matches!(
                        format.fill(),
                        Some(litchi_xlsx::style::cell_format::Fill::Pattern(pattern))
                            if !matches!(pattern.pattern(), None | Some(litchi_xlsx::style::cell_format::Pattern::None))
                    ) || matches!(
                        format.fill(),
                        Some(litchi_xlsx::style::cell_format::Fill::Gradient(_))
                    );
                    if let Some(signature) = style_signature(
                        &format_key(id, number.code()),
                        font.and_then(|font| font.bold()).unwrap_or(false),
                        font.and_then(|font| font.italic()).unwrap_or(false),
                        fill,
                    ) {
                        sheet.styles.insert(key, signature);
                    }
                }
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
        xlsx_features(&worksheet, &mut sheet);
        book.sheets.push(sheet);
    }
    for name in workbook.defined_names() {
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
    for entry in workbook
        .defined_name_entries()
        .expect("XLSB defined names read")
    {
        // Like BIFF8's defined_names() above, compare workbook declarations.
        // Excel's binary LET parameter slots are inline formula identifiers in XLSX.
        if entry.formula_binding {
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
    book
}

/// A style signature; `None` for the default look.
fn style_signature(format: &str, bold: bool, italic: bool, fill: bool) -> Option<String> {
    let mut parts = Vec::new();
    if !format.is_empty() && format != "0" && !format.eq_ignore_ascii_case("General") {
        parts.push(format!("fmt={format}"));
    }
    if bold {
        parts.push("bold".to_owned());
    }
    if italic {
        parts.push("italic".to_owned());
    }
    if fill {
        parts.push("fill".to_owned());
    }
    (!parts.is_empty()).then(|| parts.join(","))
}

/// A number format as compared: the id of a built-in format, the code of
/// a custom one.
fn format_key(id: u32, code: Option<&str>) -> String {
    if id < 164 {
        id.to_string()
    } else {
        code.unwrap_or_default().to_owned()
    }
}

fn sqref(ranges: impl Iterator<Item = (u32, u32, u32, u32)>) -> String {
    let mut texts: Vec<String> = ranges
        .map(|(first_row, first_column, last_row, last_column)| {
            if (first_row, first_column) == (last_row, last_column) {
                a1((first_row, first_column))
            } else {
                format!(
                    "{}:{}",
                    a1((first_row, first_column)),
                    a1((last_row, last_column))
                )
            }
        })
        .collect();
    texts.sort();
    texts.join(" ")
}

fn parse_sqref(text: &str) -> String {
    let cells = |cell: &str| -> Option<(u32, u32)> {
        let cell = cell.replace('$', "");
        let split = cell.find(|c: char| c.is_ascii_digit())?;
        let (letters, digits) = cell.split_at(split);
        let column = letters.bytes().try_fold(0u32, |acc, byte| {
            Some(acc * 26 + u32::from(byte.to_ascii_uppercase().checked_sub(b'A')?) + 1)
        })?;
        Some((digits.parse::<u32>().ok()? - 1, column - 1))
    };
    sqref(text.split_whitespace().filter_map(|range| {
        let (first, last) = range.split_once(':').unwrap_or((range, range));
        let (a, b) = (cells(first)?, cells(last)?);
        Some((a.0, a.1, b.0, b.1))
    }))
}

fn xls_features(
    package: &litchi_xls::Package,
    tab: usize,
    sheet: &mut SheetSnap,
    formats: Vec<(
        litchi_xls::sheet_features::ConditionalFormat,
        litchi_xls::sheet_features::VisualDetails,
    )>,
) {
    let Ok(features) = package.sheet_features(tab, litchi_xls::sheet_features::FeatureSet::ALL)
    else {
        return;
    };
    let area = |area: &litchi_xls::sheet_features::Area| {
        (
            u32::from(area.first_row),
            u32::from(area.first_column),
            u32::from(area.last_row),
            u32::from(area.last_column),
        )
    };
    for note in &features.notes {
        sheet.features.insert(format!(
            "note {} {}",
            a1((u32::from(note.row), u32::from(note.column))),
            super::normalize(&note.text)
        ));
    }
    for link in &features.hyperlinks {
        let range = link.range();
        let target = link
            .address()
            .filter(|address| !address.is_empty())
            .or(link.location())
            .unwrap_or_default();
        sheet.features.insert(format!(
            "link {} {}",
            sqref(std::iter::once((
                u32::from(range.first_row()),
                u32::from(range.first_column()),
                u32::from(range.last_row()),
                u32::from(range.last_column())
            ))),
            target.trim_end_matches('/')
        ));
    }
    for validation in &features.validations {
        sheet.features.insert(format!(
            "dv {} kind={} op={} {}",
            sqref(validation.ranges.iter().map(area)),
            validation.kind,
            if validation.kind == 0 || validation.kind == 3 || validation.kind == 7 {
                0
            } else {
                validation.operator
            },
            validation
                .formula1
                .as_deref()
                .map(normalize_formula)
                .unwrap_or_default()
        ));
    }
    for (format, _) in formats {
        let Some(rule) = &format.rule else { continue };
        let kind = match rule.rule_type {
            litchi_xls::sheet_features::RuleType::CellIs => "cellIs",
            litchi_xls::sheet_features::RuleType::Expression => "expression",
            litchi_xls::sheet_features::RuleType::TopN => "top10",
            _ => "other",
        };
        let formulas: Vec<String> = rule
            .formulas
            .iter()
            .map(|text| normalize_formula(text))
            .collect();
        sheet.features.insert(format!(
            "cf {} {kind} {}",
            sqref(format.ranges.iter().map(area)),
            formulas.join(";")
        ));
    }
    if let Some(filter) = features.auto_filter.and_then(|filter| filter.area) {
        sheet
            .features
            .insert(format!("filter {}", sqref(std::iter::once(area(&filter)))));
    }
    for brk in &features.row_breaks {
        sheet.features.insert(format!("rowbreak {}", brk.index));
    }
    for brk in &features.column_breaks {
        sheet.features.insert(format!("colbreak {}", brk.index));
    }
}

fn page_lines(header: Option<&str>, footer: Option<&str>, sheet: &mut SheetSnap) {
    if let Some(header) = header.filter(|text| !text.is_empty()) {
        sheet.features.insert(format!("header {header}"));
    }
    if let Some(footer) = footer.filter(|text| !text.is_empty()) {
        sheet.features.insert(format!("footer {footer}"));
    }
}

fn xlsx_features(worksheet: &litchi_xlsx::Worksheet, sheet: &mut SheetSnap) {
    if let Ok(Some(comments)) = worksheet.comments() {
        for (cell, comment) in comments.iter() {
            sheet.features.insert(format!(
                "note {} {}",
                cell.replace('$', ""),
                super::normalize(&comment.text)
            ));
        }
    }
    for link in worksheet.hyperlinks().unwrap_or_default() {
        let range = link.reference().range();
        let start = range.start();
        let (end_row, end_column) = range.end();
        let target = link
            .external_target()
            .or(link.location())
            .unwrap_or_default();
        sheet.features.insert(format!(
            "link {} {}",
            sqref(std::iter::once((
                start.row().get(),
                start.column().get(),
                end_row - 1,
                end_column - 1
            ))),
            target.trim_end_matches('/')
        ));
    }
    for collection in worksheet.data_validations().unwrap_or_default() {
        for validation in collection.validations() {
            let kind = [
                "none",
                "whole",
                "decimal",
                "list",
                "date",
                "time",
                "textLength",
                "custom",
            ]
            .iter()
            .position(|name| *name == validation.validation_type().as_str())
            .unwrap_or(0);
            let operator = [
                "between",
                "notBetween",
                "equal",
                "notEqual",
                "greaterThan",
                "lessThan",
                "greaterThanOrEqual",
                "lessThanOrEqual",
            ]
            .iter()
            .position(|name| *name == validation.operator().as_str())
            .unwrap_or(0);
            let formula = match validation.formula1() {
                Some(litchi_xlsx::data_validation::ListSource::Formula(formula)) => {
                    normalize_formula(formula.as_str())
                },
                Some(litchi_xlsx::data_validation::ListSource::QuotedList(list)) => {
                    normalize_formula(&format!("\"{list}\""))
                },
                None => String::new(),
            };
            let ranges: Vec<&str> = validation
                .sqref()
                .ranges()
                .iter()
                .map(|range| range.as_str())
                .collect();
            sheet.features.insert(format!(
                "dv {} kind={kind} op={} {formula}",
                parse_sqref(&ranges.join(" ")),
                if kind == 0 || kind == 3 || kind == 7 {
                    0
                } else {
                    operator
                }
            ));
        }
    }
    for formatting in worksheet.conditional_formattings().unwrap_or_default() {
        let ranges: Vec<&str> = formatting
            .ranges
            .iter()
            .map(|range| range.as_str())
            .collect();
        for rule in &formatting.rules {
            let kind = match rule.rule_type.map(|kind| format!("{kind:?}")) {
                Some(kind) if kind == "CellIs" => "cellIs",
                Some(kind) if kind == "Expression" => "expression",
                Some(kind) if kind == "Top10" => "top10",
                _ => "other",
            };
            let formulas: Vec<String> = rule
                .formulas
                .iter()
                .map(|text| normalize_formula(text))
                .collect();
            sheet.features.insert(format!(
                "cf {} {kind} {}",
                parse_sqref(&ranges.join(" ")),
                formulas.join(";")
            ));
        }
    }
    if let Ok(Some(settings)) = worksheet.header_footer() {
        page_lines(
            settings.odd_header().map(|text| text.raw()),
            settings.odd_footer().map(|text| text.raw()),
            sheet,
        );
    }
    if let Ok(breaks) = worksheet.page_breaks() {
        for brk in breaks
            .horizontal()
            .map(|rows| rows.breaks())
            .unwrap_or_default()
        {
            sheet.features.insert(format!("rowbreak {}", brk.id()));
        }
        for brk in breaks
            .vertical()
            .map(|columns| columns.breaks())
            .unwrap_or_default()
        {
            sheet.features.insert(format!("colbreak {}", brk.id()));
        }
    }
    if let Ok(Some(filter)) = worksheet.auto_filter()
        && let Some(reference) = filter.reference()
    {
        sheet
            .features
            .insert(format!("filter {}", parse_sqref(reference.as_str())));
    }
}
