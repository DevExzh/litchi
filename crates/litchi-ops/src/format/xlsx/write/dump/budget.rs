//! Snapshot accounting for separate formatted string edits on a fresh sheet.
//! This is a dump planning estimate only. Batch admission always uses the
//! actual retained endpoints and native patches under the caller's limits.

use super::{Item, Key, PropValue, Props, TextCell};
use litchi_sheet::Cell;
use litchi_xlsx::workbook::{Change, Patch};

// Byte lengths of the three XML payloads in Package::new(). The first
// cell edit adds dirty calculation flags to the workbook part.
const SHEET: usize = 177;
const STYLES: usize = 603;
const BOOK: usize = 283;
const DIRTY: usize = r#"<calcPr calcId="0" fullCalcOnLoad="true" calcCompleted="false" calcOnSave="true" forceFullCalc="true"/>"#.len();
const BOOK_PART: usize = Patch::part_change_overhead("/xl/workbook.xml");
const STYLE_PART: usize = Patch::part_change_overhead("/xl/styles.xml");
const SHEET_PART: usize = Patch::part_change_overhead("/xl/worksheets/sheet1.xml");

pub(super) struct Projection {
    /// Charge of the plan without the new iteration and precision attributes.
    pub baseline: usize,
    /// Additional fixed cost to include any of the optional attributes.
    fixed: usize,
    /// Number of copies of the early attributes in later workbook images.
    copies: usize,
    renamed: bool,
    /// Retained state after the plan, to price trailing layout commands.
    pub(super) layout: Option<Seed>,
}

/// The exact charge and retained sizes after a priced formatted-text plan.
#[derive(Clone, Copy)]
pub(crate) struct Seed {
    charge: usize,
    endpoint: usize,
    sheet: usize,
    styles: usize,
    book: usize,
}

impl Projection {
    /// A trailing patch reserves the same capacity for any subset. For
    /// early assignments the dirty workbook contains canonical XML text.
    fn extra(&self, key: &Key<'_>, value: &PropValue<'_>) -> usize {
        if self.copies == 0 {
            return 0;
        }
        let name = key.as_str().trim_start_matches("calc.");
        let len = match value {
            PropValue::Bool(true) => "true".len(),
            PropValue::Bool(false) => "false".len(),
            PropValue::Int(n) => n.to_string().len(),
            PropValue::Text(t) => t.len(),
            _ => return 0,
        };
        let width = name.len() + r#" ="""#.len();
        let raw = if matches!(value, PropValue::Bool(_)) {
            1
        } else {
            len
        };
        self.copies * (width + len) + usize::from(self.renamed) * 4 * (width + raw)
    }

    pub(super) fn total(&self, calc: &Props<'_>) -> usize {
        if calc.len() == usize::from(calc.get(Key::wire("calc.mode")).is_some()) {
            return self.baseline;
        }
        let xml: usize = calc.iter().map(|(key, value)| self.extra(key, value)).sum();
        self.baseline.saturating_add(self.fixed + xml)
    }

    /// Keep mode and as many independent keys as fit, in schema order.
    pub(super) fn retain(&self, calc: &mut Props<'static>, limit: usize) -> String {
        let mut room = limit.checked_sub(self.baseline + self.fixed);
        let mut omitted = Vec::new();
        *calc = std::mem::take(calc)
            .into_iter()
            .filter(|(key, value)| {
                if key.as_str() == "calc.mode" {
                    return true;
                }
                if let Some(left) = room.and_then(|n| n.checked_sub(self.extra(key, value))) {
                    room = Some(left);
                    true
                } else {
                    omitted.push(key.as_str().to_owned());
                    false
                }
            })
            .collect();
        omitted.join(", ")
    }
}

// XML entities and SpreadsheetML's escaped controls both expand the
// inline value. Count their bytes without allocating a second string.
fn encoded_len(text: &str) -> usize {
    let bytes = text.as_bytes();
    let mut len = bytes.len();
    // Skip whole blocks without markup, controls or underscores. Escapes
    // that start in a block may still read the following bytes.
    const BLOCK: usize = 64;
    for (index, block) in bytes.chunks(BLOCK).enumerate() {
        if block.len() == BLOCK
            && !block
                .iter()
                .fold(false, |any, &b| any | (b <= b'>') | (b == b'_'))
        {
            continue;
        }
        let base = index * BLOCK;
        for (offset, &byte) in block.iter().enumerate() {
            let at = base + offset;
            len += match byte {
                b'&' => 4,
                b'<' | b'>' => 3,
                b'"' | b'\'' => 5,
                b'\t' | b'\n' | b'\r' => 0,
                0..=31 => 6,
                b'_' if bytes.get(at..at + 7).is_some_and(|s| {
                    s[1] == b'x' && s[6] == b'_' && s[2..6].iter().all(u8::is_ascii_hexdigit)
                }) =>
                {
                    6
                },
                _ => 0,
            };
        }
    }
    len
}

#[derive(Default)]
struct Sheet {
    body: usize,
    growth: usize,
    styles: usize,
    fonts: [bool; 4],
    row: u32,
    first_ref: usize,
    last_col: usize,
}

impl Sheet {
    /// A cell is retained in the new endpoint and its part patch. Each
    /// subsequent edit retains both the before and after copies of each.
    fn push(&mut self, item: &Item) -> Option<usize> {
        let cell = TextCell::read(item)?;
        let address = item.path.as_deref()?.strip_prefix("/sheet[1]/")?;
        let mut font = 0usize;
        for (key, value) in cell.font {
            if !matches!(value, PropValue::Bool(true)) {
                return None;
            }
            font |= match key.as_str() {
                "font.bold" => 1,
                "font.italic" => 2,
                _ => return None,
            };
        }
        let row = cell.address.row().get() + 1;
        let digits = row.ilog10() as usize + 1;
        self.last_col = self.last_col.max(address.len() - digits);
        if row != self.row {
            self.row = row;
            self.body += r#"<row r=""></row>"#.len() + digits;
        }
        self.body += r#"<c r="" t="inlineStr" s="1"><is><t xml:space="preserve"></t></is></c>"#
            .len()
            + address.len()
            + encoded_len(cell.text);
        let dimension = if self.growth == 0 {
            self.first_ref = address.len();
            self.first_ref
        } else {
            self.first_ref + 1 + self.last_col + digits
        };
        let next = self.body + "</sheetData>".len() - 1 + dimension - "A1".len();
        let mut charge = 2 * (self.growth + next + self.styles);
        self.growth = next;
        if !self.fonts[font] {
            self.fonts[font] = true;
            // New fonts append one font and one cell format.
            self.styles += r#"<font></font><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>"#.len()
                + "<b/>".len() * font.count_ones() as usize;
            charge += STYLE_PART + 2 * (STYLES + self.styles);
        }
        Some(charge)
    }
}

/// Separate cell edits dominate the cumulative budget. Don't extrapolate
/// that cost to scalar runs, which the transaction coalesces, or to other
/// worksheet features with different native patch shapes.
pub(super) fn project(
    items: &[Item],
    settings: &Props<'_>,
    calc: &Props<'_>,
) -> Option<Projection> {
    if items.len() < 16 {
        return None;
    }
    let (first, rest) = items.split_first()?;
    let rename = first.path.as_deref() == Some("/sheet[1]");
    let (cells, name) = if rename {
        let props = first.props.as_ref()?;
        if props.len() != 1 {
            return None;
        }
        (rest, props.get(Key::wire("name"))?.as_text()?)
    } else {
        (items, "Sheet1")
    };
    let (cells, added) = match cells.last()? {
        item if item.parent.as_deref() == Some("/") => {
            let name = item.props.as_ref()?.get(Key::wire("name"))?.as_text()?;
            (&cells[..cells.len() - 1], name.len())
        },
        _ => (cells, 0),
    };
    let mut sheet = Sheet::default();
    let mut charge = 0usize;
    for item in cells {
        charge = charge.saturating_add(sheet.push(item)?);
    }
    // Size the empty endpoint once. Its layout depends on enabled features.
    // No edits, history or replay snapshots are constructed.
    let blank = litchi_xlsx::Package::new().ok()?.retained_bytes();
    // The name occurs in the catalog, its comparison key and the workbook XML.
    let n = cells.len();
    let renamed = name != "Sheet1";
    let base = blank - 3 * "Sheet1".len() + 2 * name.len() + encoded_len(name);
    let book = BOOK - "Sheet1".len() + encoded_len(name);
    if rename {
        charge = charge.saturating_add(blank + base);
        if renamed {
            charge = charge.saturating_add(BOOK_PART + size_of::<Change>() + BOOK + book);
        }
    }
    let fixed = 2 * (base + SHEET + DIRTY) + SHEET_PART + size_of::<Change>();
    charge = charge.saturating_add(n * fixed + BOOK_PART + 2 * book);
    let mode = calc
        .get(Key::wire("calc.mode"))
        .and_then(PropValue::as_text);
    if settings.is_empty() && mode.is_none() {
        // The splice reserves twice the original XML capacity. The first
        // cell rewrite normalizes that capacity to the dirty XML length.
        let mut fixed = 2 * blank + workbook_patch(BOOK, false) + 2 * BOOK;
        if renamed {
            fixed += 4 * "<calcPr/>".len();
        } else if rename {
            fixed += 2 * BOOK;
        }
        return Some(Projection {
            baseline: charge,
            fixed,
            copies: 2 * n,
            renamed,
            layout: (added == 0).then_some(Seed {
                charge,
                endpoint: base + sheet.growth + sheet.styles + DIRTY,
                sheet: SHEET + sheet.growth,
                styles: sheet.styles,
                book: book + DIRTY,
            }),
        });
    }
    let endpoint = base + sheet.growth + sheet.styles + DIRTY;
    Some(trailing(
        charge,
        endpoint,
        book + DIRTY,
        added,
        settings,
        mode,
    ))
}

// The reversible workbook part edit retains the URI, content type and
// relationship images on both sides. A second tab adds a worksheet edge.
// Splicing an attribute grows the workbook buffer to twice its old length.
fn workbook_patch(xml: usize, second_tab: bool) -> usize {
    const OWNER: usize = 1390;
    const EDGE: usize = 486;
    OWNER + 4 * xml + usize::from(second_tab) * EDGE
}

fn trailing(
    mut charge: usize,
    endpoint: usize,
    mut xml: usize,
    added: usize,
    settings: &Props<'_>,
    mode: Option<&str>,
) -> Projection {
    if added != 0 {
        charge = charge.saturating_add(2 * endpoint + ADD_SHEET + 4 * added);
        charge = charge.saturating_add(2 * (SHEET_ENDPOINT + 3 * added));
        xml += r#"<sheet name="" sheetId="2" r:id="rId3"/>"#.len() + added;
    }
    charge = charge.saturating_add(2 * endpoint);
    let app = settings
        .get(Key::wire("extended.application"))
        .and_then(PropValue::as_text);
    if let Some(name) = app {
        charge = charge.saturating_add(APP_CREATION + 2 * encoded_len(name));
    }
    // One workbook patch has room for all attributes in its replacement
    // buffer. When only app properties were present, adding calculation
    // settings instead introduces a workbook patch and its staged capacity.
    let has_workbook_patch = mode.is_some()
        || settings.get(Key::wire("workbook.date1904")).is_some()
        || settings.get(Key::wire("firstSheet")).is_some();
    let patch = workbook_patch(xml, added != 0) + if app.is_some() { xml } else { 0 };
    if has_workbook_patch {
        charge = charge.saturating_add(patch);
    }
    Projection {
        baseline: charge,
        fixed: if has_workbook_patch { 0 } else { patch },
        copies: 0,
        renamed: false,
        layout: None,
    }
}

/// Whether replaying the whole plan might exceed `maximum`, priced in one
/// pass without a replay. Only called when a dump has trailing worksheet
/// layout commands. Endpoints, part images and stylesheet entries grow
/// with the XML each command adds. Commands without a closer model are
/// charged generous allowances so that the result stays an upper bound.
pub(super) fn exceeds_limit(
    items: &[Item],
    start: usize,
    seed: Option<Seed>,
    maximum: usize,
) -> bool {
    let (mut bound, items) = if let Some(seed) = seed {
        // The cell plan was already priced exactly.
        let bound = Bound {
            charge: seed.charge,
            endpoint: seed.endpoint,
            book: seed.book,
            styles: seed.styles,
            sheets: vec![seed.sheet],
            dirty: true,
            ..Bound::default()
        };
        (bound, &items[start..])
    } else {
        // The empty endpoint is the same for every dump.
        static BLANK: std::sync::OnceLock<Option<usize>> = std::sync::OnceLock::new();
        let Some(blank) = *BLANK.get_or_init(|| {
            litchi_xlsx::Package::new()
                .ok()
                .map(|package| package.retained_bytes())
        }) else {
            return true;
        };
        let bound = Bound {
            endpoint: blank,
            book: BOOK,
            sheets: vec![SHEET],
            ..Bound::default()
        };
        (bound, items)
    };
    for (index, item) in items.iter().enumerate() {
        bound.push(item, items.get(index + 1));
        if bound.charge > maximum {
            return true;
        }
    }
    false
}

#[derive(Default)]
struct Bound<'a> {
    charge: usize,
    /// Retained package endpoint after the last command.
    endpoint: usize,
    book: usize,
    styles: usize,
    sheets: Vec<usize>,
    /// Distinct cell formatting, which shares one stylesheet entry, and
    /// the last formatted cell, which commonly repeats it.
    formats: std::collections::HashSet<u64>,
    format: Option<&'a Props<'static>>,
    dirty: bool,
    /// Sheet, endpoint and sheet size at the start of a scalar run, and
    /// the bytes staged in it.
    run: Option<(usize, usize, usize, usize)>,
    /// Sheet and row of the previous cell, which share a row element.
    row: (usize, u32),
}

// Fixed payloads of an empty new sheet, its catalog entry and the
// accompanying package changes. Names grow XML and catalog storage.
const ADD_SHEET: usize = 3521;
const SHEET_ENDPOINT: usize = 1177;
const APP_CREATION: usize = 2266;
// Owner images of a worksheet or workbook part patch, and the allowance
// for commands without a closer model.
const SHEET_OWNER: usize = 481;
const BOOK_OWNER: usize = 1390;
const ALLOWANCE: usize = 16384;

fn text_len(value: &PropValue<'_>) -> usize {
    match value {
        PropValue::Text(text) => encoded_len(text),
        PropValue::List(list) => list.iter().map(|t| encoded_len(t) + 16).sum(),
        PropValue::Bool(_) => 5,
        PropValue::Int(n) => n.unsigned_abs().checked_ilog10().unwrap_or(0) as usize + 2,
        // The shortest round trip of a double.
        _ => 24,
    }
}

fn sheet_step(path: &str) -> Option<(usize, &str)> {
    let rest = path.strip_prefix("/sheet[")?;
    let (number, rest) = rest.split_once(']')?;
    let index = number.parse::<usize>().ok()?.checked_sub(1)?;
    Some((index, rest))
}

/// A single cell or rectangular range address, as `(cells, row)`.
fn address(step: &str) -> Option<(usize, u32)> {
    let (first, last) = step.split_once(':').unwrap_or((step, step));
    let first = Cell::from_a1(first).ok()?;
    let last = Cell::from_a1(last).ok()?;
    let rows = last.row().get().checked_sub(first.row().get())? as usize + 1;
    let cols = last.column().get().checked_sub(first.column().get())? as usize + 1;
    Some((rows.saturating_mul(cols), first.row().get()))
}

fn scalar(item: &Item) -> bool {
    item.props
        .as_ref()
        .is_some_and(|p| p.len() == 1 && p.get(Key::wire("value")).is_some())
}

fn format_keys<'p>(
    props: &'p Props<'static>,
) -> impl Iterator<Item = &'p (Key<'static>, PropValue<'static>)> + 'p {
    props.as_slice().iter().filter(|(key, _)| {
        !matches!(
            key.as_str(),
            "value" | "formula" | "merge" | "link" | "tooltip" | "display"
        )
    })
}

impl<'a> Bound<'a> {
    fn sheet(&mut self, index: usize, growth: usize) -> (usize, usize) {
        if index >= self.sheets.len() {
            self.sheets.resize(index + 1, SHEET);
        }
        let before = self.sheets[index];
        self.sheets[index] = before.saturating_add(growth);
        (before, self.sheets[index])
    }

    /// Both endpoints of a command that adds `growth` retained bytes.
    fn grow(&mut self, growth: usize) -> usize {
        let before = self.endpoint;
        self.endpoint = self.endpoint.saturating_add(growth);
        before.saturating_add(self.endpoint)
    }

    fn workbook(&mut self, growth: usize) -> usize {
        self.book = self.book.saturating_add(growth);
        BOOK_OWNER.saturating_add(self.book.saturating_mul(4))
    }

    fn add(&mut self, charge: usize) {
        self.charge = self.charge.saturating_add(charge);
    }

    fn close_run(&mut self) {
        if let Some((index, endpoint, sheet, _)) = self.run.take() {
            let (_, size) = self.sheet(index, 0);
            self.add(endpoint + self.endpoint + sheet + size + SHEET_PART);
        }
    }

    fn push(&mut self, item: &'a Item, next: Option<&Item>) {
        if item.dump_version.is_some() {
            return;
        }
        let Some(props) = item.props.as_ref() else {
            self.close_run();
            self.generic(0, 0, ALLOWANCE);
            return;
        };
        // Cell commands measure their own values.
        let text = || -> usize {
            props
                .iter()
                .map(|(k, v)| k.as_str().len() + text_len(v))
                .sum()
        };
        match item.path.as_deref().map(|path| (path, sheet_step(path))) {
            Some((_, Some((sheet, step)))) if step.starts_with('/') => {
                if let Some((cells, row)) = address(&step[1..]) {
                    self.cell(item, next, sheet, step.len(), cells, row);
                    return;
                }
                self.close_run();
                if step.starts_with("/row[") {
                    // Row attributes patch only the worksheet.
                    let text = text();
                    let (before, after) = self.sheet(sheet, 64 + text);
                    let ends = self.grow(64 + text);
                    self.add(ends + before + after + SHEET_PART + size_of::<Change>() + 1024);
                    return;
                }
                // Column widths and other worksheet settings.
                let text = text();
                self.generic(sheet, 256 + 2 * text, 256 + 2 * text);
            },
            Some((_, Some((sheet, "")))) => {
                self.close_run();
                self.tab(sheet, props);
            },
            Some(("/", _)) => {
                self.close_run();
                // Workbook settings, application properties and dirty flags.
                let growth = 256 + 2 * text();
                let patch = self.workbook(growth);
                let ends = self.grow(growth);
                self.add(ends + patch + APP_CREATION + ALLOWANCE);
            },
            _ if item.parent.as_deref() == Some("/") && item.kind.as_deref() == Some("sheet") => {
                self.close_run();
                let name = props.get(Key::wire("name")).map_or(0, text_len);
                self.sheets.push(SHEET);
                let patch = self.workbook(64 + name);
                let ends = self.grow(SHEET_ENDPOINT + SHEET + 128 + 4 * name);
                self.add(ends + ADD_SHEET + 2 * SHEET_ENDPOINT + 10 * name + patch);
                if props.len() > 1 {
                    // Tab colour, filter or visibility patch the new sheet.
                    self.tab(self.sheets.len() - 1, props);
                }
            },
            _ => {
                self.close_run();
                // New parts such as drawings, comments or tables.
                let sheet = item
                    .parent
                    .as_deref()
                    .and_then(sheet_step)
                    .map_or(0, |(sheet, _)| sheet);
                let text = text();
                self.generic(sheet, 512 + 2 * text, ALLOWANCE + 4 * text);
            },
        }
    }

    /// Unmodelled commands can touch the sheet, its owner, the workbook
    /// and the stylesheet, with an allowance for other parts.
    fn generic(&mut self, sheet: usize, growth: usize, parts: usize) {
        let (_, size) = self.sheet(sheet, growth);
        let patch = self.workbook(0);
        let ends = self.grow(growth + parts);
        self.add(ends + 4 * size + patch + 4 * (STYLES + self.styles) + 2 * parts + ALLOWANCE);
    }

    fn tab(&mut self, sheet: usize, props: &Props<'_>) {
        let mut title = 0;
        let mut book = 0;
        let mut worksheet = false;
        for (key, value) in props.iter() {
            match key.as_str() {
                "printTitleRows" | "printTitleCols" => title += text_len(value),
                "name" => book += 3 * text_len(value),
                _ => {
                    worksheet = true;
                    book += 64 + text_len(value);
                },
            }
        }
        let mut charge = size_of::<Change>();
        let mut growth = book + 1024;
        if title != 0 {
            // A new local definition: its catalog entry and formula text,
            // which repeats the sheet name.
            let name = 128 + 2 * title + 4 * self.name_bound();
            growth += name + size_of::<litchi_xlsx::raw::DefinedName>();
            book += name;
        }
        if book != 0 {
            charge += BOOK_PART + self.workbook(book);
        }
        if worksheet {
            let (_, size) = self.sheet(sheet, 1024);
            charge += SHEET_OWNER + 4 * size + ALLOWANCE;
        }
        let ends = self.grow(growth);
        self.add(ends + charge);
    }

    /// Worksheet names are at most 31 characters of up to four bytes.
    fn name_bound(&self) -> usize {
        31 * 4 + 16
    }

    fn new_format(&mut self, props: &'a Props<'static>) -> bool {
        use std::hash::{Hash, Hasher};

        if self
            .format
            .replace(props)
            .is_some_and(|last| format_keys(last).eq(format_keys(props)))
        {
            return false;
        }
        let mut format = std::hash::DefaultHasher::new();
        for (key, value) in format_keys(props) {
            key.as_str().hash(&mut format);
            match value {
                PropValue::Text(t) => t.hash(&mut format),
                PropValue::Bool(b) => b.hash(&mut format),
                PropValue::Int(n) => n.hash(&mut format),
                PropValue::Number(n) => n.to_bits().hash(&mut format),
                // Charge other values as distinct formats.
                _ => return true,
            }
        }
        self.formats.insert(format.finish())
    }

    fn cell(
        &mut self,
        item: &'a Item,
        next: Option<&Item>,
        sheet: usize,
        address: usize,
        cells: usize,
        row: u32,
    ) {
        let props = item.props.as_ref().expect("cell properties");
        let mut formatted = false;
        let mut style = 0usize;
        // Cell element with address and style, and the dimension reference.
        let mut growth = r#"<c r="" s=""><v></v></c>"#.len() + 2 * address + 8;
        let mut parts = 0;
        for (key, value) in props.iter() {
            let len = text_len(value);
            match key.as_str() {
                "value" if matches!(value, PropValue::Text(_)) => {
                    growth += r#" t="inlineStr"><is><t xml:space="preserve"></t></is>"#.len() + len;
                },
                "value" => growth += len,
                "formula" => growth += "<f></f>".len() + len,
                "merge" => {
                    growth +=
                        r#"<mergeCells count=""><mergeCell ref=""/></mergeCells>"#.len() + 2 * len
                },
                // Hyperlinks have their own relationship and element.
                "link" | "tooltip" | "display" => {
                    growth += 256 + 2 * len;
                    parts += ALLOWANCE;
                },
                // Everything else is a cell format.
                _ => {
                    formatted = true;
                    style += 64 + key.as_str().len() + 2 * len;
                },
            }
        }
        if (sheet, row) != self.row {
            growth += r#"<row r=""></row>"#.len() + 10;
        }
        let previous = std::mem::replace(&mut self.row, (sheet, row));
        growth = growth.saturating_mul(cells.max(1));
        if !self.dirty {
            self.dirty = true;
            growth += DIRTY;
            let patch = BOOK_PART + 2 * (self.book + DIRTY);
            self.book += DIRTY;
            self.add(patch);
        }
        let mut charge = size_of::<Change>();
        if formatted && self.new_format(props) {
            self.styles = self.styles.saturating_add(style + 128);
            growth += style + 128;
            charge += STYLE_PART + 2 * (STYLES + self.styles);
        }
        if scalar(item) {
            // Runs also close at the transaction's staged byte limit.
            if self
                .run
                .is_some_and(|(run, _, _, staged)| run != sheet || staged > 4 << 20)
                || previous.0 != sheet
            {
                self.close_run();
            }
            let (size, _) = self.sheet(sheet, growth);
            let endpoint = self.endpoint;
            let (_, _, _, staged) = self.run.get_or_insert((sheet, endpoint, size, 0));
            *staged = staged.saturating_add(growth);
            self.endpoint = self.endpoint.saturating_add(growth);
            self.add(charge);
            let continues = next.is_some_and(|n| {
                scalar(n)
                    && n.path
                        .as_deref()
                        .and_then(sheet_step)
                        .is_some_and(|(s, _)| s == sheet)
            });
            if !continues {
                self.close_run();
            }
            return;
        }
        self.close_run();
        let (before, after) = self.sheet(sheet, growth);
        let ends = self.grow(growth + parts);
        self.add(ends + before + after + SHEET_PART + charge + 2 * parts);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::transaction::SemanticLimits;
    use crate::{BatchMode, EditOptions, create};
    use litchi_core::FileFormat;

    fn set(path: String, props: Props<'static>) -> Item {
        let mut item = Item::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        item
    }

    fn column(name: &'static str) -> Vec<Item> {
        let mut items = vec![set(
            "/sheet[1]".into(),
            Props::new().with(Key::wire("name"), name),
        )];
        for row in 1..=20 {
            let font = if row % 2 == 0 {
                "font.bold"
            } else {
                "font.italic"
            };
            items.push(set(
                format!("/sheet[1]/A{row}"),
                Props::new()
                    .with(Key::wire(font), true)
                    .with(Key::wire("value"), "x<&>_x0001_"),
            ));
        }
        items
    }

    /// Exercise the real native writer independently of the pricing pass.
    /// Changes in templates or retained buffer capacities must be reflected
    /// in the estimate on both sides of the admission boundary.
    fn check_price(mut cells: Vec<Item>, mut settings: Props<'static>, calc: Props<'static>) {
        let blank = create(FileFormat::Xlsx).unwrap();
        let price = project(&cells, &settings, &calc).unwrap().total(&calc);
        let early = settings.is_empty() && calc.get(Key::wire("calc.mode")).is_none();
        settings.extend(calc);
        if !settings.is_empty() {
            cells.insert(
                if early { 0 } else { cells.len() },
                set("/".into(), settings),
            );
        }
        let replay = |maximum| {
            let limits = SemanticLimits::builder()
                .max_snapshot_bytes(maximum)
                .unwrap()
                .build()
                .unwrap();
            blank.batch_with_options(
                &cells,
                BatchMode::Atomic,
                EditOptions::new().semantic_limits(limits),
            )
        };
        let actual = blank
            .batch(&cells, BatchMode::Atomic)
            .unwrap()
            .diagnostics()
            .snapshot_bytes();
        assert!(
            replay(price).is_ok(),
            "underestimate {price}, charged {actual}"
        );
        assert!(
            replay(price - 1).is_err(),
            "overestimate {price}, charged {actual}"
        );
    }

    #[test]
    fn encoded_lengths_count_escapes_across_blocks() {
        for n in 0..140 {
            let value = format!("{}_x0001_&<\u{1}\"{}", "A".repeat(n), "\u{fc}".repeat(40));
            assert_eq!(encoded_len(&value), value.len() + 6 + 4 + 3 + 6 + 5);
        }
    }

    #[test]
    fn standalone_charges_match_the_native_writer() {
        for name in ["Sheet1", "Sales"] {
            let cells = column(name);
            check_price(cells.clone(), Props::new(), Props::new());
            check_price(
                cells,
                Props::new(),
                Props::new()
                    .with(Key::wire("calc.iterate"), true)
                    .with(Key::wire("calc.iterateCount"), 7)
                    .with(Key::wire("calc.iterateDelta"), "0.5")
                    .with(Key::wire("calc.fullPrecision"), false),
            );
        }
    }

    #[test]
    fn a_partial_budget_keeps_independent_attributes_and_names_the_omission() {
        let cells = column("Sheet1");
        let kept = Props::new()
            .with(Key::wire("calc.iterate"), true)
            .with(Key::wire("calc.iterateCount"), 7);
        let mut all = kept.clone().with(Key::wire("calc.fullPrecision"), false);
        let estimate = project(&cells, &Props::new(), &all).unwrap();
        let limit = estimate.total(&kept);
        assert!(estimate.total(&all) > limit);
        assert_eq!(estimate.retain(&mut all, limit), "calc.fullPrecision");
        assert_eq!(all, kept);
    }

    #[test]
    fn grouping_is_independent_of_calculation_and_cannot_mask_an_unrelated_limit() {
        let mut items = column("Sheet1");
        let mut settings = Props::new();
        for (index, item) in items.iter_mut().enumerate().skip(1) {
            item.props = Some(
                Props::new()
                    .with(
                        Key::wire(if index % 2 == 0 {
                            "font.bold"
                        } else {
                            "font.italic"
                        }),
                        true,
                    )
                    .with(Key::wire("value"), "a".repeat(14_000)),
            );
        }
        for row in 21..=100 {
            items.push(set(
                format!("/sheet[1]/A{row}"),
                items[row % 2 + 1].props.clone().unwrap(),
            ));
        }
        let mut uniform = items.clone();
        for item in uniform.iter_mut().skip(1) {
            item.props = items[1].props.clone();
        }
        assert!(
            super::super::plan_calculation(&mut uniform, 0, &mut settings, Props::new(), &mut None)
                .is_none()
        );
        assert_eq!(uniform[1].path.as_deref(), Some("/sheet[1]/A1:A100"));

        let calc = Props::new().with(Key::wire("calc.iterate"), true);
        assert!(
            super::super::plan_calculation(&mut items, 0, &mut settings, calc.clone(), &mut None)
                .is_none()
        );
        assert_eq!(items[0].props.as_ref(), Some(&calc));
    }

    #[test]
    fn shared_workbook_charges_include_intermediate_buffers() {
        let cells = column("Sheet1");
        for calc in [
            Props::new(),
            Props::new().with(Key::wire("calc.iterate"), true),
        ] {
            let app = Props::new().with(Key::wire("extended.application"), "Spreadsheet");
            check_price(cells.clone(), app.clone(), calc.clone());
            check_price(
                cells.clone(),
                app,
                calc.clone().with(Key::wire("calc.mode"), "manual"),
            );
            check_price(
                cells.clone(),
                Props::new().with(Key::wire("workbook.date1904"), true),
                calc.clone(),
            );
            let mut add = Item::new("add");
            add.parent = Some("/".into());
            add.kind = Some("sheet".into());
            add.props = Some(Props::new().with(Key::wire("name"), "Notes"));
            let mut two = cells.clone();
            two.push(add);
            check_price(two, Props::new().with(Key::wire("firstSheet"), 1), calc);
        }
    }

    fn estimate(items: &[Item]) -> usize {
        let mut bound = Bound {
            endpoint: litchi_xlsx::Package::new().unwrap().retained_bytes(),
            book: BOOK,
            sheets: vec![SHEET],
            ..Bound::default()
        };
        for (index, item) in items.iter().enumerate() {
            bound.push(item, items.get(index + 1));
        }
        bound.charge
    }

    fn add_sheet(name: String) -> Item {
        let mut item = Item::new("add");
        item.parent = Some("/".into());
        item.kind = Some("sheet".into());
        item.props = Some(Props::new().with(Key::wire("name"), name));
        item
    }

    /// The single-pass price must cover the real replay, including the
    /// trailing layout, and stay close to it on ordinary workbooks.
    #[test]
    fn layout_price_bounds_the_native_replay() {
        let gridlines = || Props::new().with(Key::wire("gridlines"), false);
        let mut cases: Vec<(Vec<Item>, f64)> = Vec::new();

        let mut bold: Vec<Item> = (1..=1000)
            .map(|i| {
                set(
                    format!("/sheet[1]/A{i}"),
                    Props::new()
                        .with(Key::wire("font.bold"), true)
                        .with(Key::wire("value"), i64::from(i)),
                )
            })
            .collect();
        bold.push(set("/sheet[1]".into(), gridlines()));
        cases.push((bold, 1.5));

        let mut numbers: Vec<Item> = (1..=1000)
            .map(|i| {
                set(
                    format!("/sheet[1]/A{i}"),
                    Props::new().with(Key::wire("value"), i64::from(i)),
                )
            })
            .collect();
        numbers.push(set(
            "/sheet[1]".into(),
            Props::new().with(Key::wire("protection.sort"), false),
        ));
        numbers.push(set(
            "/sheet[1]".into(),
            Props::new().with(Key::wire("protect"), true),
        ));
        cases.push((numbers, 1.5));

        let mut titles: Vec<Item> = (2..=150).map(|s| add_sheet(format!("Sheet{s}"))).collect();
        for s in 1..=150 {
            titles.push(set(
                format!("/sheet[{s}]"),
                Props::new().with(Key::wire("printTitleRows"), "1:2"),
            ));
        }
        cases.push((titles, 1.7));

        let mut text = vec![set(
            "/sheet[1]".into(),
            Props::new().with(Key::wire("name"), "Data"),
        )];
        for i in 1..=40 {
            let mut props = Props::new();
            if i % 3 == 0 {
                props.push(Key::wire("font.italic"), true);
            }
            props.push(
                Key::wire("value"),
                "x<".repeat(if i == 1 { 500 } else { 10_000 }),
            );
            text.push(set(format!("/sheet[1]/A{i}"), props));
        }
        text.push(set("/sheet[1]".into(), gridlines()));
        cases.push((text, 1.01));

        let bytes =
            include_bytes!("../../../../../../../test-data/ooxml/xlsx/sheet-state-show.xlsx");
        let mut fixture = crate::open_bytes(bytes.to_vec())
            .unwrap()
            .dump()
            .unwrap()
            .into_items();
        fixture.push(set("/sheet[1]".into(), gridlines()));
        fixture.push(set(
            "/sheet[1]".into(),
            Props::new().with(Key::wire("protect"), true),
        ));
        cases.push((fixture, 3.0));

        let blank = create(FileFormat::Xlsx).unwrap();
        let limit = SemanticLimits::default().max_snapshot_bytes();
        for (items, ratio) in cases {
            let price = estimate(&items);
            let actual = blank
                .batch(&items, BatchMode::Atomic)
                .unwrap()
                .diagnostics()
                .snapshot_bytes();
            assert!(price >= actual, "underestimate {price}, charged {actual}");
            assert!(
                price as f64 <= ratio * actual as f64,
                "estimate {price}, charged {actual}"
            );
            assert!(!exceeds_limit(&items, 0, None, limit));
        }
    }
}
