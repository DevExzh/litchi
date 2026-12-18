//! Snapshot accounting for separate formatted string edits on a fresh sheet.
//! This is a dump planning estimate only. Batch admission always uses the
//! actual retained endpoints and native patches under the caller's limits.

use super::{Item, Key, PropValue, Props, TextCell};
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
    pub(super) layout: Option<LayoutCost>,
}

/// Retained state of the first sheet after the priced cell runs.
#[derive(Clone, Copy)]
pub(crate) struct LayoutCost {
    baseline: usize,
    endpoint: usize,
    sheet: usize,
    book: usize,
    name_allowance: usize,
}

impl LayoutCost {
    // A splice adds a before and after endpoint plus the part patch.
    // A fresh exact-length XML buffer doubles on the first insertion.
    // A second command can also retain that enlarged source buffer.
    fn exceeds(self, commands: &[Item], maximum: usize) -> Option<bool> {
        let mut low = self.baseline.saturating_sub(self.name_allowance);
        let mut high = self.baseline.saturating_add(self.name_allowance);
        if low > maximum {
            // The limit was reached before the first layout command.
            return Some(false);
        }
        if high > maximum {
            return None;
        }
        for (i, command) in commands.iter().enumerate() {
            if command.path.as_deref()? != "/sheet[1]" {
                return None;
            }
            let mut sheet = false;
            let mut title = false;
            for (key, _) in command.props.as_ref()?.iter() {
                match key.as_str() {
                    "printTitleRows" | "printTitleCols" => title = true,
                    _ => sheet = true,
                }
            }
            let mut charge = 2 * self.endpoint;
            if sheet {
                // URI, content types and empty relationship images for
                // the worksheet part, plus the four extra XML copies.
                const SHEET_OWNER: usize = 481;
                charge += SHEET_OWNER + 4 * self.sheet;
            }
            if title {
                charge +=
                    workbook_patch(self.book, false) + size_of::<litchi_xlsx::raw::DefinedName>();
            }
            low = low.saturating_add(charge);
            high = high.saturating_add(charge);
            // A small XML buffer or a long escaped title can grow beyond
            // double its length. Allow for the newly inserted settings on
            // both sides of a subsequent protection patch.
            if i > 0 {
                high = high.saturating_add(2 * self.sheet + 32768);
            } else if self.sheet < 4096 || title {
                high = high.saturating_add(8192);
            }
        }
        if low > maximum {
            Some(true)
        } else if high <= maximum {
            Some(false)
        } else {
            None
        }
    }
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
    let mut len = text.len();
    // Check whole blocks of plain data at once. The slow path still
    // checks escapes against the full input across block boundaries.
    const BLOCK: usize = 64;
    for (index, block) in text.as_bytes().chunks(BLOCK).enumerate() {
        if let Ok(bytes) = <&[u8; BLOCK]>::try_from(block)
            && !bytes
                .iter()
                .fold(false, |any, &b| any | (b <= b'>') | (b == b'_'))
        {
            continue;
        }
        let base = BLOCK * index;
        for (offset, &byte) in block.iter().enumerate() {
            len += match byte {
                b'&' => 4,
                b'<' | b'>' => 3,
                b'"' | b'\'' => 5,
                b'\t' | b'\n' | b'\r' => 0,
                0..=31 => 6,
                b'_' if text
                    .as_bytes()
                    .get(base + offset..base + offset + 7)
                    .is_some_and(|s| {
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
struct Sheet<'a> {
    last_text: Option<(&'a str, usize)>,
    body: usize,
    growth: usize,
    styles: usize,
    fonts: [bool; 4],
    row: u32,
    first_ref: usize,
    last_col: usize,
}

impl<'a> Sheet<'a> {
    /// A cell is retained in the new endpoint and its part patch. Each
    /// subsequent edit retains both the before and after copies of each.
    fn push(&mut self, item: &'a Item, continuing: bool) -> Option<usize> {
        let cell = TextCell::value(item)?;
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
        // Adjacent equal text can alternate between scalar and styled
        // cells. Reuse its encoded size independently of the style run.
        let len = match self.last_text {
            Some((text, len)) if text == cell.text => len,
            _ => encoded_len(cell.text),
        };
        self.last_text = Some((cell.text, len));
        self.body += r#"<c r="" t="inlineStr" s="1"><is><t xml:space="preserve"></t></is></c>"#
            .len()
            + address.len()
            + len;
        if font == 0 {
            self.body -= r#" s="1""#.len();
        }
        let dimension = if self.growth == 0 {
            self.first_ref = address.len();
            self.first_ref
        } else {
            self.first_ref + 1 + self.last_col + digits
        };
        let next = self.body + "</sheetData>".len() - 1 + dimension - "A1".len();
        let mut charge = if continuing {
            // The transaction replaces the end of the current scalar run.
            // Only the delta at its target and the new semantic change remain.
            2 * (next - self.growth) + size_of::<Change>()
        } else {
            2 * (self.growth + next + self.styles)
        };
        self.growth = next;
        if font != 0 && !self.fonts[font] {
            self.fonts[font] = true;
            // New fonts append one font and one cell format.
            self.styles += r#"<font></font><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>"#.len()
                + "<b/>".len() * font.count_ones() as usize;
            charge += STYLE_PART + 2 * (STYLES + self.styles);
        }
        Some(charge)
    }
}

fn scalar(item: &Item) -> bool {
    item.props
        .as_ref()
        .is_some_and(|p| p.len() == 1 && p.get(Key::wire("value")).is_some())
}

/// A cheap screen for plans that might run out of room. Only lengths
/// are needed here. The existing formatted-text projection has already
/// counted escapes. Consecutive scalar cell commands share one snapshot.
fn needs_check(items: &[Item], maximum: usize) -> bool {
    let mut bytes = 8192usize;
    let mut remaining = maximum;
    for (index, item) in items.iter().enumerate() {
        if item.dump_version.is_some() {
            continue;
        }
        bytes = bytes.saturating_add(if item.parent.is_some() { 2048 } else { 256 });
        if let Some(props) = &item.props {
            for (_, value) in props.iter() {
                let len = match value {
                    PropValue::Text(t) => t.len(),
                    PropValue::List(list) => list.iter().map(String::len).sum(),
                    _ => 0,
                };
                // Allow for XML entities and SpreadsheetML escapes.
                bytes = bytes
                    .saturating_add(256)
                    .saturating_add(len.saturating_mul(7));
            }
        }
        if scalar(item) && items.get(index + 1).is_some_and(scalar) {
            continue;
        }
        let Some(left) = remaining.checked_sub(bytes.saturating_mul(8)) else {
            return true;
        };
        remaining = left;
    }
    false
}

/// Bound a heterogeneous plan by the XML it creates. Repeated styles
/// share a single stylesheet entry, even on different rows and sheets.
/// Unmodeled assignments retain the larger allowance of the first pass.
fn fits_with_shared_styles(items: &[Item], mut remaining: usize) -> bool {
    #[derive(PartialEq, Eq, Hash)]
    enum Value<'a> {
        Text(&'a str),
        Bool(bool),
        Int(i64),
        Number(u64),
    }

    let mut styles = std::collections::HashSet::new();
    let mut xml = 8192usize;
    for (index, item) in items.iter().enumerate() {
        if item.dump_version.is_some() {
            continue;
        }
        let Some(props) = item.props.as_ref() else {
            return false;
        };
        let mut style = Vec::new();
        let mut size = 384;
        let cell = props.get(Key::wire("value")).is_some();
        let height = props.len() == 1 && props.get(Key::wire("height")).is_some();
        if cell {
            // Row, cell and inline-string markup, including the address.
            xml += 128;
        } else if height {
            xml += 96;
        } else {
            xml += 4096;
        }
        for (key, value) in props.iter() {
            let len = match value {
                PropValue::Text(t) => encoded_len(t),
                PropValue::List(_) => return false,
                _ => 0,
            };
            match key.as_str() {
                "height" | "value" => xml += len,
                "merge" => xml += 48 + len,
                k if cell
                    && (k.starts_with("font.")
                        || k.starts_with("alignment.")
                        || k.starts_with("border.")
                        || k == "numberformat") =>
                {
                    let value = match value {
                        PropValue::Text(t) => Value::Text(t),
                        PropValue::Bool(b) => Value::Bool(*b),
                        PropValue::Int(n) => Value::Int(*n),
                        PropValue::Number(n) => Value::Number(n.to_bits()),
                        _ => return false,
                    };
                    style.push((k, value));
                    size += 80 + len;
                },
                _ => xml += 512 + 2 * len,
            }
        }
        if !style.is_empty() && styles.insert(style) {
            xml += size;
        }
        // Each semantic change survives scalar coalescing, but package
        // endpoints and XML part images are retained once per run.
        let end = !scalar(item) || !items.get(index + 1).is_some_and(scalar);
        let charge = size_of::<Change>()
            + if end {
                xml * if cell || height { 4 } else { 8 }
            } else {
                0
            };
        let Some(room) = remaining.checked_sub(charge) else {
            return false;
        };
        remaining = room;
    }
    true
}

pub(super) fn layout_exceeds_limit(
    items: &[Item],
    start: usize,
    projection: Option<LayoutCost>,
    maximum: usize,
) -> bool {
    if let Some(exceeds) = projection.and_then(|cost| cost.exceeds(&items[start..], maximum)) {
        return exceeds;
    }
    if projection.is_none()
        && (!needs_check(items, maximum) || fits_with_shared_styles(items, maximum))
    {
        return false;
    }
    // A high estimate alone must never discard a protection policy.
    // Run only the XLSX commands the dump can emit, discarding each
    // intermediate patch as soon as its exact charge has been counted.
    check_replay(items, start, maximum).unwrap_or(false)
}

#[cold]
fn check_replay(items: &[Item], start: usize, mut remaining: usize) -> crate::Result<bool> {
    use crate::format::xlsx::{create, write::coalesce::Run};
    use crate::{IntoTarget, NewNode, path::IntoPath, transaction::SemanticLimits};

    let mut book = create::create(&crate::CreateOptions::new())?;
    let mut run: Option<Run> = None;
    let limits = SemanticLimits::default();
    for (i, item) in items.iter().enumerate() {
        if item.dump_version.is_some() {
            continue;
        }
        let Some(props) = item.props.as_ref() else {
            return Ok(false);
        };
        let path = item
            .path
            .as_deref()
            .map(IntoTarget::into_target)
            .transpose()?;
        let plan = if let Some(target) = &path {
            match &run {
                Some(current) => current.cell_plan(target, props, &limits)?,
                None => book.cell_plan_with_snapshot_limit(target, props, &limits, remaining)?,
            }
        } else {
            None
        };
        if let Some(current) = &run
            && plan
                .as_ref()
                .is_none_or(|p| current.requires_barrier(p, &limits))
            && let Some(previous) = run.take()
        {
            let (_, commit) = previous.commit()?;
            remaining = remaining.saturating_sub(commit.snapshot_bytes());
            book = commit.into_file();
        }
        if let Some(plan) = plan {
            let current = match &mut run {
                Some(current) => current,
                None => run.insert(Run::new(&book, &limits, remaining, None)?),
            };
            current.stage(plan, i)?;
            continue;
        }
        let budget = limits.with_snapshot_budget(remaining);
        let result = if let Some(target) = path {
            book.set_with_limits(target, props, &budget)
        } else if let (Some(parent), Some(kind)) = (item.parent.as_deref(), item.kind.as_deref()) {
            let node = NewNode::wire(kind).with_props(props)?;
            book.add_with_limits(parent.into_path()?, node, &budget)
                .map(|(commit, _)| commit)
        } else {
            return Ok(false);
        };
        let commit = match result {
            Err(error) if i >= start && error.code() == crate::Code::LimitExceeded => {
                return Ok(true);
            },
            result => result?,
        };
        remaining = remaining.saturating_sub(commit.snapshot_bytes());
        book = commit.into_file();
    }
    Ok(false)
}

/// Each formatted cell and each contiguous run of scalar cells needs
/// one pair of endpoints. Other worksheet features use different patches.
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
    let mut scalar = false;
    let mut n = 0;
    for item in cells {
        let single = item.props.as_ref()?.len() == 1;
        let continuing = single && scalar;
        n += usize::from(!continuing);
        charge = charge.saturating_add(sheet.push(item, continuing)?);
        scalar = single;
    }
    // Size the empty endpoint once. Its layout depends on enabled features.
    // No edits, history or replay snapshots are constructed.
    let blank = litchi_xlsx::Package::new().ok()?.retained_bytes();
    // The name occurs in the catalog, its comparison key and the workbook XML.
    let renamed = name != "Sheet1";
    let name_bytes = encoded_len(name);
    let base = blank - 3 * "Sheet1".len() + 2 * name.len() + name_bytes;
    let book = BOOK - "Sheet1".len() + name_bytes;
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
            layout: (added == 0).then_some(LayoutCost {
                baseline: charge,
                endpoint: base + sheet.growth + sheet.styles + DIRTY,
                sheet: SHEET + sheet.growth,
                book: book + DIRTY,
                // A normalized Unicode key or XML attribute reference can
                // differ from the original spelling at every endpoint. For
                // these 31-character names allow a page per pair of copies.
                name_allowance: if name.is_ascii()
                    && name_bytes == name.len()
                    && !name.contains(['\t', '\r', '\n'])
                {
                    0
                } else {
                    (n + 3) * 4096
                },
            }),
            renamed,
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
    // Fixed payloads of an empty new sheet, its catalog entry and the
    // accompanying package changes. Names grow XML and catalog storage.
    const ADD_SHEET: usize = 3521;
    const SHEET_ENDPOINT: usize = 1177;
    const APP_CREATION: usize = 2266;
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
        layout: None,
        renamed: false,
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
    fn encoded_lengths_include_escapes_across_block_boundaries() {
        for n in 0..70 {
            let value = format!("{}_x0001_&<{}", "A".repeat(n), "ü".repeat(32));
            assert_eq!(encoded_len(&value), value.len() + 6 + 4 + 3);
        }
    }

    #[test]
    fn worksheet_splice_price_tracks_the_real_snapshot_boundary() {
        let blank = create(FileFormat::Xlsx).unwrap();
        for name in ["Sheet1", "Sales"] {
            let mut cells = column(name);
            cells[1].props = Some(
                Props::new()
                    .with(Key::wire("font.italic"), true)
                    .with(Key::wire("value"), "x".repeat(5000)),
            );
            let price = project(&cells, &Props::new(), &Props::new())
                .unwrap()
                .layout
                .unwrap();
            let start = cells.len();
            for props in [
                Props::new().with(Key::wire("gridlines"), false),
                Props::new().with(Key::wire("protect"), true),
                Props::new().with(Key::wire("printTitleRows"), "1:4"),
            ] {
                cells.truncate(start);
                cells.push(set("/sheet[1]".into(), props));
                let actual = blank
                    .batch(&cells, BatchMode::Atomic)
                    .unwrap()
                    .diagnostics()
                    .snapshot_bytes();
                assert_eq!(price.exceeds(&cells[start..], actual - 1), Some(true));
                assert_ne!(price.exceeds(&cells[start..], actual), Some(true));
                assert_eq!(price.exceeds(&cells[start..], actual + 8192), Some(false));
            }
        }
    }

    #[test]
    fn shared_styles_on_multiple_sheets_fit_without_a_replay() {
        let bytes =
            include_bytes!("../../../../../../../test-data/ooxml/xlsx/sheet-state-show.xlsx");
        let file = crate::open_bytes(bytes.to_vec()).unwrap();
        let dump = file.dump().unwrap();
        let limit = SemanticLimits::default().max_snapshot_bytes();
        assert!(fits_with_shared_styles(dump.items(), limit));
    }

    #[test]
    fn coalesced_text_and_formatted_cells_share_endpoints_per_run() {
        for name in ["Sheet1", "Data"] {
            let mut items = column(name);
            for (i, item) in items.iter_mut().enumerate().skip(1) {
                if i % 3 != 0 {
                    item.props = Some(Props::new().with(Key::wire("value"), "abc<&>"));
                }
            }
            check_price(items, Props::new(), Props::new());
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
}
