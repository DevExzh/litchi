//! Bound the history retained by a replay on a fresh XLSX workbook.
//! Each native commit charges both workbook endpoints, both images of
//! every changed part and a Change for every changed cell or dimension.

use super::{BatchItem, Key, Out, SemanticLimits, extent, row_sheet, sheet_number, trial};
use crate::PropValue;
use litchi_xlsx::workbook::{Change, Patch};

// The new package retains 5,920 bytes with all features. Leave room for
// the first edit's calculation flags and different feature combinations.
// A sheet's initial XML is already part of that endpoint.
const BOOK: usize = 6400;
// Initial XML lengths in Package::new().
const SHEET: usize = 177;
const STYLES: usize = 603;
const CHANGE: usize = size_of::<Change>();
const PART: usize = Patch::part_change_overhead("/xl/worksheets/sheet10000.xml");

#[derive(Clone, Copy, Default)]
pub(super) struct Bound {
    pub(super) atomic: usize,
    pub(super) best: usize,
    pub(super) publication: bool,
    pub(super) endpoint: usize,
}

impl Bound {
    fn add(&mut self, bytes: usize) {
        self.atomic = self.atomic.saturating_add(bytes);
        self.best = self.best.saturating_add(bytes);
    }

    pub(super) fn fits(self) -> bool {
        !self.publication
            && self.atomic.max(self.best) <= SemanticLimits::default().max_snapshot_bytes()
    }

    pub(super) fn check(self, out: &Out) -> Option<trial::Modes> {
        use trial::Modes;
        if self.fits() {
            return Some(Modes::Both);
        }
        if oversized_grid(&out.items) {
            return None;
        }
        let limit = SemanticLimits::default().max_snapshot_bytes();
        if self.publication || self.atomic.min(self.best) > limit {
            return Modes::of(out.format, &out.items);
        }
        let (known, uncertain) = if self.best > limit {
            (Modes::Atomic, Modes::BestEffort)
        } else {
            (Modes::BestEffort, Modes::Atomic)
        };
        Some(if uncertain.accepts(out.format, &out.items) {
            Modes::Both
        } else {
            known
        })
    }
}

/// A lower bound for the scalar projection, even after every optional
/// command is removed. Each address occurs once. A formatted value ends
/// the streaming run and retains both workbook endpoints and both images
/// of the changed sheet. Typed dates can still join a run.
pub(super) fn oversized_grid(items: &[BatchItem<'_>]) -> bool {
    let mut room = trial::Budget::history();
    // The empty package retains 5,920 bytes, including a short tab name.
    let mut book = 5800;
    let mut pages = vec![(SHEET, 0); 2];
    for item in items {
        if item.kind.as_deref() == Some("sheet") {
            // Empty sheet, catalog entry and package relationships.
            book += 721 + Patch::sheet_entry_overhead();
        }
        if item.kind.is_some() {
            continue;
        }
        let Some(path) = item.path.as_deref() else {
            continue;
        };
        let Some(sheet) = sheet_number(path) else {
            continue;
        };
        let Some((_, at)) = path.rsplit_once('/') else {
            continue;
        };
        let Some(props) = &item.props else { continue };
        let Some(((key, value), style)) = props.as_slice().split_last() else {
            continue;
        };
        if !matches!(key.as_str(), "value" | "formula") {
            continue;
        }
        let Ok(cell) = litchi_sheet::Cell::from_a1(at) else {
            continue;
        };
        if pages.len() <= sheet {
            pages.resize(sheet + 1, (SHEET, 0));
        }
        let (page, last) = &mut pages[sheet];
        let typed = props.get(Key::wire("type")).is_some();
        if !typed
            && !style.is_empty()
            && !room.take(
                2 * (book + *page)
                    + CHANGE
                    + Patch::part_change_overhead("/xl/worksheets/sheet1.xml"),
            )
        {
            return true;
        }
        let mut bytes = match value {
            PropValue::Text(t) if !typed && key.as_str() == "value" => {
                r#"<c r="" t="inlineStr"><is><t xml:space="preserve"></t></is></c>"#.len()
                    + Patch::inline_string_xml_len(t)
            },
            _ => r#"<c r=""><v>0</v></c>"#.len(),
        } + at.len();
        // The blank stylesheet has no font name. An explicit name
        // therefore needs a nonzero style index, even when reused.
        if props.get(Key::wire("font.name")).is_some() {
            bytes += r#" s="1""#.len();
        }
        let row = cell.row().get() + 1;
        if row > *last {
            *last = row;
            bytes += r#"<row r=""></row>"#.len() + digits(row as usize);
        }
        *page += bytes;
        book += bytes;
    }
    false
}

#[derive(Default)]
struct Page {
    bytes: usize,
    last_row: u32,
    links: bool,
    columns: bool,
}

impl Page {
    fn edit(&self, book: usize) -> usize {
        2 * (book + SHEET + self.bytes) + PART
    }

    fn row(&mut self, row: u32, digits: usize) -> usize {
        if row == self.last_row {
            return 0;
        }
        // Expand sheetData once. Allow two full addresses in dimension.
        let first = self.last_row == 0;
        self.last_row = row;
        usize::from(first) * 32 + r#"<row r=""></row>"#.len() + digits
    }
}

// A contiguous run of ordinary cells is one commit. Best effort also
// stages an empty row edit ahead of a multi-cell run. Rows among cells
// have a bounded lookahead in the atomic batch reader.
#[derive(Default)]
struct Run {
    cells: usize,
    rows: usize,
    gap: usize,
    between: bool,
    start: usize,
    rules: bool,
    columns: bool,
}

impl Run {
    fn row(&mut self, bound: &mut Bound, edit: usize) {
        // An initial cell tail streams before the first row. At the
        // reader's lookahead boundary the next row starts a new edit,
        // with a separate stream for the intervening cells.
        if self.rows == 0 || self.gap >= 32 {
            let edits = usize::from(self.gap != 0)
                + usize::from(self.rows != 0)
                + usize::from(self.between);
            bound.atomic = bound.atomic.saturating_add(edit.saturating_mul(edits));
            self.between = false;
        } else {
            self.between |= self.gap != 0;
        }
        self.rows += 1;
        self.gap = 0;
    }

    fn finish(&mut self, bound: &mut Bound, edit: usize) {
        if self.rows != 0 && self.cells != 0 {
            // In atomic mode the trailing cells stream separately from
            // those between rows. Best effort includes all of them.
            let edits = usize::from(self.between) + usize::from(self.gap != 0);
            bound.atomic = bound.atomic.saturating_add(edit.saturating_mul(edits));
            bound.best = bound.best.saturating_add(edit);
        } else if self.cells > 1 {
            bound.best = bound.best.saturating_add(2 * self.start);
        }
        *self = Self::default();
    }
}

fn digits(value: usize) -> usize {
    value.max(1).ilog10() as usize + 1
}

fn number(n: f64) -> usize {
    if n.abs() < 1e16 && n.fract() == 0.0 {
        (n.abs() as u64).max(1).ilog10() as usize + 1 + usize::from(n.is_sign_negative())
    } else {
        n.to_string().len()
    }
}

fn length(v: &PropValue<'_>) -> usize {
    match v {
        PropValue::Number(n) => number(*n),
        PropValue::Int(n) => n.unsigned_abs().max(1).ilog10() as usize + 1 + usize::from(*n < 0),
        PropValue::Bool(_) => 1,
        _ => v.as_text().map_or(40, Patch::inline_string_xml_len),
    }
}

type Fields<'a> = &'a [(Key<'static>, PropValue<'static>)];

struct Styles<'a> {
    seen: Vec<Fields<'a>>,
    bytes: usize,
}

impl<'a> Styles<'a> {
    /// A repeated style adds only the cell's s attribute. A new one
    /// appends an XF and possibly a font, fill or number format too.
    fn assign(&mut self, fields: Fields<'a>, cell: &mut usize) -> usize {
        let style = match fields.split_last() {
            Some(((k, _), rest)) if matches!(k.as_str(), "formula" | "value") => rest,
            _ => fields,
        };
        // Bound the lookup cost even if every cell is different. Charge
        // uncached styles as new and allow for the full index width.
        let cache = self.seen.len() < 32;
        *cell += 5 + if cache {
            digits(self.seen.len() + 1)
        } else {
            5
        };
        if self.seen.contains(&style) {
            return 0;
        }
        let mut size = 128;
        let mut reusable = cache;
        for (k, v) in style {
            size += match k.as_str() {
                "numberformat" => 64 + length(v),
                "runs" | "merge" => {
                    // Inline, even if the same content appears elsewhere.
                    reusable = false;
                    *cell = cell.saturating_add(32usize.saturating_mul(length(v)));
                    0
                },
                _ => 256 + 2 * length(v),
            };
        }
        if reusable {
            self.seen.push(style);
        }
        self.bytes += size;
        size
    }
}

fn cell_size(fields: Fields<'_>, at: &str, page: &mut Page) -> usize {
    let payload = match fields.split_last() {
        Some(((key, v), _)) if matches!(key.as_str(), "formula" | "value") => {
            let bytes = match v {
                // Typed dates and errors store their text in v. Charging
                // inline strings here repeats the extra markup at every
                // subsequent edit of a pivot source.
                PropValue::Text(_) if fields.iter().any(|(k, _)| k.as_str() == "type") => {
                    r#"<c r="" t="d"><v></v></c>"#.len()
                },
                PropValue::Text(_) if key.as_str() == "value" => {
                    r#"<c r="" t="inlineStr"><is><t xml:space="preserve"></t></is></c>"#.len()
                },
                PropValue::Bool(_) => r#"<c r="" t="b"><v></v></c>"#.len(),
                _ => r#"<c r=""><v></v></c>"#.len(),
            };
            bytes + length(v)
        },
        _ => r#"<c r=""/>"#.len(),
    };
    let split = at
        .as_bytes()
        .iter()
        .position(u8::is_ascii_digit)
        .unwrap_or(0);
    let row = at[split..].parse().unwrap_or(0);
    page.row(row, at.len() - split) + at.len() + payload
}

fn dimensions(count: usize, fields: Fields<'_>, rows: bool, page: &mut Page) -> usize {
    let extra = fields
        .iter()
        .map(|(k, v)| match k.as_str() {
            "height" => r#" ht="" customHeight="1""#.len() + length(v),
            "width" => r#" width="" customWidth="1""#.len() + length(v),
            _ => k.as_str().len() + 8 + length(v),
        })
        .sum::<usize>();
    if rows {
        // Row bands can expand to noncontiguous populated rows. Count
        // each row even when a later cell may reuse it.
        count * (r#"<row r=""/>"#.len() + 7 + extra) + 11
    } else {
        let head = if page.columns {
            0
        } else {
            page.columns = true;
            13
        };
        head + count * (r#"<col min="" max="" width="9.140625"/>"#.len() + 10 + extra)
    }
}

fn link_size(fields: Fields<'_>, page: &mut Page) -> usize {
    let header = if page.links {
        0
    } else {
        page.links = true;
        "<hyperlinks></hyperlinks>".len()
    };
    header
        + "<hyperlink/>".len()
        + fields
            .iter()
            .map(|(k, v)| k.as_str().len() + 4 + length(v))
            .sum::<usize>()
}

/// Estimate in the final order. The book carries the growth of every sheet,
/// while only the changed sheet is retained again in the patch.
pub(super) fn estimate(items: &[BatchItem<'static>]) -> Bound {
    with_reports(items, 0)
}

pub(super) fn with_reports(items: &[BatchItem<'static>], growth: usize) -> Bound {
    let mut total = Bound::default();
    let mut pages = vec![Page::default(), Page::default()];
    let mut book = BOOK;
    let mut page_id = 0;
    let mut run = Run::default();
    let mut styles = Styles {
        seen: Vec::new(),
        bytes: STYLES,
    };
    let mut text = 0usize;
    let mut fields = 0usize;
    let mut rows = 0usize;
    let mut sheet_count = 1;
    // Initial dirty workbook part and endpoint capacity slack.
    total.add(2048);
    for item in items {
        let Some(props) = item.props.as_ref() else {
            run.columns = false;
            continue;
        };
        let path = item
            .path
            .as_deref()
            .or(item.parent.as_deref())
            .unwrap_or_default();
        let kind = item.kind.as_deref();
        let tab = if kind == Some("sheet") {
            sheet_count += 1;
            sheet_count
        } else {
            sheet_number(path).unwrap_or_default()
        };
        let delta = props.as_slice();
        if tab != page_id {
            run.finish(&mut total, pages[page_id].edit(book));
            if tab >= pages.len() {
                pages.resize_with(tab + 1, Page::default);
            }
            page_id = tab;
        }
        let page = &mut pages[tab];
        let edit = page.edit(book);

        let mut units = 1usize;
        let mut more = 0usize;
        let mut additional = 0usize;
        let at = path
            .strip_prefix("/sheet[")
            .and_then(|s| s.split_once("]/"))
            .map(|p| p.1);
        let row = row_sheet(path).is_some();
        let cell = kind.is_none() && !row && at.is_some_and(|s| !s.contains(['[', ':']));
        let plain = cell && matches!(delta, [(k, _)] if matches!(k.as_str(), "formula" | "value"));
        // Dumps emit each column once per sheet. Single-column layout
        // commands share an edit, while bands and number formats do not.
        let column = kind.is_none()
            && at.is_some_and(|a| a.starts_with("col["))
            && props.iter().all(|(key, _)| {
                crate::format::xlsx::COLUMN_WRITE_TABLE
                    .lookup(key.as_str())
                    .is_some()
            });
        let rule = kind == Some("conditionalFormatting") && props.get(Key::wire("type")).is_some();
        // A delayed band can follow cells on its own rows. The row
        // writer cannot move it ahead of those cells in a shared edit.
        let delayed = row
            && run.cells != 0
            && at.is_some_and(|step| {
                let first = step
                    .strip_prefix("row[")
                    .and_then(|s| s.strip_suffix(']'))
                    .or_else(|| step.split_once(':').map(|p| p.0));
                first
                    .and_then(|s| s.parse::<u32>().ok())
                    .is_some_and(|n| n <= page.last_row)
            });
        if delayed && run.cells > 1 {
            // On a refused row group the atomic reader also commits
            // the cell prefix through the empty row stage.
            total.atomic = total.atomic.saturating_add(2 * run.start);
        }
        let group = if (row && !delayed) || plain {
            if run.rules || run.columns {
                run.finish(&mut total, edit);
            }
            let joined = run.cells + run.rows != 0;
            if !joined {
                run.start = book;
            }
            if row {
                run.row(&mut total, edit);
            } else {
                run.cells += 1;
                run.gap += 1;
            }
            joined
        } else if (rule && run.rules) || (column && run.columns) {
            true
        } else {
            run.finish(&mut total, edit);
            run.rules = rule;
            run.columns = column;
            false
        };
        if !group {
            total.add(edit);
        }
        let size = match kind {
            None if row
                || at.is_some_and(|a| {
                    a.starts_with("col[")
                        || (a.contains(':') && !a.bytes().any(|b| b.is_ascii_digit()))
                }) =>
            {
                units = extent(item);
                if row {
                    rows += units;
                }
                if !row && props.get(Key::wire("numberformat")).is_some() {
                    let added = styles.assign(delta, &mut 0);
                    more += added;
                    if added != 0 {
                        additional +=
                            2 * styles.bytes + Patch::part_change_overhead("/xl/styles.xml");
                    }
                }
                dimensions(units, delta, row, page)
            },
            None if cell => {
                let mut n = cell_size(delta, at.expect("checked cell"), page);
                if !plain {
                    let added = styles.assign(delta, &mut n);
                    more += added;
                    if added != 0 {
                        additional +=
                            2 * styles.bytes + Patch::part_change_overhead("/xl/styles.xml");
                    }
                }
                text += n;
                n
            },
            Some("hyperlink") if props.get(Key::wire("url")).is_none() => link_size(delta, page),
            None if path == "/sheet[1]"
                && matches!(delta, [(k, v)] if k.as_str() == "name" && v.as_text() == Some("Sheet1")) =>
            {
                0
            },
            Some("sheet") => {
                let attrs = delta.iter().map(|(_, v)| length(v)).sum::<usize>();
                additional += 8192 + 4 * attrs;
                more += 1400 + 4 * attrs;
                if delta.len() > 1 {
                    more += 2048;
                    additional += edit * 2;
                }
                0
            },
            _ => {
                // Multi-part settings can also change relationships,
                // drawings and styles. Allow two further part pairs.
                let len = delta.iter().map(|(_, v)| length(v)).sum::<usize>();
                text += len;
                let mut n = 512 + 96 * delta.len() + 2 * len;
                match kind {
                    Some("cells") => {
                        fields += delta.len();
                        units = delta.len();
                        n += 128 * delta.len();
                    },
                    _ if rule => {
                        fields += delta.len();
                        n += 1024;
                        additional += 4 * n;
                    },
                    Some("table") => {
                        n += props
                            .get(Key::wire("ref"))
                            .and_then(|p| p.as_text())
                            .and_then(|t| litchi_sheet::Rect::from_a1(t).ok())
                            .map_or(0, |r| 512 * r.columns() as usize);
                    },
                    Some("pivottable") => n += growth,
                    // The cache has at most one button per source row.
                    // The frame, view and links have fixed overhead too.
                    Some("slicer") => n += 8192 + growth / 4 + 4 * len,
                    // A vector adds a second image part, its relationship
                    // and the extension in the drawing.
                    Some("picture")
                        if props
                            .get(Key::wire("src"))
                            .and_then(|p| p.as_text())
                            .is_some_and(|s| s.starts_with("data:image/svg+xml;")) =>
                    {
                        n += 1024;
                        additional += 2 * PART;
                    },
                    // VML, drawing, worksheet, image and payload, their
                    // relationships and content type declarations.
                    Some("ole") => {
                        n += 16384 + len;
                        additional += 4 * edit + 8 * PART;
                    },
                    Some("comment") => n += 2048 + 8 * len,
                    Some("chart") => {
                        // The chart, its style and colour parts and the frame.
                        n += 1536;
                        let series = delta
                            .iter()
                            .filter(|(k, _)| k.as_str().ends_with(".values"))
                            .count();
                        more += 12 * 1024 + 1024 * series + 32 * len;
                        // Each value painted by a rule writes a point shape
                        // with a fill, inversion flag and any series outline.
                        if props.get(Key::wire("colorrule")).is_some() {
                            for (k, v) in delta {
                                if k.as_str().ends_with(".values")
                                    && let Some(text) = v.as_text()
                                {
                                    more += 1024
                                        * (1 + memchr::memchr_iter(b',', text.as_bytes()).count());
                                }
                            }
                        }
                        // The target value occurs once in the command and
                        // once per category in the literal line series.
                        if let Some(line) = props
                            .get(Key::wire("referenceline"))
                            .and_then(PropValue::as_text)
                        {
                            let width = line.split(':').next().unwrap_or_default().len();
                            let count = delta
                                .iter()
                                .filter(|(k, _)| {
                                    k.as_str().ends_with(".values") || k.as_str() == "categories"
                                })
                                .filter_map(|(_, v)| v.as_text())
                                .map(|s| 1 + memchr::memchr_iter(b',', s.as_bytes()).count())
                                .max()
                                .unwrap_or_default();
                            more += 1024 + (48 + width) * count;
                        }
                    },
                    Some("hyperlink") => n += 1536,
                    Some("namedrange") => n += 256,
                    _ => {},
                }
                if !rule {
                    // When the chart parts or the pivot cache and output
                    // have been priced, only existing companion parts remain.
                    // Their before and after images cost at most twice the book
                    // in addition to the worksheet already included in edit.
                    let priced = kind == Some("chart")
                        || growth != 0 && matches!(kind, Some("pivottable" | "slicer"));
                    let parts = if priced { book } else { edit };
                    additional += 2 * parts + 4 * (more + n);
                }
                n
            },
        };
        total.add(
            (units * CHANGE)
                .saturating_add(size.saturating_mul(2))
                .saturating_add(additional),
        );
        if total.atomic.min(total.best) > SemanticLimits::default().max_snapshot_bytes() {
            // Neither mode can be certified. Stop pricing this plan.
            return total;
        }
        page.bytes += size;
        book += size + more;
    }
    run.finish(&mut total, pages[page_id].edit(book));
    // Large imports and worksheet XML have independent publication
    // limits. The native replay is authoritative for those as well.
    // Each escaped reference can introduce another XML event, even
    // when the sheet is well below its byte limit.
    total.endpoint = book;
    total.publication = fields > 30_000
        || rows > 30_000
        || text > 4 * 1024 * 1024
        || (text > 512 * 1024
            && items
                .iter()
                .filter_map(|item| item.props.as_ref())
                .flat_map(|props| props.iter())
                .filter_map(|(_, v)| v.as_text())
                .any(|s| {
                    memchr::memchr3(b'&', b'<', b'>', s.as_bytes()).is_some()
                        || memchr::memchr2(b'\'', b'"', s.as_bytes()).is_some()
                }));
    total
}

// Give the accepted worksheet plan priority over attachment edits. In
// particular a large formatted cell block may fit only as a single import.
impl super::Drawings {
    pub(in crate::batch::dump) fn emit_attachments(out: &mut Out) {
        let objects = std::mem::take(&mut out.xlsx_drawings.attachments);
        if objects.is_empty() {
            return;
        }
        let count = out.items.len();
        let mut ranks = vec![0; count];
        let at = out
            .items
            .iter()
            .position(|i| {
                i.props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("protect")).is_some())
            })
            .unwrap_or(count);
        for (i, (sheet, props)) in objects.into_iter().enumerate() {
            out.add(&format!("/sheet[{sheet}]"), crate::ElementKind::Ole, props);
            ranks.push(i as u32 + 1);
        }
        out.items[at..].rotate_left(count - at);
        ranks[at..].rotate_left(count - at);
        // The scalar bound does not include cache growth from pivot source
        // rows or the results of an array formula.
        let near = !estimate(&out.items).fits()
            || out.items.iter().any(|i| {
                i.kind.as_deref() == Some("pivottable")
                    || i.props
                        .as_ref()
                        .is_some_and(|p| p.get(Key::wire("arrayformula")).is_some())
            });
        let mut omitted = super::Omissions::default();
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            near,
            &|items, _| super::order::history(items),
            &mut |_, _, item| {
                let parent = item.parent.as_deref().unwrap_or_default();
                omitted.count(
                    sheet_number(parent).unwrap_or(0),
                    "embedded objects",
                    1,
                    &|| parent.to_owned(),
                );
            },
        );
        omitted.emit(out);
    }
}

#[cfg(test)]
#[test]
fn initial_endpoint_includes_the_new_calculation_flags() {
    let empty = litchi_xlsx::Package::new().unwrap().retained_bytes();
    let dirty = r#"<calcPr calcId="0" fullCalcOnLoad="true" calcCompleted="false" calcOnSave="true" forceFullCalc="true"/>"#;
    assert!(empty + dirty.len() <= BOOK);
}
