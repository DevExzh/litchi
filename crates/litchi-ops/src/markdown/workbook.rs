//! Worksheet tables in physical tab order. Only stored display text and
//! merge rectangles are retained while measuring a sheet's printable area.
use std::collections::BTreeMap;
use std::fmt::{self, Write};
use std::ops::Range;

use litchi_core::text_output::{DEFAULT_MAX_TEXT_OUTPUT_BYTES, DEFAULT_MAX_TEXT_OUTPUT_CELLS};
#[cfg(workbook_view)]
use litchi_markdown::ToMarkdown;
use litchi_markdown::{MarkdownOptions, TableStyle};

use crate::{Code, Error, Result};
#[cfg(workbook_view)]
use crate::{WorkbookView, view::workbook::Inner};

#[cfg(feature = "numbers")]
mod numbers;

#[cfg(workbook_view)]
impl ToMarkdown for WorkbookView<'_> {
    type Error = Error;

    /// Render one section per worksheet. The first non-empty row of the
    /// trimmed range supplies the table header, and hidden rows and columns
    /// are included. Merges select HTML; of overlapping merges the first in
    /// row and column order is kept. Hidden tabs carry a marker. Excel
    /// formulas use their stored results. Numbers uses one section per
    /// worksheet, showing saved results or the formula when there is none.
    ///
    /// # Errors
    ///
    /// Returns the format's read error, or [`Code::LimitExceeded`] if a
    /// sheet's table or the complete output exceeds its budget.
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        self.render_markdown(options, None)
    }
}

#[cfg(workbook_view)]
impl WorkbookView<'_> {
    pub(super) fn render_markdown(
        &self,
        options: &MarkdownOptions,
        images: Option<&super::inline::ImageBudget>,
    ) -> Result<String> {
        let mut book = Book::new(options);
        book.images = images;
        let result = (|| {
            if options.include_metadata {
                #[cfg(not(feature = "yaml"))]
                return Err(super::yaml_required());
                #[cfg(feature = "yaml")]
                {
                    let metadata = match self.inner() {
                        #[cfg(feature = "xls")]
                        Inner::Xls(file) => file.metadata()?,
                        #[cfg(feature = "xlsx")]
                        Inner::Xlsx(file) => file.metadata()?,
                        #[cfg(feature = "xlsb")]
                        Inner::Xlsb(file) => file.metadata()?,
                        #[cfg(feature = "ods")]
                        Inner::Ods(file) => file.metadata()?,
                        #[cfg(feature = "numbers")]
                        Inner::Numbers { package, .. } => {
                            package.workbook_ref().metadata().cloned()
                        },
                    };
                    if let Some(metadata) = metadata {
                        book.out
                            .write_str(&super::yaml_front_matter(&metadata)?)
                            .map_err(byte_limit)?;
                    }
                }
            }
            match self.inner() {
                #[cfg(feature = "xls")]
                Inner::Xls(file) => file.finish(|| xls(file, &mut book))?,
                #[cfg(feature = "xlsx")]
                Inner::Xlsx(file) => file.write_markdown(&mut book)?,
                #[cfg(feature = "xlsb")]
                Inner::Xlsb(file) => file.write_markdown(&mut book)?,
                #[cfg(feature = "ods")]
                Inner::Ods(file) => file.finish(|| file.write_markdown(&mut book))?,
                #[cfg(feature = "numbers")]
                Inner::Numbers { package, catalog } => {
                    numbers::render(package, catalog, &mut book)?
                },
            }
            Ok(book.finish())
        })();
        result.map_err(|error| super::in_format(error, self.format()))
    }
}

struct Limited {
    text: String,
    max: usize,
}

impl Limited {
    fn new(max: usize) -> Self {
        Self {
            text: String::new(),
            max,
        }
    }
    fn indent(&mut self, width: usize) -> Result<()> {
        if width > self.remaining() {
            return Err(byte_limit(fmt::Error));
        }
        self.text.extend(std::iter::repeat_n(' ', width));
        Ok(())
    }

    fn remaining(&self) -> usize {
        self.max - self.text.len()
    }
}

impl Write for Limited {
    fn write_str(&mut self, text: &str) -> fmt::Result {
        if text.len() > self.remaining() {
            return Err(fmt::Error);
        }
        self.text.push_str(text);
        Ok(())
    }
}

fn byte_limit(_: fmt::Error) -> Error {
    Error::new(
        Code::LimitExceeded,
        "Markdown exceeds the output byte limit",
    )
}

fn cell_limit() -> Error {
    Error::new(Code::LimitExceeded, "table exceeds the Markdown cell limit")
}

pub(crate) struct Book<'a> {
    options: &'a MarkdownOptions,
    out: Limited,
    pub(super) images: Option<&'a super::inline::ImageBudget>,
}

#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "pptx"))]
#[derive(Clone, Copy)]
pub(crate) enum Parts<'a> {
    Eager(&'a litchi_opc::OpcPackage),
    Source(&'a litchi_opc::SourceBackedPackage),
}

#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "pptx"))]
impl Book<'_> {
    pub(crate) fn opc_picture(
        &mut self,
        part: Option<(Parts<'_>, litchi_opc::PackURI)>,
        alt: &str,
    ) -> Result<()> {
        let Some((package, uri)) = part else {
            return self.picture("", &[], alt);
        };
        let Some(images) = self.images else {
            return self.placeholder("Image");
        };
        let source = images.cached(uri.as_str().as_bytes(), &mut || {
            let data;
            let bytes = match package {
                Parts::Eager(package) => {
                    let part = package.get_part(&uri).ok()?;
                    part.ensure_payload().ok()?;
                    part.blob()
                },
                Parts::Source(package) => {
                    data = package.part(&uri).ok()?.data().ok()?;
                    data.as_bytes()
                },
            };
            images.picture_uri(uri.as_str(), bytes)
        });
        self.write_picture(images.labeled(source, alt))
    }
}

impl<'a> Book<'a> {
    pub(super) fn new(options: &'a MarkdownOptions) -> Self {
        Self {
            options,
            images: None,
            out: Limited::new(DEFAULT_MAX_TEXT_OUTPUT_BYTES as usize),
        }
    }

    #[cfg(any(feature = "pages", feature = "keynote", feature = "pptx"))]
    pub(super) fn push(&mut self, value: impl fmt::Display) -> Result<()> {
        write!(self.out, "{value}").map_err(byte_limit)
    }

    pub(super) fn finish(self) -> String {
        self.out.text
    }

    #[cfg(workbook_view)]
    pub(crate) fn heading(&mut self, name: &str, hidden: bool) -> Result<()> {
        self.out.write_str("# ").map_err(byte_limit)?;
        self.out
            .write_str(&litchi_markdown::escape::heading(
                litchi_markdown::escape::trim_block_breaks(name),
                self.options.line_break_style,
            ))
            .map_err(byte_limit)?;
        self.out
            .write_str(if hidden { " (hidden)\n\n" } else { "\n\n" })
            .map_err(byte_limit)
    }

    pub(crate) fn grid(&self) -> Grid {
        Grid {
            arena: Limited::new(self.out.remaining()),
            cells: Vec::new(),
            merges: Vec::new(),
            bounds: None,
        }
    }

    pub(crate) fn placeholder(&mut self, kind: &str) -> Result<()> {
        write!(self.out, "![{kind}]\n\n").map_err(byte_limit)
    }

    #[cfg(any(feature = "xlsx", feature = "xlsb", feature = "pptx", feature = "ods"))]
    pub(crate) fn exporting_images(&self) -> bool {
        self.images.is_some()
    }

    #[cfg(feature = "ods")]
    pub(crate) fn object_label(&mut self, alt: String) -> Result<()> {
        self.write_picture(Some(super::inline::EmbeddedImage::placeholder(alt)))
    }

    pub(crate) fn picture(&mut self, hint: &str, data: &[u8], alt: &str) -> Result<()> {
        let Some(images) = self.images else {
            return self.placeholder("Image");
        };
        self.write_picture(images.picture(hint, data, alt))
    }

    #[inline(never)]
    fn write_picture(&mut self, image: Option<super::inline::EmbeddedImage>) -> Result<()> {
        if let Some(image) = image {
            // Append directly so even a large inline URI needs no temporary copy.
            image.write(&mut self.out.text);
            if self.out.text.len().saturating_add(2) > self.out.max {
                return Err(byte_limit(fmt::Error));
            }
            self.out.text.push_str("\n\n");
        }
        Ok(())
    }

    pub(crate) fn table(&mut self, mut grid: Grid) -> Result<()> {
        let Some(mut bounds) = grid.bounds else {
            return Ok(());
        };
        grid.cells.sort_unstable_by_key(|cell| cell.0);
        for &merge in &grid.merges {
            if grid
                .cells
                .binary_search_by_key(&(merge.r, merge.c), |cell| cell.0)
                .is_ok()
            {
                bounds.include(merge)?;
            }
        }
        grid.merges.retain_mut(|merge| {
            merge.r = merge.r.max(bounds.r);
            merge.c = merge.c.max(bounds.c);
            merge.end_r = merge.end_r.min(bounds.end_r);
            merge.end_c = merge.end_c.min(bounds.end_c);
            merge.r <= merge.end_r
                && merge.c <= merge.end_c
                && (merge.r != merge.end_r || merge.c != merge.end_c)
        });
        // BIFF can list the same range twice. Each occurrence describes the
        // same HTML span.
        grid.merges
            .sort_unstable_by_key(|m| (m.r, m.c, m.end_r, m.end_c));
        grid.merges.dedup();
        let style = super::table::style(self.options.table_style, !grid.merges.is_empty());
        let html = style != TableStyle::Markdown;
        let styled = style == TableStyle::StyledHtml;
        let indent = self.options.html_table_indent;
        let mut cells = grid.cells.iter().peekable();
        let mut merges = grid.merges.into_iter().peekable();
        let mut active = BTreeMap::<u32, Rectangle>::new();
        if html {
            self.out
                .write_str(if styled { "<table>\n" } else { "<table>" })
                .map_err(byte_limit)?;
        }
        for r in bounds.r..=bounds.end_r {
            let tag = if r == bounds.r { "th" } else { "td" };
            active.retain(|_, m| m.end_r >= r);
            while let Some(m) = merges.next_if(|m| m.r == r) {
                // Overlapping spans cannot form an HTML table. The first
                // merge in row and column order wins; a later merge that
                // overlaps it renders its cells unmerged.
                if active
                    .range(..=m.end_c)
                    .next_back()
                    .is_some_and(|(_, other)| other.end_c >= m.c)
                {
                    continue;
                }
                active.insert(m.c, m);
            }
            if styled {
                self.out.indent(indent)?;
                self.out.write_str("<tr>\n").map_err(byte_limit)?;
            } else {
                self.out
                    .write_str(if html { "<tr>" } else { "|" })
                    .map_err(byte_limit)?;
            }
            let mut c = u64::from(bounds.c);
            let mut spans = active.values().peekable();
            while c <= u64::from(bounds.end_c) {
                let col = c as u32;
                let span = spans.next_if(|m| m.c == col);
                let width = span.map_or(1, |m| 1 + u64::from(m.end_c - col));
                c += width;
                if span.is_some_and(|m| m.r < r) {
                    continue;
                }
                while cells.next_if(|cell| cell.0 < (r, col)).is_some() {}
                let text = cells.next_if(|cell| cell.0 == (r, col)).map_or("", |cell| {
                    &grid.arena.text[cell.1.start as usize..cell.1.end as usize]
                });
                if html {
                    if styled {
                        self.out.indent(indent.saturating_mul(2))?;
                    }
                    let rows = span.map_or(1, |m| 1 + (m.end_r - r) as usize);
                    super::table::html_cell_start(&mut self.out, tag, width as usize, rows)
                        .map_err(byte_limit)?;
                    super::table::html_text(&mut self.out, text).map_err(byte_limit)?;
                    write!(self.out, "</{tag}>").map_err(byte_limit)?;
                    if styled {
                        self.out.write_char('\n').map_err(byte_limit)?;
                    }
                } else {
                    self.out.write_char(' ').map_err(byte_limit)?;
                    super::table::inline_text(&mut self.out, text, "<br>").map_err(byte_limit)?;
                    self.out.write_str(" |").map_err(byte_limit)?;
                }
            }
            if styled {
                self.out.indent(indent)?;
                self.out.write_str("</tr>\n").map_err(byte_limit)?;
            } else {
                self.out
                    .write_str(if html { "</tr>" } else { "\n" })
                    .map_err(byte_limit)?;
            }
            if !html && r == bounds.r {
                self.out.write_char('|').map_err(byte_limit)?;
                for _ in bounds.c..=bounds.end_c {
                    self.out.write_str("----------|").map_err(byte_limit)?;
                }
                self.out.write_char('\n').map_err(byte_limit)?;
            }
        }
        self.out
            .write_str(if html { "</table>\n\n" } else { "\n" })
            .map_err(byte_limit)
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
struct Rectangle {
    r: u32,
    c: u32,
    end_r: u32,
    end_c: u32,
}

impl Rectangle {
    fn include(&mut self, other: Self) -> Result<()> {
        self.r = self.r.min(other.r);
        self.c = self.c.min(other.c);
        self.end_r = self.end_r.max(other.end_r);
        self.end_c = self.end_c.max(other.end_c);
        let rows = 1 + u64::from(self.end_r - self.r);
        let cols = 1 + u64::from(self.end_c - self.c);
        if rows.saturating_mul(cols) > DEFAULT_MAX_TEXT_OUTPUT_CELLS {
            return Err(cell_limit());
        }
        Ok(())
    }
}

pub(crate) struct Grid {
    arena: Limited,
    cells: Vec<((u32, u32), Range<u32>)>,
    merges: Vec<Rectangle>,
    bounds: Option<Rectangle>,
}

impl Grid {
    /// Document and slide tables have physical bounds, including blank cells.
    #[cfg(any(feature = "pptx", feature = "pages", feature = "keynote"))]
    pub(super) fn include_cell(&mut self, r: u32, c: u32) -> Result<()> {
        let cell = Rectangle {
            r,
            c,
            end_r: r,
            end_c: c,
        };
        self.bounds.get_or_insert(cell).include(cell)
    }

    pub(crate) fn cell(&mut self, r: u32, c: u32, text: impl fmt::Display) -> Result<()> {
        let start = self.arena.text.len();
        write!(self.arena, "{text}").map_err(byte_limit)?;
        self.record(r, c, start..self.arena.text.len())
    }

    #[cfg(any(feature = "xls", feature = "xlsb"))]
    fn repeat(&mut self, r: u32, c: u32, range: Range<usize>) -> Result<()> {
        // Reusing display text must charge exactly the bytes that formatting
        // it again would have written, even under a tight Markdown limit.
        if range.len() > self.arena.remaining() {
            return Err(byte_limit(fmt::Error));
        }
        self.arena.max -= range.len();
        self.record(r, c, range)
    }

    fn record(&mut self, r: u32, c: u32, range: Range<usize>) -> Result<()> {
        if range.is_empty() {
            return Ok(());
        }
        let coordinate = Rectangle {
            r,
            c,
            end_r: r,
            end_c: c,
        };
        self.bounds.get_or_insert(coordinate).include(coordinate)?;
        // The arena shares the workbook byte limit, so both offsets fit
        // in 32 bits even on a sheet with millions of stored cells.
        const { assert!(DEFAULT_MAX_TEXT_OUTPUT_BYTES <= u32::MAX as u64) }
        self.cells
            .push(((r, c), range.start as u32..range.end as u32));
        Ok(())
    }

    // Include empty anchors before trimming. Otherwise a stored value in a
    // covered cell could become the first visible value of a clipped span.
    #[cfg(any(feature = "keynote", feature = "pages"))]
    pub(super) fn iwork_merge(&mut self, r: u32, c: u32, end_r: u32, end_c: u32) -> Result<()> {
        let rect = Rectangle { r, c, end_r, end_c };
        self.bounds.get_or_insert(rect).include(rect)?;
        self.merge(r, c, end_r, end_c)
    }

    pub(crate) fn merge(&mut self, r: u32, c: u32, end_r: u32, end_c: u32) -> Result<()> {
        if self.merges.len() as u64 >= DEFAULT_MAX_TEXT_OUTPUT_CELLS {
            return Err(cell_limit());
        }
        self.merges.push(Rectangle { r, c, end_r, end_c });
        Ok(())
    }
}

/// XLSB style IDs are workbook-wide. Keep common codes in a small
/// direct lookup and sparse or large IDs in the map.
#[cfg(feature = "xlsb")]
#[derive(Default)]
pub(crate) struct XlsbCodes {
    common: [Option<String>; 32],
    other: std::collections::HashMap<u32, Option<String>>,
}

#[cfg(feature = "xlsb")]
impl XlsbCodes {
    pub(crate) fn get(
        &mut self,
        id: u32,
        resolve: impl FnOnce() -> Result<String>,
    ) -> Result<&str> {
        let slot = match self.common.get_mut(id as usize) {
            Some(slot) => slot,
            None => self.other.entry(id).or_default(),
        };
        Ok(match slot {
            Some(code) => code,
            None => slot.insert(resolve()?),
        })
    }
}

/// XLS and XLSB store a style index alongside each number. A sheet has a single
/// date system and one resolved display code per style. Reuse the arena
/// ranges of repeated numbers, including when rows alternate between styles.
#[cfg(any(feature = "xls", feature = "xlsb"))]
#[derive(Default)]
pub(crate) struct NumberCache {
    entries: [Option<(u32, u64, Range<usize>)>; 32],
}

#[cfg(any(feature = "xls", feature = "xlsb"))]
impl NumberCache {
    pub(crate) fn cell(
        &mut self,
        grid: &mut Grid,
        position: (u32, u32),
        style: u32,
        value: &litchi_core::sheet::CellValue,
        code: &str,
        date_1904: bool,
    ) -> Result<()> {
        let (row, col) = position;
        // General and the plain text placeholder preserve a string verbatim.
        // Other codes can have a custom fourth section for text.
        if let litchi_core::sheet::CellValue::String(text) = value
            && matches!(code, "General" | "@")
        {
            let start = grid.arena.text.len();
            grid.arena.write_str(text).map_err(byte_limit)?;
            return grid.record(row, col, start..grid.arena.text.len());
        }
        let display = litchi_sheet::number_format::display(value, code, date_1904);
        let litchi_core::sheet::CellValue::Float(number) = value else {
            return grid.cell(row, col, display);
        };
        let bits = number.to_bits();
        // Mix the exponent and high mantissa as well as the low bits so
        // whole numbers do not all select the same entry.
        let hash = bits ^ (bits >> 32) ^ (bits >> 48) ^ u64::from(style);
        let index = hash as usize % self.entries.len();
        let slot = &mut self.entries[index];
        if let Some((previous_style, previous_bits, range)) = slot
            && *previous_style == style
            && *previous_bits == bits
        {
            return grid.repeat(row, col, range.clone());
        }
        let start = grid.arena.text.len();
        grid.cell(row, col, display)?;
        *slot = Some((style, bits, start..grid.arena.text.len()));
        Ok(())
    }
}

#[cfg(feature = "xls")]
fn xls(file: &crate::format::xls::Xls, book: &mut Book<'_>) -> Result<()> {
    use litchi_core::sheet::{Cell as _, CellValue};
    use litchi_xls::sheet_features::{DrawingKind, FeatureSet};
    let package = file.owner();
    let reader = package.reader_ref()?;
    let styles = reader.formatting();
    // The XF table is common to every sheet. Keep a bounded direct lookup
    // for the low indices and resolve higher ones through the same table.
    let mut codes = [None; 64];
    let date_1904 = matches!(reader.date_system(), litchi_xls::DateSystem::Excel1904);
    let mut chart_counts = vec![0; reader.sheets().len()];
    let chart_inventory = (|| -> Result<()> {
        let mut charts = package.edit_charts()?;
        for chart in charts.charts()? {
            if let litchi_xls::chart::Location::Embedded { sheet_index, .. } = chart.location
                && let Some(count) = chart_counts.get_mut(sheet_index)
            {
                *count += 1;
            }
        }
        Ok(())
    })();
    let drawings = std::cell::OnceCell::new();
    for (pos, tab) in reader.sheets().iter().enumerate() {
        book.heading(tab.name(), !tab.is_visible())?;
        let Some(index) = tab.parsed_worksheet_index() else {
            book.placeholder(if tab.kind() == litchi_xls::SheetKind::ChartSheet {
                "Chart"
            } else {
                "Non-worksheet tab"
            })?;
            continue;
        };
        let sheet = reader.xls_worksheet(index)?;
        let mut grid = book.grid();
        let mut numbers = NumberCache::default();
        sheet.visit_stored_cells(|view| {
            let litchi_xls::worksheet::StoredCellView::Cell(cell) = view else {
                return Ok(());
            };
            let xf = cell.xf_index();
            if matches!(cell.value(), CellValue::Empty) {
                return Ok(());
            }
            let resolve = || crate::view::sheet::display::xls(styles, xf);
            let code = match codes.get_mut(usize::from(xf)) {
                Some(slot) => *slot.get_or_insert_with(resolve),
                None => resolve(),
            };
            numbers.cell(
                &mut grid,
                (cell.row(), cell.column()),
                u32::from(xf),
                cell.value(),
                code,
                date_1904,
            )
        })?;
        for m in sheet.merged_cells() {
            grid.merge(
                m.first_row.into(),
                m.first_col.into(),
                m.last_row.into(),
                m.last_col.into(),
            )?;
        }
        book.table(grid)?;
        for _ in 0..chart_counts[pos] {
            book.placeholder("Chart")?;
        }
        match package.sheet_features(pos, FeatureSet::DRAWINGS) {
            Ok(features) => {
                if !features
                    .drawings
                    .iter()
                    .any(|d| d.kind == DrawingKind::Picture)
                {
                    continue;
                }
                let lookup = book.images.and_then(|images| {
                    let (reader, pictures) = drawings
                        .get_or_init(|| {
                            let reader = package.sheet_feature_reader().ok()?;
                            let pictures = reader.pictures().ok()??;
                            Some((reader, pictures))
                        })
                        .as_ref()?;
                    let objects = reader.worksheet(pos).ok()?.drawing_content().drawings;
                    Some((images, pictures, objects))
                });
                for (order, drawing) in features.drawings.into_iter().enumerate() {
                    if drawing.kind != DrawingKind::Picture {
                        continue;
                    }
                    // Both projections use the same OfficeArt stacking order.
                    let alt = drawing.description.as_deref().unwrap_or_default();
                    let Some((images, pictures, objects)) = lookup.as_ref() else {
                        book.picture("", &[], alt)?;
                        continue;
                    };
                    let id = objects
                        .get(order)
                        .filter(|o| o.drawing.shape_id == drawing.shape_id)
                        .and_then(|o| o.picture_id);
                    let source = id.and_then(|id| {
                        images.cached(&id.to_le_bytes(), &mut || {
                            let file = pictures.get(id).ok()??;
                            let data =
                                file.file_data_within(images.remaining())
                                    .ok()?
                                    .or_else(|| {
                                        images.exhausted();
                                        None
                                    })?;
                            images.picture_uri(file.extension(), &data)
                        })
                    });
                    book.write_picture(images.labeled(source, alt))?;
                }
            },
            Err(error) => book.optional_inventory(error.into(), "Drawing inventory unavailable")?,
        }
    }
    if let Err(error) = chart_inventory {
        book.optional_inventory(error, "Chart inventory unavailable")?;
    }
    Ok(())
}

impl Book<'_> {
    #[cfg(feature = "xls")]
    fn optional_inventory(&mut self, error: Error, label: &str) -> Result<()> {
        match error.code() {
            // The worksheet grid is independent of an unsupported drawing or
            // chart grammar. Source, allocation and policy failures propagate.
            Code::UnsupportedCapability | Code::UnsupportedElement | Code::CorruptFile => {
                self.placeholder(label)
            },
            _ => Err(error),
        }
    }
}

#[cfg(all(test, workbook_view))]
mod tests {
    use super::*;

    #[cfg(any(feature = "xls", feature = "xlsb"))]
    #[test]
    fn repeated_workbook_numbers_preserve_format_and_consume_the_full_budget() -> Result<()> {
        use litchi_core::sheet::CellValue::Float;
        let options = MarkdownOptions::new();
        let book = Book {
            options: &options,
            images: None,
            out: Limited::new(11),
        };
        let mut grid = book.grid();
        let mut cache = NumberCache::default();
        cache.cell(&mut grid, (0, 0), 1, &Float(0.5), "0.00", false)?;
        cache.cell(&mut grid, (0, 1), 2, &Float(0.5), "0%", false)?;
        cache.cell(&mut grid, (0, 2), 1, &Float(0.5), "0.00", false)?;
        assert_eq!(grid.arena.text, "0.5050%");
        assert_eq!(grid.cells[0].1, grid.cells[2].1);
        assert_eq!(grid.arena.remaining(), 0);
        let error = cache
            .cell(&mut grid, (0, 3), 1, &Float(0.5), "0.00", false)
            .unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
        assert_eq!(grid.cells.len(), 3);
        Ok(())
    }

    #[cfg(any(feature = "xls", feature = "xlsb"))]
    #[test]
    fn number_cache_collisions_do_not_replace_cell_values() -> Result<()> {
        use litchi_core::sheet::CellValue::Float;
        let options = MarkdownOptions::new();
        let mut book = Book {
            options: &options,
            images: None,
            out: Limited::new(256),
        };
        let mut grid = book.grid();
        let mut cache = NumberCache::default();
        for (row, value) in [(0, 1.0), (1, 4.0), (2, 1.0)] {
            cache.cell(&mut grid, (row, 0), 1, &Float(value), "0.0", false)?;
        }
        book.table(grid)?;
        assert_eq!(book.out.text, "| 1.0 |\n|----------|\n| 4.0 |\n| 1.0 |\n\n");
        Ok(())
    }

    #[cfg(any(feature = "xls", feature = "xlsb"))]
    #[test]
    fn string_tables_keep_custom_formats_and_escaping_with_a_tight_budget() -> Result<()> {
        use litchi_core::sheet::CellValue;
        let options = MarkdownOptions::new();
        let expected = "| A\\|B |\n|----------|\n| 中 |\n| Name Bob |\n\n";
        for limit in [expected.len(), expected.len() - 1] {
            let mut book = Book {
                options: &options,
                images: None,
                out: Limited::new(limit),
            };
            let mut grid = book.grid();
            let mut numbers = NumberCache::default();
            for (row, code, text) in [
                (0, "General", "A|B"),
                (1, "@", "中"),
                (2, r#"0;0;0;"Name "@"#, "Bob"),
            ] {
                numbers.cell(
                    &mut grid,
                    (row, 0),
                    row,
                    &CellValue::String(text.into()),
                    code,
                    false,
                )?;
            }
            let result = book.table(grid);
            if limit == expected.len() {
                result?;
                assert_eq!(book.out.text, expected);
            } else {
                assert_eq!(result.unwrap_err().code(), Code::LimitExceeded);
            }
        }
        Ok(())
    }

    #[cfg(feature = "xlsb")]
    #[test]
    fn xlsb_display_codes_resolve_once_for_small_and_sparse_style_ids() -> Result<()> {
        let mut codes = XlsbCodes::default();
        for id in [0, 31, 32, u32::MAX] {
            let err = codes.get(id, || Err(cell_limit())).unwrap_err();
            assert_eq!(err.code(), Code::LimitExceeded);
            assert_eq!(codes.get(id, || Ok(id.to_string()))?, id.to_string());
        }
        for id in [u32::MAX, 0, 32, 31] {
            assert_eq!(codes.get(id, || Err(cell_limit()))?, id.to_string());
        }
        assert_eq!(codes.other.len(), 2);
        Ok(())
    }

    #[test]
    fn compact_cell_offsets_retain_wide_utf8_ranges_after_sorting() -> Result<()> {
        let options = MarkdownOptions::new();
        let mut book = Book {
            options: &options,
            images: None,
            out: Limited::new(DEFAULT_MAX_TEXT_OUTPUT_BYTES as usize),
        };
        let mut grid = book.grid();
        let wide = "é".repeat(32_769);
        grid.cell(2, 0, &wide)?;
        grid.cell(1, 0, "First")?;
        assert_eq!(size_of_val(&grid.cells[0]), 16);
        assert_eq!(grid.cells[1].1, 65_538..65_543);
        book.table(grid)?;
        assert_eq!(
            book.out.text,
            format!("| First |\n|----------|\n| {wide} |\n\n")
        );
        Ok(())
    }

    #[cfg(feature = "xls")]
    #[test]
    fn repeated_display_text_counts_toward_the_sheet_budget() -> Result<()> {
        let options = MarkdownOptions::new();
        let book = Book {
            options: &options,
            images: None,
            out: Limited::new(7),
        };
        let mut grid = book.grid();
        grid.cell(1, 1, "123")?;
        grid.repeat(1, 2, 0..3)?;
        grid.cell(1, 3, "4")?;
        assert_eq!(grid.arena.text, "1234");
        assert_eq!(grid.cells[1], ((1, 2), 0..3));
        assert_eq!(
            grid.repeat(1, 4, 0..3).unwrap_err().code(),
            Code::LimitExceeded
        );
        assert_eq!(grid.cells.len(), 3);
        Ok(())
    }

    #[test]
    fn cell_display_and_workbook_tables_agree_on_both_open_routes() -> Result<()> {
        use crate::vocab::keys::DISPLAY;
        for (extension, enabled) in [
            ("xls", cfg!(feature = "xls")),
            ("xlsx", cfg!(feature = "xlsx")),
            ("xlsb", cfg!(feature = "xlsb")),
            ("ods", cfg!(feature = "ods")),
        ] {
            if !enabled {
                continue;
            }
            let path =
                crate::tests::test_data(&format!("workbook-display/formatted-sheets.{extension}"));
            for file in [
                crate::open(&path)?,
                crate::open_bytes(std::fs::read(&path)?)?,
            ] {
                for (address, expected) in [
                    ("B4", "2024-01-02"),
                    ("C4", "12.5%"),
                    ("D4", "$1,234.50"),
                    ("E4", "$2,469.00"),
                    ("F4", "A|B\nC & <D>"),
                    ("G4", "#N/A"),
                    ("Z99", ""),
                ] {
                    let path = format!("/Summary/{address}");
                    let cell = file.get(path.as_str())?;
                    let display = cell.get(DISPLAY)?;
                    #[cfg(feature = "xls")]
                    if let Some(xls_cell) = cell.as_xls() {
                        assert_eq!(display, xls_cell.display()?);
                    }
                    assert_eq!(
                        display.as_deref().unwrap_or_default(),
                        expected,
                        "{extension} {address}"
                    );
                }
                let markdown = file.to_markdown()?;
                assert!(markdown.contains(r"A\|B<br>C \& \<D\>"));
                let hard = MarkdownOptions::new()
                    .with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
                assert_eq!(file.to_markdown_with_options(&hard)?, markdown);
                assert!(markdown.starts_with(
                    "# Summary\n\n| Date | Rate | Revenue | Cached | Notes | Error |"
                ));
                assert!(markdown.contains(r"| 2024\-01\-02 | 12.5% | \$1,234.50 | \$2,469.00 |"));
                assert!(
                    markdown
                        .contains("# Detail (hidden)\n\n<table><tr><th colspan=\"2\">Quarter</th>")
                );
                assert!(markdown.contains("<td rowspan=\"2\">North</td>"));
            }
        }
        Ok(())
    }

    #[test]
    fn lf_and_crlf_each_make_one_html_break_in_all_table_styles() -> Result<()> {
        for style in [
            TableStyle::Markdown,
            TableStyle::MinimalHtml,
            TableStyle::StyledHtml,
        ] {
            let options = MarkdownOptions::default().with_table_style(style);
            let mut book = Book {
                options: &options,
                images: None,
                out: Limited::new(1024),
            };
            let mut grid = book.grid();
            grid.cell(0, 0, "A\nB\r\nC")?;
            book.table(grid)?;
            assert!(book.out.text.contains("A<br>B<br>C"));
            assert!(!book.out.text.contains('\r'));
        }
        Ok(())
    }

    #[test]
    fn sparse_bounds_and_escaped_headers() -> Result<()> {
        let options = MarkdownOptions::new();
        let mut book = Book {
            options: &options,
            images: None,
            out: Limited::new(256),
        };
        let mut grid = book.grid();
        grid.cell(1_048_575, 16_382, "a|b\r\nc")?;
        grid.cell(1_048_575, 16_383, "last")?;
        grid.merge(0, 0, 100, 100)?;
        book.table(grid)?;
        assert_eq!(
            book.out.text,
            "| a\\|b<br>c | last |\n|----------|----------|\n\n"
        );
        let mut html = String::new();
        super::super::table::html_text(&mut html, "a|b\r\nc").unwrap();
        assert_eq!(html, "a|b<br>c");
        let mut grid = book.grid();
        grid.cell(0, 0, "a")?;
        let error = grid.cell(1_048_575, 16_383, "b").unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
        Ok(())
    }

    #[cfg(feature = "pages")]
    #[test]
    fn an_empty_iwork_anchor_does_not_promote_a_covered_value() -> Result<()> {
        let options = MarkdownOptions::new();
        let mut book = Book {
            options: &options,
            images: None,
            out: Limited::new(256),
        };
        let mut grid = book.grid();
        grid.iwork_merge(0, 0, 0, 1)?;
        grid.cell(0, 1, "covered")?;
        book.table(grid)?;
        assert_eq!(
            book.out.text,
            "<table><tr><th colspan=\"2\"></th></tr></table>\n\n"
        );
        Ok(())
    }

    #[test]
    fn duplicate_merge_records_describe_one_html_span() -> Result<()> {
        let options = MarkdownOptions::new();
        let mut book = Book {
            options: &options,
            images: None,
            out: Limited::new(256),
        };
        let mut grid = book.grid();
        grid.cell(1, 2, "heading")?;
        grid.merge(1, 2, 2, 3)?;
        grid.merge(1, 2, 2, 3)?;
        book.table(grid)?;
        assert_eq!(
            book.out.text,
            "<table><tr><th colspan=\"2\" rowspan=\"2\">heading</th></tr><tr></tr></table>\n\n"
        );
        Ok(())
    }

    #[test]
    fn overlapping_merges_keep_the_first_and_render_later_ones_unmerged() -> Result<()> {
        let options = MarkdownOptions::new();
        let mut book = Book {
            options: &options,
            images: None,
            out: Limited::new(512),
        };
        let mut grid = book.grid();
        grid.cell(0, 0, "A")?;
        grid.cell(1, 1, "hidden")?;
        grid.cell(1, 2, "B")?;
        grid.cell(2, 2, "C")?;
        grid.merge(0, 0, 1, 1)?;
        // Overlaps the first merge at B2.
        grid.merge(1, 1, 2, 2)?;
        // Starts in a row the first merge covers, beside it.
        grid.merge(1, 2, 1, 3)?;
        book.table(grid)?;
        assert_eq!(
            book.out.text,
            concat!(
                "<table><tr><th colspan=\"2\" rowspan=\"2\">A</th><th></th><th></th></tr>",
                "<tr><td colspan=\"2\">B</td></tr>",
                "<tr><td></td><td></td><td>C</td><td></td></tr></table>\n\n"
            )
        );
        Ok(())
    }

    #[test]
    fn a_large_html_indent_returns_the_byte_limit() -> Result<()> {
        let options = MarkdownOptions::new()
            .with_table_style(TableStyle::StyledHtml)
            .with_html_table_indent(usize::MAX);
        let mut book = Book {
            options: &options,
            images: None,
            out: Limited::new(128),
        };
        let mut grid = book.grid();
        grid.cell(0, 0, "A")?;
        assert_eq!(book.table(grid).unwrap_err().code(), Code::LimitExceeded);
        Ok(())
    }

    #[test]
    fn markup_and_merged_area_are_budgeted() -> Result<()> {
        let options = MarkdownOptions::new();
        let mut book = Book {
            options: &options,
            images: None,
            out: Limited::new(8),
        };
        let mut grid = book.grid();
        grid.cell(0, 0, "a|b")?;
        assert_eq!(book.table(grid).unwrap_err().code(), Code::LimitExceeded);
        book.out = Limited::new(64);
        let mut grid = book.grid();
        grid.cell(0, 0, "A")?;
        grid.merge(0, 0, 1_048_575, 16_383)?;
        assert_eq!(book.table(grid).unwrap_err().code(), Code::LimitExceeded);
        Ok(())
    }
}
