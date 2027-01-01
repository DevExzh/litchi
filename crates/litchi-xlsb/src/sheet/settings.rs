//! Part-level edits of Excel binary worksheet settings.

use crate::package::chartsheet::{Color, ColorType};
use crate::package::error::Result;
use crate::part_edit::{Rank, SheetLayout, Staged, family, record_with_limits, snapshot_options};
use crate::raw::{Encoder, Limits, Records, kind};
use litchi_sheet::{
    Cell, Rect,
    view::{Pane, Position, Scale, Split, State, View},
};
use std::ops::Range;

mod dimensions;
mod table;
pub use dimensions::{FormulaResult, Layout, Line, OutdatedResult, Resize, ResultCell};
pub(crate) use table::references::{formulas, invalidate_tables, is_named as names_table};
pub(crate) use table::{relabel, write_totals};
mod page;
mod pivot;
pub(crate) mod print;
pub(crate) mod titles;
mod workbook;
pub use print::{HeaderFooter, HeaderFooterSettings, PrintContent};

family!("worksheet settings");
snapshot_options!("worksheet settings");

/// Worksheet settings describe a single worksheet at a time.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {
    /// The selected worksheet.
    Worksheet,
}

/// The order in which worksheet columns appear in the primary view.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Direction {
    /// Column A is on the left.
    LeftToRight,
    /// Column A is on the right.
    RightToLeft,
}

/// A partial change to worksheet display and print settings.
#[derive(Default, Debug)]
pub struct Change {
    /// Set or clear the frozen-pane anchor.
    pub freeze: Option<Option<Cell>>,
    /// Set the primary view's zoom percentage.
    pub zoom: Option<Scale>,
    /// Set or clear the worksheet tab colour.
    pub tab_color: Option<Option<Color>>,
    /// Enable or remove sheet protection.
    pub protect: Option<bool>,
    /// Set or clear the sheet-scoped print area.
    pub print_area: Option<Option<Rect>>,
    /// Set or clear the worksheet auto-filter.
    pub auto_filter: Option<Option<crate::sheet::AutoFilter>>,
}

/// A detached worksheet settings edit.
#[derive(Debug, Clone)]
pub struct Edit {
    staged: Staged,
    options: EditOptions,
    /// Formulas that need a new result, in tab, row and column order.
    outdated: Vec<OutdatedResult>,
    hidden: Vec<(usize, u32)>,
    date_changed: bool,
    changed_tables: Vec<u32>,
    /// Worksheets and tables whose records were copied without reading them fully.
    copied: Vec<litchi_opc::PackURI>,
}

impl crate::Package {
    /// Start an edit of worksheet settings with a retained-payload ceiling.
    pub fn edit_worksheet_settings_with_options(&self, options: EditOptions) -> Result<Edit> {
        Ok(Edit::over(Staged::of_package(self)?, options))
    }
}

impl Edit {
    /// Continue an edit whose parts are staged already.
    fn over(staged: Staged, options: EditOptions) -> Self {
        Self {
            staged,
            options,
            outdated: Vec::new(),
            hidden: Vec::new(),
            date_changed: false,
            changed_tables: Vec::new(),
            copied: Vec::new(),
        }
    }

    /// Change one worksheet's settings, maintaining the binary index and preserving unrelated records.
    pub fn set(&mut self, sheet: usize, change: &Change) -> Result<()> {
        if change.print_area.is_some() {
            let mut candidate = self.clone();
            candidate.apply(sheet, change)?;
            *self = candidate;
            Ok(())
        } else {
            self.apply(sheet, change)
        }
    }
    fn apply(&mut self, sheet: usize, change: &Change) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        let limits = self.staged.raw_limits();
        if change.zoom.is_some()
            || change.freeze.is_some()
            || change.tab_color.is_some()
            || change.protect.is_some()
        {
            let replacement = edit_sheet(
                self.staged.blob(&uri)?,
                limits,
                change,
                None,
                [None; 2],
                None,
            )?;
            self.staged.replace_worksheet(&uri, replacement)?;
        }
        if let Some(filter) = change.auto_filter {
            crate::auto_filter::edit::replace(&mut self.staged, sheet, filter)?;
        }
        if let Some(area) = change.print_area {
            self.set_print_areas(sheet, area.as_slice())?;
        }
        Ok(())
    }

    /// Set the primary worksheet view's column direction.
    ///
    /// # Errors
    ///
    /// Returns an error if the tab has no worksheet or the view cannot be edited.
    pub fn set_direction(&mut self, sheet: usize, direction: Direction) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        let replacement = edit_sheet(
            self.staged.blob(&uri)?,
            self.staged.raw_limits(),
            &Change::default(),
            Some(direction),
            [None; 2],
            None,
        )?;
        self.staged.replace_worksheet(&uri, replacement)?;
        Ok(())
    }

    /// Show or hide gridlines and row and column headings in the primary view.
    /// An omitted switch preserves its current value.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing worksheet or malformed view.
    pub fn set_display(
        &mut self,
        sheet: usize,
        gridlines: Option<bool>,
        headings: Option<bool>,
    ) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        let replacement = edit_sheet(
            self.staged.blob(&uri)?,
            self.staged.raw_limits(),
            &Change::default(),
            None,
            [gridlines, headings],
            None,
        )?;
        self.staged.replace_worksheet(&uri, replacement)?;
        Ok(())
    }

    /// Replace the selected sheet's complete print area. An empty slice clears it.
    pub fn set_print_areas(&mut self, sheet: usize, areas: &[Rect]) -> Result<()> {
        self.staged.worksheet(sheet)?;
        let ranges = areas
            .iter()
            .map(|r| {
                let (er, ec) = r.end();
                crate::formula::Range::new(
                    r.start().row().get(),
                    er - 1,
                    r.start().column().get(),
                    ec - 1,
                )
            })
            .collect::<std::result::Result<Vec<_>, _>>()?;
        let parts = crate::cell_values::names::rewrite(
            self.staged.opc(),
            self.staged.raw_limits(),
            "Print_Area",
            Some(sheet),
            (!ranges.is_empty()).then_some((sheet, ranges.as_slice())),
            Some(litchi_sheet::names::BuiltinName::PrintArea),
        )?;
        // Only fixed-width name indices change in worksheets. Their cached
        // cell values and binary-index record offsets stay identical.
        for (uri, bytes) in parts {
            self.staged.replace_blob(&uri, bytes)?;
        }
        Ok(())
    }

    fn table_uri(&self, sheet: usize, table: usize) -> Result<litchi_opc::PackURI> {
        let limits = self.staged.raw_limits();
        let sheet_uri = self.staged.worksheet(sheet)?;
        let sheet = self.staged.opc().get_part(&sheet_uri)?;
        let ids = crate::package::table::parse_table_part_rel_ids(sheet.blob(), limits)?;
        let id = ids.get(table).ok_or(Error::InvalidFormat(
            "table index outside the selected worksheet",
        ))?;
        let rel = sheet
            .rels()
            .get(id)
            .ok_or(Error::InvalidFormat("missing table relationship"))?;
        let uri = rel.target_partname()?;
        Ok(uri)
    }

    /// Change a table's rectangular range or header and totals visibility.
    /// The range must keep the declared columns and leave room for its header and totals rows.
    pub fn set_table_layout(
        &mut self,
        sheet: usize,
        table: usize,
        reference: Option<Rect>,
        header: Option<bool>,
        total: Option<bool>,
    ) -> Result<bool> {
        let uri = self.table_uri(sheet, table)?;
        let xml = self.staged.blob(&uri)?;
        let limits = self.staged.raw_limits();
        let before = crate::package::table::parse_table_part(xml, limits)?;
        let r = before.range;
        let rect = reference.unwrap_or(Rect::at(
            r.first_row,
            r.first_column,
            r.last_row + 1,
            r.last_column + 1,
        )?);
        let headers = header.map(u32::from).unwrap_or(before.header_row_count);
        let totals = total.map(u32::from).unwrap_or(before.totals_row_count);
        if rect.columns() as usize != before.columns.len()
            || rect.rows() < headers + totals
            || rect.rows() <= totals
        {
            return Err(Error::InvalidFormat(
                "the table range does not fit its columns, header and totals",
            ));
        }
        let mut out = xml.to_vec();
        let mut drop_filter = None;
        let mut list_end = 0;
        let mut depth = 0;
        for record in Records::new(xml, limits) {
            let rec = record?;
            match rec.kind() {
                kind::AC_BEGIN | kind::FRT_BEGIN => depth += 1,
                kind::AC_END | kind::FRT_END => depth -= 1,
                kind::BEGIN_LIST_COLS if depth == 0 => break,
                _ => {},
            }
            if depth != 0 {
                continue;
            }
            let payload = rec.payload();
            let start = rec.offset() + crate::raw::Header::parse(&xml[rec.offset()..], limits)?.1;
            if rec.kind() == kind::BEGIN_LIST {
                list_end = start + payload.len();
            } else if rec.kind() == kind::BEGIN_A_FILTER
                && header == Some(false)
                && before.header_row_count != 0
                && let Some(filter) = &before.auto_filter
                && xml[rec.offset()..].starts_with(filter.source_records())
            {
                // Excel may put an ACUID immediately before the filter.
                let mut prefix = Records::new(&xml[list_end..rec.offset()], limits);
                let from = if prefix
                    .next()
                    .transpose()?
                    .is_some_and(|r| r.kind() == kind::AC_BEGIN)
                    && prefix
                        .next()
                        .transpose()?
                        .is_some_and(|r| r.kind().get() == 0x0c00 && r.len() == 16)
                    && prefix
                        .next()
                        .transpose()?
                        .is_some_and(|r| r.kind() == kind::AC_END)
                    && prefix.next().is_none()
                {
                    list_end
                } else {
                    rec.offset()
                };
                drop_filter = Some(from..rec.offset() + filter.source_records().len());
                continue;
            }
            if matches!(rec.kind(), kind::BEGIN_LIST | kind::BEGIN_A_FILTER) {
                let end = rect.end();
                let last_row = end.0
                    - 1
                    - if rec.kind() == kind::BEGIN_A_FILTER {
                        totals
                    } else {
                        0
                    };
                if payload.len() < 16 {
                    return Err(Error::InvalidFormat("truncated table range"));
                }
                for (i, value) in [
                    rect.start().row().get(),
                    last_row,
                    rect.start().column().get(),
                    end.1 - 1,
                ]
                .into_iter()
                .enumerate()
                {
                    out[start + 4 * i..start + 4 * i + 4].copy_from_slice(&value.to_le_bytes());
                }
                if rec.kind() == kind::BEGIN_LIST {
                    if payload.len() < 36 {
                        return Err(Error::InvalidFormat("truncated table header"));
                    }
                    out[start + 24..start + 28].copy_from_slice(&headers.to_le_bytes());
                    out[start + 28..start + 32].copy_from_slice(&totals.to_le_bytes());
                    if let Some(on) = total {
                        out[start + 32] = (out[start + 32] & !1) | u8::from(on);
                    }
                }
            }
        }
        if let Some(span) = drop_filter {
            out.drain(span);
        } else if header == Some(true)
            && before.header_row_count == 0
            && before.auto_filter.is_none()
        {
            // The buttons leave with the header row, so they return with it.
            let end = rect.end();
            let range = crate::package::table::Range {
                first_row: rect.start().row().get(),
                last_row: end.0 - 1,
                first_column: rect.start().column().get(),
                last_column: end.1 - 1,
            };
            let mut filter = Vec::new();
            crate::package::table::write::write_header_filter(
                &mut Encoder::new(&mut filter, limits),
                range,
                totals,
            )?;
            out.splice(list_end..list_end, filter);
        }
        crate::package::table::parse_table_part(&out, limits)?;
        let changed = self.staged.replace_blob(&uri, out)?;
        if changed {
            self.changed_tables.push(before.id);
        }
        Ok(changed)
    }

    /// Change one ListObject's style record, retaining the remaining BIFF12 records.
    pub fn set_table_style(
        &mut self,
        sheet: usize,
        table: usize,
        style: &crate::package::table::StyleInfo,
    ) -> Result<bool> {
        let limits = self.staged.raw_limits();
        let uri = self.table_uri(sheet, table)?;
        let bytes = self.staged.blob(&uri)?;
        let mut records = Records::new(bytes, limits);
        let mut span = None;
        let mut payload = crate::package::table::style_client_payload(style);
        while let Some(record) = records.next() {
            let r = record?;
            if r.kind() == kind::TABLE_STYLE_CLIENT {
                // Only the low four flags describe a ListObject. Preserve
                // the ignored PivotTable and reserved flags on a style edit.
                if let [low, high, ..] = r.payload() {
                    payload[0] |= low & !0x0f;
                    payload[1] = *high;
                }
                span = Some(r.offset()..records.offset());
                break;
            }
            if r.kind() == kind::END_LIST || r.kind() == kind::FRT_BEGIN {
                span = Some(r.offset()..r.offset());
                break;
            }
        }
        let span = span.ok_or(Error::InvalidFormat("missing end of table"))?;
        let replacement = record_with_limits(kind::TABLE_STYLE_CLIENT, &payload, limits)?;
        let bytes = crate::part_edit::splice(bytes, span, &replacement);
        crate::package::table::parse_table_part(&bytes, limits)?;
        self.staged.replace_blob(&uri, bytes)
    }

    /// Update the date system and calculation settings without rewriting the sheet catalog.
    #[inline(never)]
    pub fn set_workbook_settings(
        &mut self,
        date_1904: Option<bool>,
        calculation: Option<&crate::calc::Props>,
    ) -> Result<()> {
        if let Some(date) = date_1904 {
            use litchi_core::sheet::WorkbookTrait;
            self.date_changed = self.staged.workbook()?.is_1904_date_system() != date;
        }
        let book = self.staged.opc().main_document_part()?;
        let uri = book.partname().clone();
        let result = Self::workbook_settings_bytes(
            book.blob(),
            self.staged.raw_limits(),
            date_1904,
            calculation,
        )?;
        self.staged.replace_blob(&uri, result)?;
        Ok(())
    }

    pub(crate) fn workbook_settings_bytes(
        data: &[u8],
        limits: Limits,
        date_1904: Option<bool>,
        calculation: Option<&crate::calc::Props>,
    ) -> Result<Vec<u8>> {
        let mut result = data.to_vec();
        let mut date_at = None;
        let mut calc_at = None;
        let mut records = Records::new(data, limits);
        // Optional records follow the workbook grammar in [MS-XLSB] 2.1.7.61.
        while let Some(record) = records.step() {
            let record = record?;
            let end = records.offset();
            let start = end - record.len();
            match record.kind() {
                kind::BEGIN_BOOK | kind::FILE_VERSION | kind::FILE_SHARING => date_at = Some(end),
                kind::END_BUNDLE_SHS | kind::END_FN_GROUP | kind::END_EXTERNALS | kind::NAME => {
                    calc_at = Some(end)
                },
                kind::WORKBOOK_PROP => {
                    date_at = None;
                    if let Some(on) = date_1904 {
                        let flags = result[start..end]
                            .first_mut()
                            .ok_or(Error::InvalidFormat("empty workbook properties"))?;
                        *flags = (*flags & !1) | u8::from(on);
                    }
                },
                kind::CALC_PROP => {
                    calc_at = None;
                    if let Some(calc) = calculation {
                        let mut payload = Vec::new();
                        crate::calc::write(calc, &mut Encoder::new(&mut payload, limits))?;
                        // Keep the legacy one-byte option field and ignored extension bytes.
                        let old = &mut result[start..end];
                        if old.len() < 25 {
                            return Err(Error::InvalidFormat("truncated calculation properties"));
                        }
                        if old.len() == 25 && payload[25] != 0 {
                            let replacement =
                                record_with_limits(kind::CALC_PROP, &payload, limits)?;
                            result.splice(record.offset()..end, replacement);
                        } else {
                            old[..25].copy_from_slice(&payload[..25]);
                            if let Some(high) = old.get_mut(25) {
                                *high = (*high & !1) | payload[25];
                            }
                        }
                    }
                },
                _ => {},
            }
        }
        if let (Some(at), Some(calc)) = (calc_at, calculation)
            && calc != &crate::calc::Props::default()
        {
            let mut payload = Vec::new();
            crate::calc::write(calc, &mut Encoder::new(&mut payload, limits))?;
            result.splice(
                at..at,
                record_with_limits(kind::CALC_PROP, &payload, limits)?,
            );
        }
        if let (Some(at), Some(true)) = (date_at, date_1904) {
            let mut payload = [0; 12];
            payload[0] = 1;
            result.splice(
                at..at,
                record_with_limits(kind::WORKBOOK_PROP, &payload, limits)?,
            );
        }
        Ok(result)
    }

    /// Publish the settings and the reversible change.
    pub fn commit(mut self) -> Result<Commit> {
        if !self.outdated.is_empty() {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "commit worksheet edit",
                "store the outdated formula results first",
            ));
        }
        self.invalidate_inputs()?;
        let (package, patch) = self
            .staged
            .commit_with_snapshot_limit(self.options.max_snapshot_bytes_value())?;
        if !self.copied.is_empty() {
            crate::cell_values::workbook::validate_rewritten(
                package.projection()?.as_ref(),
                &self.copied,
            )?;
        }
        Ok(Commit::new((package, patch)))
    }
}

fn pane(anchor: Cell) -> Result<Option<Pane>> {
    let (r, c) = (anchor.row().get(), anchor.column().get());
    if r == 0 && c == 0 {
        return Ok(None);
    }
    let split = |v| {
        Split::new(f64::from(v)).map_err(|_error| Error::InvalidFormat("invalid frozen pane split"))
    };
    Ok(Some(Pane {
        top_left: anchor,
        state: State::Frozen,
        horizontal: if c == 0 { None } else { Some(split(c)?) },
        vertical: if r == 0 { None } else { Some(split(r)?) },
        position: if r == 0 {
            Position::TopRight
        } else if c == 0 {
            Position::BottomLeft
        } else {
            Position::BottomRight
        },
    }))
}

fn edit_sheet(
    data: &[u8],
    limits: Limits,
    change: &Change,
    direction: Option<Direction>,
    [gridlines, headings]: [Option<bool>; 2],
    password: Option<u16>,
) -> Result<Vec<u8>> {
    use crate::package::sheet_view::{parse_view, write_pane_payload, write_view_payload};
    let mut edits: Vec<(Range<usize>, Vec<u8>)> = Vec::new();
    let mut records = Records::new(data, limits);
    let mut properties = false;
    let mut property_at = None;
    let mut view_at = None;
    let mut view_end = None;
    let mut primary = false;
    let mut pane_span = None;
    let mut has_protection = false;
    let protect = change.protect.or_else(|| {
        password
            .is_some_and(|verifier| verifier != 0)
            .then_some(true)
    });
    while let Some(record) = records.next() {
        let record = record?;
        let span = record.offset()..records.offset();
        let bytes = record.payload();
        match record.kind() {
            kind::BEGIN_SHEET => property_at = Some(span.end),
            kind::WS_PROP => {
                properties = true;
                if let Some(color) = change.tab_color {
                    let mut payload = bytes.to_vec();
                    let target = payload
                        .get_mut(3..11)
                        .ok_or(Error::InvalidFormat("truncated worksheet tab colour"))?;
                    target.copy_from_slice(&color_bytes(color));
                    if payload != bytes {
                        edits.push((span, record_with_limits(kind::WS_PROP, &payload, limits)?));
                    }
                }
            },
            kind::WS_FMT_INFO | kind::BEGIN_COL_INFOS | kind::BEGIN_SHEET_DATA
                if view_at.is_none() =>
            {
                view_at = Some(span.start)
            },
            kind::BEGIN_WS_VIEW => {
                primary = view_end.is_none();
                if primary {
                    view_end = Some(span.end);
                    if change.zoom.is_some()
                        || direction.is_some()
                        || gridlines.is_some()
                        || headings.is_some()
                    {
                        let mut view = parse_view(bytes, limits)?;
                        let zoom = change.zoom.unwrap_or(view.zoom.current);
                        let rtl = direction
                            .map_or(view.display.right_to_left, |d| d == Direction::RightToLeft);
                        let lines = gridlines.unwrap_or(view.display.grid_lines);
                        let headers = headings.unwrap_or(view.display.row_column_headers);
                        if view.zoom.current != zoom
                            || view.display.right_to_left != rtl
                            || view.display.grid_lines != lines
                            || view.display.row_column_headers != headers
                        {
                            view.display.grid_lines = lines;
                            view.display.row_column_headers = headers;
                            view.zoom.current = zoom;
                            view.display.right_to_left = rtl;
                            edits.push((
                                span,
                                record_with_limits(
                                    kind::BEGIN_WS_VIEW,
                                    &write_view_payload(Some(&view), limits)?,
                                    limits,
                                )?,
                            ));
                        }
                    }
                }
            },
            kind::END_WS_VIEW => primary = false,
            kind::PANE if primary => pane_span = Some(span),
            // The verifier takes the place of the stronger hash, and the
            // record after it holds the same permissions.
            kind::SHEET_PROTECTION_ISO if password.is_some() => edits.push((span, Vec::new())),
            kind::SHEET_PROTECTION if protect != Some(false) && password.is_some() => {
                has_protection = true;
                let mut payload = bytes.to_vec();
                if let (Some(verifier), Some([low, high, flag @ ..])) =
                    (password, payload.get_mut(..6))
                {
                    [*low, *high] = verifier.to_le_bytes();
                    if protect == Some(true) {
                        flag.copy_from_slice(&1u32.to_le_bytes());
                    }
                }
                if payload != bytes {
                    edits.push((
                        span,
                        record_with_limits(kind::SHEET_PROTECTION, &payload, limits)?,
                    ));
                }
            },
            kind::SHEET_PROTECTION | kind::SHEET_PROTECTION_ISO => {
                has_protection = true;
                if let Some(on) = change.protect {
                    if !on {
                        edits.push((span, Vec::new()));
                    } else if record.kind() == kind::SHEET_PROTECTION {
                        let protection = crate::package::cells_reader::CellsReader::<
                            std::io::Cursor<&[u8]>,
                        >::parse_sheet_protection(bytes)?;
                        if !protection.locked {
                            let mut payload = bytes.to_vec();
                            payload[2..6].copy_from_slice(&1u32.to_le_bytes());
                            edits.push((
                                span,
                                record_with_limits(kind::SHEET_PROTECTION, &payload, limits)?,
                            ));
                        }
                    } else {
                        let flag = bytes
                            .get(4..8)
                            .ok_or(Error::InvalidFormat("truncated strong sheet protection"))?;
                        if flag != 1u32.to_le_bytes() {
                            let mut payload = bytes.to_vec();
                            payload[4..8].copy_from_slice(&1u32.to_le_bytes());
                            edits.push((
                                span,
                                record_with_limits(kind::SHEET_PROTECTION_ISO, &payload, limits)?,
                            ));
                        }
                    }
                }
            },
            _ => {},
        }
    }
    if !properties && let Some(Some(color)) = change.tab_color {
        let at = property_at.ok_or(Error::InvalidFormat("worksheet has no start record"))?;
        let mut original = Vec::new();
        crate::builder::Worksheet::new("")
            .write_ws_properties(&mut Encoder::new(&mut original, limits))?;
        let props = Records::new(&original, limits)
            .next()
            .transpose()?
            .ok_or(Error::InvalidFormat("missing worksheet properties"))?;
        let mut payload = props.payload().to_vec();
        payload[3..11].copy_from_slice(&color_bytes(Some(color)));
        edits.push((at..at, record_with_limits(kind::WS_PROP, &payload, limits)?));
    }
    let pane = change.freeze.flatten().map(pane).transpose()?.flatten();
    let pane_bytes = match pane {
        Some(pane) => record_with_limits(kind::PANE, &write_pane_payload(&pane, limits)?, limits)?,
        None => Vec::new(),
    };
    if let Some(end) = view_end {
        if change.freeze.is_some() {
            let span = pane_span.unwrap_or(end..end);
            if data[span.clone()] != pane_bytes {
                edits.push((span, pane_bytes));
            }
        }
    } else if change.zoom.is_some()
        || pane.is_some()
        || direction == Some(Direction::RightToLeft)
        || gridlines == Some(false)
        || headings == Some(false)
    {
        let at = view_at.ok_or(Error::InvalidFormat("worksheet has no cell table"))?;
        let mut view = View::default();
        view.display.right_to_left = direction == Some(Direction::RightToLeft);
        view.display.grid_lines = gridlines.unwrap_or(true);
        view.display.row_column_headers = headings.unwrap_or(true);
        if let Some(zoom) = change.zoom {
            view.zoom.current = zoom;
        }
        let mut out = record_with_limits(kind::BEGIN_WS_VIEWS, &[], limits)?;
        out.extend(record_with_limits(
            kind::BEGIN_WS_VIEW,
            &write_view_payload(Some(&view), limits)?,
            limits,
        )?);
        out.extend(pane_bytes);
        out.extend(record_with_limits(kind::END_WS_VIEW, &[], limits)?);
        out.extend(record_with_limits(kind::END_WS_VIEWS, &[], limits)?);
        edits.push((at..at, out));
    }
    if !has_protection && protect == Some(true) {
        let layout = SheetLayout::scan_with_limits(data, limits)?;
        let at = layout.insertion(Rank::SheetProtection);
        let mut sheet = crate::builder::Worksheet::new("");
        sheet.set_sheet_protection(Some(crate::builder::SheetProtection {
            password_hash: password,
            ..Default::default()
        }));
        let mut bytes = Vec::new();
        sheet.write_sheet_protection(&mut Encoder::new(&mut bytes, limits))?;
        edits.push((at..at, bytes));
    }
    edits.sort_by_key(|(r, _)| r.start);
    let mut out = Vec::with_capacity(data.len());
    let mut start = 0;
    for (r, bytes) in edits {
        out.extend_from_slice(&data[start..r.start]);
        out.extend(bytes);
        start = r.end;
    }
    out.extend_from_slice(&data[start..]);
    Ok(out)
}

fn color_bytes(color: Option<Color>) -> [u8; 8] {
    let color = color.unwrap_or_else(Color::automatic);
    let kind = match color.color_type {
        ColorType::Automatic => 0,
        ColorType::Indexed => 1,
        ColorType::Rgb => 2,
        ColorType::Theme => 3,
    };
    let [t1, t2] = color.tint.to_le_bytes();
    let [r, g, b, a] = color.rgba;
    [
        (kind << 1) | u8::from(color.valid_rgb),
        color.index,
        t1,
        t2,
        r,
        g,
        b,
        a,
    ]
}
