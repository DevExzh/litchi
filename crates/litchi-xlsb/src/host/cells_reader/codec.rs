#![allow(
    clippy::wildcard_enum_match_arm,
    reason = "legacy module confines an intentional opaque or future-variant fallback to this codec boundary"
)]

//! BIFF12 stream decoding and worksheet feature orchestration.

use super::CellSink;
use super::model::{CellsReader, Dimensions};
use super::{DataRecord, FormulaSite, GroupRole};
use crate::binary_index::{CellOffset, LimitKind};
use crate::conditional_formatting::{Formatting, parse_classic_header};
use crate::hyperlinks::Hyperlink;
use crate::leniency::{Leniency, Tolerance, ToleranceReport};
use crate::merged_cells::MergedCell;
use crate::package::cell::{Cell, CheckedFormula};
use crate::package::data_validation::parse_collection_settings;
use crate::package::error::{Error, Result};
use crate::package::formula::{Context, Group};
use crate::package::records::Stream;
use crate::package::shared_strings::SharedString;
use crate::package::web_extension_bindings::Binding;
use crate::raw::kind;
use std::collections::HashSet;
use std::io::Read;
use std::ops::ControlFlow;
use std::sync::Arc;

impl<'a, RS> CellsReader<'a, RS>
where
    RS: Read,
{
    pub fn new(
        mut iter: Stream<RS>,
        shared_strings: &'a [SharedString],
        formula_context: &'a Context,
        cell_xf_count: usize,
        raw_limits: crate::raw::Limits,
        leniency: Leniency,
    ) -> Result<Self> {
        let mut buf = Vec::with_capacity(1024);

        // Walk the worksheet preamble up to BrtWsDim (worksheet dimensions),
        // capturing the sheet-view collection while skipping everything else.
        let mut views = Vec::new();
        let mut tolerance = ToleranceReport::default();
        loop {
            let typ = iter.read_type()?;
            let _ = iter.fill_buffer(&mut buf)?;
            if typ == kind::WS_DIM {
                break;
            }
            if typ == kind::BEGIN_WS_VIEWS {
                views = crate::package::sheet_view::read_views(
                    &mut iter,
                    &mut buf,
                    raw_limits,
                    &mut Tolerance::recording(&mut tolerance),
                )?;
            }
        }
        let dimensions = super::parse_dimensions(&buf)?;

        // Read worksheet preamble through BrtBeginSheetData, retaining column
        // formatting and sheet views while safely ignoring unrelated and
        // future records. Producers disagree on whether the WSVIEWS block
        // precedes or follows BrtWsDim, so both phases capture it.
        let mut column_infos = Vec::new();
        loop {
            let typ = iter.read_type()?;
            let _ = iter.fill_buffer(&mut buf)?;
            if typ == kind::BEGIN_SHEET_DATA {
                break;
            }
            if typ == kind::COL_INFO {
                column_infos.push(Self::parse_column_info(
                    &buf,
                    cell_xf_count,
                    Tolerance::recording(&mut tolerance),
                )?);
            } else if typ == kind::BEGIN_WS_VIEWS {
                views = crate::package::sheet_view::read_views(
                    &mut iter,
                    &mut buf,
                    raw_limits,
                    &mut Tolerance::recording(&mut tolerance),
                )?;
            }
        }

        Ok(CellsReader {
            iter,
            shared_strings,
            formula_context,
            cell_xf_count,
            raw_limits,
            dimensions,
            current_row: 0,
            last_row: None,
            buf,
            scenarios: None,
            formula_groups: Vec::new(),
            has_what_if_tables: false,
            merged_cells: Vec::new(),
            hyperlinks: Vec::new(),
            column_infos,
            row_infos: Vec::new(),
            auto_filter: None,
            sheet_protection: None,
            strong_sheet_protection: None,
            data_validations: Vec::new(),
            data_validation_settings: None,
            data_validation14_settings: None,
            conditional_formattings: Vec::new(),
            web_extension_bindings: Vec::new(),
            views,
            saw_web_extension_collection: false,
            tolerance,
            leniency,
        })
    }

    #[allow(
        dead_code,
        reason = "retained for BIFF12 codec completeness and staged host integration"
    )]
    pub fn dimensions(&self) -> Dimensions {
        self.dimensions
    }

    /// Skip the cell table without decoding it, then read the worksheet
    /// features after it: the cheap read the worksheet feature edit families
    /// and their unified nodes share with full materialization, so both
    /// number features identically.
    pub(crate) fn skip_to_features(&mut self) -> Result<()> {
        while self.iter.next_record()?.kind != kind::END_SHEET_DATA {}
        self.read_advanced_features()
    }

    pub fn next_cell(&mut self) -> Result<Option<Cell>> {
        Ok(self
            .walk(&mut super::sink::NextCell, usize::MAX)?
            .break_value())
    }

    /// The sole cell-table dispatch for full grids, cursors and scalar scans.
    /// The same pull reader owns nested collections before and after the table.
    pub(crate) fn walk<S: CellSink>(
        &mut self,
        sink: &mut S,
        max_cells: usize,
    ) -> Result<ControlFlow<S::Break>> {
        let mut count = 0usize;
        loop {
            let record = self.iter.next_record()?;
            let typ = record.kind;
            let data = self.iter.payload(record);
            match DataRecord::classify(typ) {
                DataRecord::End => {
                    let flow = sink.finish_row(self.shared_strings)?;
                    if flow.is_continue() {
                        self.read_advanced_features()?;
                        self.scenarios = self.iter.finish()?;
                    }
                    return Ok(flow);
                },
                DataRecord::Row => {
                    let info = super::parse_row_info(
                        data,
                        self.cell_xf_count,
                        self.last_row,
                        Tolerance::recording(&mut self.tolerance),
                        S::KEEP_ROWS,
                    )?;
                    // An initial explicit row zero continues the implicit row.
                    if info.row != self.current_row
                        && let ControlFlow::Break(value) = sink.finish_row(self.shared_strings)?
                    {
                        return Ok(ControlFlow::Break(value));
                    }
                    self.current_row = info.row;
                    self.last_row = Some(info.row);
                    if S::KEEP_ROWS {
                        self.row_infos.push(info);
                    }
                },
                DataRecord::Definition(_) => return Err(super::orphan_definition()),
                DataRecord::Cell => {
                    count += 1;
                    if count > max_cells {
                        // A later record can still replace a value in this row.
                        // Only a validated row boundary can finalize it.
                        return Err(Error::limit(LimitKind::WorksheetCells, count, max_cells));
                    }
                    let row = self.current_row;
                    let (header, content) = super::decode_cell(
                        typ,
                        data,
                        row,
                        self.cell_xf_count,
                        self.raw_limits,
                        self.leniency,
                        &mut self.tolerance,
                    )?;
                    let at = CellOffset {
                        row,
                        column: header.col,
                        offset: u64::try_from(record.offset).map_err(|_source| {
                            Error::CapacityOverflow {
                                resource: "worksheet cell offset",
                            }
                        })?,
                        record_kind: typ.get(),
                    };
                    let flow = match content {
                        super::CellContent::Scalar(value) => sink.scalar(at, header, value)?,
                        super::CellContent::Shared(index) => {
                            super::payload::check_shared_units(
                                self.shared_strings,
                                index,
                                self.raw_limits,
                            )?;
                            sink.shared(at, header, index, self.shared_strings)?
                        },
                        super::CellContent::Rich(string) => sink.rich(at, header, string)?,
                        super::CellContent::Formula {
                            cached_value,
                            streams,
                            flags,
                        } => {
                            let site = FormulaSite::new((row, header.col), &streams)?;
                            // Validate while the borrowed record is live, but report
                            // placement errors first. Only a grid stores formula bytes.
                            let standalone = if streams.is_placeholder() {
                                None
                            } else {
                                let (tokens, extra) = streams.parts();
                                Some(CheckedFormula::check(
                                    tokens,
                                    extra,
                                    None,
                                    self.formula_context,
                                    self.raw_limits,
                                ))
                            };
                            let original = S::retain(streams);
                            let group = self.follow_formula(site)?;
                            let checked = if let Some(group) = group.as_ref() {
                                CheckedFormula::group(
                                    group,
                                    row,
                                    header.col,
                                    self.formula_context,
                                    self.raw_limits,
                                )?
                            } else {
                                standalone
                                    .ok_or(Error::InvalidFormula("missing formula definition"))??
                            };
                            sink.formula(at, header, cached_value, original, flags, group, checked)?
                        },
                    };
                    if flow.is_break() {
                        return Ok(flow);
                    }
                },
                DataRecord::Other => self.has_what_if_tables |= typ == kind::TABLE,
            }
        }
    }

    pub(crate) fn publish(self, worksheet: &mut crate::sheet::Worksheet) -> ToleranceReport {
        worksheet.has_what_if_tables = self.has_what_if_tables;
        worksheet.set_scenarios(self.scenarios);
        // Transfer advanced features from reader to worksheet
        for merged in self.merged_cells {
            worksheet.add_merged_cell(merged);
        }
        for hyperlink in self.hyperlinks {
            worksheet.add_hyperlink(hyperlink);
        }
        worksheet.set_column_infos(self.column_infos);
        worksheet.set_row_infos(self.row_infos);
        worksheet.set_auto_filter(self.auto_filter);
        worksheet.set_sheet_protection(self.sheet_protection);
        worksheet.set_strong_sheet_protection(self.strong_sheet_protection);
        worksheet.set_data_validations(
            self.data_validation_settings,
            self.data_validation14_settings,
            self.data_validations,
        );
        worksheet.set_conditional_formattings(self.conditional_formattings);
        worksheet.set_web_extension_bindings(self.web_extension_bindings);
        worksheet.set_views(self.views);
        self.tolerance
    }

    fn follow_formula(&mut self, site: FormulaSite) -> Result<Option<Arc<Group>>> {
        let next = self.iter.peek()?;
        let role = site.follow(
            DataRecord::classify(next.kind),
            self.iter.payload(next),
            self.raw_limits,
            &self.formula_groups,
            |group| group.range,
        )?;
        let group = match role {
            GroupRole::Definition(anchor, frame) => {
                let group = Arc::new(frame.into_owned());
                self.iter.next_record()?;
                self.formula_groups.push((anchor, Arc::clone(&group)));
                Some(group)
            },
            GroupRole::Member(group) => Some(group),
            GroupRole::Standalone => None,
        };
        Ok(group)
    }

    /// Read advanced features after sheet data
    ///
    /// This reads merged cells, hyperlinks, and other advanced features
    /// that appear after the sheet data section.
    fn read_advanced_features(&mut self) -> Result<()> {
        loop {
            self.buf.clear();

            let Some(typ) = self.iter.try_read_type()? else {
                break;
            };

            let _ = self.iter.fill_buffer(&mut self.buf)?;

            match typ {
                kind::BEGIN_MERGE_CELLS => {
                    // BrtBeginMergeCells - start of merged cells section
                    self.read_merged_cells()?;
                },
                kind::MERGE_CELL => {
                    // BrtMergeCell - single merged cell
                    if let Ok(merged) = MergedCell::parse(&self.buf, self.raw_limits) {
                        self.merged_cells.push(merged);
                    }
                },
                kind::H_LINK => {
                    // BrtHLink - hyperlink
                    if let Ok(hyperlink) = Hyperlink::parse(&self.buf, self.raw_limits) {
                        self.hyperlinks.push(hyperlink);
                    }
                },
                kind::BEGIN_A_FILTER => {
                    if self.auto_filter.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginAFilter",
                            val: "duplicate worksheet AutoFilter",
                        });
                    }
                    self.auto_filter = Some(Self::parse_auto_filter(&self.buf)?);
                    self.consume_auto_filter_records()?;
                },
                kind::SHEET_PROTECTION => {
                    if self.sheet_protection.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtSheetProtection",
                            val: "duplicate record",
                        });
                    }
                    self.sheet_protection = Some(Self::parse_sheet_protection(&self.buf)?);
                },
                kind::SHEET_PROTECTION_ISO => {
                    if self.sheet_protection.is_some() || self.strong_sheet_protection.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtSheetProtectionIso",
                            val: "duplicate protection record",
                        });
                    }
                    let (strong, iso_flags) = Self::parse_strong_sheet_protection(&self.buf)?;
                    self.buf.clear();
                    let next_type = self.iter.read_type()?;
                    let _ = self.iter.fill_buffer(&mut self.buf)?;
                    if next_type != kind::SHEET_PROTECTION {
                        return Err(Error::Unrecognized {
                            typ: "BrtSheetProtectionIso",
                            val: "not immediately followed by BrtSheetProtection",
                        });
                    }
                    let base = Self::parse_sheet_protection(&self.buf)?;
                    if base.password_hash.is_some()
                        || Self::sheet_protection_flags(&base) != iso_flags
                    {
                        return Err(Error::Unrecognized {
                            typ: "BrtSheetProtectionIso",
                            val: "following protection record does not match",
                        });
                    }
                    self.sheet_protection = Some(base);
                    self.strong_sheet_protection = Some(strong);
                },
                kind::BEGIN_D_VALS => {
                    if self.data_validation_settings.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginDVals",
                            val: "duplicate collection",
                        });
                    }
                    let (settings, count) =
                        parse_collection_settings(&self.buf, false, self.raw_limits)?;
                    self.data_validation_settings = Some(settings);
                    self.consume_classic_data_validations(count)?;
                },
                kind::BEGIN_D_VALS14 => {
                    if self.data_validation14_settings.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginDVals14",
                            val: "duplicate collection",
                        });
                    }
                    let (settings, count) =
                        parse_collection_settings(&self.buf, true, self.raw_limits)?;
                    self.data_validation14_settings = Some(settings);
                    self.consume_extension_data_validations(count)?;
                },
                kind::BEGIN_COND_FORMATTING => {
                    let (mut formatting, count, base) =
                        parse_classic_header(&self.buf, self.raw_limits)?;
                    self.consume_conditional_formatting(&mut formatting, count, base)?;
                    self.conditional_formattings.push(formatting);
                },
                kind::BEGIN_COND_FORMATTING14 => {
                    let (mut formatting, count, base) =
                        Formatting::parse_extension14_header_with_base(&self.buf, self.raw_limits)?;
                    self.consume_extension_conditional_formatting(&mut formatting, count, base)?;
                    self.conditional_formattings.push(formatting);
                },
                kind::BEGIN_WEB_EXTENSIONS => {
                    if self.saw_web_extension_collection {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginWebExtensions",
                            val: "duplicate collection",
                        });
                    }
                    if !self.buf.is_empty() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginWebExtensions",
                            val: "begin record must be empty",
                        });
                    }
                    self.saw_web_extension_collection = true;
                    self.consume_web_extension_bindings()?;
                },
                kind::END_SHEET => {
                    // BrtEndSheet - end of worksheet
                    self.resolve_conditional_formatting_links()?;
                    break;
                },
                _ => {
                    // Skip other records
                },
            }
        }

        Ok(())
    }

    /// Excel repeats the indexed style inside an extended rule. The
    /// nested records have four extra bytes before the regular DXF fields.
    pub(super) fn read_inline_style(&mut self) -> Result<()> {
        let invalid = || Error::InvalidFormat("invalid inline conditional format style");
        let style = self.iter.next_record()?;
        if self.buf != [0, 0, 0, 0, 1, 0, 0, 0] || style.kind != kind::DXF {
            return Err(invalid());
        }
        let data = self
            .iter
            .payload(style)
            .strip_prefix(&[0; 4])
            .ok_or_else(invalid)?;
        crate::conditional_formatting::edit::DifferentialStyle::parse(data, self.raw_limits)?;
        let end = self.iter.next_record()?;
        if end.kind != kind::END_DXFS || !self.iter.payload(end).is_empty() {
            return Err(invalid());
        }
        Ok(())
    }

    fn consume_web_extension_bindings(&mut self) -> Result<()> {
        let mut app_refs = HashSet::new();
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::WEB_EXTENSION => {
                    if self.web_extension_bindings.len() == 65_536 {
                        return Err(Error::Unrecognized {
                            typ: "WEBEXTENSIONS",
                            val: "binding count exceeds 65,536",
                        });
                    }
                    let context = self.formula_context;
                    let binding = Binding::parse_payload(
                        &self.buf,
                        |index| context.is_internal_single_sheet_xti(index),
                        self.raw_limits,
                    )?;
                    if !app_refs.insert(binding.application_reference.clone()) {
                        return Err(Error::Unrecognized {
                            typ: "WEBEXTENSIONS",
                            val: "duplicate binding appRef",
                        });
                    }
                    self.web_extension_bindings.push(binding);
                },
                kind::END_WEB_EXTENSIONS => {
                    if !self.buf.is_empty() {
                        return Err(Error::Unrecognized {
                            typ: "BrtEndWebExtensions",
                            val: "end record must be empty",
                        });
                    }
                    if self.web_extension_bindings.is_empty() {
                        return Err(Error::Unrecognized {
                            typ: "WEBEXTENSIONS",
                            val: "collection requires at least one binding",
                        });
                    }
                    return Ok(());
                },
                _other => {
                    return Err(Error::Unrecognized {
                        typ: "WEBEXTENSIONS",
                        val: "unexpected record",
                    });
                },
            }
        }
    }

    /// Read merged cells section
    fn read_merged_cells(&mut self) -> Result<()> {
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;

            if typ == kind::END_MERGE_CELLS {
                // BrtEndMergeCells
                break;
            }

            if typ == kind::MERGE_CELL {
                // BrtMergeCell
                if let Ok(merged) = MergedCell::parse(&self.buf, self.raw_limits) {
                    self.merged_cells.push(merged);
                }
            }
        }

        Ok(())
    }
}
