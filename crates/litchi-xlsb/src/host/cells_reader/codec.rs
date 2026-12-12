#![allow(
    clippy::wildcard_enum_match_arm,
    reason = "legacy module confines an intentional opaque or future-variant fallback to this codec boundary"
)]

//! BIFF12 stream decoding and worksheet feature orchestration.

use super::model::{CellsReader, Dimensions, ParsedFormulaCell};
use super::{DataRecord, FormulaSite, GroupRole};
use crate::conditional_formatting::{Formatting, parse_classic_header};
use crate::hyperlinks::Hyperlink;
use crate::leniency::{Leniency, Tolerance, ToleranceReport};
use crate::merged_cells::MergedCell;
use crate::package::cell::Cell;
use crate::package::data_validation::parse_collection_settings;
use crate::package::error::{Error, Result};
use crate::package::formula::Context;
use crate::package::records::Stream;
use crate::package::shared_strings::SharedString;
use crate::package::web_extension_bindings::Binding;
use crate::raw::kind;
use std::collections::HashSet;
use std::io::{Read, Seek};
use std::sync::Arc;

impl<'a, RS> CellsReader<'a, RS>
where
    RS: Read + Seek,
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
            pending_record: None,
            formula_groups: Vec::new(),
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
        loop {
            self.buf.clear();
            let typ = if let Some((typ, data)) = self.pending_record.take() {
                self.buf = data;
                typ
            } else {
                let typ = self.iter.read_type()?;
                let _ = self.iter.fill_buffer(&mut self.buf)?;
                typ
            };
            if typ == kind::END_SHEET_DATA {
                return self.read_advanced_features();
            }
        }
    }

    pub fn next_cell(&mut self) -> Result<Option<Cell>> {
        loop {
            self.buf.clear();
            let typ = if let Some((typ, data)) = self.pending_record.take() {
                self.buf = data;
                typ
            } else {
                let typ = self.iter.read_type()?;
                let _ = self.iter.fill_buffer(&mut self.buf)?;
                typ
            };

            match DataRecord::classify(typ) {
                DataRecord::End => {
                    self.read_advanced_features()?;
                    return Ok(None);
                },
                DataRecord::Row => {
                    let info = super::parse_row_info(
                        &self.buf,
                        self.cell_xf_count,
                        self.last_row,
                        Tolerance::recording(&mut self.tolerance),
                        true,
                    )?;
                    self.current_row = info.row;
                    self.last_row = Some(info.row);
                    self.row_infos.push(info);
                },
                DataRecord::Definition(_) => return Err(super::orphan_definition()),
                DataRecord::Cell => {
                    let row = self.current_row;
                    let (header, content) = super::decode_cell(
                        typ,
                        &self.buf,
                        row,
                        self.cell_xf_count,
                        self.raw_limits,
                        self.leniency,
                        &mut self.tolerance,
                    )?;
                    let cell = match content {
                        super::CellContent::Scalar(value) => {
                            Cell::new_styled(row, header, value.into())
                        },
                        super::CellContent::Shared(index) => {
                            let value =
                                super::shared_value(self.shared_strings, index, self.raw_limits)?;
                            Cell::new_styled(row, header, value).with_string_index(index)
                        },
                        super::CellContent::Rich(string) => {
                            Cell::new_rich_string(row, header, string)
                        },
                        super::CellContent::Formula {
                            cached_value,
                            streams,
                            flags,
                        } => {
                            let site = FormulaSite::new((row, header.col), &streams)?;
                            let parsed = ParsedFormulaCell {
                                header,
                                cached_value: cached_value.into(),
                                formula: streams.into_owned(),
                                flags,
                            };
                            self.resolve_formula_record(parsed, site)?
                        },
                    };
                    return Ok(Some(cell));
                },
                DataRecord::Other => {},
            }
        }
    }

    fn resolve_formula_record(
        &mut self,
        parsed: ParsedFormulaCell,
        site: FormulaSite,
    ) -> Result<Cell> {
        let next_type = self.iter.read_type()?;
        let mut next_data = Vec::new();
        let _ = self.iter.fill_buffer(&mut next_data)?;
        let role = site.follow(
            DataRecord::classify(next_type),
            &next_data,
            self.raw_limits,
            &self.formula_groups,
            |group| group.range,
        )?;
        let group = match role {
            GroupRole::Definition(frame) => {
                let group = Arc::new(frame.into_owned());
                self.formula_groups.push(Arc::clone(&group));
                Some(group)
            },
            GroupRole::Member(group) => {
                self.pending_record = Some((next_type, next_data));
                Some(group)
            },
            GroupRole::Standalone => {
                self.pending_record = Some((next_type, next_data));
                None
            },
        };

        if let Some(group) = group {
            Ok(Cell::new_grouped_formula(
                self.current_row,
                parsed.header,
                parsed.cached_value,
                parsed.formula,
                parsed.flags,
                group,
                self.formula_context,
                self.raw_limits,
            )?)
        } else {
            Ok(Cell::new_formula_binary(
                self.current_row,
                parsed.header,
                parsed.cached_value,
                parsed.formula,
                parsed.flags,
                self.formula_context,
                self.raw_limits,
            )?)
        }
    }

    /// Resume the grid's feature parser after a streaming caller has
    /// consumed the entire cell table, including BrtEndSheetData.
    pub(crate) fn read_feature_tail(&mut self, tail: RS) -> Result<()> {
        self.iter = Stream::new(tail, self.raw_limits);
        self.read_advanced_features()
    }

    /// Read advanced features after sheet data
    ///
    /// This reads merged cells, hyperlinks, and other advanced features
    /// that appear after the sheet data section.
    fn read_advanced_features(&mut self) -> Result<()> {
        loop {
            self.buf.clear();

            // Try to read next record type
            let typ = match self.iter.read_type() {
                Ok(t) => t,
                Err(_) => break, // End of stream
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
                    let binding = Binding::parse_payload(
                        &self.buf,
                        |index| self.formula_context.is_internal_single_sheet_xti(index),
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
