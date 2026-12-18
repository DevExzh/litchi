//! Semantic collection of worksheet BIFF records.

use super::super::WorksheetStreamRegion;
use super::super::validation::cell_record_xf;
use super::super::wire::{SharedFormulaTemplate, parse_shared_formula_template};
use super::cells::{CellSlot, CellStore};
use crate::cell::Cell;
use crate::error::{Error, Result};
use crate::formula::{FormulaContext, ptg_exp_anchor, render_formula};
use crate::formula_metadata::array::{self, Owner as ArrayFormula};
use crate::formula_metadata::{Cell as FormulaCell, Defect as FormulaDefect, FlagDefect};
use crate::leniency::{EncodingDefect, RecordRepairs, ToleranceReport, WorksheetDefect};
use crate::number_format::Formatting;
use crate::records::{
    BoundSheetRecord, CellRecord, DimensionsRecord, Encoding, FormulaValue, SharedStringProperties,
};
use crate::workbook::model::Reader;
use crate::worksheet::Worksheet;
use crate::{
    SourceLimits, autofilter, comments, compatibility::CompatibilityProfile, conditional_format,
    hyperlinks, layout, merged_cells, page_setup, pivot_table, protection, utils, view,
};
use litchi_biff::Records;
use std::collections::{HashMap, HashSet};
use std::io::{Read, Seek};
use std::sync::Arc;

/// Consumes an embedded substream whose BOF was just read, through its
/// matching EOF (nested substreams included).
fn skip_embedded_substream(records: &mut Records<'_>) -> Result<()> {
    let mut depth = 1_usize;
    for record in records.by_ref() {
        match record?.kind().get() {
            0x0809 => depth += 1,
            0x000A => {
                depth -= 1;
                if depth == 0 {
                    return Ok(());
                }
            },
            _ => {},
        }
    }
    Err(Error::Eof("embedded substream has no EOF record"))
}

#[derive(Clone, Copy)]
struct FormulaLink {
    row: u16,
    col: u16,
    anchor: Option<(u16, u16)>,
    shared: bool,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum CompanionKind {
    Array,
    Table,
    Shared,
    Sub,
}

impl FormulaLink {
    fn from_record(record: &CellRecord) -> Option<Self> {
        let CellRecord::Formula {
            row,
            col,
            formula,
            metadata,
            ..
        } = record
        else {
            return None;
        };
        Some(Self {
            row: *row,
            col: *col,
            anchor: ptg_exp_anchor(formula),
            shared: metadata.shared_formula(),
        })
    }
}

/// Records one validated cell record at its `(row, column)` position.
///
/// A position an earlier record already occupies is a duplicate, counted
/// against the tracking limit exactly once per position. The store then keeps
/// the record: the public reader decodes it through `decode`, a
/// validation-only store may count it without decoding. `decode` is the
/// complete, infallible conversion of this record into the cell the public
/// reader keeps, so skipping it cannot hide a refusal.
fn add_cell<S: CellStore>(
    store: &mut S,
    worksheet: &mut Worksheet,
    record: CellRecord,
    decode: impl FnOnce(CellRecord) -> Cell,
    duplicate_cells: &mut HashSet<(u16, u16)>,
    maximum: usize,
) -> Result<()> {
    if S::PACK_ASCENDING && worksheet.append_scalar(&record) {
        return Ok(());
    }
    let position = (record.row(), record.col());
    let occupied = || {
        if !duplicate_cells.contains(&position) && duplicate_cells.len() >= maximum {
            return Err(Error::InvalidRecord {
                record_type: 0x0006,
                message: "duplicate cell count exceeds the configured limit".to_string(),
            });
        }
        duplicate_cells
            .try_reserve(1)
            .map_err(|_error| Error::Allocation("tracking duplicate worksheet cells"))?;
        duplicate_cells.insert(position);
        Ok(())
    };
    store.store(
        worksheet,
        position,
        matches!(record, CellRecord::Formula { .. }),
        occupied,
        || decode(record),
    )
}

/// Decodes the cell the public reader keeps for one validated cell record: its
/// value, formula text and flags, with a `PtgExp` formula rendered through the
/// shared-formula template that owns it when that template has already been
/// read.
fn decode_cell(
    record: CellRecord,
    shared_strings: &[String],
    formula_context: Option<&Arc<FormulaContext>>,
    formatting: &Formatting,
    shared_formulas: &HashMap<(u16, u16), SharedFormulaTemplate>,
) -> Cell {
    let mut cell = Cell::from_owned_record(
        record,
        Some(shared_strings),
        formula_context,
        Some(formatting),
    );
    if let Some(anchor) = cell.formula_bytes().and_then(ptg_exp_anchor)
        && let Some(template) = shared_formulas.get(&anchor)
        && template.contains(cell.row() as u16, cell.column() as u16)
    {
        cell.set_shared_formula(&template.rendering);
    }
    cell
}

fn claim_companion(
    predecessor: Option<FormulaLink>,
    kind: CompanionKind,
    record_type: u16,
    claims: &mut HashMap<(u16, u16), CompanionKind>,
    maximum: usize,
) -> Result<FormulaLink> {
    let predecessor = predecessor.ok_or_else(|| Error::InvalidRecord {
        record_type,
        message: format!("{kind:?} must immediately follow its Formula record"),
    })?;
    let anchor = (predecessor.row, predecessor.col);
    if let Some(existing) = claims.get(&anchor) {
        return Err(Error::InvalidRecord {
            record_type,
            message: format!(
                "Formula at ({}, {}) already owns a {existing:?} companion",
                anchor.0, anchor.1
            ),
        });
    }
    if claims.len() >= maximum {
        return Err(Error::InvalidRecord {
            record_type,
            message: "Formula companion count exceeds the configured limit".to_string(),
        });
    }
    claims
        .try_reserve(1)
        .map_err(|_error| Error::Allocation("tracking Formula companion ownership"))?;
    claims.insert(anchor, kind);
    Ok(predecessor)
}

fn column_mask(first: u8, last: u8, word: usize) -> u64 {
    let word_first = word * 64;
    let word_last = word_first + 63;
    let first = usize::from(first).max(word_first);
    let last = usize::from(last).min(word_last);
    if first > last {
        return 0;
    }
    let width = last - first + 1;
    let bits = if width == 64 {
        u64::MAX
    } else {
        (1u64 << width) - 1
    };
    bits << (first - word_first)
}

fn claim_array_range(occupancy: &mut HashMap<u16, [u64; 4]>, owner: &ArrayFormula) -> Result<()> {
    let range = owner.range();
    let first_row = range.first().row();
    let last_row = range.last().row();
    let masks: [u64; 4] =
        std::array::from_fn(|word| column_mask(range.first().col(), range.last().col(), word));
    let mut missing_rows = 0usize;
    for row in first_row..=last_row {
        if let Some(columns) = occupancy.get(&row) {
            if columns
                .iter()
                .zip(masks)
                .any(|(occupied, mask)| occupied & mask != 0)
            {
                return Err(Error::InvalidRecord {
                    record_type: 0x0221,
                    message: "Array owner overlaps an existing Array range".to_string(),
                });
            }
        } else {
            missing_rows = missing_rows
                .checked_add(1)
                .ok_or_else(|| Error::InvalidRecord {
                    record_type: 0x0221,
                    message: "Array occupancy row count overflows".to_string(),
                })?;
        }
    }
    occupancy
        .try_reserve(missing_rows)
        .map_err(|_error| Error::Allocation("indexing Array range occupancy"))?;
    for row in first_row..=last_row {
        let columns = occupancy.entry(row).or_insert([0; 4]);
        for (occupied, mask) in columns.iter_mut().zip(masks) {
            *occupied |= mask;
        }
    }
    Ok(())
}

impl<R: Read + Seek> Reader<R> {
    /// Parse a worksheet from its position in the workbook stream.
    ///
    /// `store` decides which validated cell records become decoded cells; it
    /// never changes which records are validated or in what order.
    pub(crate) fn parse_worksheet_from_position<S: CellStore>(
        &self,
        workbook_data: &[u8],
        bound_sheet: &BoundSheetRecord,
        encoding: &Encoding,
        compatibility_profile: CompatibilityProfile,
        store: &mut S,
        tolerance: &mut ToleranceReport,
    ) -> Result<Worksheet> {
        let worksheet_position = usize::try_from(bound_sheet.position).map_err(|_error| {
            Error::InvalidData("worksheet position does not fit in usize".to_string())
        })?;
        let worksheet_data = workbook_data.get(worksheet_position..).ok_or_else(|| {
            Error::InvalidData("BoundSheet8 points outside the Workbook stream".to_string())
        })?;
        let mut records = Records::new(worksheet_data, litchi_biff::Limits::default())?;

        // Start directly at the worksheet BOF. The borrowed BIFF iterator
        // reports offsets relative to this slice; the absolute base is passed
        // below for row-block indexing.
        let bof = match records.next() {
            Some(record_result) => record_result?,
            None => return Err(Error::Eof("Expected BOF record for worksheet")),
        };

        if bof.kind().get() != 0x0809 {
            return Err(Error::UnexpectedRecordType {
                expected: 0x0809,
                found: bof.kind().get(),
            });
        }

        // Parse worksheet records (clone Arc is cheap - just increments ref count)
        let shared_strings = self
            .shared_strings
            .clone()
            .unwrap_or_else(|| Arc::new(Vec::new()));
        let shared_string_properties = self
            .shared_string_properties
            .clone()
            .unwrap_or_else(|| Arc::new(Vec::new()));
        let worksheet_position = worksheet_position as u64;
        let current_position = worksheet_position
            .checked_add(bof.encoded().len() as u64)
            .ok_or_else(|| Error::InvalidData("worksheet position overflows".to_string()))?;
        Self::parse_worksheet_records_with_compatibility(
            &mut records,
            WorksheetStreamRegion {
                stream_len: workbook_data.len() as u64,
                base_position: worksheet_position,
                current_position,
            },
            encoding,
            &bound_sheet.name,
            shared_strings,
            shared_string_properties,
            Some(&self.formula_context),
            self.formatting.clone(),
            self.source_limits,
            compatibility_profile,
            store,
            tolerance,
        )
    }

    /// Parse worksheet records sequentially
    #[cfg(test)]
    pub(crate) fn parse_worksheet_records(
        records_iter: &mut Records<'_>,
        stream_len: u64,
        base_position: u64,
        current_position: u64,
        encoding: &Encoding,
        name: &str,
        shared_strings: Arc<Vec<String>>,
        shared_string_properties: Arc<Vec<Option<Box<SharedStringProperties>>>>,
        context: Option<&Arc<FormulaContext>>,
        formatting: Arc<Formatting>,
    ) -> Result<Worksheet> {
        let mut tolerance = ToleranceReport::default();
        Self::parse_worksheet_records_with_compatibility(
            records_iter,
            WorksheetStreamRegion {
                stream_len,
                base_position,
                current_position,
            },
            encoding,
            name,
            shared_strings,
            shared_string_properties,
            context,
            formatting,
            SourceLimits::default(),
            CompatibilityProfile::Strict,
            &mut super::cells::DecodeEveryCell,
            &mut tolerance,
        )
    }

    pub(in crate::workbook) fn parse_worksheet_records_with_compatibility<S: CellStore>(
        records_iter: &mut Records<'_>,
        region: WorksheetStreamRegion,
        encoding: &Encoding,
        name: &str,
        shared_strings: Arc<Vec<String>>,
        shared_string_properties: Arc<Vec<Option<Box<SharedStringProperties>>>>,
        context: Option<&Arc<FormulaContext>>,
        formatting: Arc<Formatting>,
        source_limits: SourceLimits,
        compatibility_profile: CompatibilityProfile,
        store: &mut S,
        tolerance: &mut ToleranceReport,
    ) -> Result<Worksheet> {
        // The decoded cells read the same shared-string table the worksheet
        // holds; the handle is kept here so decoding never borrows the
        // worksheet the store is writing to.
        let formula_context = context.map(Arc::as_ref);
        let decode_strings = Arc::clone(&shared_strings);
        let mut worksheet = Worksheet::with_shared_string_properties(
            name.to_string(),
            shared_strings,
            shared_string_properties,
        );
        worksheet.set_formatting(formatting.clone());

        let mut pivot_table_collector = pivot_table::PivotTableCollector::new();

        let mut comment_collector = comments::CommentCollector::new();
        let mut hyperlink_collector = hyperlinks::HyperlinkCollector::new(source_limits);
        let mut layout_collector = layout::Collector::new();
        let mut sheet_layout_collector = crate::worksheet::layout::Collector::new();
        let mut view_collector = view::ViewCollector::new();
        let mut page_setup_collector = page_setup::PageSetupCollector::new();
        let mut protection_collector = protection::SheetProtectionCollector::new();
        let mut conditional_format_collector =
            conditional_format::ConditionalFormatCollector::new();
        let mut calculation_collector = crate::calculation::WorksheetCalculationCollector::new();
        let mut scenario_collector = crate::scenario::ScenarioCollector::new();
        let mut vba_collector = crate::vba::WorksheetVbaCollector::new();
        let mut consolidation_collector = crate::consolidation::ConsolidationCollector::new();
        let mut formula_error_collector = crate::formula_errors::FormulaErrorCollector::new();
        let mut list_object_collector = crate::list_object::ListObjectCollector::new();
        // The query-table collector must see records before the sort-data
        // collector: a QUERYTABLE sequence may end with a SortData record
        // (0x0895) that must not be mistaken for the sheet-level sort.
        let mut query_table_collector = crate::query_table::QueryTableCollector::new();
        let mut sort_data_collector = crate::sort_data::SortDataCollector::default();
        let mut row_block_index_collector = crate::row_block_index::RowBlockIndexCollector::new(
            region.stream_len,
            region.current_position,
        );
        let mut pending_string_formula: Option<CellRecord> = None;
        let mut shared_formulas = HashMap::<(u16, u16), SharedFormulaTemplate>::new();
        let array_limits = array::Limits::default();
        let tracking_limit = array_limits.max_cells();
        let mut array_formulas = Vec::<Arc<ArrayFormula>>::new();
        let mut array_formula_by_anchor = HashMap::<(u16, u16), Arc<ArrayFormula>>::new();
        let mut array_occupancy = HashMap::<u16, [u64; 4]>::new();
        let mut ptg_exp_cells = HashMap::<(u16, u16), FormulaLink>::new();
        let mut duplicate_cells = HashSet::<(u16, u16)>::new();
        let mut formula_metadata_defects = Vec::<FormulaDefect>::new();
        let mut companion_claims = HashMap::<(u16, u16), CompanionKind>::new();
        let mut immediately_preceding_formula: Option<FormulaLink> = None;
        let mut dimensions: Option<DimensionsRecord> = None;
        let mut remaining_data_validations: Option<usize> = None;

        let mut previous_cell = false;
        let mut blank_formats = crate::worksheet::BlankFormats::default();
        let mut validated_blank_formats = None;
        while let Some(record_result) = records_iter.next() {
            let record = record_result?;
            if record.kind().get() == 0x0809 {
                // The worksheet's own BOF was consumed by the caller, so a
                // BOF here opens an embedded substream (an embedded chart
                // after its drawing object: MS-XLS 2.1.7.20.6 OBJECTS). Its
                // records belong to that substream, whose own owner (the chart
                // inventory) reads them; the worksheet collectors must not see
                // its HEADER, WINDOW2 or EOF.
                skip_embedded_substream(records_iter)?;
                continue;
            }
            let record_position = region.base_position + record.offset() as u64;
            // A cell may end a feature sequence. Let every collector see
            // the first one, including on malformed input. After that
            // boundary none of these collectors accepts another cell or
            // changes state until a non-cell record. Row-block offsets,
            // formula companions and the grid still see every record.
            let cell = crate::row_block_index::is_cell_record(record.kind().get());
            let repeated = previous_cell && cell;
            previous_cell = cell;
            if !repeated {
                sheet_layout_collector.feed_record(
                    record.kind().get(),
                    record.payload(),
                    &mut RecordRepairs::new(tolerance, record_position),
                )?;
                comment_collector.feed_record_with(
                    record.kind().get(),
                    record.payload(),
                    &mut RecordRepairs::new(tolerance, record_position),
                )?;
                hyperlink_collector.feed_record(
                    record.kind().get(),
                    record.payload(),
                    &mut RecordRepairs::new(tolerance, record_position),
                )?;
                layout_collector.feed_record(
                    record.kind().get(),
                    record.payload(),
                    &formatting,
                    tolerance,
                )?;
                view_collector.feed_record_at(
                    record.kind().get(),
                    record.payload(),
                    u32::try_from(record_position).unwrap_or(u32::MAX),
                )?;
                for defect in view_collector.take_defects() {
                    tolerance.record(defect.defect, defect.offset, defect.raw);
                }
                page_setup_collector.feed_record(
                    record.kind().get(),
                    record.payload(),
                    &mut RecordRepairs::new(tolerance, record_position),
                )?;
                protection_collector.feed_record(
                    record.kind().get(),
                    record.payload(),
                    u32::try_from(record_position).unwrap_or(u32::MAX),
                )?;
                conditional_format_collector.feed_record(
                    record.kind().get(),
                    record.payload(),
                    formula_context,
                )?;
                calculation_collector.feed_record(
                    record.kind().get(),
                    record.payload(),
                    &mut RecordRepairs::new(tolerance, record_position),
                )?;
                scenario_collector.feed_record(
                    record.kind().get(),
                    record.payload(),
                    &mut RecordRepairs::new(tolerance, record_position),
                )?;
                vba_collector.feed_record(record.kind().get(), record.payload())?;
                consolidation_collector.feed_record(record.kind().get(), record.payload())?;
                formula_error_collector.feed_record(record.kind().get(), record.payload())?;
                list_object_collector.feed_record(record.kind().get(), record.payload())?;
            }
            let query_table_consumed =
                query_table_collector.feed_record(record.kind().get(), record.payload());
            if !query_table_consumed
                && let Some(sort_data) =
                    sort_data_collector.feed_record(record.kind().get(), record.payload())?
            {
                worksheet.set_extended_sort(sort_data);
            }
            row_block_index_collector.feed_record(
                record_position,
                record.kind().get(),
                record.payload(),
            );
            let preceding_formula = immediately_preceding_formula.take();

            if matches!(remaining_data_validations, Some(1..))
                && record.kind().get() != crate::data_validation::DV_RECORD_TYPE
            {
                return Err(Error::InvalidRecord {
                    record_type: record.kind().get(),
                    message: "DVAL must be followed immediately by its declared DV records"
                        .to_string(),
                });
            }

            if let Some(mut formula) = pending_string_formula.take() {
                if record.kind().get() == 0x0207 {
                    // The cached string result may span Continue records
                    // (MS-XLS 2.1: FORMULA = ... [String *Continue]).
                    let mut continues = Vec::new();
                    let text = loop {
                        match utils::decode_string_record(record.payload(), &continues)? {
                            utils::StringRecordDecode::Complete(text) => break text,
                            utils::StringRecordDecode::NeedContinue => {
                                let next =
                                    records_iter.next().ok_or_else(|| Error::InvalidRecord {
                                        record_type: 0x0207,
                                        message: "String result ends before its Continue records"
                                            .to_string(),
                                    })??;
                                if next.kind().get() != 0x003C {
                                    return Err(Error::InvalidRecord {
                                        record_type: next.kind().get(),
                                        message:
                                            "String result continuation must be a Continue record"
                                                .to_string(),
                                    });
                                }
                                continues.push(next.payload().to_vec());
                            },
                        }
                    };
                    if let CellRecord::Formula { value, .. } = &mut formula {
                        *value = FormulaValue::String(text);
                    }
                    formatting.check_cell_xf(
                        cell_record_xf(&formula),
                        u32::from(formula.row()),
                        tolerance,
                    );
                    add_cell(
                        store,
                        &mut worksheet,
                        formula,
                        |record| {
                            decode_cell(
                                record,
                                &decode_strings,
                                context,
                                &formatting,
                                &shared_formulas,
                            )
                        },
                        &mut duplicate_cells,
                        tracking_limit,
                    )?;
                    continue;
                }
                // Per MS-XLS 2.1 (FORMULA = Formula [Array / Table / ShrFmla /
                // SUB] [String *Continue]) these records legally intervene
                // between the Formula and its String; keep the formula pending
                // and let the records flow through the normal walk.
                if !matches!(record.kind().get(), 0x0221 | 0x0236 | 0x04BC | 0x0091) {
                    return Err(Error::InvalidRecord {
                        record_type: record.kind().get(),
                        message: "String-valued Formula must be followed by a String record"
                            .to_string(),
                    });
                }
                pending_string_formula = Some(formula);
            }

            if !query_table_consumed {
                if record.kind().get() == pivot_table::SXVIEW_TYPE {
                    worksheet.source_pivot_table_count += 1;
                }
                let payload = if record.kind().get() == pivot_table::SXLI_TYPE {
                    pivot_table::layout_payload(record.payload(), records_iter)?
                } else {
                    std::borrow::Cow::Borrowed(record.payload())
                };
                match pivot_table_collector.feed_record(record.kind().get(), &payload) {
                    Ok(true) => continue,
                    Ok(false) => {},
                    Err(error) if is_unreadable_pivot(&error) => {
                        // The sheet's PivotTables are left out and recorded;
                        // their output cells read as stored, as Excel keeps
                        // them when it removes an unreadable PivotTable.
                        RecordRepairs::new(tolerance, region.base_position).record(
                            WorksheetDefect::PivotTableUnreadable,
                            u32::from(record.kind().get()),
                        );
                        pivot_table_collector.abandon();
                        continue;
                    },
                    Err(error) => return Err(error),
                }
            }

            match record.kind().get() {
                0x0809 => { // BOF - Beginning of worksheet
                    // This marks the start of a worksheet
                }
                crate::data_validation::DVAL_RECORD_TYPE => {
                    if remaining_data_validations.is_some() {
                        return Err(Error::InvalidRecord {
                            record_type: crate::data_validation::DVAL_RECORD_TYPE,
                            message: "worksheet contains more than one DVAL record".to_string(),
                        });
                    }
                    let settings = crate::data_validation::parse_dval(record.payload())?;
                    remaining_data_validations = Some(usize::from(settings.declared_rule_count()));
                    worksheet.set_data_validation_settings(settings);
                }
                crate::data_validation::DV_RECORD_TYPE => {
                    let remaining = remaining_data_validations.as_mut().ok_or_else(|| {
                        Error::InvalidRecord {
                            record_type: crate::data_validation::DV_RECORD_TYPE,
                            message: "DV record appears without a preceding DVAL record".to_string(),
                        }
                    })?;
                    if *remaining == 0 {
                        return Err(Error::InvalidRecord {
                            record_type: crate::data_validation::DV_RECORD_TYPE,
                            message: "DV record exceeds the count declared by DVAL".to_string(),
                        });
                    }
                    let (rule, unused) =
                        crate::data_validation::parse_dv_reporting(record.payload(), formula_context)?;
                    let ordinal = u32::try_from(record_position).unwrap_or(u32::MAX);
                    if unused.second {
                        tolerance.record(WorksheetDefect::ValidationSecondFormula, ordinal, 0);
                    }
                    if unused.any_value {
                        tolerance.record(WorksheetDefect::ValidationAnyValueFormula, ordinal, 0);
                    }
                    worksheet.add_data_validation(rule);
                    *remaining -= 1;
                }
                0x000A => { // EOF - End of worksheet
                    *worksheet.protection_mut()? = protection_collector.finish(tolerance)?;
                    break;
                }
                crate::sheet_ext::SHEET_EXT_RECORD_TYPE => { // SheetExt
                    if worksheet.sheet_ext().is_some() {
                        return Err(Error::InvalidRecord {
                            record_type: crate::sheet_ext::SHEET_EXT_RECORD_TYPE,
                            message: "worksheet contains more than one SheetExt record".to_string(),
                        });
                    }
                    worksheet.set_sheet_ext(crate::sheet_ext::SheetExt::parse(record.payload())?);
                }
                crate::data_table::TABLE_RECORD_TYPE => { // Table
                    claim_companion(
                        preceding_formula,
                        CompanionKind::Table,
                        crate::data_table::TABLE_RECORD_TYPE,
                        &mut companion_claims,
                        tracking_limit,
                    )?;
                    worksheet.add_data_table(crate::data_table::DataTable::parse(record.payload())?);
                }
                0x0091 => { // SUB
                    claim_companion(
                        preceding_formula,
                        CompanionKind::Sub,
                        0x0091,
                        &mut companion_claims,
                        tracking_limit,
                    )?;
                }
                0x0207 => {
                    return Err(Error::InvalidRecord {
                        record_type: 0x0207,
                        message: "String record has no pending string-valued Formula".to_string(),
                    });
                }
                crate::web_pub::WEB_PUB_RECORD_TYPE => { // WebPub
                    let (publication, unpadded) =
                        crate::web_pub::WebPub::parse_reporting(record.payload())?;
                    if unpadded {
                        tolerance.record(
                            crate::leniency::WorkbookDefect::WebPubStringPadding,
                            u32::try_from(record_position).unwrap_or(u32::MAX),
                            0,
                        );
                    }
                    worksheet.add_web_publication(publication);
                }
                crate::custom_view::USER_S_VIEW_BEGIN_RECORD_TYPE => { // UserSViewBegin
                    let begin =
                        crate::custom_view::SheetCustomViewBegin::parse(record.payload())?;
                    // CUSTOMVIEW = UserSViewBegin *CUSTOMVIEWCONTENT
                    // UserSViewEnd: the inner records duplicate ordinary
                    // sheet settings for the view, so consume them inertly
                    // instead of feeding them to the sheet collectors.
                    let end = loop {
                        let next = records_iter.next().ok_or_else(|| Error::InvalidRecord {
                            record_type: crate::custom_view::USER_S_VIEW_BEGIN_RECORD_TYPE,
                            message: "UserSViewBegin is not closed by a UserSViewEnd".to_string(),
                        })??;
                        if next.kind().get()
                            == crate::custom_view::USER_S_VIEW_END_RECORD_TYPE
                        {
                            let end = crate::custom_view::SheetCustomViewEnd::parse(
                                next.payload(),
                            )?;
                            // The closing record is consumed by this loop rather than the
                            // normal collector feed path. Close the stateful page-setup
                            // collector explicitly so primary records after the custom-view
                            // bracket are not mistaken for custom-view content.
                            page_setup_collector.feed_record(
                                next.kind().get(),
                                next.payload(),
                                &mut RecordRepairs::new(
                                    tolerance,
                                    region.base_position + next.offset() as u64,
                                ),
                            )?;
                            break end;
                        }
                    };
                    worksheet
                        .add_custom_view(crate::custom_view::SheetCustomView::new(begin, end));
                }
                crate::custom_view::USER_S_VIEW_END_RECORD_TYPE => { // UserSViewEnd
                    return Err(Error::InvalidRecord {
                        record_type: crate::custom_view::USER_S_VIEW_END_RECORD_TYPE,
                        message: "UserSViewEnd without a matching UserSViewBegin".to_string(),
                    });
                }
                crate::phonetic_info::PHONETIC_INFO_RECORD_TYPE => { // PhoneticInfo
                    if worksheet.phonetic_info().is_some() {
                        return Err(Error::InvalidRecord {
                            record_type: crate::phonetic_info::PHONETIC_INFO_RECORD_TYPE,
                            message: "worksheet contains more than one PhoneticInfo record"
                                .to_string(),
                        });
                    }
                    // PHONETICINFO = PhoneticInfo *Continue: pull Continue
                    // records while the declared range list is incomplete.
                    let mut payload = record.payload().to_vec();
                    while payload.len() < 6
                        || payload.len()
                            < 6 + usize::from(u16::from_le_bytes([payload[4], payload[5]])) * 6
                    {
                        let next = records_iter.next().ok_or(Error::InvalidLength {
                            expected: payload.len() + 1,
                            found: payload.len(),
                        })??;
                        if next.kind().get() != 0x003C {
                            return Err(Error::InvalidRecord {
                                record_type: next.kind().get(),
                                message: "PhoneticInfo continuation must be a Continue record"
                                    .to_string(),
                            });
                        }
                        payload.extend_from_slice(next.payload());
                    }
                    worksheet
                        .set_phonetic_info(crate::phonetic_info::PhoneticInfo::parse(&payload)?);
                }
                0x0200 => { // Dimensions
                    if let Ok(parsed_dimensions) = DimensionsRecord::parse(record.payload()) {
                        worksheet.set_dimensions(
                            parsed_dimensions.first_row,
                            parsed_dimensions.last_row,
                            parsed_dimensions.first_col,
                            parsed_dimensions.last_col,
                        )?;
                        dimensions = Some(parsed_dimensions);
                    }
                }
                // Fixed-width cells have no formula companions or inline text.
                // Store them here so their fields need not pass through the
                // pending formula and defect handling below.
                0x0201 | 0x0203 | 0x0205 | 0x027E | 0x00FD => {
                    let cell = CellRecord::parse_fixed(record.kind().get(), record.payload())?;
                    formatting.check_cell_xf(
                        cell_record_xf(&cell),
                        u32::from(cell.row()),
                        tolerance,
                    );
                    add_cell(
                        store,
                        &mut worksheet,
                        cell,
                        |record| Cell::from_owned_record(
                            record,
                            Some(&decode_strings),
                            None,
                            Some(&formatting),
                        ),
                        &mut duplicate_cells,
                        tracking_limit,
                    )?;
                }
                0x0204 | 0x00d6 | // Label, RString
                0x0006   // Formula
                => {
                    let preserve_formula_defect = compatibility_profile
                        .preserves_shared_formula_flag_without_ptg_exp();
                    let (mut cell_record, formula_defect) = if record.kind().get() == 0x0006 {
                        CellRecord::parse_formula_reporting_defect(
                            record.payload(),
                            preserve_formula_defect,
                        )?
                    } else {
                        (CellRecord::parse(record.kind().get(), record.payload(), encoding)?, None)
                    };
                    if !preserve_formula_defect
                        && matches!(formula_defect, Some(FlagDefect::SharedWithoutPtgExp))
                    {
                        // The stale flag is ignored.
                        tolerance.record(
                            WorksheetDefect::SharedFormulaFlag,
                            u32::from(cell_record.row()),
                            u32::from(cell_record.col()),
                        );
                    }
                    if let Some((row, col, _unit)) =
                        CellRecord::label_unpaired_surrogate(record.kind().get(), record.payload())
                    {
                        tolerance.record(
                            EncodingDefect::LabelSurrogate,
                            u32::from(row),
                            u32::from(col),
                        );
                    }
                    if preserve_formula_defect
                        && matches!(formula_defect, Some(FlagDefect::SharedWithoutPtgExp))
                    {
                        if formula_metadata_defects.len() >= tracking_limit {
                            return Err(Error::InvalidRecord {
                                record_type: 0x0006,
                                message: "Formula metadata defect count exceeds the configured limit"
                                    .to_string(),
                            });
                        }
                        formula_metadata_defects
                            .try_reserve(1)
                            .map_err(|_error| Error::Allocation("tracking Formula metadata defects"))?;
                        formula_metadata_defects.push(
                            FormulaDefect::SharedFlagWithoutPtgExp {
                                cell: FormulaCell::try_new(
                                    u32::from(cell_record.row()),
                                    cell_record.col(),
                                )?,
                                compatibility_profile,
                            },
                        );
                    }
                    formatting.check_cell_xf(
                        cell_record_xf(&cell_record),
                        u32::from(cell_record.row()),
                        tolerance,
                    );
                    if let Some(link) = FormulaLink::from_record(&cell_record) {
                        let position = (link.row, link.col);
                        if link.anchor.is_some() {
                            if ptg_exp_cells.len() >= tracking_limit {
                                return Err(Error::InvalidRecord {
                                    record_type: 0x0006,
                                    message: "PtgExp Formula count exceeds the configured limit"
                                        .to_string(),
                                });
                            }
                            ptg_exp_cells
                                .try_reserve(1)
                                .map_err(|_error| Error::Allocation("tracking PtgExp Formula cells"))?;
                            ptg_exp_cells.insert(position, link);
                        }
                        immediately_preceding_formula = Some(link);
                    }
                    // A recalculation placeholder followed by a String takes
                    // the String as its cached result; see
                    // `formula_has_recalculation_placeholder`.
                    if let CellRecord::Formula { value, .. } = &mut cell_record
                        && !matches!(value, FormulaValue::StringPending)
                        && crate::records::formula_has_recalculation_placeholder(
                            record.payload(),
                        )
                        && records_iter
                            .clone()
                            .next()
                            .is_some_and(|next| next.is_ok_and(|next| next.kind().get() == 0x0207))
                    {
                        *value = FormulaValue::StringPending;
                        tolerance.record(
                            WorksheetDefect::FormulaStringMismatch,
                            u32::try_from(record_position).unwrap_or(u32::MAX),
                            u32::from(cell_record.row()),
                        );
                    }
                    if matches!(
                        &cell_record,
                        CellRecord::Formula {
                            value: FormulaValue::StringPending,
                            ..
                        }
                    ) {
                        pending_string_formula = Some(cell_record);
                    } else {
                        add_cell(
                            store,
                            &mut worksheet,
                            cell_record,
                            |record| {
                                decode_cell(
                                    record,
                                    &decode_strings,
                                    context,
                                    &formatting,
                                    &shared_formulas,
                                )
                            },
                            &mut duplicate_cells,
                            tracking_limit,
                        )?;
                    }
                }

                0x04BC => { // ShrFmla
                    let predecessor = claim_companion(
                        preceding_formula,
                        CompanionKind::Shared,
                        0x04BC,
                        &mut companion_claims,
                        tracking_limit,
                    )?;
                    let template = parse_shared_formula_template(
                        record.kind().get(),
                        record.payload(),
                        context,
                    )?;
                    // MS-XLS 2.4.260: the predecessor is the first cell using
                    // this formula, not necessarily the range's top-left.
                    let anchor = (predecessor.row, predecessor.col);
                    if !template.contains(anchor.0, anchor.1)
                        || predecessor.anchor != Some(anchor)
                        || !predecessor.shared
                    {
                        return Err(Error::InvalidRecord {
                            record_type: 0x04BC,
                            message: "ShrFmla must follow its fShrFmla/PtgExp anchor Formula"
                                .to_string(),
                        });
                    }
                    if shared_formulas.contains_key(&anchor)
                        || array_formula_by_anchor.contains_key(&anchor)
                    {
                        return Err(Error::InvalidRecord {
                            record_type: 0x04BC,
                            message: "Formula anchor already owns an Array or ShrFmla record"
                                .to_string(),
                        });
                    }
                    if shared_formulas.len() >= tracking_limit {
                        return Err(Error::InvalidRecord {
                            record_type: 0x04BC,
                            message: "ShrFmla owner count exceeds the configured limit".to_string(),
                        });
                    }
                    shared_formulas
                        .try_reserve(1)
                        .map_err(|_error| Error::Allocation("tracking ShrFmla owners"))?;
                    // Bind the predecessor to this exact template. Like its
                    // followers it renders only when formula text is needed.
                    if let CellSlot::Occupied { cell: Some(cell), .. } =
                        store.slot(&mut worksheet, anchor)
                    {
                        cell.set_shared_formula(&template.rendering);
                    }
                    shared_formulas.insert(anchor, template);
                }

                0x0221 => { // Array
                    let predecessor = claim_companion(
                        preceding_formula,
                        CompanionKind::Array,
                        0x0221,
                        &mut companion_claims,
                        tracking_limit,
                    )?;
                    let (owner, ignored_attributes) =
                        array::parse_payload_counting(record.payload(), array_limits)?;
                    if ignored_attributes > 0 {
                        RecordRepairs::new(tolerance, record_position).record(
                            WorksheetDefect::FormulaAttribute,
                            ignored_attributes,
                        );
                    }
                    let owner = Arc::new(owner);
                    let anchor = owner.anchor();
                    let anchor_position = (anchor.row(), u16::from(anchor.col()));
                    if (predecessor.row, predecessor.col) != anchor_position
                        || predecessor.anchor != Some(anchor_position)
                    {
                        return Err(Error::InvalidRecord {
                            record_type: 0x0221,
                            message: "Array anchor Formula must be at RefU top-left and contain its exact standalone PtgExp".to_string(),
                        });
                    }
                    if predecessor.shared {
                        return Err(Error::InvalidRecord {
                            record_type: 0x0221,
                            message: "Array anchor Formula must have fShrFmla cleared".to_string(),
                        });
                    }
                    if array_formula_by_anchor.contains_key(&anchor_position)
                        || shared_formulas.contains_key(&anchor_position)
                    {
                        return Err(Error::InvalidRecord {
                            record_type: 0x0221,
                            message: "Array owner duplicates or overlaps an existing Array range"
                                .to_string(),
                        });
                    }
                    if array_formulas.len() >= tracking_limit {
                        return Err(Error::InvalidRecord {
                            record_type: 0x0221,
                            message: "Array owner count exceeds the configured limit".to_string(),
                        });
                    }
                    array_formulas
                        .try_reserve(1)
                        .map_err(|_error| Error::Allocation("tracking Array owners"))?;
                    array_formula_by_anchor
                        .try_reserve(1)
                        .map_err(|_error| Error::Allocation("indexing Array owners"))?;
                    claim_array_range(&mut array_occupancy, &owner)?;
                    array_formula_by_anchor.insert(anchor_position, Arc::clone(&owner));
                    array_formulas.push(owner);
                }

                0x00BD => { // MulRk
                    for cell_record in CellRecord::parse_mul_rk(record.payload())? {
                        formatting.check_cell_xf(
                        cell_record_xf(&cell_record),
                        u32::from(cell_record.row()),
                        tolerance,
                    );
                        add_cell(
                            store,
                            &mut worksheet,
                            cell_record,
                            |record| {
                                decode_cell(
                                    record,
                                    &decode_strings,
                                    context,
                                    &formatting,
                                    &shared_formulas,
                                )
                            },
                            &mut duplicate_cells,
                            tracking_limit,
                        )?;
                    }
                }

                0x00BE => { // MulBlank
                    let (row, first, formats) = CellRecord::packed_blanks(record.payload())?;
                    if S::PACK_ASCENDING && worksheet.append_blank_range(row, first, formats, &mut blank_formats) {
                        // The XF table is immutable throughout this sheet. Only
                        // reuse clean checks, since each repair names its row.
                        if validated_blank_formats != Some(formats) {
                            let before = tolerance.total();
                            for &xf in formats {
                                formatting.check_cell_xf(u16::from_le_bytes(xf), u32::from(row), tolerance);
                            }
                            if tolerance.total() == before {
                                validated_blank_formats = Some(formats);
                            }
                        }
                        continue;
                    }
                    for cell_record in CellRecord::blank_cells(row, first, formats) {
                        formatting.check_cell_xf(
                        cell_record_xf(&cell_record),
                        u32::from(cell_record.row()),
                        tolerance,
                    );
                        add_cell(
                            store,
                            &mut worksheet,
                            cell_record,
                            |record| {
                                decode_cell(
                                    record,
                                    &decode_strings,
                                    context,
                                    &formatting,
                                    &shared_formulas,
                                )
                            },
                            &mut duplicate_cells,
                            tracking_limit,
                        )?;
                    }
                }

                // --- Merged cells (MERGECELLS 0x00E5) ---
                rt if rt == merged_cells::RECORD_TYPE => {
                    let mut ranges = Vec::new();
                    if merged_cells::parse_mergecells_record(record.payload(), &mut ranges).is_ok() {
                        worksheet.add_merged_cells(&ranges)?;
                    }
                }

                // --- AutoFilter (AUTOFILTERINFO 0x009D) ---
                rt if rt == autofilter::AUTOFILTERINFO_TYPE => {
                    if let Ok(count) = autofilter::parse_autofilterinfo(record.payload()) {
                        worksheet.set_autofilter_info(count)?;
                    }
                }

                // --- AutoFilter column (AUTOFILTER 0x009E) ---
                rt if rt == autofilter::AUTOFILTER_TYPE => {
                    if let Ok(col) = autofilter::parse_autofilter(record.payload()) {
                        worksheet.add_autofilter_column(col)?;
                    }
                }

                // --- Sort (SORT 0x0090) ---
                rt if rt == autofilter::SORT_TYPE => {
                    if let Ok(info) = autofilter::parse_sort(record.payload()) {
                        worksheet.set_sort_info(info)?;
                    }
                }

                // --- Filter mode (FILTERMODE 0x009B) ---
                rt if rt == autofilter::FILTERMODE_TYPE
                    && autofilter::parse_filtermode(record.payload()).is_ok() =>
                {
                    worksheet.set_filter_mode(true);
                }

                _ => {
                    // Skip other records
                }
            }
        }

        if matches!(remaining_data_validations, Some(1..)) {
            return Err(Error::InvalidRecord {
                record_type: crate::data_validation::DVAL_RECORD_TYPE,
                message: "worksheet ended before all DV records declared by DVAL".to_string(),
            });
        }

        // Several orphans are refused by naming the lowest `(row, column)`,
        // so the refusal is the same on every open of the same bytes; the
        // map's hash iteration order differs between two maps and would not
        // be. This is the lowest position, not the first orphan in record
        // order: the map keeps positions, not arrival order, and the minimum
        // is found in the one pass the check already makes, with no ordering
        // state added to the per-record walk. Any orphan refuses the sheet
        // with the same error kind, so which one is named changes only the
        // message, never the outcome.
        let orphan = ptg_exp_cells
            .iter()
            .filter(|(position, link)| {
                let Some(anchor) = link.anchor else {
                    return false;
                };
                let resolved_array = !link.shared
                    && array_formula_by_anchor.get(&anchor).is_some_and(|owner| {
                        owner.range().contains(FormulaCell::new(
                            position.0,
                            u8::try_from(position.1).unwrap_or(u8::MAX),
                        ))
                    });
                let resolved_shared = link.shared
                    && shared_formulas
                        .get(&anchor)
                        .is_some_and(|owner| owner.contains(position.0, position.1));
                !resolved_array && !resolved_shared
            })
            .map(|(position, _)| *position)
            .min();
        if let Some(position) = orphan {
            return Err(Error::InvalidRecord {
                record_type: 0x0006,
                message: format!(
                    "Formula at ({}, {}) contains an orphan PtgExp",
                    position.0, position.1
                ),
            });
        }

        if !array_formulas.is_empty() && dimensions.is_none() {
            return Err(Error::InvalidRecord {
                record_type: 0x0221,
                message: "Array formulas require worksheet Dimensions".to_string(),
            });
        }

        for owner in &array_formulas {
            let range = owner.range();
            if let Some(dimensions) = &dimensions
                && (u32::from(range.first().row()) < dimensions.first_row
                    || u32::from(range.last().row()) >= dimensions.last_row
                    || u32::from(range.first().col()) < dimensions.first_col
                    || u32::from(range.last().col()) >= dimensions.last_col)
            {
                return Err(Error::InvalidRecord {
                    record_type: 0x0221,
                    message: "Array range is outside worksheet Dimensions".to_string(),
                });
            }
            let anchor = owner.anchor();
            let anchor_position = (anchor.row(), u16::from(anchor.col()));
            // Rendered once per owner, on the first kept cell that takes it.
            // Rendering is pure, so a store that keeps none of this range's
            // cells skips it unobservably.
            let mut rendered: Option<Option<Arc<str>>> = None;
            for coordinate in owner.cells() {
                let position = (coordinate.row(), u16::from(coordinate.col()));
                let link = ptg_exp_cells
                    .get(&position)
                    .ok_or_else(|| Error::InvalidRecord {
                        record_type: 0x0221,
                        message: format!(
                            "Array range cell ({}, {}) has no Formula/PtgExp record",
                            position.0, position.1
                        ),
                    })?;
                if duplicate_cells.contains(&position)
                    || link.anchor != Some(anchor_position)
                    || link.shared
                {
                    return Err(Error::InvalidRecord {
                        record_type: 0x0221,
                        message: format!(
                            "Array range cell ({}, {}) is not exactly one Formula/PtgExp to its anchor",
                            position.0, position.1
                        ),
                    });
                }
                let CellSlot::Occupied { formula, cell } = store.slot(&mut worksheet, position)
                else {
                    return Err(Error::InvalidRecord {
                        record_type: 0x0221,
                        message: "Array Formula cell was not materialized".to_string(),
                    });
                };
                if !formula {
                    return Err(Error::InvalidRecord {
                        record_type: 0x0221,
                        message: "Array owner cannot attach to a non-Formula cell".to_string(),
                    });
                }
                if let Some(cell) = cell {
                    let rendered = rendered.get_or_insert_with(|| {
                        render_formula(owner.tokens(), formula_context).map(Arc::from)
                    });
                    cell.set_rendered_formula_arc(rendered.clone());
                    let attached = cell.set_array_formula(Arc::clone(owner));
                    debug_assert!(attached, "a Formula slot holds a Formula cell");
                }
            }
        }
        worksheet.set_array_formulas(array_formulas);
        let mut shared: Vec<_> = shared_formulas
            .iter()
            .map(|(anchor, template)| {
                crate::shared_formula::SharedFormula::new(
                    (template.first_row, template.last_row),
                    (
                        u8::try_from(template.first_col).unwrap_or(u8::MAX),
                        u8::try_from(template.last_col).unwrap_or(u8::MAX),
                    ),
                    *anchor,
                    template.tokens(),
                )
            })
            .collect();
        shared.sort_unstable_by_key(crate::shared_formula::SharedFormula::anchor);
        worksheet.set_shared_formulas(shared);
        let tables = match pivot_table_collector.finish() {
            Ok(tables) => tables,
            Err(error) if is_unreadable_pivot(&error) => {
                RecordRepairs::new(tolerance, region.base_position)
                    .record(WorksheetDefect::PivotTableUnreadable, 0);
                Vec::new()
            },
            Err(error) => return Err(error),
        };
        for table in tables {
            worksheet.add_pivot_table(table)?;
        }
        worksheet.set_query_tables(query_table_collector.finish());
        sort_data_collector.finish()?;

        worksheet.set_comments(comment_collector.finish()?);
        worksheet.set_hyperlinks(hyperlink_collector.finish());
        let (row_layouts, column_layouts) = layout_collector.finish();
        worksheet.set_layouts(row_layouts, column_layouts);
        worksheet.set_layout(sheet_layout_collector.finish());
        let (views, view_defects) = view_collector.finish_reporting()?;
        for defect in view_defects {
            tolerance.record(defect.defect, defect.offset, defect.raw);
        }
        worksheet.set_worksheet_views(views);
        worksheet.set_page_setup(page_setup_collector.finish()?);
        let (legacy, future, extensions) = conditional_format_collector.finish()?;
        worksheet.set_conditional_formattings(legacy);
        worksheet.set_conditional_formattings12(future);
        worksheet.set_conditional_format_extensions(extensions);
        worksheet.set_calculation(calculation_collector.finish()?);
        worksheet.set_scenario_manager(scenario_collector.finish()?);
        worksheet.set_vba_code_name(vba_collector.finish());
        worksheet.set_consolidation(consolidation_collector.finish());
        worksheet.set_formula_error_features(formula_error_collector.finish()?);
        worksheet.set_formula_metadata_defects(formula_metadata_defects);
        let (tables, unstyled) = list_object_collector.finish_counting()?;
        if unstyled > 0 {
            RecordRepairs::new(tolerance, region.base_position)
                .record(WorksheetDefect::TableStyle, unstyled);
        }
        worksheet.set_list_objects(tables);
        worksheet.set_row_block_index(row_block_index_collector.finish());

        worksheet.mark_source_bound();
        Ok(worksheet)
    }
}

/// Whether a PivotTable view error is one of an unreadable view (a record
/// that breaks the PivotTable rules), not a resource limit or allocation
/// failure, which stay errors.
fn is_unreadable_pivot(error: &Error) -> bool {
    matches!(
        error,
        Error::InvalidRecord { .. }
            | Error::InvalidLength { .. }
            | Error::InvalidData(_)
            | Error::UnexpectedEndOfStream(_)
            | Error::Eof(_)
    )
}
