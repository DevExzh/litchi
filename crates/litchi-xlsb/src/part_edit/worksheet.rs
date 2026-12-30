//! BIFF12 worksheet layout and insertion order.

use std::ops::Range;

use super::{Result, invalid};
use crate::raw::{Kind, Records, kind};

/// The stream rank of a worksheet record after the cell table, in
/// [MS-XLSB] section 2.1.7.62 order. Authored units are inserted before the
/// first top-level unit of a higher rank.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum Rank {
    SheetCalcProp,
    SheetProtectionIso,
    SheetProtection,
    RangeProtectionIso,
    RangeProtection,
    ScenarioManager,
    AutoFilter,
    SortState,
    DataConsolidation,
    UserSheetViews,
    MergeCells,
    PhoneticInfo,
    ConditionalFormatting,
    DataValidations,
    Hyperlink,
    PrintOptions,
    Margins,
    PageSetup,
    HeaderFooter,
    RowBreaks,
    ColumnBreaks,
    BigName,
    CellWatches,
    IgnoredErrors,
    SmartTags,
    Drawing,
    LegacyDrawing,
    LegacyDrawingHeaderFooter,
    BackgroundPicture,
    OleObjects,
    ActiveXControls,
    WebPublishItems,
    ListParts,
    FutureRecords,
}

/// The collections (begin and end kinds) and single records the layout
/// knows, with their stream rank; `None` ranks an alternate-content block.
const BLOCKS: &[(Kind, Kind, Option<Rank>)] = &[
    (
        kind::BEGIN_SCEN_MAN,
        kind::END_SCEN_MAN,
        Some(Rank::ScenarioManager),
    ),
    (
        kind::BEGIN_A_FILTER,
        kind::END_A_FILTER,
        Some(Rank::AutoFilter),
    ),
    (
        kind::BEGIN_SORT_STATE,
        kind::END_SORT_STATE,
        Some(Rank::SortState),
    ),
    (
        kind::BEGIN_D_CON,
        kind::END_D_CON,
        Some(Rank::DataConsolidation),
    ),
    (
        kind::BEGIN_USER_SH_VIEWS,
        kind::END_USER_SH_VIEWS,
        Some(Rank::UserSheetViews),
    ),
    (
        kind::BEGIN_MERGE_CELLS,
        kind::END_MERGE_CELLS,
        Some(Rank::MergeCells),
    ),
    (
        kind::BEGIN_COND_FORMATTING,
        kind::END_COND_FORMATTING,
        Some(Rank::ConditionalFormatting),
    ),
    (
        kind::BEGIN_D_VALS,
        kind::END_D_VALS,
        Some(Rank::DataValidations),
    ),
    (
        kind::BEGIN_HEADER_FOOTER,
        kind::END_HEADER_FOOTER,
        Some(Rank::HeaderFooter),
    ),
    (kind::BEGIN_RW_BRK, kind::END_RW_BRK, Some(Rank::RowBreaks)),
    (
        kind::BEGIN_COL_BRK,
        kind::END_COL_BRK,
        Some(Rank::ColumnBreaks),
    ),
    (
        kind::BEGIN_CELL_WATCHES,
        kind::END_CELL_WATCHES,
        Some(Rank::CellWatches),
    ),
    (
        kind::BEGIN_CELL_IGNORE_ECS,
        kind::END_CELL_IGNORE_ECS,
        Some(Rank::IgnoredErrors),
    ),
    (
        kind::BEGIN_SMART_TAGS,
        kind::END_SMART_TAGS,
        Some(Rank::SmartTags),
    ),
    (
        kind::BEGIN_OLE_OBJECTS,
        kind::END_OLE_OBJECTS,
        Some(Rank::OleObjects),
    ),
    (
        kind::BEGIN_ACTIVE_X_CONTROLS,
        kind::END_ACTIVE_X_CONTROLS,
        Some(Rank::ActiveXControls),
    ),
    (
        kind::BEGIN_WEB_PUB_ITEMS,
        kind::END_WEB_PUB_ITEMS,
        Some(Rank::WebPublishItems),
    ),
    (
        kind::BEGIN_LIST_PARTS,
        kind::END_LIST_PARTS,
        Some(Rank::ListParts),
    ),
    (kind::FRT_BEGIN, kind::FRT_END, Some(Rank::FutureRecords)),
    (kind::AC_BEGIN, kind::AC_END, None),
];

const SINGLES: &[(Kind, Rank)] = &[
    (kind::SHEET_CALC_PROP, Rank::SheetCalcProp),
    (kind::SHEET_PROTECTION_ISO, Rank::SheetProtectionIso),
    (kind::SHEET_PROTECTION, Rank::SheetProtection),
    (kind::RANGE_PROTECTION_ISO, Rank::RangeProtectionIso),
    (kind::RANGE_PROTECTION, Rank::RangeProtection),
    (kind::PHONETIC_INFO, Rank::PhoneticInfo),
    (kind::H_LINK, Rank::Hyperlink),
    (kind::PRINT_OPTIONS, Rank::PrintOptions),
    (kind::MARGINS, Rank::Margins),
    (kind::PAGE_SETUP, Rank::PageSetup),
    (kind::BIG_NAME, Rank::BigName),
    (kind::DRAWING, Rank::Drawing),
    (kind::LEGACY_DRAWING, Rank::LegacyDrawing),
    (kind::LEGACY_DRAWING_HF, Rank::LegacyDrawingHeaderFooter),
    (kind::BK_HIM, Rank::BackgroundPicture),
];

/// One top-level unit after the cell table: a single record, or a begin/end
/// collection with every record it nests.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Unit {
    /// The kind of the unit's first record.
    pub(crate) kind: Kind,
    /// The unit's stream rank, when the layout knows its kind.
    pub(crate) rank: Option<Rank>,
    /// The unit's byte span.
    pub(crate) span: Range<usize>,
}

/// The top-level record units of a worksheet stream after its cell table.
#[derive(Debug, Clone)]
pub(crate) struct SheetLayout {
    pub(crate) units: Vec<Unit>,
    pub(crate) arrays: bool,
    pub(crate) data_tables: bool,
    /// The offset of `BrtEndSheet`.
    pub(crate) end_sheet: usize,
}

impl SheetLayout {
    /// Prove one post-cell-table boundary without allocating a complete unit
    /// index. Unknown unwrapped records keep the result conservative.
    pub(crate) fn is_top_level_boundary(
        data: &[u8],
        limits: crate::raw::Limits,
        wanted: usize,
    ) -> Result<bool> {
        let mut after_cells = false;
        let mut known = true;
        let mut stack = [kind::END_SHEET; 64];
        let mut depth = 0usize;
        for record in Records::new(data, limits) {
            let record = record?;
            if record.offset() == wanted {
                return Ok(after_cells && known && depth == 0);
            }
            if record.offset() > wanted {
                return Ok(false);
            }
            let current = record.kind();
            if !after_cells {
                after_cells = current == kind::END_SHEET_DATA;
                continue;
            }
            if depth > 0 && stack[depth - 1] == current {
                depth -= 1;
            } else if let Some((_, end, _)) = BLOCKS.iter().find(|(begin, _, _)| *begin == current)
            {
                if depth == stack.len() {
                    return Err(invalid("worksheet collection nesting exceeds 64"));
                }
                stack[depth] = *end;
                depth += 1;
            } else if BLOCKS.iter().any(|(_, end, _)| *end == current) {
                return Err(invalid(
                    "worksheet record closes a collection it did not open",
                ));
            } else if depth == 0 && !SINGLES.iter().any(|(single, _)| *single == current) {
                known = false;
            }
        }
        Ok(false)
    }

    /// Scan a worksheet stream under the owning workbook's raw policy.
    pub(crate) fn scan_with_limits(data: &[u8], limits: crate::raw::Limits) -> Result<Self> {
        let mut records = Records::new(data, limits);
        let mut after_cells = false;
        let (mut arrays, mut data_tables) = (false, false);
        let mut units = Vec::new();
        let mut stack: Vec<Kind> = Vec::new();
        let mut open: Option<(Kind, Option<Rank>, usize)> = None;
        while let Some(record) = records.next() {
            let record = record?;
            let start = record.offset();
            let end = records.offset();
            let kind = record.kind();
            if !after_cells {
                match kind {
                    kind::END_SHEET_DATA => after_cells = true,
                    kind::ARR_FMLA => arrays = true,
                    kind::TABLE => data_tables = true,
                    _ => {},
                }
                continue;
            }
            if let Some(top) = stack.last().copied() {
                if kind == top {
                    stack.pop();
                    if stack.is_empty()
                        && let Some((first, rank, begin)) = open.take()
                    {
                        units.push(Unit {
                            kind: first,
                            rank,
                            span: begin..end,
                        });
                    }
                } else if let Some((_, close, _)) =
                    BLOCKS.iter().find(|(begin, _, _)| *begin == kind)
                {
                    stack.push(*close);
                } else if BLOCKS.iter().any(|(_, close, _)| *close == kind) {
                    return Err(invalid(
                        "worksheet record closes a collection it did not open",
                    ));
                }
                continue;
            }
            if kind == kind::END_SHEET {
                return Ok(Self {
                    units,
                    arrays,
                    data_tables,
                    end_sheet: start,
                });
            }
            if let Some((_, close, rank)) = BLOCKS.iter().find(|(begin, _, _)| *begin == kind) {
                stack.push(*close);
                open = Some((kind, *rank, start));
                continue;
            }
            if BLOCKS.iter().any(|(_, close, _)| *close == kind) {
                return Err(invalid(
                    "worksheet record closes a collection it did not open",
                ));
            }
            let rank = SINGLES
                .iter()
                .find(|(single, _)| *single == kind)
                .map(|(_, rank)| *rank);
            units.push(Unit {
                kind,
                rank,
                span: start..end,
            });
        }
        if !after_cells {
            return Err(invalid("worksheet stream has no cell table"));
        }
        Err(invalid("worksheet stream has no BrtEndSheet"))
    }

    /// Does an alternate branch hide a record required for this edit?
    pub(crate) fn alternate_contains(
        &self,
        data: &[u8],
        limits: crate::raw::Limits,
        wanted: Kind,
    ) -> Result<bool> {
        for unit in self
            .units_of(kind::AC_BEGIN)
            .chain(self.units_of(kind::FRT_BEGIN))
        {
            for record in Records::new(&data[unit.span.clone()], limits) {
                if record?.kind() == wanted {
                    return Ok(true);
                }
            }
        }
        Ok(false)
    }

    /// The units whose first record is `kind`, in stream order.
    pub(crate) fn units_of(&self, kind: Kind) -> impl Iterator<Item = &Unit> + '_ {
        self.units.iter().filter(move |unit| unit.kind == kind)
    }

    /// In [MS-XLSB] 2.1.7.62 an ACUID belongs to the following hyperlink
    /// or, immediately before BrtEndSheet, to the sheet itself.
    pub(crate) fn insertion(&self, rank: Rank) -> usize {
        let mut previous = None;
        for unit in &self.units {
            if unit.rank.is_some_and(|other| other > rank) {
                if unit.kind == kind::H_LINK
                    && let Some(start) = previous
                {
                    return start;
                }
                return unit.span.start;
            }
            previous = (unit.kind == kind::AC_BEGIN).then_some(unit.span.start);
        }
        previous.unwrap_or(self.end_sheet)
    }
}

/// Replace `span` of `data` with `replacement`.
pub(crate) fn splice(data: &[u8], span: Range<usize>, replacement: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(data.len() - span.len() + replacement.len());
    out.extend_from_slice(&data[..span.start]);
    out.extend_from_slice(replacement);
    out.extend_from_slice(&data[span.end..]);
    out
}

/// Encode one record under an owning workbook's raw policy.
pub(crate) fn record_with_limits(
    kind: Kind,
    payload: &[u8],
    limits: crate::raw::Limits,
) -> Result<Vec<u8>> {
    let mut out = Vec::with_capacity(payload.len() + 6);
    crate::raw::Encoder::new(&mut out, limits).write_record(kind, payload)?;
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn stream(records: &[(Kind, &[u8])]) -> Vec<u8> {
        let mut out = Vec::new();
        let mut encoder = crate::raw::Encoder::new(&mut out, crate::raw::Limits::DEFAULT);
        for (kind, payload) in records {
            encoder.write_record(*kind, payload).unwrap();
        }
        out
    }

    #[test]
    fn layout_splits_units_and_ranks_insertions() {
        let data = stream(&[
            (kind::BEGIN_SHEET, &[]),
            (kind::BEGIN_SHEET_DATA, &[]),
            (kind::ROW_HDR, &[0; 17]),
            (kind::END_SHEET_DATA, &[]),
            (kind::SHEET_PROTECTION, &[0; 66]),
            (kind::BEGIN_A_FILTER, &[0; 16]),
            (kind::BEGIN_FILTER_COLUMN, &[0; 6]),
            (kind::END_FILTER_COLUMN, &[]),
            (kind::END_A_FILTER, &[]),
            (kind::MARGINS, &[0; 48]),
            (kind::FRT_BEGIN, &[0; 4]),
            (kind::FRT_END, &[]),
            (kind::END_SHEET, &[]),
        ]);
        let layout = SheetLayout::scan_with_limits(&data, crate::raw::Limits::DEFAULT).unwrap();
        let kinds: Vec<_> = layout.units.iter().map(|unit| unit.kind).collect();
        assert_eq!(
            kinds,
            [
                kind::SHEET_PROTECTION,
                kind::BEGIN_A_FILTER,
                kind::MARGINS,
                kind::FRT_BEGIN
            ]
        );
        let margins = &layout.units[2];
        assert_eq!(layout.insertion(Rank::Hyperlink), margins.span.start);
        assert_eq!(
            layout.insertion(Rank::RowBreaks),
            layout.units[3].span.start
        );
        assert_eq!(
            layout.insertion(Rank::AutoFilter),
            layout.units[2].span.start
        );
        assert_eq!(
            layout.insertion(Rank::SheetCalcProp),
            layout.units[0].span.start
        );
    }

    #[test]
    fn layout_refuses_unbalanced_collections() {
        let data = stream(&[
            (kind::BEGIN_SHEET, &[]),
            (kind::BEGIN_SHEET_DATA, &[]),
            (kind::END_SHEET_DATA, &[]),
            (kind::END_D_VALS, &[]),
            (kind::END_SHEET, &[]),
        ]);
        assert!(SheetLayout::scan_with_limits(&data, crate::raw::Limits::DEFAULT).is_err());
    }
}
