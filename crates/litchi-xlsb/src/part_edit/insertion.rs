//! Worksheet insertions shared by structural edits and view owners.

use super::{Rank, Result, SheetLayout, record_with_limits, splice};
use crate::raw::{Encoder, Limits, Records, kind};

impl SheetLayout {
    pub(crate) fn insert_drawing(data: &[u8], id: &str, limits: Limits) -> Result<Vec<u8>> {
        let at = Self::scan_with_limits(data, limits)?.insertion(Rank::Drawing);
        let mut payload = Vec::new();
        Encoder::new(&mut payload, limits).write_wide_string(id)?;
        let record = record_with_limits(kind::DRAWING, &payload, limits)?;
        Ok(splice(data, at..at, &record))
    }
}

#[derive(Clone, Copy)]
pub(crate) enum ViewCollection {
    Slicers,
    Timelines,
}

impl ViewCollection {
    /// In [MS-XLSB] 2.1.7.62 both view references are inside a collection
    /// in their own FRT. Preserve existing wrappers on replacement, including
    /// older files with just the inner pair.
    pub(crate) fn rewrite(
        self,
        data: &[u8],
        existing: Option<(usize, usize)>,
        replacement: Option<&[u8]>,
    ) -> Result<Vec<u8>> {
        if let Some((start, end)) = existing
            && let Some(bytes) = replacement
        {
            return Ok(splice(data, start..end, bytes));
        }
        let (version, begin, end) = match self {
            Self::Slicers => ([2, 14, 0, 0], kind::BEGIN_SLICERS_EX, kind::END_SLICERS_EX),
            Self::Timelines => (
                [3, 15, 0, 0],
                kind::BEGIN_TIMELINES_EX,
                kind::END_TIMELINES_EX,
            ),
        };
        if let Some((start, stop)) = existing {
            // Only remove a complete, otherwise empty top-level wrapper.
            // Its product version and record header widths are producer choices.
            let mut span = start..stop;
            if let Ok(sheet) = SheetLayout::scan_with_limits(data, Limits::DEFAULT) {
                let pair = |bytes: &[u8], first, last| {
                    Records::new(bytes, Limits::DEFAULT)
                        .map(|r| r.ok().map(|r| r.kind()))
                        .eq([Some(first), Some(last)])
                };
                if let Some(unit) = sheet.units_of(kind::FRT_BEGIN).find(|unit| {
                    unit.span.start < start
                        && stop < unit.span.end
                        && pair(&data[unit.span.start..start], kind::FRT_BEGIN, begin)
                        && pair(&data[stop..unit.span.end], end, kind::FRT_END)
                }) {
                    span = unit.span.clone();
                }
            }
            return Ok(splice(data, span, &[]));
        }
        let mut prefix = Vec::new();
        let mut writer = Encoder::new(&mut prefix, Limits::DEFAULT);
        writer.write_record(kind::FRT_BEGIN, &version)?;
        writer.write_record(begin, &[])?;
        let mut suffix = Vec::new();
        let mut writer = Encoder::new(&mut suffix, Limits::DEFAULT);
        writer.write_record(end, &[])?;
        writer.write_record(kind::FRT_END, &[])?;

        let Some(bytes) = replacement else {
            return Ok(data.to_vec());
        };
        let sheet = SheetLayout::scan_with_limits(data, Limits::DEFAULT)?;
        let mut at = sheet.insertion(Rank::FutureRecords);
        // FRTWORKSHEET orders the known extensions before the opaque FRT tail.
        for unit in sheet.units_of(kind::FRT_BEGIN) {
            let mut records = Records::new(&data[unit.span.clone()], Limits::DEFAULT);
            let Some(first) = records.nth(1).transpose()? else {
                continue;
            };
            match first.kind() {
                kind::BEGIN_COND_FORMATTINGS
                | kind::BEGIN_D_VALS14
                | kind::BEGIN_SPARKLINE_GROUPS => {},
                kind::BEGIN_SLICERS_EX
                | kind::RANGE_PROTECTION14
                | kind::RANGE_PROTECTION_ISO14
                | kind::BEGIN_CELL_IGNORE_ECS14
                | kind::BEGIN_WEB_EXTENSIONS
                    if matches!(self, Self::Timelines) => {},
                _ => {
                    at = unit.span.start;
                    break;
                },
            }
        }
        prefix.extend_from_slice(bytes);
        prefix.extend_from_slice(&suffix);
        Ok(splice(data, at..at, &prefix))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::raw::Kind;

    #[test]
    fn hyperlink_keeps_its_own_identifier() {
        for closing_id in [false, true] {
            let mut data = Vec::new();
            let mut writer = Encoder::new(&mut data, Limits::DEFAULT);
            writer.write_record(kind::END_SHEET_DATA, &[]).unwrap();
            let uid = |writer: &mut Encoder<&mut Vec<u8>>| {
                writer
                    .write_record(kind::AC_BEGIN, &[1, 0, 0, 16, 0, 128])
                    .unwrap();
                writer
                    .write_record(Kind::new(3072).unwrap(), &[0; 16])
                    .unwrap();
                writer.write_record(kind::AC_END, &[]).unwrap();
            };
            uid(&mut writer);
            writer.write_record(kind::H_LINK, &[]).unwrap();
            if closing_id {
                uid(&mut writer);
            }
            writer.write_record(kind::END_SHEET, &[]).unwrap();
            let sheet = SheetLayout::scan_with_limits(&data, Limits::DEFAULT).unwrap();
            for rank in [
                Rank::SheetProtection,
                Rank::AutoFilter,
                Rank::MergeCells,
                Rank::ConditionalFormatting,
                Rank::DataValidations,
            ] {
                assert_eq!(sheet.insertion(rank), sheet.units[0].span.start, "{rank:?}");
            }
            assert_eq!(sheet.insertion(Rank::Hyperlink), sheet.units[1].span.end);
        }
    }
}
