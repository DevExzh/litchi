//! Optional cell hyperlink metadata, independent of the worksheet's cell values.

use super::{BOF, EOF, Result, SourceBackedWorksheet, SourceInner, WorksheetScan, finish_scan};
use crate::SourceLimits;
use crate::hyperlinks::{
    Hyperlink, RECORD_TYPE, TOOLTIP_RECORD_TYPE, parse_hlink_record, parse_tooltip,
    target_less_flags,
};
use crate::merged_cells::{self, MergedCellRange};

impl SourceBackedWorksheet {
    /// Visit decodable cell hyperlinks in worksheet record order.
    ///
    /// A malformed link is omitted and a malformed or mismatched adjacent
    /// tooltip is ignored. The ordinary worksheet hyperlink reader retains
    /// its own validation policy. No cell values or formulas are decoded.
    ///
    /// # Errors
    ///
    /// Propagates framing, scan budget and source freshness errors. The
    /// visitor may already have seen some links when an error is returned.
    pub fn visit_cell_hyperlinks(&self, mut visit: impl FnMut(&Hyperlink)) -> Result<()> {
        self.cell_metadata(&mut visit, None)
    }

    /// Visit hyperlinks and collect merged ranges in the same worksheet scan.
    ///
    /// # Errors
    ///
    /// Propagates the same errors as [`Self::visit_cell_hyperlinks`].
    pub fn cell_metadata(
        &self,
        visit: &mut dyn FnMut(&Hyperlink),
        merges: Option<&mut Vec<MergedCellRange>>,
    ) -> Result<()> {
        let owner = self.effective_owner()?;
        let result = scan_links(&owner, self.sheet_index, visit, merges);
        self.finish_projection(result)
    }
}

fn scan_links(
    owner: &SourceInner,
    sheet_index: usize,
    visit: &mut dyn FnMut(&Hyperlink),
    mut merges: Option<&mut Vec<MergedCellRange>>,
) -> Result<()> {
    let sheet = &owner.sheets[sheet_index];
    // A cell lookup has already framed the sheet through EOF. Only an
    // independent link visit before any cell scan needs the whole range.
    let checked = sheet.link_span.get();
    let (start, end) = match checked {
        Some(Some(span)) => *span,
        Some(None) => return finish_scan(owner, None),
        None => (sheet.start, sheet.end),
    };
    let refs = owner
        .workbook_path
        .iter()
        .map(String::as_str)
        .collect::<Vec<_>>();
    let mut chain = owner.cfb.chain_hint();
    let mut scan = WorksheetScan::new(
        &owner.cfb,
        &refs,
        start,
        end,
        owner.limits,
        None,
        &mut chain,
    )?;
    if checked.is_none() {
        let frame = scan.next_frame()?;
        if frame.kind != BOF {
            return Err(super::SourceBackedError::InvalidData(
                "BoundSheet8 position does not point to a BIFF worksheet BOF".into(),
            ));
        }
        super::validate_worksheet_bof(scan.read_payload(&frame)?)?;
    }
    let limits = SourceLimits::from_physical_profile(owner.limits.max_input_bytes)?;
    let mut pending: Option<Hyperlink> = None;
    while scan.position < end {
        let frame = scan.next_frame()?;
        if let Some(mut link) = pending.take() {
            if frame.kind == TOOLTIP_RECORD_TYPE {
                if let Ok((range, tip)) = parse_tooltip(scan.read_payload(&frame)?, &limits)
                    && range == link.range()
                {
                    link.tooltip = Some(tip);
                }
                visit(&link);
                continue;
            }
            visit(&link);
        }
        match frame.kind {
            merged_cells::RECORD_TYPE if merges.is_some() => {
                if let Some(out) = merges.as_deref_mut() {
                    let _ = merged_cells::parse_mergecells_record(scan.read_payload(&frame)?, out);
                }
            },
            RECORD_TYPE => {
                let data = scan.read_payload(&frame)?;
                if target_less_flags(data).is_none() {
                    pending = parse_hlink_record(data, &limits).ok();
                }
            },
            BOF => {
                scan.skip_payload(&frame)?;
                scan.skip_embedded_substream()?;
            },
            EOF => break,
            _ => scan.skip_payload(&frame)?,
        }
    }
    if let Some(link) = pending {
        visit(&link);
    }
    finish_scan(owner, None)
}

impl super::SourceBackedWorkbook {
    /// Whether a worksheet might contain table records at
    /// this zero-based tab position. An unscanned tab may contain tables.
    #[must_use]
    pub fn may_have_tables(&self, sheet: usize) -> bool {
        self.inner
            .sheets
            .get(sheet)
            .and_then(|s| s.has_tables.get())
            .copied()
            .unwrap_or(true)
    }
}
