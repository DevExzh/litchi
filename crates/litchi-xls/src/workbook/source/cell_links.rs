//! Optional cell hyperlink metadata, independent of the worksheet's cell values.

use super::{BOF, EOF, Result, SourceBackedWorksheet, SourceInner, WorksheetScan, finish_scan};
use crate::SourceLimits;
use crate::hyperlinks::{
    Hyperlink, RECORD_TYPE, TOOLTIP_RECORD_TYPE, parse_hlink_record, parse_tooltip,
    target_less_flags,
};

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
        let owner = self.effective_owner()?;
        let result = scan_links(&owner, self.sheet_index, &mut visit);
        self.finish_projection(result)
    }
}

fn scan_links(
    owner: &SourceInner,
    sheet_index: usize,
    visit: &mut impl FnMut(&Hyperlink),
) -> Result<()> {
    let sheet = &owner.sheets[sheet_index];
    // A cell cursor has already validated the framing and bounded the
    // link records. A direct lookup can instead walk the frame headers.
    let check = owner
        .cursor_checks
        .get(sheet_index)
        .and_then(std::sync::OnceLock::get);
    let (start, end) = match check {
        Some(check) => match check.link_span {
            Some(span) => span,
            None => return finish_scan(owner, None),
        },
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
    if check.is_none() {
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
