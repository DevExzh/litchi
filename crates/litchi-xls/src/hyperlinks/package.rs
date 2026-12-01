//! Worksheet-level BIFF8 HLink/HLinkTooltip record linkage.
//!
//! A tooltip is associated only with the immediately preceding hyperlink
//! and only when its checked `Ref8U` range matches. Targets remain inert.

use super::codec::{invalid, parse_hlink_record_reporting, parse_tooltip};
use super::model::{Hyperlink, RECORD_TYPE, TOOLTIP_RECORD_TYPE};
use crate::SourceLimits;
use crate::error::{Error, Result};
use crate::leniency::{RecordRepairs, WorksheetDefect};

#[derive(Debug)]
pub(crate) struct HyperlinkCollector {
    hyperlinks: Vec<Hyperlink>,
    pending_tooltip_index: Option<usize>,
    /// The preceding HLink was left out, so a tooltip after it is too.
    dropped_pending: bool,
    limits: SourceLimits,
}
impl HyperlinkCollector {
    pub(crate) fn new(limits: SourceLimits) -> Self {
        Self {
            hyperlinks: Vec::new(),
            pending_tooltip_index: None,
            dropped_pending: false,
            limits,
        }
    }
    pub(crate) fn feed_record(
        &mut self,
        record_type: u16,
        data: &[u8],
        repairs: &mut RecordRepairs<'_>,
    ) -> Result<()> {
        if record_type == TOOLTIP_RECORD_TYPE && std::mem::take(&mut self.dropped_pending) {
            return Ok(());
        }
        if record_type == TOOLTIP_RECORD_TYPE {
            let index = self.pending_tooltip_index.take().ok_or_else(|| {
                Error::InvalidData("HLinkTooltip must immediately follow an HLink".to_string())
            })?;
            let (range, tooltip) = parse_tooltip(data, &self.limits)?;
            if self.hyperlinks[index].range != range {
                return invalid(
                    "HLinkTooltip range does not match its preceding HLink".to_string(),
                );
            }
            self.hyperlinks[index].tooltip = Some(tooltip);
            return Ok(());
        }
        self.pending_tooltip_index = None;
        self.dropped_pending = false;
        if record_type == RECORD_TYPE {
            if let Some(flags) = target_less_flags(data) {
                // A hyperlink with neither a moniker nor a location goes
                // nowhere; LibreOffice reads no URL and inserts no link.
                repairs.record(WorksheetDefect::HyperlinkTarget, flags);
                self.dropped_pending = true;
                return Ok(());
            }
            let (hyperlink, repaired_terminator) =
                parse_hlink_record_reporting(data, &self.limits)?;
            if let Some(unit) = repaired_terminator {
                repairs.record(WorksheetDefect::HyperlinkStringTerminator, u32::from(unit));
            }
            self.hyperlinks.push(hyperlink);
            self.pending_tooltip_index = Some(self.hyperlinks.len() - 1);
        }
        Ok(())
    }
    pub(crate) fn finish(self) -> Vec<Hyperlink> {
        self.hyperlinks
    }
}

/// The `HLink` flags (MS-XLS 2.4.140, [MS-OSHARED] 2.3.7.1) of a version-2
/// link that sets neither `hlstmfHasMoniker` nor `hlstmfHasLocation`.
pub(crate) fn target_less_flags(data: &[u8]) -> Option<u32> {
    let version = u32::from_le_bytes(data.get(24..28)?.try_into().ok()?);
    let flags = u32::from_le_bytes(data.get(28..32)?.try_into().ok()?);
    (version == 2 && flags & !0x03FF == 0 && flags & 0x0009 == 0).then_some(flags)
}
