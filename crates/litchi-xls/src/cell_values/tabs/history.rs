//! Revision streams of a shared workbook can retain deleted worksheet data.

use super::{Error, RefusalKind, Result};
use crate::cell_values::Snapshot;
use crate::revision_records::{
    EOF_RECORD_TYPE, FILE_LOCK_RECORD_TYPE, FileLock, RRD_INFO_RECORD_TYPE, RrdInfo,
    USR_EXCL_RECORD_TYPE, UsrExcl,
};
use litchi_biff::{Limits, Records};

pub(in crate::cell_values) fn require_untracked(
    source: &Snapshot,
    operation: &'static str,
) -> Result<()> {
    let mut ole = litchi_cfb::OleFile::open_slice(source.bytes(), source.inner.cfb_limits)?;
    let log = &[crate::REVISION_LOG_STREAM_NAME];
    if !ole.exists(&[crate::USER_NAMES_STREAM_NAME]) {
        if !ole.exists(log) {
            return Ok(());
        }
        let len = ole.stream_len(log)?;
        if len == 0 {
            return Ok(());
        }
        // An inactive log can be padded to the compound file mini-stream
        // cutoff. The user field of UsrExcl can be compressed or UTF-16.
        let mut bytes = [0; 4096];
        if len <= bytes.len() as u64 {
            let data = &mut bytes[..len as usize];
            ole.read_stream_range(log, 0, data)?;
            if inactive(data) == Some(true) {
                return Ok(());
            }
        }
    }
    Err(Error::refused(
        RefusalKind::Protected,
        operation,
        "the workbook has tracked changes. To copy or remove a sheet, stop sharing the workbook in Excel first",
    ))
}

// Only the three header records and an immediate EOF qualify. Nothing
// after a revision header needs to be decoded to decline the removal.
fn inactive(bytes: &[u8]) -> Option<bool> {
    let mut records = Records::new(bytes, Limits::default()).ok()?;
    let mut next = |kind| records.next()?.ok().filter(|r| r.kind().get() == kind);
    let info = RrdInfo::parse_payload(next(RRD_INFO_RECORD_TYPE)?.payload()).ok()?;
    FileLock::validate_payload_borrowed(next(FILE_LOCK_RECORD_TYPE)?.payload()).ok()?;
    UsrExcl::validate_payload_borrowed(next(USR_EXCL_RECORD_TYPE)?.payload()).ok()?;
    let end = next(EOF_RECORD_TYPE)?;
    Some(
        !info.is_shared()
            && end.payload().is_empty()
            && bytes[end.offset() + end.encoded().len()..]
                .iter()
                .all(|&b| b == 0),
    )
}
