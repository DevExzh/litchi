//! The query output follows a sheet-local name. A parameter can read a
//! different sheet and stores its own coordinates in the connections part.

use super::{Result, Shift, blocked, kind, put};
use crate::formula::{Token, ptg_types};
use crate::package::connections::{ParameterType, parse_param};
use crate::package::walker::RecordWalker;
use litchi_sheet::names::NameScope;

impl Shift<'_> {
    /// The destination is stored as a defined name. Refresh field IDs
    /// and captions are independent of its row and column positions.
    pub(super) fn query_output(&self, content: &str, data: &[u8]) -> Result<Option<usize>> {
        if content != "application/vnd.ms-excel.queryTable" {
            return Ok(None);
        }
        let mut walker = RecordWalker::new(data, self.limits);
        let (_, name) = crate::package::connections::query_binding(&mut walker)?;
        loop {
            let r = walker.required("BrtEndQsi")?;
            match r.kind().get() {
                0x01c0 if r.is_empty() && walker.next()?.is_none() => break,
                // BrtBeginQSIR, BrtBeginQSIFs and BrtBeginQSIF with
                // their ends. A sort or extension may carry addresses.
                0x01c1 | 0x01c2 | 0x01c7..=0x01ca => {},
                _ => return Ok(None),
            }
        }
        Ok(self
            .context
            .name_bindings
            .lookup(&name, NameScope::Sheet(self.sheet), false)
            .map(|binding| binding.ordinal))
    }

    pub(super) fn parameters(&self, data: &[u8]) -> Result<Option<Vec<u8>>> {
        let mut out = None;
        let mut walker = RecordWalker::new(data, self.limits);
        while let Some(r) = walker.next()? {
            match r.kind() {
                kind::BEGIN_EXT_CONNECTIONS
                | kind::BEGIN_EXT_CONNECTION
                | kind::BEGIN_EC_PARAMS => continue,
                kind::BEGIN_EC_PARAM => {},
                other => {
                    walker.skip_unhandled(other, "connection parameters")?;
                    continue;
                },
            }
            let param = parse_param(&mut walker, r.payload())?;
            if param.parameter_type != ParameterType::CellReference {
                continue;
            }
            let token = param
                .cell_token(self.limits)
                .ok_or_else(|| blocked(&param.name, "change the connection parameter in Excel"))?;
            let Token::CellRef3d {
                sheet_index,
                row,
                col,
                ..
            } = token
            else {
                continue;
            };
            if !self.applies(sheet_index, None)? {
                continue;
            }
            let line = if self.rows { row } else { col };
            let start = walker.offset() - 17;
            if self.removed(line) {
                out.get_or_insert_with(|| data.to_vec())[start + 4] = ptg_types::PTG_REF_ERR_3D;
            } else {
                let new = self.point(line)?;
                if line == new {
                    continue;
                }
                let bytes = out.get_or_insert_with(|| data.to_vec());
                if self.rows {
                    put(bytes, start + 7, new)?;
                } else {
                    // The two high bits mark a relative row and column.
                    let flags = bytes[start + 12] & 0xc0;
                    bytes[start + 11..start + 13].copy_from_slice(&(new as u16).to_le_bytes());
                    bytes[start + 12] |= flags;
                }
            }
        }
        Ok(out)
    }
}
