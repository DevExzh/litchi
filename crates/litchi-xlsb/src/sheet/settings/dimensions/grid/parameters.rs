//! The query output follows a sheet-local name. A parameter can read a
//! different sheet and stores its own coordinates in the connections part.

use super::{Result, Shift, blocked, kind, put};
use crate::formula::{Token, ptg_types};
use crate::package::connections::{ParameterType, parse_param};
use crate::package::walker::RecordWalker;
use crate::raw::{Cursor, Kind};
use litchi_sheet::names::NameScope;

impl Shift<'_> {
    /// A plain standalone query has no sort keys or refresh layout to move.
    pub(super) fn query_output(&self, content: &str, data: &[u8]) -> Result<Option<usize>> {
        if content != "application/vnd.ms-excel.queryTable" {
            return Ok(None);
        }
        let mut walker = RecordWalker::new(data, self.limits);
        let begin = walker.required_begin(Kind::new(0x01bf)?, "BrtBeginQsi")?;
        let mut qsi = Cursor::new(begin.payload(), "BrtBeginQsi", self.limits);
        qsi.skip(10)?;
        let name = qsi.read_wide_string()?;
        qsi.finish()?;
        let end = walker.required("BrtEndQsi")?;
        if end.kind().get() != 0x01c0 || !end.is_empty() || walker.next()?.is_some() {
            return Ok(None);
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
                    bytes[start + 11..start + 13].copy_from_slice(&(new as u16).to_le_bytes());
                }
            }
        }
        Ok(out)
    }
}
