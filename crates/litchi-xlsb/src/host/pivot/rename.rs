//! Update only the local sheet name in a worksheet cache source.
use super::parse::{RANGE_LOAD_REL_ID, RANGE_LOAD_SHEET};
use crate::package::{error::Result, formula::excel_name_eq, walker::RecordWalker};
use crate::part_edit::{record_with_limits, splice};
use crate::raw::{Cursor, Encoder, Limits, kind};
use litchi_ooxml_common::xml::sheet_name::Rename;

pub(crate) fn rename_source(
    data: &[u8],
    renames: &[Rename<'_>],
    limits: Limits,
) -> Result<Option<Vec<u8>>> {
    let mut records = RecordWalker::new(data, limits);
    let mut local = false;
    while let Some(r) = records.next()? {
        match r.kind() {
            kind::FRT_BEGIN | kind::AC_BEGIN => records.skip_unhandled(r.kind(), "pivot cache")?,
            kind::BEGIN_PCD_SOURCE => {
                local = r
                    .payload()
                    .starts_with(&(super::PivotCacheSourceType::Worksheet as u32).to_le_bytes())
            },
            kind::END_PCD_SOURCE | kind::BEGIN_PCD_FIELDS => break,
            kind::BEGIN_PCDS_RANGE if local => {
                let mut c = Cursor::new(r.payload(), "BrtBeginPCDSRange", limits);
                let flags = c.read_bytes(3)?;
                if flags[2] & (RANGE_LOAD_SHEET | RANGE_LOAD_REL_ID) != RANGE_LOAD_SHEET {
                    break;
                }
                let sheet = c.read_wide_string()?;
                let Some(rename) = renames.iter().find(|n| excel_name_eq(n.before, &sheet)) else {
                    break;
                };
                let mut payload = flags.to_vec();
                Encoder::new(&mut payload, limits).write_wide_string(rename.after)?;
                payload.extend_from_slice(&r.payload()[c.position()..]);
                let record = record_with_limits(r.kind(), &payload, limits)?;
                return Ok(Some(splice(data, r.offset()..records.offset(), &record)));
            },
            _ => {},
        }
    }
    Ok(None)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_the_local_sheet_field_changes() {
        let limits = Limits::DEFAULT;
        let source = |name: &str, flags: u8| {
            let mut data = Encoder::new(Vec::new(), limits);
            let range = |name: &str, flags| {
                let mut p = vec![1, 0, flags];
                let mut w = Encoder::new(&mut p, limits);
                w.write_wide_string(name).unwrap();
                if flags & RANGE_LOAD_REL_ID != 0 {
                    w.write_wide_string("rId1").unwrap();
                }
                w.write_wide_string("Data").unwrap();
                p
            };
            data.write_record(kind::BEGIN_PCD_SOURCE, &[0; 8]).unwrap();
            data.write_record(kind::FRT_BEGIN, &[0; 4]).unwrap();
            data.write_record(kind::BEGIN_PCDS_RANGE, &range("Data", RANGE_LOAD_SHEET))
                .unwrap();
            data.write_record(kind::END_PCDS_RANGE, &[]).unwrap();
            data.write_record(kind::FRT_END, &[]).unwrap();
            data.write_record(kind::BEGIN_PCDS_RANGE, &range(name, flags))
                .unwrap();
            data.write_record(kind::END_PCDS_RANGE, &[]).unwrap();
            data.write_record(kind::END_PCD_SOURCE, &[]).unwrap();
            data.finish()
        };
        let renames = [Rename {
            before: "DATA",
            after: "Longer name",
        }];
        let apply = |data: &[u8]| rename_source(data, &renames, limits).unwrap();
        assert_eq!(
            apply(&source("Data", RANGE_LOAD_SHEET)),
            Some(source("Longer name", RANGE_LOAD_SHEET))
        );
        assert_eq!(apply(&source("Other", RANGE_LOAD_SHEET)), None);
        assert_eq!(
            apply(&source("Data", RANGE_LOAD_SHEET | RANGE_LOAD_REL_ID)),
            None
        );
    }
}
