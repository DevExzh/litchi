//! Internal hyperlink destinations name a Lbl by spelling, not by ordinal.

use super::{Globals, Result, field_refusal, invalid, stream, user_name};
use crate::hyperlinks::parse_hlink_record;
use crate::sheet_features::encode::hyperlink_string;

pub(super) fn update(
    bytes: &mut Vec<u8>,
    globals: &Globals,
    limits: &crate::SourceLimits,
    old: &str,
    scope: u16,
    rename: Option<&str>,
    moving: bool,
) -> Result<()> {
    let tab = scope
        .checked_sub(1)
        .and_then(|i| globals.bounds.get(usize::from(i)))
        .and_then(|sheet| crate::sheet_features::read::sheet_name(sheet.record.payload(bytes)));
    // BoundSheet order can differ from the physical sheet order.
    let mut sheets = Vec::new();
    for sheet in &globals.bounds {
        if matches!(sheet.kind, 0 | 1) {
            sheets.push(sheet.position);
        }
    }
    sheets.sort_unstable();
    let mut links = Vec::new();
    for position in sheets {
        stream::visit_substream(bytes, position, |r| {
            if r.kind == stream::HLINK {
                links.push(r);
            }
        })?;
    }
    if links.is_empty() {
        return Ok(());
    }
    let mut ambiguous = false;
    for label in globals.records.iter().filter(|r| r.kind == stream::LBL) {
        let p = label.payload(bytes);
        if p.len() >= 15
            && p[0] & 0x20 == 0
            && stream::u16_at(p, 8) != scope
            && crate::defined_names::unicode_name_eq(&user_name(p)?, old)
        {
            ambiguous = true;
            break;
        }
    }

    // Rebuild all matching records together so every INDEX and BoundSheet
    // pointer is relocated once. Preserve display, frame, GUID and time.
    let mut spans = Vec::new();
    let mut delta = 0i64;
    for r in links {
        let p = r.payload(bytes);
        if crate::hyperlinks::target_less_flags(p).is_some() || stream::u32_at(p, 28) & 9 != 8 {
            continue;
        }
        let link = parse_hlink_record(p, limits)?;
        let Some(location) = link.location() else {
            continue;
        };
        let (prefix, name) = location
            .rsplit_once('!')
            .map_or(("", location), |(prefix, name)| {
                (&location[..prefix.len() + 1], name)
            });
        if !crate::defined_names::unicode_name_eq(name, old) {
            continue;
        }
        if let Some(sheet) = prefix.strip_suffix('!') {
            let sheet = sheet.trim_matches('\'').replace("''", "'");
            if tab
                .as_ref()
                .is_some_and(|t| !crate::sheet_name::equivalent(t, &sheet))
            {
                continue;
            }
        }
        if moving {
            return Err(field_refusal(
                "scope",
                "a hyperlink depends on the existing name scope",
            ));
        }
        let Some(new) = rename else {
            return Err(field_refusal(
                "name",
                "a hyperlink refers to this defined name",
            ));
        };
        if ambiguous && (prefix.is_empty() || tab.is_none()) {
            return Err(field_refusal(
                "name",
                "the hyperlink destination has more than one possible name scope",
            ));
        }
        let end = p.len()
            - 16 * usize::from(link.hyperlink_guid().is_some())
            - 8 * usize::from(link.creation_time().is_some());
        let start = end
            .checked_sub(6 + 2 * location.encode_utf16().count())
            .ok_or_else(|| invalid("invalid hyperlink location length"))?;
        let mut data = p[..start].to_vec();
        hyperlink_string(&mut data, &format!("{prefix}{new}"))?;
        data.extend_from_slice(&p[end..]);
        let record = stream::record(r.kind, &data)?;
        delta += record.len() as i64 - (r.end - r.start) as i64;
        spans.push((r, record, delta));
    }
    let Some((first, _, _)) = spans.first() else {
        return Ok(());
    };
    let patches = stream::offset_patches(bytes, globals, false, &|at| at >= first.end, &|at| {
        let n = spans.partition_point(|(r, _, _)| r.end <= at);
        let shift = spans[..n].last().map_or(0, |s| s.2);
        u32::try_from(at as i64 + shift).map_err(|_| {
            crate::Error::InvalidData("hyperlink edit exceeds the Workbook stream limit".into())
        })
    })?;
    for (at, value) in patches {
        bytes[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    let mut result = Vec::new();
    let mut start = 0;
    for (r, record, _) in spans {
        if r.start < start {
            return Err(invalid("overlapping worksheet hyperlinks"));
        }
        result.extend_from_slice(&bytes[start..r.start]);
        result.extend_from_slice(&record);
        start = r.end;
    }
    result.extend_from_slice(&bytes[start..]);
    *bytes = result;
    Ok(())
}
