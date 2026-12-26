//! Keep ShtProps and the chart-level XmlTkDispBlanksAsFrt in agreement.
use super::{GroupKind, Patch, Range, Result, refusal, unique};
use crate::chart::frt::CrtMlFrt;
use crate::chart::frt::continuation::{
    CRT_ML_FRT_CONTINUE_RECORD_TYPE as CONTINUE, CRT_ML_FRT_RECORD_TYPE as FRT,
};
use crate::chart::model::Chart;
use crate::chart::wire::{BEGIN, END, SHT_PROPS, record, u32_at};

const CHART_PARENT: u8 = 5;
const TOKEN: usize = 6;

#[cold]
#[inline(never)]
fn unsupported() -> crate::Error {
    refusal("blank display needs one complete, editable Excel chart token chain")
}

// Offsets are relative to the beginning of XmlTkChain. The second byte of
// every header is unused. In Excel's 3-D pie output the token follows a
// surface block, whose compressed shape data must never be searched for tags.
fn find(chain: &[u8]) -> Result<Option<(usize, u8)>> {
    if !matches!(chain, [0, _, CHART_PARENT, 0, ..]) {
        return Err(unsupported());
    }
    let mut rest = &chain[4..];
    let mut found = None;
    let mut surface = false;
    while !rest.is_empty() {
        let len = match rest {
            [2, _, 0x5b, 0, ..] if !surface => 6,
            [4, _, 0x35 | 0x36, 0, ..] if !surface => 8,
            [6, _, 0x66, 0, value, 0, ..] if !surface && found.is_none() => {
                let n = match value {
                    0x67 => 0,
                    0x69 => 2,
                    _ => return Err(unsupported()),
                };
                found = Some((chain.len() - rest.len(), n));
                TOKEN
            },
            [0, _, 0x59, 0, ..] if !surface => {
                surface = true;
                4
            },
            [1, _, 0x59, 0, ..] if surface => {
                surface = false;
                4
            },
            [4, _, 0x5a, 0, ..] if surface => 8,
            // Excel writes a format identifier or string, then optional
            // XmlTkBlob shape and text streams. Only the string counts UTF-16 units.
            [7, _, 0x1e | 0x20, 0, ..] | [5, _, 0x64, 0, ..] if surface && rest.len() >= 8 => {
                let n = u32_at(rest, 4)? as usize;
                let unit = if rest[0] == 5 { 2 } else { 1 };
                n.checked_mul(unit)
                    .and_then(|bytes| bytes.checked_add(8))
                    .ok_or_else(unsupported)?
            },
            _ => return Err(unsupported()),
        };
        rest = rest.get(len..).ok_or_else(unsupported)?;
    }
    if surface {
        return Err(unsupported());
    }
    Ok(found)
}

fn chain(data: &[u8]) -> Result<&[u8]> {
    if data.len() < 24
        || !data.starts_with(&FRT.to_le_bytes())
        || data[2] & 3 != 0
        || u32_at(data, 12)? as usize != data.len() - 20
    {
        return Err(unsupported());
    }
    Ok(&data[16..data.len() - 4])
}

pub(in crate::chart) fn read(input: &[u8], data: &[u8], following: &[Range]) -> Option<u8> {
    if following.first().is_some_and(|r| r.kind == CONTINUE) {
        let parts: Vec<_> = following
            .iter()
            .take_while(|r| r.kind == CONTINUE)
            .map(|r| input[r.body_start..r.end].to_vec())
            .collect();
        let joined = CrtMlFrt::parse(data, &parts).ok()?;
        return find(joined.chain()).ok()?.map(|(_, value)| value);
    }
    find(chain(data).ok()?).ok()?.map(|(_, value)| value)
}

pub(super) fn patch(input: &[u8], records: &[Range], chart: &Chart, n: u8) -> Result<Patch> {
    let at = unique(records, SHT_PROPS)?.body_start + 2;
    let mut depth = 0;
    let mut end = None;
    let mut target = None;
    for (i, r) in records.iter().enumerate() {
        match r.kind {
            BEGIN => depth += 1,
            END => {
                depth -= 1;
                if depth == 0 && r.start > at {
                    // Excel closes the chart's future-record block before End.
                    let prev = &records[i - 1];
                    end = Some(if prev.kind == 0x853 {
                        prev.start
                    } else {
                        r.start
                    });
                    break;
                }
            },
            CONTINUE if depth == 1 => return Err(unsupported()),
            FRT if depth == 1 => {
                let data = &input[r.body_start..r.end];
                let tokens = chain(data)?;
                match tokens {
                    [0, _, CHART_PARENT, 0, ..] if target.is_none() && r.start > at => {
                        target = Some((r, find(tokens)?))
                    },
                    [0, _, 0x37 | 0x16, 0, ..] => (),
                    _ => return Err(unsupported()),
                }
            },
            _ => (),
        }
    }
    let old = target.and_then(|(_, v)| v);
    // Older producers sometimes omit the optional chain entirely.
    if input[at] == n && old.is_none_or(|(_, v)| v == n) {
        return Ok((0..0, Vec::new()));
    }
    let mut pie = false;
    let mut area_or_stacked_line = false;
    for group in &chart.groups {
        match group.kind {
            GroupKind::Pie { .. } | GroupKind::OfPie { .. } => pie = true,
            GroupKind::Area { .. } => area_or_stacked_line = true,
            GroupKind::Line { flags } if flags & 1 != 0 => area_or_stacked_line = true,
            _ => (),
        }
    }
    if pie && n == 2 && old.is_none_or(|(_, v)| v != 2) {
        return Err(refusal(
            "use gap or zero for blank cells on a pie or doughnut chart",
        ));
    }
    let keep_token = n != 1 && (area_or_stacked_line || pie || old.is_some());
    if !keep_token && old.is_none() {
        return Ok((at..at + 1, vec![n]));
    }
    let (start, stop, mut body) = if let Some((r, _)) = target {
        (r.start, r.end, input[r.body_start..r.end].to_vec())
    } else {
        let pos = end.ok_or_else(unsupported)?;
        let mut body = vec![0; 24];
        body[..2].copy_from_slice(&FRT.to_le_bytes());
        body[18] = CHART_PARENT;
        (pos, pos, body)
    };
    let value = if n == 0 { 0x67 } else { 0x69 };
    match old {
        Some((offset, _)) if keep_token => body[16 + offset + 4] = value,
        Some((offset, _)) => {
            body.drain(16 + offset..16 + offset + TOKEN);
        },
        None => {
            if body.len() + TOKEN > 8224 {
                return Err(unsupported());
            }
            let pos = body.len() - 4;
            body.splice(pos..pos, [6, 0, 0x66, 0, value, 0]);
        },
    }
    let size = (body.len() - 20) as u32;
    body[12..16].copy_from_slice(&size.to_le_bytes());
    let mut bytes = input[at..start].to_vec();
    bytes[0] = n;
    bytes.extend(record(FRT, &body)?);
    Ok((at..stop, bytes))
}
