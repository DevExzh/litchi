//! Excel's simple solid series styles. Keep the original XML outside the
//! affected attribute or element and preserve intervening BIFF records.
use super::{GEL_FRAME, Patch, Range, SeriesChange, SeriesDetails, unsupported};
use crate::Result;
use crate::chart::wire::{record, u16_at};
use crate::chart_property_stream::SHAPE_PROPS_STREAM_RECORD_TYPE;
use litchi_core::mso_crc32;

pub(super) fn checksum(line: &[u8]) -> u32 {
    // [MS-XLS] LinePropertiesForShapePropsStreamChecksum
    mso_crc32::compute(&[
        line[10],
        line[4],
        line[6].wrapping_add(1),
        line[8] & 1,
        line[0],
        line[1],
        line[2],
        line[3],
    ])
}

fn xml(source: &[u8], change: SeriesChange<'_>, line: bool) -> Option<Vec<u8>> {
    let mut xml = std::str::from_utf8(source).ok()?.to_owned();
    // Admit the Excel serialization with a single direct, untransformed
    // solidFill. In particular, never rewrite colors in effects or gradients.
    let root = concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n",
        "<a:spPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
    );
    let body = xml.strip_prefix(root)?;
    let fill = if line {
        let (w, tail) = body
            .strip_prefix("<a:ln w=\"")?
            .split_once("\" cap=\"rnd\">")?;
        w.parse::<u32>().ok()?;
        tail
    } else {
        body
    };
    let (color, tail) = fill
        .strip_prefix("<a:solidFill>")?
        .split_once("</a:solidFill>")?;
    let value = color
        .strip_prefix("<a:schemeClr val=\"")
        .or_else(|| color.strip_prefix("<a:srgbClr val=\""))?
        .strip_suffix("\"/>")?;
    if !value.bytes().all(|b| b.is_ascii_alphanumeric()) {
        return None;
    }
    let dash = tail.strip_suffix(if line {
        "<a:round/></a:ln><a:effectLst/></a:spPr>"
    } else {
        "<a:ln><a:noFill/></a:ln><a:effectLst/></a:spPr>"
    })?;
    if !dash.is_empty()
        && !(line
            && dash
                .strip_prefix("<a:prstDash val=\"")?
                .strip_suffix("\"/>")?
                .bytes()
                .all(|b| b.is_ascii_alphanumeric()))
    {
        return None;
    }
    let (at, len, new) = match change {
        SeriesChange::Color(c) => (
            xml.len() - tail.len() - "</a:solidFill>".len() - color.len(),
            color.len(),
            format!(
                "<a:srgbClr val=\"{:02X}{:02X}{:02X}\"/>",
                c.red(),
                c.green(),
                c.blue()
            ),
        ),
        SeriesChange::LineWidth(width) => {
            let start = root.len() + "<a:ln w=\"".len();
            (start, xml[start..].find('"')?, width.to_string())
        },
        SeriesChange::Dash(n) => {
            let token = ["solid", "dash", "dot", "dashDot", "sysDashDotDot"].get(n as usize)?;
            (
                xml.len() - tail.len(),
                dash.len(),
                format!("<a:prstDash val=\"{token}\"/>"),
            )
        },
        _ => return None,
    };
    xml.replace_range(at..at + len, &new);
    Some(xml.into_bytes())
}

pub(super) fn patch(
    input: &[u8],
    records: &[Range],
    d: &SeriesDetails,
    target: &Range,
    data: &[u8],
    change: SeriesChange<'_>,
) -> Result<Patch> {
    let shape = d.shapes[0].as_ref().ok_or_else(unsupported)?;
    let r = records
        .iter()
        .find(|r| r.kind == SHAPE_PROPS_STREAM_RECORD_TYPE)
        .ok_or_else(unsupported)?;
    let line = target.kind == super::LINE_FORMAT;
    if r.start < target.end
        || records
            .iter()
            .filter(|r| r.kind == SHAPE_PROPS_STREAM_RECORD_TYPE)
            .count()
            != 1
        || r.end - r.body_start != 24 + shape.stream().len()
    {
        return Err(unsupported());
    }
    let mut bytes = input[target.body_start..r.start].to_vec();
    bytes[..data.len()].copy_from_slice(data);
    let crc = if line {
        if d.area.as_ref().is_none_or(|a| a.flags & 1 == 0)
            || records.iter().any(|r| r.kind == GEL_FRAME)
            || checksum(&input[target.body_start..target.end]) != shape.checksum()
        {
            return Err(unsupported());
        }
        checksum(data)
    } else {
        let gel = records
            .iter()
            .find(|g| g.kind == GEL_FRAME && g.start >= target.end && g.end <= r.start)
            .ok_or_else(unsupported)?;
        let v = &input[gel.body_start..gel.end];
        // Excel's complete two-OPT solid fill, with no complex payloads.
        if d.fill.is_none()
            || v.len() != 262
            || v[..8] != [0xe3, 1, 11, 240, 180, 0, 0, 0]
            || v[188..196] != [0xb3, 0, 34, 241, 66, 0, 0, 0]
            || u16_at(v, 14)? != 0x181
            || v[19] != 2
            || ![6, 7, 23]
                .iter()
                .all(|i| v[10 + 6 * i..14 + 6 * i] == [0; 4])
        {
            return Err(unsupported());
        }
        let at = gel.body_start - target.body_start + 16;
        let SeriesChange::Color(c) = change else {
            return Err(unsupported());
        };
        let exact = [c.red(), c.green(), c.blue()];
        bytes[at..at + 3].copy_from_slice(&exact);
        // In [MS-XLS] FillStylePropertiesForShapePropsStreamChecksum
        // exactly 40 fixed (identifier,value) pairs follow fillColor.
        // CRC is linear, so update only the three changed RGB bytes.
        let mut delta = [0u8; 324];
        for i in 0..3 {
            delta[i] = v[16 + i] ^ exact[i];
        }
        shape.checksum() ^ mso_crc32::compute(&delta)
    };
    let xml = xml(shape.stream(), change, line).ok_or_else(unsupported)?;
    let mut body = input[r.body_start..r.body_start + 16].to_vec();
    body.extend(crc.to_le_bytes());
    body.extend((xml.len() as u32).to_le_bytes());
    body.extend(xml);
    bytes.extend(record(r.kind, &body)?);
    Ok((target.body_start..r.end, bytes))
}
