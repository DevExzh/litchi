//! Chart and plot frames. An attached label or legend can own a frame too.
use super::{Color, Patch, Range, Result, refusal, unique};
use crate::Palette;
use crate::chart::wire::{
    AREA_FORMAT, AXIS_PARENT, BEGIN, CHART_FORMAT, END, FRAME, LINE_FORMAT, PLOT_AREA, PLOT_GROWTH,
    record, u16_at, u32_at,
};
use crate::chart_property_stream::SHAPE_PROPS_STREAM_RECORD_TYPE as SHAPE;
use litchi_core::mso_crc32;

/// A chart or plot area fill with a classic BIFF representation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FrameFill {
    /// No interior.
    None,
    /// Explicit RGB.
    Solid(Color),
    /// Excel's first background theme color.
    Background,
}

const ROOT: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n",
    "<a:spPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
);
const BG: &str = "<a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill>";
const NONE: &str = "<a:noFill/>";

fn xml(data: &[u8]) -> Option<(FrameFill, &str)> {
    let body = std::str::from_utf8(data).ok()?.strip_prefix(ROOT)?;
    let (paint, tail) = if let Some(tail) = body.strip_prefix(NONE) {
        (FrameFill::None, tail)
    } else if let Some(tail) = body.strip_prefix(BG) {
        (FrameFill::Background, tail)
    } else {
        let (s, tail) = body
            .strip_prefix("<a:solidFill><a:srgbClr val=\"")?
            .split_once("\"/></a:solidFill>")?;
        if s.len() != 6 || !s.bytes().all(|v| v.is_ascii_hexdigit()) {
            return None;
        }
        let n = u32::from_str_radix(s, 16).ok()?;
        (
            FrameFill::Solid(Color::new((n >> 16) as u8, (n >> 8) as u8, n as u8)),
            tail,
        )
    };
    (tail.starts_with("<a:ln") && tail.ends_with("</a:spPr>")).then_some((paint, tail))
}

fn checksum(line: &[u8], area: &[u8]) -> u32 {
    // Excel uses 0xff for an invisible line in the frame checksum.
    let mut bytes = [
        line[10],
        line[4],
        line[6].wrapping_add(1),
        line[8] & 1,
        line[0],
        line[1],
        line[2],
        line[3],
    ];
    if bytes[1] == 5 {
        bytes[1] = 255;
    }
    mso_crc32::update(mso_crc32::compute(&bytes), &area[..9])
}

struct Frame<'a> {
    line: &'a [u8],
    area: &'a Range,
    shape: Option<&'a Range>,
}

fn parse<'a>(input: &'a [u8], records: &'a [Range]) -> Option<Frame<'a>> {
    let [begin, line, area, rest @ ..] = records else {
        return None;
    };
    if begin.kind != BEGIN
        || line.kind != LINE_FORMAT
        || area.kind != AREA_FORMAT
        || line.end - line.body_start != 12
        || area.end - area.body_start != 16
    {
        return None;
    }
    let mut shape = None;
    for r in rest {
        match r.kind {
            END => {
                return Some(Frame {
                    line: &input[line.body_start..line.end],
                    area,
                    shape,
                });
            },
            SHAPE
                if shape.is_none()
                    && r.end - r.body_start >= 24
                    && u32_at(input, r.body_start + 20).ok()? as usize
                        == r.end - r.body_start - 24 =>
            {
                shape = Some(r)
            },
            0x852 | 0x853 => (),
            _ => return None,
        }
    }
    None
}

pub(in crate::chart) fn frame(input: &[u8], records: &[Range]) -> Option<FrameFill> {
    let Frame { line, area, shape } = parse(input, records)?;
    let v = &input[area.body_start..area.end];
    if let Some(r) = shape
        && r.end > r.body_start + 24
        && checksum(line, v) == u32_at(input, r.body_start + 16).ok()?
    {
        return Some(xml(&input[r.body_start + 24..r.end])?.0);
    }
    match u16_at(v, 8).ok()? {
        0 => Some(FrameFill::None),
        1 if v[10] & 1 == 0 => Some(FrameFill::Solid(Color::new(v[0], v[1], v[2]))),
        _ => None,
    }
}

fn unsupported() -> crate::Error {
    refusal("select a single chart or plot frame with a plain solid fill or no fill")
}

pub(super) fn patch(
    input: &[u8],
    records: &[Range],
    palette: &Palette,
    plot: bool,
    fill: FrameFill,
) -> Result<Patch> {
    let mut depth = 0;
    let mut target = None;
    for (i, r) in records.iter().enumerate() {
        match r.kind {
            BEGIN => depth += 1,
            END => depth -= 1,
            FRAME
                if (!plot && depth == 1)
                    || (plot && depth == 2 && records[i - 1].kind == PLOT_AREA) =>
            {
                if target.replace(&records[i + 1..]).is_some() {
                    return Err(unsupported());
                }
            },
            _ => (),
        }
    }
    if plot
        && target.is_none()
        && fill == FrameFill::None
        && !records.iter().any(|r| r.kind == PLOT_AREA)
    {
        return Ok((0..0, Vec::new()));
    }
    let current = target
        .map(|t| parse(input, t).ok_or_else(unsupported))
        .transpose()?;
    let mut area = [255, 255, 255, 0, 0, 0, 0, 0, 0, 0, 0, 0, 78, 0, 77, 0];
    let shape = current.as_ref().and_then(|f| f.shape);
    let extended = shape.is_some_and(|r| r.end > r.body_start + 24);
    if let Some(f) = &current {
        area.copy_from_slice(&input[f.area.body_start..f.area.end]);
        if u16_at(&area, 8)? > 1 {
            return Err(unsupported());
        }
    }
    area[10] &= !1;
    area[8] = u8::from(fill != FrameFill::None);
    match fill {
        FrameFill::Solid(c) => {
            let (index, fallback) = palette.nearest(c);
            if fallback != c && !extended {
                return Err(refusal(
                    "choose a workbook palette color for a frame without an extended RGB fill",
                ));
            }
            area[..3].copy_from_slice(&[fallback.red(), fallback.green(), fallback.blue()]);
            if palette.color(u16_at(&area, 12)?) != Some(fallback) {
                area[12..14].copy_from_slice(&u16::from(index).to_le_bytes());
            }
        },
        FrameFill::Background if !extended => {
            return Err(refusal(
                "the background theme color requires a frame with an extended fill",
            ));
        },
        FrameFill::Background => {
            area[..3].fill(255);
            area[12..14].copy_from_slice(&9u16.to_le_bytes());
        },
        FrameFill::None => (),
    }
    let Some(f) = current else {
        let (at, mut bytes) = if plot {
            unique(records, AXIS_PARENT)?;
            if records.iter().any(|r| r.kind == PLOT_AREA) {
                return Err(unsupported());
            }
            (
                unique(records, CHART_FORMAT)?.start,
                record(PLOT_AREA, &[])?,
            )
        } else {
            (unique(records, PLOT_GROWTH)?.end, Vec::new())
        };
        bytes.extend(record(FRAME, &[0, 0, 2, 0])?);
        bytes.extend(record(BEGIN, &[])?);
        bytes.extend(record(
            LINE_FORMAT,
            &[0, 0, 0, 0, 5, 0, 255, 255, 8, 0, 77, 0],
        )?);
        bytes.extend(record(AREA_FORMAT, &area)?);
        bytes.extend(record(END, &[])?);
        return Ok((at..at, bytes));
    };
    let start = f.area.body_start;
    let Some(r) = shape else {
        return Ok((start..f.area.end, area.to_vec()));
    };
    let mut bytes = area.to_vec();
    bytes.extend_from_slice(&input[f.area.end..r.start]);
    let mut body = input[r.body_start..r.body_start + 16].to_vec();
    body.extend(checksum(f.line, &area).to_le_bytes());
    let mut value = String::new();
    if extended {
        let (_, tail) = xml(&input[r.body_start + 24..r.end]).ok_or_else(unsupported)?;
        value.push_str(ROOT);
        match fill {
            FrameFill::None => value.push_str(NONE),
            FrameFill::Background => value.push_str(BG),
            FrameFill::Solid(c) => value.push_str(&format!(
                "<a:solidFill><a:srgbClr val=\"{:02X}{:02X}{:02X}\"/></a:solidFill>",
                c.red(),
                c.green(),
                c.blue()
            )),
        }
        value.push_str(tail);
    }
    body.extend((value.len() as u32).to_le_bytes());
    body.extend(value.as_bytes());
    bytes.extend(record(SHAPE, &body)?);
    Ok((start..r.end, bytes))
}
