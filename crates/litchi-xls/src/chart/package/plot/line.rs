//! Lines of axes, gridlines and frames with their extended shape streams.
use super::axis::{Axis, children};
use super::draft::Draft;
use super::fill::{self, SHAPE};
use super::read::{body, byte, join, push_solid, split};
use super::{Color, Range, Result, refusal};
use crate::Palette;
use crate::chart::wire::{AREA_FORMAT, AXIS_LINE, LINE_FORMAT, u16_at};

/// Dash pattern of a chart line.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum LineDash {
    /// Unbroken line.
    Solid,
    /// Short dots.
    Dot,
    /// Dashes.
    Dash,
    /// Alternating dashes and dots.
    DashDot,
    /// Short dashes.
    ShortDash,
    /// Alternating short dashes and dots.
    ShortDashDot,
    /// Short dashes, each followed by two dots.
    DashDotDot,
    /// Long dashes.
    LongDash,
    /// Alternating long dashes and dots.
    LongDashDot,
    /// Long dashes, each followed by two dots.
    LongDashDotDot,
}

impl LineDash {
    /// The LineFormat pattern and the `a:prstDash` token.
    const fn wire(self) -> (u8, &'static str) {
        match self {
            Self::Solid => (0, "solid"),
            Self::Dot => (2, "sysDot"),
            Self::Dash => (1, "dash"),
            Self::DashDot => (3, "dashDot"),
            Self::ShortDash => (1, "sysDash"),
            Self::ShortDashDot => (3, "sysDashDot"),
            Self::DashDotDot => (4, "sysDashDotDot"),
            Self::LongDash => (1, "lgDash"),
            Self::LongDashDot => (3, "lgDashDot"),
            Self::LongDashDotDot => (4, "lgDashDotDot"),
        }
    }
}

/// A solid chart line.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct LineStyle {
    /// Line color.
    pub color: Color,
    /// Width in English Metric Units, or the thinnest line of the file format.
    pub width: Option<u32>,
    /// Dash pattern.
    pub dash: LineDash,
}

/// A line that belongs to an axis or a frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum LineTarget {
    /// The line of an axis, by index in [`crate::builder::Chart::axes`].
    Axis(usize),
    /// The major gridlines of an axis.
    MajorGridlines(usize),
    /// The minor gridlines of an axis.
    MinorGridlines(usize),
    /// The border of the chart.
    Chart,
    /// The border of the plot area.
    Plot,
}

/// The appearance of a chart line.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LineChange {
    /// Remove the line.
    None,
    /// Show the line, and keep its existing style.
    Automatic,
    /// Draw the line with an explicit style.
    Style(LineStyle),
}

#[cold]
#[inline(never)]
fn unsupported() -> crate::Error {
    refusal("the chart has no editable BIFF line for this setting")
}

const HAIRLINE: u32 = 9525;

/// An automatic line, with the axis flags in `keep`.
pub(super) const fn automatic(keep: u8) -> [u8; 12] {
    [0, 0, 0, 0, 0, 0, 255, 255, keep | 1, 0, 77, 0]
}

fn shown(input: &[u8], line: &Range) -> bool {
    byte(input, line.body_start + 4) != 5
}

/// The classic record, with the flags outside the style in `keep`.
#[inline(never)]
pub(super) fn classic(
    palette: &Palette,
    style: Option<LineStyle>,
    keep: u8,
    extended: bool,
) -> Result<[u8; 12]> {
    let Some(style) = style else {
        return Ok([0, 0, 0, 0, 5, 0, 255, 255, keep | 8, 0, 77, 0]);
    };
    let (index, fallback) = palette.nearest(style.color);
    let width = style.width.unwrap_or(HAIRLINE);
    let weight: i16 = match width {
        0..=9525 => -1,
        9526..=19_050 => 0,
        19_051..=31_750 => 1,
        _ => 2,
    };
    let exact = matches!(width, 0 | 3175 | 9525 | 12_700 | 25_400 | 38_100);
    if !extended && (fallback != style.color || !exact) {
        return Err(refusal(
            "a line without an extended style takes a workbook palette color and a width of 0.25, 0.75, 1, 2 or 3 points",
        ));
    }
    let (dash, token) = style.dash.wire();
    if !extended && token.starts_with("lg") {
        return Err(refusal(
            "a line without an extended style has no long dashes",
        ));
    }
    let weight = weight.to_le_bytes();
    Ok([
        fallback.red(),
        fallback.green(),
        fallback.blue(),
        0,
        dash,
        0,
        weight[0],
        weight[1],
        keep,
        0,
        index,
        0,
    ])
}

/// Replace the direct `a:ln` element of an Excel shape stream.
fn outline(source: &str, style: Option<LineStyle>) -> Option<String> {
    let (head, tail) = split(source, "<a:ln")?;
    if !tail.starts_with([' ', '>']) {
        return None;
    }
    let (_, tail) = split(tail, "</a:ln>")?;
    let Some(style) = style else {
        return Some(join(&[head, "<a:ln><a:noFill/></a:ln>", tail]));
    };
    let mut fill = String::new();
    push_solid(&mut fill, style.color);
    Some(join(&[
        head,
        "<a:ln w=\"",
        &style.width.unwrap_or(HAIRLINE).to_string(),
        "\">",
        &fill,
        "<a:prstDash val=\"",
        style.dash.wire().1,
        "\"/></a:ln>",
        tail,
    ]))
}

/// An existing LineFormat with the shape stream and AreaFormat beside it.
#[derive(Clone, Copy)]
pub(super) struct Existing<'a> {
    pub(super) line: &'a Range,
    pub(super) shape: Option<&'a Range>,
    pub(super) area: &'a [u8],
}

/// Rewrite a LineFormat and the shape stream that repeats it.
#[inline(never)]
pub(super) fn restyle(
    draft: &mut Draft<'_>,
    palette: &Palette,
    old: Existing<'_>,
    style: Option<LineStyle>,
    keep: u8,
) -> Result<()> {
    let extended = old.shape.is_some_and(|r| r.end > r.body_start + 24);
    let data = classic(palette, style, keep, extended)?;
    draft.put(old.line.body_start, &data);
    let Some(r) = old.shape else {
        return Ok(());
    };
    let input = draft.input;
    let mut text = String::new();
    if extended {
        text = body(input, r)
            .get(24..)
            .and_then(|text| std::str::from_utf8(text).ok())
            .and_then(|text| outline(text, style))
            .ok_or_else(unsupported)?;
    }
    draft.stream(r, 16, fill::checksum(&data, old.area), &text);
    Ok(())
}

/// Insert a line after the record that names its role.
#[inline(never)]
pub(super) fn insert(draft: &mut Draft<'_>, at: usize, owner: u16, id: u16, data: &[u8; 12]) {
    draft.records(at, at, &[(owner, &id.to_le_bytes()), (LINE_FORMAT, data)]);
}

/// Remove a line with the record that names its role and its shape stream.
#[inline(never)]
pub(super) fn remove(draft: &mut Draft<'_>, owner: usize, old: Existing<'_>) {
    draft.replace(owner, old.line.end, &[]);
    if let Some(r) = old.shape {
        draft.replace(r.start, r.end, &[]);
    }
}

/// The shape stream with this object context among sibling records.
#[inline(never)]
pub(super) fn stream<'a>(
    input: &[u8],
    records: &[&'a Range],
    context: u16,
) -> Result<Option<&'a Range>> {
    let mut found = None;
    for &r in records {
        let data = body(input, r);
        let own =
            r.kind == SHAPE && data.len() >= 24 && u16_at(data, 12).is_ok_and(|v| v == context);
        // A continued stream is not contained in a single record.
        if r.kind == 0x087f || (own && found.replace(r).is_some()) {
            return Err(unsupported());
        }
    }
    Ok(found)
}

#[inline(never)]
fn axis(
    draft: &mut Draft<'_>,
    records: &[Range],
    palette: &Palette,
    index: usize,
    id: u16,
    change: LineChange,
) -> Result<()> {
    let input = draft.input;
    let axis = Axis::new(input, records, index).ok_or_else(unsupported)?;
    let shape = stream(input, &axis.records, id)?;
    let current = axis.line(id);
    let shown = current.is_some_and(|(_, r)| shown(input, r));
    let keep = match current {
        Some((_, line)) => byte(input, line.body_start + 8) & 4,
        None if id == 0 => 4,
        None => 0,
    };
    let style = match change {
        LineChange::Automatic if shown => return Ok(()),
        LineChange::None if !shown && (id != 0 || current.is_some()) => return Ok(()),
        LineChange::Style(style) => Some(style),
        _ => None,
    };
    if let Some((owner, line)) = current {
        let old = Existing {
            line,
            shape,
            area: &[],
        };
        match change {
            // Gridlines without a line have no records.
            LineChange::None if id != 0 => remove(draft, owner.start, old),
            LineChange::Automatic if shape.is_none() => {
                draft.put(line.body_start, &automatic(keep));
            },
            LineChange::Automatic => return Err(unsupported()),
            _ => return restyle(draft, palette, old, style, keep),
        }
        return Ok(());
    }
    if shape.is_some() {
        return Err(unsupported());
    }
    // AxisLine collections follow the text and number format, by identifier.
    let before = |r: &&Range| match r.kind {
        0x104e | 0x101e | 0x1026 => true,
        AXIS_LINE => u16_at(input, r.body_start).is_ok_and(|n| n < id),
        _ => false,
    };
    let after = axis.records.iter().rposition(before);
    let after = after.ok_or_else(unsupported)?;
    let line = usize::from(axis.records[after].kind == AXIS_LINE);
    let at = axis.records.get(after + line).ok_or_else(unsupported)?.end;
    let data = if change == LineChange::Automatic {
        automatic(keep)
    } else {
        classic(palette, style, keep, false)?
    };
    insert(draft, at, AXIS_LINE, id, &data);
    Ok(())
}

#[inline(never)]
fn frame(
    draft: &mut Draft<'_>,
    records: &[Range],
    palette: &Palette,
    plot: bool,
    change: LineChange,
) -> Result<()> {
    let input = draft.input;
    let Some(at) = fill::find(records, plot)? else {
        return match change {
            LineChange::None => Ok(()),
            // Excel omits the frame of a plot area without a border and fill.
            LineChange::Style(style) if plot => {
                let line = classic(palette, Some(style), 0, false)?;
                fill::insert(draft, records, plot, &line, &fill::EMPTY)
            },
            _ => Err(unsupported()),
        };
    };
    let inner = children(&records[at..]);
    let [line, area, ..] = inner.as_slice() else {
        return Err(unsupported());
    };
    if line.kind != LINE_FORMAT
        || line.end - line.body_start != 12
        || area.kind != AREA_FORMAT
        || area.end - area.body_start != 16
        || inner.iter().any(|r| r.kind == 0x1066)
    {
        return Err(unsupported());
    }
    let shown = shown(input, line);
    let style = match change {
        LineChange::Automatic if shown => return Ok(()),
        LineChange::None if !shown => return Ok(()),
        LineChange::None => None,
        LineChange::Automatic => {
            return Err(refusal("give a color for the border of an XLS chart frame"));
        },
        LineChange::Style(style) => Some(style),
    };
    let old = Existing {
        line,
        shape: stream(input, &inner, 0)?,
        area: body(input, area),
    };
    restyle(draft, palette, old, style, 0)
}

pub(super) fn patch(
    draft: &mut Draft<'_>,
    records: &[Range],
    palette: &Palette,
    target: LineTarget,
    change: LineChange,
) -> Result<()> {
    use LineTarget::{Axis, Chart, MajorGridlines, MinorGridlines, Plot};
    let (index, id) = match target {
        Axis(i) => (i, 0),
        MajorGridlines(i) => (i, 1),
        MinorGridlines(i) => (i, 2),
        Chart | Plot => return frame(draft, records, palette, target == Plot, change),
    };
    axis(draft, records, palette, index, id, change)
}
