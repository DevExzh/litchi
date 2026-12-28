//! A non-repeating ODF picture can be centered or aligned to either edge
//! on each axis. Impress uses whole percentages for its relative size.
use super::{Attr, GraphicProperties, Length, Value};
use crate::{Code, Error, Result};
use litchi_odp::scene::Object;
use std::borrow::Cow;

static POINTS: &[&str] = &[
    "top-left",
    "top",
    "top-right",
    "left",
    "center",
    "right",
    "bottom-left",
    "bottom",
    "bottom-right",
];

#[inline(never)]
fn axis(a: i32, b: i32) -> Result<(usize, i32)> {
    let unsupported = || {
        Error::new(
            Code::UnsupportedProperty,
            "ODP picture fills align to an edge or the center at whole percentage sizes",
        )
    };
    let width = 100_000i32
        .checked_sub(a)
        .and_then(|n| n.checked_sub(b))
        .ok_or_else(unsupported)?;
    if !(1000..=100_000).contains(&width) || width % 1000 != 0 {
        return Err(unsupported());
    }
    let index = if a == b {
        1
    } else if a == 0 {
        0
    } else if b == 0 {
        2
    } else {
        return Err(unsupported());
    };
    Ok((index, width / 1000))
}

pub(in crate::format::odp) fn stage(text: &str, out: &mut Vec<(Attr, String)>) -> Result<()> {
    let mut sides = text.split(',').map(|s| s.trim().parse::<i32>().ok());
    let [
        Some(Some(l)),
        Some(Some(t)),
        Some(Some(r)),
        Some(Some(b)),
        None,
    ] = std::array::from_fn(|_| sides.next())
    else {
        return Err(Error::new(
            Code::InvalidValue,
            "use left,top,right,bottom in thousandths of a percent, such as 10000,0,10000,0",
        ));
    };
    let (x, w) = axis(l, r)?;
    let (y, h) = axis(t, b)?;
    if (w, h) == (100, 100) {
        super::assign(out, Attr::Repeat, "stretch");
    } else {
        super::assign(out, Attr::Repeat, "no-repeat");
        out.push((Attr::FillImageWidth, format!("{w}%")));
        out.push((Attr::FillImageHeight, format!("{h}%")));
        super::assign(out, Attr::FillImageRefPoint, POINTS[y * 3 + x]);
    }
    Ok(())
}

pub(in crate::format::odp) fn read(
    style: &GraphicProperties<'_>,
    object: &Object,
) -> Option<Value<'static>> {
    let repeat = style.get(Attr::Repeat)?;
    if style.get(Attr::Fill)? != "bitmap" {
        return None;
    }
    if repeat == "stretch" {
        return Some(Value::Text(Cow::Borrowed("0,0,0,0")));
    }
    if repeat != "no-repeat" {
        return None;
    }
    let point = style.get(Attr::FillImageRefPoint)?;
    let index = POINTS.iter().position(|&s| s == point)?;
    #[inline(never)]
    fn pair(
        style: &GraphicProperties<'_>,
        key: Attr,
        extent: Option<&str>,
        anchor: usize,
    ) -> Option<(i32, i32)> {
        let raw = style.get(key)?;
        let pct = if let Some(s) = raw.strip_suffix('%') {
            s.parse::<f64>().ok()?
        } else {
            // Impress rounds shape and image extents independently
            // to hundredths of a millimetre.
            let size = Length::parse(&raw).ok()?.emu() as f64;
            let shape = Length::parse(extent?).ok()?.emu() as f64;
            let percent = (100. * size / shape).round();
            if (shape * percent / 100. - size).abs() > 360. {
                return None;
            }
            percent
        };
        if !(1.0..=100.).contains(&pct) || (pct - pct.round()).abs() > 0.00001 {
            return None;
        }
        let rest = 100_000 - pct.round() as i32 * 1000;
        Some([(0, rest), (rest / 2, rest / 2), (rest, 0)][anchor])
    }
    let (l, r) = pair(style, Attr::FillImageWidth, object.width(), index % 3)?;
    let (t, b) = pair(style, Attr::FillImageHeight, object.height(), index / 3)?;
    Some(Value::Text(Cow::Owned(format!("{l},{t},{r},{b}"))))
}
