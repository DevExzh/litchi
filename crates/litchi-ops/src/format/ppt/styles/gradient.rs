//! PPTX linear gradient spelling for the two colors of an OfficeArt shade.
use super::{Code, Error, Result, paint};
use litchi_ppt::slide_order::LinearGradient;

fn unsupported() -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "PPT gradient editing requires two RGB endpoint colors and a whole-degree linear angle",
    )
}

pub(super) fn parse(text: &str) -> Result<LinearGradient> {
    let mut parts = text.split([';', ',', '-']).map(str::trim).peekable();
    let linear = parts
        .next_if(|s| s.eq_ignore_ascii_case("linear"))
        .is_some();
    let mut colors = [[0; 3]; 2];
    let mut positions = [None; 2];
    for (i, rgb) in colors.iter_mut().enumerate() {
        let stop = parts.next().ok_or_else(unsupported)?;
        let name = if let Some((name, pos)) = stop.split_once('@') {
            positions[i] = Some(
                pos.strip_suffix('%')
                    .unwrap_or(pos)
                    .parse::<f64>()
                    .map_err(|_| unsupported())?,
            );
            name
        } else {
            stop
        };
        *rgb = paint(name)
            .map_err(|_| unsupported())?
            .ok_or_else(unsupported)?;
    }
    let angle = match parts.next() {
        None if linear => return Err(unsupported()),
        Some(angle) => angle,
        None => "0",
    };
    if parts.next().is_some()
        || (!linear && angle.len() >= 3 && !angle.starts_with("angle="))
        || !(positions == [None, None] || positions == [Some(0.0), Some(100.0)])
    {
        return Err(unsupported());
    }
    let angle = angle
        .strip_prefix("angle=")
        .unwrap_or(angle)
        .trim_end_matches("deg")
        .parse::<u16>()
        .map_err(|_| unsupported())?
        % 360;
    Ok(LinearGradient { colors, angle })
}

pub(super) fn format(shade: LinearGradient) -> String {
    let [[r, g, b], [x, y, z]] = shade.colors;
    format!(
        "linear;{r:02X}{g:02X}{b:02X};{x:02X}{y:02X}{z:02X};{}",
        shade.angle
    )
}
