//! DrawingML alpha projected onto the opacity byte of an RGB cell fill.

pub(crate) fn opacity_byte(raw: &[u8]) -> Option<u8> {
    let value = std::str::from_utf8(raw).ok()?.trim();
    let percent = match value.strip_suffix('%') {
        Some(p) => p.parse::<f64>().ok()? * 1000.,
        None => f64::from(value.parse::<u32>().ok()?),
    };
    (0.0..=100_000.)
        .contains(&percent)
        .then(|| (percent * 255. / 100_000.).round() as u8)
}
