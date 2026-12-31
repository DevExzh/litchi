//! ODF clips use lengths on the original image, independent of frame size.

use crate::shared::odf::units::{emu_to_cm, parse_length};
use crate::word::picture::natural;

pub(super) fn read(clip: &str, bytes: &[u8]) -> Option<[i32; 4]> {
    if clip == "auto" {
        return Some([0; 4]);
    }
    let raw = clip.trim().strip_prefix("rect(")?.strip_suffix(')')?;
    let mut values = raw
        .split(|c: char| c == ',' || c.is_ascii_whitespace())
        .filter(|s| !s.is_empty());
    let mut lengths = [0; 4];
    for edge in &mut lengths {
        let value = values.next()?;
        if !matches!(value, "auto" | "0") {
            *edge = parse_length(value)?.emu()?.value;
        }
    }
    if values.next().is_some() {
        return None;
    }
    if lengths == [0; 4] {
        return Some([0; 4]);
    }
    let [w, h] = natural(bytes)?;
    let [t, r, b, l] = lengths;
    let frac = |v: i64, size: f64| {
        let scaled = (v as f64 * 100_000. / size).round();
        (f64::from(i32::MIN)..=f64::from(i32::MAX))
            .contains(&scaled)
            .then_some(scaled as i32)
    };
    Some([frac(l, w)?, frac(t, h)?, frac(r, w)?, frac(b, h)?])
}

pub(super) fn write([l, t, r, b]: [i32; 4], bytes: &[u8]) -> Option<String> {
    let [w, h] = natural(bytes)?;
    let length = |v: i32, size: f64| emu_to_cm((f64::from(v) * size / 100_000.).round() as i64);
    Some(format!(
        "rect({}, {}, {}, {})",
        length(t, h),
        length(r, w),
        length(b, h),
        length(l, w)
    ))
}
