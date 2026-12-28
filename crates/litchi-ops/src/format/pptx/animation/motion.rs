//! Native slide-relative motion paths. The direction is encoded by the preset ID.
use litchi_pptx::animations::{Effect, Playback};

type Motion = (&'static str, Option<&'static str>, u32, &'static str);
static PATHS: &[Motion] = &[
    ("line", Some("right"), 63, "M 0 0 L 0.25 0 E"),
    ("line", Some("left"), 35, "M 0 0 L -0.25 0 E"),
    ("line", Some("down"), 42, "M 0 0 L 0 0.25 E"),
    ("line", Some("up"), 64, "M 0 0 L 0 -0.25 E"),
    (
        "arc",
        Some("right"),
        58,
        "M 0 0 C 0 -0.14 0.11 -0.25 0.25 -0.25 E",
    ),
    (
        "arc",
        Some("left"),
        51,
        "M 0 0 C 0 -0.14 -0.11 -0.25 -0.25 -0.25 E",
    ),
    (
        "arc",
        Some("up"),
        44,
        "M 0 0 C 0.14 0 0.25 -0.11 0.25 -0.25 E",
    ),
    (
        "arc",
        Some("down"),
        37,
        "M 0 0 C 0.14 0 0.25 0.11 0.25 0.25 E",
    ),
    (
        "circle",
        None,
        1,
        "M 0 0 C 0.138 0 0.138 0.2 0 0.2 C -0.138 0.2 -0.138 0 0 0 Z E",
    ),
    ("diamond", None, 3, "M 0 0 L 0.1 0.1 L 0 0.2 L -0.1 0.1 Z E"),
    ("square", None, 7, "M 0 0 L 0.2 0 L 0.2 0.2 L 0 0.2 Z E"),
    ("triangle", None, 13, "M 0 0 L 0.1 0.2 L -0.1 0.2 Z E"),
    ("custom", None, 0, ""),
];

pub(super) fn preset(id: u32) -> Option<&'static Motion> {
    PATHS.iter().find(|x| x.2 == id)
}

fn custom(s: &str) -> Option<String> {
    let mut parts = s
        .split(|c: char| c.is_ascii_whitespace() || c == ',')
        .filter(|s| !s.is_empty());
    let mut moved = false;
    let mut first = true;
    while let Some(op) = parts.next() {
        if first && op != "M" {
            return None;
        }
        first = false;
        let n = match op {
            "M" => 2,
            "L" | "l" => 2,
            "C" | "c" => 6,
            "Z" | "z" => 0,
            "E" | "e" if parts.next().is_none() => break,
            _ => return None,
        };
        for _ in 0..n {
            if !parts.next()?.parse::<f64>().ok()?.is_finite() {
                return None;
            }
        }
        moved |= matches!(op, "L" | "l" | "C" | "c");
    }
    moved.then(|| {
        if s.trim_end().ends_with(['E', 'e']) {
            let mut path = s.trim().to_owned();
            path.pop();
            path.push('E');
            path
        } else {
            format!("{} E", s.trim())
        }
    })
}

pub(super) fn apply(
    p: &mut Playback,
    name: Option<&str>,
    raw: Option<&str>,
    dir: Option<&str>,
    id: Option<u32>,
) -> Result<(), usize> {
    let e = &mut p.timing;
    let old = p
        .motion_path
        .as_ref()
        .and_then(|_| preset(e.effect.preset_id()));
    let by_id = id.map(|v| preset(v).ok_or(2usize)).transpose()?;
    let default = by_id.or(old);
    let changed = raw.is_some() && raw != p.motion_path.as_deref();
    let path = name.unwrap_or_else(|| {
        if changed && id.is_none() {
            "custom"
        } else {
            default.map_or("", |x| x.0)
        }
    });
    let dir = dir.or_else(|| default.filter(|x| path == x.0).and_then(|x| x.1));
    let item = PATHS
        .iter()
        .find(|x| x.0 == path && dir.is_none_or(|d| x.1 == Some(d)))
        .ok_or(if dir.is_some() { 6usize } else { 12 })?;
    if id.is_some_and(|n| n != item.2) {
        return Err(2);
    }
    // After resolving all path assignments, leave a producer's exact
    // spelling alone when the requested custom path is already in use.
    if item.2 == 0
        && raw.is_some()
        && !changed
        && e.effect.preset_id() == 0
        && e.effect.preset_class() == "path"
    {
        return Ok(());
    }
    let data = if item.2 == 0 {
        custom(raw.or(p.motion_path.as_deref()).ok_or(13usize)?).ok_or(13usize)?
    } else {
        if raw.is_some_and(|v| v != item.3) {
            return Err(13);
        }
        item.3.to_owned()
    };
    e.effect = Effect::from_preset_parts("path", item.2);
    e.direction = None;
    p.motion_path = Some(data);
    Ok(())
}
