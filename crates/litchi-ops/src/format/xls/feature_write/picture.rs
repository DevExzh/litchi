//! Worksheet picture assignments in the same units as XLSX.

use super::{Arg, Operation, PictureKey, Props, Result, admit, features, invalid, link_target, sf};

type Fields = Vec<(PictureKey, &'static str, Arg)>;

pub(in crate::format::xls) fn replayable(props: &Props<'_>) -> bool {
    parse(Operation::Add, props, None).is_ok()
}

pub(super) fn parse(
    op: Operation,
    props: &Props<'_>,
    current: Option<&str>,
) -> Result<(Fields, sf::PictureFormat)> {
    let mut args = admit(&features::PICTURE_TABLE, op, props)?;
    let mut format = sf::PictureFormat::default();
    let composite = args.iter().any(|(key, ..)| *key == PictureKey::Crop);
    for (key, name, arg) in &args {
        if !key.formatting() {
            continue;
        }
        let raw = arg.text().unwrap_or_default();
        let s = raw.trim();
        let bad = || invalid(name, "invalid picture formatting value");
        let edge = |s: &str| {
            let s = s.trim();
            let decimal = s.strip_suffix('%').unwrap_or(s).trim();
            if decimal.contains(['e', 'E']) {
                return Err(bad());
            }
            let percent = decimal.parse::<f64>().map_err(|_| bad())?;
            let fixed = (percent * 65536.0 / 100.0).round();
            if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&fixed) {
                return Err(bad());
            }
            Ok(Some(fixed as i32))
        };
        match key {
            PictureKey::Hyperlink => {
                if current == Some(&raw) {
                    format.hyperlink = Some(raw);
                } else if s.is_empty() || s.eq_ignore_ascii_case("none") {
                    format.hyperlink = Some(String::new());
                } else if link_target(name, s)?.0.is_some() || s.contains('\0') {
                    return Err(invalid(
                        name,
                        "a picture hyperlink needs an external target",
                    ));
                } else {
                    format.hyperlink = Some(raw);
                }
            },
            PictureKey::Crop if s.contains('=') => {
                for pair in s.split(',') {
                    let (k, v) = pair.split_once('=').ok_or_else(bad)?;
                    let i = ["l", "t", "r", "b"]
                        .iter()
                        .position(|e| k.trim().eq_ignore_ascii_case(e))
                        .ok_or_else(bad)?;
                    if format.crop[i].is_some() {
                        return Err(invalid(name, "a crop edge was assigned twice"));
                    }
                    format.crop[i] = edge(v)?;
                }
            },
            PictureKey::Crop => {
                let mut parts = s.split(',');
                let l = edge(parts.next().ok_or_else(bad)?)?;
                format.crop = match (parts.next(), parts.next(), parts.next(), parts.next()) {
                    (None, None, None, None) => [l; 4],
                    (Some(h), None, None, None) => {
                        let h = edge(h)?;
                        [h, l, h, l]
                    },
                    (Some(t), Some(r), Some(b), None) => [l, edge(t)?, edge(r)?, edge(b)?],
                    _ => return Err(bad()),
                };
            },
            _ if composite => return Err(invalid(name, "use crop or individual edges separately")),
            _ => format.crop[key.side().ok_or_else(bad)?] = edge(s)?,
        }
    }
    args.retain(|(key, ..)| !key.formatting());
    Ok((args, format))
}
