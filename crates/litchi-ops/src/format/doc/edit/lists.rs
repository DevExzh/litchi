//! One request per paragraph. Collect aliases before resolving any target.
use super::{Code, Error, FileFormat, ParagraphValue, PropValue, Props, Result, run::unsupported};

static NAMES: &[&str] = &[
    "listStyle",
    "numId",
    "start",
    "numLevel",
    "ilvl",
    "listLevel",
    "level",
];

fn index(key: &str) -> Option<usize> {
    NAMES
        .iter()
        .position(|s| s.eq_ignore_ascii_case(key))
        .map(|i| i.min(3))
}

pub(super) fn level_key<'a>(props: &'a Props<'_>) -> Option<&'a str> {
    props
        .iter()
        .find_map(|(k, _)| (index(k.as_str()) == Some(3)).then_some(k.as_str()))
}
pub(in crate::format::doc) fn key<'a>(props: &'a Props<'_>) -> Option<&'a str> {
    props
        .iter()
        .filter_map(|(k, _)| index(k.as_str()).map(|i| (i, k.as_str())))
        .min_by_key(|v| v.0)
        .map(|v| v.1)
}

pub(in crate::format::doc) fn collect(
    layout: &mut Vec<ParagraphValue>,
    name: &str,
    value: &PropValue<'_>,
) -> Result<bool> {
    let Some(i) = index(name) else {
        return Ok(false);
    };
    if !matches!(layout.first(), Some(ParagraphValue::List { .. })) {
        layout.insert(
            0,
            ParagraphValue::List {
                id: None,
                level: None,
                bullet: None,
                start: None,
                adding: false,
            },
        );
    }
    let ParagraphValue::List {
        id,
        level,
        bullet,
        start,
        ..
    } = &mut layout[0]
    else {
        unreachable!()
    };
    let conflict = || unsupported(name, "repeated or conflicting DOC list properties");
    let invalid = || {
        Error::new(
            Code::InvalidValue,
            "expected a DOC list kind, level 0–8, start 0–32767 or list id 0–2046",
        )
        .with_property_wire(name)
        .with_format(FileFormat::Doc)
    };
    let number = |max| {
        let n = super::super::marks_write::int(value, name)?;
        u16::try_from(n)
            .ok()
            .filter(|&v| v <= max)
            .ok_or_else(invalid)
    };
    match i {
        0 => {
            let text = value
                .as_text()
                .map(str::trim)
                .filter(|s| !s.is_empty())
                .ok_or_else(invalid)?;
            if bullet.is_some() || id.is_some() {
                return Err(conflict());
            }
            let any = |names: &[&str]| names.iter().any(|v| v.eq_ignore_ascii_case(text));
            if any(&["none", "clear", "remove"]) {
                if level.is_some() || start.is_some() {
                    return Err(conflict());
                }
                *id = Some(0);
            } else {
                *bullet = Some(any(&["bullet", "unordered", "ul"]));
            }
        },
        1 => {
            let n = number(2046)?;
            if id.is_some() || bullet.is_some() || start.is_some() || n == 0 && level.is_some() {
                return Err(conflict());
            }
            *id = Some(n);
        },
        2 => {
            let n = number(32767)?;
            if start.is_some() || id.is_some() {
                return Err(conflict());
            }
            *start = Some(n);
        },
        _ => {
            let n = number(8)?;
            if level.is_some() || *id == Some(0) {
                return Err(conflict());
            }
            *level = Some(n as u8);
        },
    }
    Ok(true)
}
