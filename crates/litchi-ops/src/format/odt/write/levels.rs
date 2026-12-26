//! Translate a complete level assignment before touching the source declaration.

use super::super::parts;
use super::{
    Code, Coerced, Edit, Error, Odt, Props, Result, coerce, formatting, paragraph, refusal, spec,
    staging_error,
};
use crate::node::Value;
use litchi_odt::body::{ListLevelUpdate, parts::ListLevelKind};

#[cold]
pub(super) fn unsupported(key: &str) -> Error {
    refusal(
        Code::UnsupportedProperty,
        "this ODT list level cannot represent the requested property",
    )
    .with_property_wire(key)
}

#[cold]
pub(super) fn invalid(key: &str) -> Error {
    refusal(Code::InvalidValue, "invalid list level value").with_property_wire(key)
}

pub(super) fn format(value: &str, key: &str) -> Result<&'static str> {
    static NAMES: crate::value::Tokens = crate::value::Tokens::new(
        "list format",
        &[
            "decimal",
            "upperLetter",
            "lowerLetter",
            "upperRoman",
            "lowerRoman",
            "bullet",
            "none",
        ],
        &[("ul", 5), ("unordered", 5)],
    );
    static ODF: [&str; 7] = ["1", "A", "a", "I", "i", "bullet", ""];
    if let Some(i) = NAMES.index(value) {
        return Ok(ODF[i]);
    }
    if paragraph::matches_any(
        value,
        "picture decimalZero ordinal cardinalText ordinalText hex chicago decimalFullWidth \
        decimalHalfWidth numberInDash custom bahtText dollarText ideographDigital japaneseCounting \
        aiueo iroha japaneseLegal japaneseDigitalTenThousand decimalEnclosedCircle decimalFullWidth2 \
        aiueoFullWidth irohaFullWidth ganada chosung decimalEnclosedFullstop decimalEnclosedParen \
        decimalEnclosedCircleChinese ideographEnclosedCircle ideographTraditional ideographZodiac \
        ideographZodiacTraditional taiwaneseCounting ideographLegalTraditional taiwaneseCountingThousand \
        taiwaneseDigital chineseCounting chineseLegalSimplified chineseCountingThousand koreanDigital \
        koreanCounting koreanLegal koreanDigital2 hebrew1 arabicAlpha hebrew2 arabicAbjad hindiVowels \
        hindiConsonants hindiNumbers hindiCounting thaiLetters thaiNumbers thaiCounting vietnameseCounting \
        russianLower russianUpper",
    ) {
        return Err(unsupported(key));
    }
    Err(invalid(key))
}

static MARKERS: [&str; 10] = ["%1", "%2", "%3", "%4", "%5", "%6", "%7", "%8", "%9", "%10"];

// ODF shows consecutive levels separated by dots, ending at the level itself.
fn label(text: &str, level: u16, raw: &str) -> Result<(String, u16, String)> {
    let first = text
        .as_bytes()
        .windows(2)
        .position(|w| w[0] == b'%' && w[1].is_ascii_digit());
    let Some(first) = first else {
        return Err(unsupported(raw));
    };
    let mut tail = &text[first..];
    let digits = tail[1..].bytes().take_while(u8::is_ascii_digit).count();
    let start = tail[1..1 + digits]
        .parse::<u16>()
        .map_err(|_| unsupported(raw))?;
    if start == 0 || start > level || level > 10 {
        return Err(unsupported(raw));
    }
    for i in start..=level {
        if i != start {
            tail = tail.strip_prefix('.').ok_or_else(|| unsupported(raw))?;
        }
        tail = tail
            .strip_prefix(MARKERS[usize::from(i) - 1])
            .ok_or_else(|| unsupported(raw))?;
    }
    let shown = level - start + 1;
    if tail
        .as_bytes()
        .windows(2)
        .any(|w| w[0] == b'%' && w[1].is_ascii_digit())
    {
        return Err(unsupported(raw));
    }
    Ok((text[..first].to_owned(), shown, tail.to_owned()))
}

#[inline(never)]
pub(super) fn stage(
    file: &Odt,
    edit: &mut Edit,
    list: u32,
    at: u32,
    props: &Props<'_>,
) -> Result<()> {
    let level = parts::list_level(file, list, at)?;
    let update = parse(file, Some(level), level.level(), props, None)?;
    edit.set_list_level(list as usize, at as usize, &update)
        .map_err(staging_error)?;
    Ok(())
}

#[inline(never)]
pub(super) fn parse(
    file: &Odt,
    level: Option<litchi_odt::body::parts::ListLevel<'_>>,
    number: u16,
    props: &Props<'_>,
    default_format: Option<&'static str>,
) -> Result<ListLevelUpdate> {
    let current = |i| parts::level_value(level?, i);
    let mut update = ListLevelUpdate::default();
    update.format = default_format;
    let kind = level.map_or(ListLevelKind::Number, |l| l.kind());
    let mut keys = [None; spec::LEVEL_PROPS.len()];
    let mut text = None;
    let original_bullet = kind == ListLevelKind::Bullet;
    let empty = kind == ListLevelKind::Number
        && level.is_some_and(|l| l.num_format().as_deref() == Some(""));
    for (key, v) in props {
        let raw = key.as_str();
        let alias = if level.is_none() {
            let field = raw.split_once('.').map_or(raw, |(_, f)| f);
            if field.eq_ignore_ascii_case("text") {
                "lvlText"
            } else {
                field
            }
        } else if raw.eq_ignore_ascii_case("font.latin") {
            "font"
        } else {
            raw
        };
        let (i, s) = spec::LEVEL_PROPS
            .iter()
            .enumerate()
            .find(|(_, s)| s.access.set && s.name.eq_ignore_ascii_case(alias))
            .ok_or_else(|| unsupported(raw))?;
        if keys[i].replace(raw).is_some() {
            return Err(unsupported(raw));
        }
        let held = current(i);
        let same = held
            .as_ref()
            .is_some_and(|old| paragraph::equal(v, s.ty, old).unwrap_or(false));
        if same && (!matches!(i, 3 | 8..=12) || kind == ListLevelKind::Image) {
            continue;
        }
        let input = coerce(v, s.ty, s.name)
            .map_err(|e| e.with_property_wire(raw))?
            .ok_or_else(|| unsupported(raw))?;
        if kind == ListLevelKind::Image && !same && !matches!(i, 4..=7) {
            return Err(unsupported(raw));
        }
        if let (3 | 8, Coerced::Text(value)) = (i, &input)
            && !ListLevelUpdate::valid_text(value)
        {
            return Err(invalid(raw));
        }
        match (i, input) {
            (1, Coerced::Int(n @ 0..=32767)) => update.start = Some(n as u16),
            (2, Coerced::Text(s)) => update.format = Some(format(&s, raw)?),
            (3, Coerced::Text(s)) => text = Some((s, same)),
            (4, Coerced::Token(s)) => {
                update.align = Some(match s {
                    "left" => "start",
                    "right" => "end",
                    other => other,
                })
            },
            (5, Coerced::Token(s)) => update.follow = Some(if s == "tab" { "listtab" } else { s }),
            (6, Coerced::Int(n @ -31680..=31680)) => update.indent = Some(n as i32),
            (7, Coerced::Int(n @ 0..=31680)) => update.hanging = Some(n as i32),
            (8, Coerced::Text(ref s))
                if s.contains(['\t', '\r', '\n']) || s.len() > 256 && !same =>
            {
                return Err(unsupported(raw));
            },
            (8, Coerced::Text(ref s)) if s.trim().is_empty() => return Err(invalid(raw)),
            (8..=12, c) => {
                let mut field = Default::default();
                formatting::set(
                    [18, 16, 17, 12, 13][i - 8],
                    Some(c),
                    &mut field,
                    &mut Default::default(),
                )
                .map_err(|e| {
                    if i == 10 {
                        unsupported(raw)
                    } else {
                        e.with_property_wire(raw)
                    }
                })?;
                if same
                    && let Some(level) = level
                    && !level.conflicting_character(&field)
                    && parts::label_style_value(level, i)
                        .is_none_or(|old| paragraph::equal(v, s.ty, &old).unwrap_or(false))
                {
                    continue;
                }
                if !file.body()?.has_label_styles() || level.is_some_and(|l| !l.can_format_label())
                {
                    return Err(unsupported(raw));
                }
                update.character.merge(&field);
            },
            _ => return Err(invalid(raw)),
        }
    }
    let bullet = update.format.map_or(original_bullet, |f| f == "bullet");
    let none = update.format.map_or(empty, str::is_empty);
    let changed = bullet != original_bullet || empty != none;
    if bullet && let Some(k) = keys[1] {
        return Err(unsupported(k));
    }
    if let Some((s, same)) = text
        && (!same || changed || level.is_some_and(|l| l.conflicting_template(&s)))
    {
        let raw = keys[3].unwrap_or("lvlText");
        if bullet {
            let mut chars = s.chars();
            update.bullet = Some(
                chars
                    .next()
                    .filter(|_| chars.next().is_none())
                    .ok_or_else(|| unsupported(raw))?,
            );
        } else if none {
            update.label = Some((String::new(), 1, s));
        } else {
            update.label = Some(label(&s, number, raw)?);
        }
    } else if changed || level.is_none() {
        if bullet {
            update.bullet = Some('•');
        } else {
            update.label = Some((
                String::new(),
                1,
                if none { String::new() } else { ".".into() },
            ));
        }
    }
    // Preserve the other coordinate on a switch from legacy label width.
    if level.is_none() {
        update.indent.get_or_insert(720 * i32::from(number));
        update.hanging.get_or_insert(360);
        update.follow.get_or_insert("listtab");
    } else if level.is_some_and(|l| l.margin_left().is_none())
        && (update.indent.is_some() || update.hanging.is_some() || update.follow.is_some())
    {
        let twips = |i| match current(i) {
            Some(Value::Int(v)) => i32::try_from(v).ok(),
            _ => None,
        };
        update.indent = update.indent.or_else(|| twips(6));
        update.hanging = update.hanging.or_else(|| twips(7));
    }
    Ok(update)
}

pub(super) fn prepare(file: &Odt, props: &Props<'_>) -> Result<Option<Odt>> {
    let Some(flat) = file.flat() else {
        return Ok(None);
    };
    let mut font = false;
    let mut label = false;
    for (key, _) in props {
        let key = key.as_str();
        let name = key.rsplit('.').next().unwrap_or(key);
        font |= name.eq_ignore_ascii_case("font") || key.eq_ignore_ascii_case("font.latin");
        label |= paragraph::matches_any(name, "size color bold italic");
    }
    let common = if font || label {
        flat.with_style_container().map_err(super::core_error)?
    } else {
        None
    };
    let faces = if font {
        common
            .as_ref()
            .unwrap_or(flat)
            .with_label_fonts()
            .map_err(super::core_error)?
    } else {
        None
    };
    faces
        .or(common)
        .map(|doc| Odt::from_flat_document(doc, file.origin().cloned()))
        .transpose()
}
