//! Common styles. The style ID stays stable when the display name changes.
use super::super::{
    node::{Target, style_step},
    props::style_value,
};
use super::{
    Code, Coerced, Commit, Kind, LimitKind, Node, Odt, Path, Props, Result, SemanticLimits, Step,
    add_text, bound, coerce, finish, formatting, length_of, refusal, required, spec, staging_error,
    text_of,
};
use litchi_odt::body::{Body, NamedStyleEdit, NamedStyleUpdate, Style};

#[cold]
fn resolve(body: Body<'_>, family: &str, key: &str) -> Result<Option<String>> {
    let (style, count) = body.common_matches(key, Some(family), false);
    if count > 1 {
        return Err(refusal(Code::InvalidValue, "ambiguous ODT style reference"));
    }
    Ok(style.and_then(Style::name).map(|id| id.into_owned()))
}

pub(super) fn application(body: Body<'_>, name: &str, kind: Kind) -> Result<String> {
    let family = if kind == Kind::Run {
        "text"
    } else {
        "paragraph"
    };
    if body.style_in_family(name, family).is_some() {
        return Ok(name.to_owned());
    }
    if let Some(id) = resolve(body, family, name)? {
        return Ok(id);
    }
    super::check_style(body, name, kind)?;
    Ok(name.to_owned())
}

#[cold]
fn commit(
    file: &Odt,
    family: &str,
    id: &str,
    change: NamedStyleEdit<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = file.package()?.edit();
    edit.edit_named_style(family, id, change)
        .map_err(staging_error)?;
    finish(file, edit, 1, limits)
}

#[cold]
pub(super) fn modify(
    file: &Odt,
    nodes: &[Node<'_>],
    props: Option<&Props<'_>>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let [
        Node {
            target: Target::Style(style),
            ..
        },
    ] = nodes
    else {
        return Err(refusal(
            Code::InvalidSelector,
            "select one common ODT style",
        ));
    };
    let id = style
        .name()
        .ok_or_else(|| refusal(Code::InvalidValue, "missing style ID"))?;
    let family = style
        .family()
        .ok_or_else(|| refusal(Code::InvalidValue, "missing style family"))?;
    let changes;
    let action = if let Some(props) = props {
        changes = update(file.body()?, &family, &id, Some(*style), props, limits)?;
        NamedStyleEdit::Set(&changes)
    } else {
        NamedStyleEdit::Remove
    };
    commit(file, &family, &id, action, limits)
}

#[cold]
pub(super) fn add(
    file: &Odt,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let (family, id, changes) = prepare_add(file, props, limits)?;
    let prepared;
    let source = if let Some(flat) = file.flat()
        && let Some(expanded) = flat.with_style_container().map_err(super::core_error)?
    {
        prepared = Odt::from_flat_document(expanded, file.origin().cloned())?;
        &prepared
    } else {
        file
    };
    let mut result = commit(source, family, &id, NamedStyleEdit::Add(&changes), limits)?;
    result.before = file.clone();
    let name = result
        .after
        .body()?
        .common_style_in(family, &id)
        .and_then(style_step)
        .ok_or_else(|| refusal(Code::InternalError, "added ODT style was not found"))?
        .into_owned();
    Ok((
        result,
        Path::from_steps([Step::new("styles"), Step::new(name)]),
    ))
}

#[cold]
fn update(
    body: Body<'_>,
    family: &str,
    id: &str,
    held: Option<Style<'_>>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<NamedStyleUpdate> {
    let mut change = NamedStyleUpdate::default();
    let mut seen = 0u64;
    let mut paragraph_seen = 0u128;
    let mut bytes = size_of::<NamedStyleUpdate>();
    for (name, value) in props.iter() {
        let (index, property) = spec::STYLE_PROPS
            .iter()
            .enumerate()
            .find(|(_, p)| {
                p.name
                    .eq_ignore_ascii_case(super::paragraph::spelling(name.as_str()))
            })
            .ok_or_else(|| super::paragraph::unsupported(name.as_str()))?;
        if index >= 33 {
            if family != "paragraph" {
                return Err(super::paragraph::unavailable(name.as_str()));
            }
            super::paragraph::check(&mut paragraph_seen, index - 7, value, name.as_str())?;
        }
        let key = property.name;
        let writable = if held.is_some() {
            property.access.set
        } else {
            property.access.add
        };
        if !writable {
            return Err(
                refusal(Code::UnsupportedCapability, "read-only ODT style property")
                    .with_property_wire(key),
            );
        }
        // font and font.latin address the same slot.
        let bit = 1u64 << if index == 26 { 22 } else { index };
        if seen & bit != 0 {
            return Err(
                refusal(Code::InvalidValue, "duplicate style property").with_property_wire(key)
            );
        }
        seen |= bit;
        bytes = bytes.saturating_add(value.as_text().map_or(0, str::len));
        bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
        if let Some(current) = held.and_then(|s| style_value(s, index))
            && super::paragraph::equal(value, property.ty, &current)?
            && !((35..=46).contains(&index)
                && held.is_some_and(|s| {
                    super::edges::conflicting(&s.paragraph_properties(), index - 7)
                }))
        {
            continue;
        }
        let label = || style_text(value, property.ty, key);
        match index {
            0 => change.display_name = Some(label()?),
            4 | 5 => {
                label()?;
            },
            6 | 7 => {
                let label = label()?;
                let target = if label == id {
                    label
                } else {
                    resolve(body, family, &label)?.ok_or_else(|| {
                        refusal(Code::InvalidValue, "missing style in this family")
                            .with_property_wire(key)
                    })?
                };
                // A display name can resolve to the ID already stored in the tag.
                let existing = held.and_then(|style| {
                    if index == 6 {
                        style.parent_name()
                    } else {
                        style.next_name()
                    }
                });
                if existing.as_deref() == Some(&target) {
                    continue;
                }
                if index == 6 {
                    change.parent = Some(target);
                } else {
                    change.next = Some(target);
                }
            },
            12 => {
                // Word accepts both "1.5x" and "1.5" for a proportional line height.
                let value = label()?;
                let raw = value.trim();
                let height = if let Ok(factor) =
                    raw.strip_suffix(['x', 'X']).unwrap_or(raw).parse::<f64>()
                {
                    // Avoid exposing the rounding error of binary multiplication in XML.
                    format!("{:.12}%", factor * 100.0)
                } else {
                    value
                };
                let parsed = super::typed(&height, key)?;
                if held.and_then(|style| style.paragraph_properties().line_height()) != Some(parsed)
                {
                    change.paragraph.line_height = Some(parsed);
                }
            },
            18 => change.text.underline = Some(label()? == "single"),
            26 => change.text.font = Some(label()?),
            27 | 28 => change.fonts[index - 27] = Some(label()?),
            29 => change.letter_spacing = Some(length_of(coerce(value, property.ty, key)?, key)?),
            30 => {
                let position = label()?;
                change.text.superscript = Some(position == "superscript");
                change.text.subscript = Some(position == "subscript");
            },
            31 => match coerce(value, property.ty, key)? {
                Some(Coerced::Int(9)) => change.outline = Some(0),
                Some(Coerced::Int(level @ 0..=8)) => change.outline = Some(level as u8 + 1),
                _ => {
                    return Err(
                        refusal(Code::OutOfRange, "outlineLvl must be between 0 and 9")
                            .with_property_wire(key),
                    );
                },
            },
            34 => {
                if held.is_some_and(Style::has_foreign_tab_stops) {
                    return Err(super::paragraph::foreign_tabs(name.as_str()));
                }
                change.paragraph.tab_stops = Some(super::tabs::parse(value, name.as_str())?);
            },
            32 => change.right_to_left = Some(label()? == "rtl"),
            _ => {
                let slot = match index {
                    9..=15 => [2, 3, 4, 8, 9, 11, 24][index - 9],
                    16..=23 => index - 4,
                    24..=25 => index - 2,
                    33 | 35..=46 => index - 7,
                    _ => return Err(super::wrong(key)),
                };
                formatting::set(
                    slot,
                    coerce(value, property.ty, key)?,
                    &mut change.text,
                    &mut change.paragraph,
                )
                .map_err(|err| err.with_property_wire(name.as_str()))?;
            },
        }
    }
    if change.display_name.is_some() || held.is_none() {
        let name = change.display_name.as_deref().unwrap_or(id);
        let (other, count) = body.common_matches(name, Some(family), true);
        if count > 1 || other.is_some_and(|s| held.is_none_or(|h| h.ordinal() != s.ordinal())) {
            return Err(refusal(
                Code::DuplicateName,
                "the ODT style display name is already in use",
            ));
        }
    }
    Ok(change)
}

#[inline(never)]
fn style_text(
    value: &super::PropValue<'_>,
    ty: super::ValueType,
    key: &'static str,
) -> Result<String> {
    required(text_of(coerce(value, ty, key)?, key)?, key)
}

/// Inherited ODF values may be outside the direct formatting writer's range.
pub(crate) fn replayable(key: &str, value: &crate::node::Value<'_>) -> bool {
    use crate::node::Value;
    use litchi_odf_common::value::LineHeight;
    match (key, value) {
        ("font", Value::Text(s)) => !s.is_empty() && s.len() <= 256,
        ("font.latin" | "font.ea" | "font.cs", Value::Text(s)) => {
            !s.trim().is_empty() && s.len() <= 256
        },
        ("lang.latin" | "lang.ea" | "lang.cs", Value::Text(s)) => {
            litchi_odt::body::ScriptUpdate::valid_language(s)
        },
        ("lineSpacing", Value::Text(raw)) => match raw.parse::<LineHeight>() {
            Ok(LineHeight::Length(v)) => (0.0..1e6).contains(&v.value()),
            Ok(LineHeight::Percent(v)) => v.value() > 0.0,
            _ => false,
        },
        ("spaceBefore" | "spaceAfter" | "size" | "size.cs", Value::Length(v)) => {
            (0..12_700_000_000i64).contains(&v.emu())
        },
        ("indent" | "rightIndent" | "firstLineIndent" | "charSpacing", Value::Length(v)) => {
            v.emu().unsigned_abs() < 12_700_000_000
        },
        _ => true,
    }
}

#[cold]
pub(super) fn prepare_add(
    file: &Odt,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<(&'static str, String, NamedStyleUpdate)> {
    let family = match add_text(props, "type")?.as_deref() {
        None => "paragraph",
        Some(t) if t.eq_ignore_ascii_case("paragraph") => "paragraph",
        Some(t) if t.eq_ignore_ascii_case("character") => "text",
        _ => {
            return Err(
                refusal(Code::InvalidValue, "expected paragraph or character")
                    .with_property_wire("type"),
            );
        },
    };
    let id = match add_text(props, "id")? {
        Some(id) => id,
        None => add_text(props, "name")?
            .ok_or_else(|| super::missing("name", "a style needs an ID or name"))?
            .replace(' ', "_20_"),
    };
    let body = file.body()?;
    if body.common_style_in(family, &id).is_some() {
        return Err(refusal(
            Code::DuplicateName,
            "an ODT style with this ID and family already exists",
        ));
    }
    let changes = update(body, family, &id, None, props, limits)?;
    Ok((family, id, changes))
}

pub(crate) struct Set {
    pub(super) ordinal: usize,
    pub(super) family: &'static str,
    pub(super) id: String,
    pub(super) changes: NamedStyleUpdate,
    pub(super) bytes: usize,
}

#[cold]
pub(super) fn plan(
    file: &Odt,
    style: Style<'_>,
    props: &Props<'_>,
) -> Result<Option<super::Planned>> {
    let family = match style.family().as_deref() {
        Some("text") => "text",
        Some("paragraph") => "paragraph",
        _ => return Ok(None),
    };
    let Some(id) = style.name() else {
        return Ok(None);
    };
    let changes = update(
        file.body()?,
        family,
        &id,
        Some(style),
        props,
        &SemanticLimits::default(),
    )?;
    if changes.parent.is_some() || changes.display_name.is_some() {
        return Ok(None);
    }
    let bytes = props
        .iter()
        .fold(size_of::<NamedStyleUpdate>(), |bytes, (_, value)| {
            bytes.saturating_add(value.as_text().map_or(0, str::len))
        });
    Ok(Some(super::Planned::Style(Box::new(Set {
        ordinal: style.ordinal(),
        family,
        id: id.into_owned(),
        changes,
        bytes,
    }))))
}
