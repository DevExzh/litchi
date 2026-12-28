//! Check aliases and compound assignments before comparing individual values.
use super::{Code, Kind, PropValue, Props, Result, refusal, spec};

#[inline(never)]
pub(super) fn matches_any(name: &str, names: &str) -> bool {
    names
        .split_ascii_whitespace()
        .any(|s| s.eq_ignore_ascii_case(name))
}

pub(super) fn spelling(name: &str) -> &str {
    if name.eq_ignore_ascii_case("tabstops") {
        "tabs"
    } else {
        name
    }
}

fn hard_break(index: usize, value: &PropValue<'_>) -> Result<bool> {
    if index == 10 {
        value.with_coerced(super::ValueType::Bool, |v| {
            Ok(matches!(v, Some(super::Scalar::Bool(true))))
        })
    } else {
        Ok(matches!(index, 47 | 48))
    }
}

// Preflight the whole request before the original property checks. A
// warning retry must never discard an existing pageBreakBefore assignment.
pub(super) fn check_extensions(body: litchi_odt::body::Body<'_>, props: &Props<'_>) -> Result<()> {
    if let Some((key, _)) = props.iter().find(|(k, _)| {
        k.eq_ignore_ascii_case("breakBefore") || k.eq_ignore_ascii_case("breakAfter")
    }) && body.has_rebound_prefixes()
    {
        return Err(super::comment::rebound(key.as_str()));
    }
    Ok(())
}

pub(super) fn check(
    seen: &mut u128,
    index: usize,
    v: &PropValue<'_>,
    supplied: &str,
) -> Result<()> {
    // The character writer compares repeated script and effect values after coercion.
    if (spec::PARAGRAPH_CHARACTER..spec::PARAGRAPH_PROPS.len()).contains(&index) {
        return Ok(());
    }
    let primary = match index {
        36..=39 => index - 8,
        40 | 41 => 11,
        _ => index,
    };
    let mut mask = 1u128 << primary;
    if (28..32).contains(&primary) && v.as_text().is_some_and(|s| s.matches(';').count() == 3) {
        mask |= 1 << (primary + 4);
    }
    if *seen & mask != 0 {
        return Err(refusal(
            Code::UnsupportedProperty,
            "duplicate or conflicting ODT paragraph properties",
        )
        .with_property_wire(supplied));
    }
    *seen |= mask;
    Ok(())
}

#[cold]
pub(super) fn unsupported(name: &str) -> crate::Error {
    if matches_any(name, "spaceBeforeAuto spaceAfterAuto") {
        refusal(
            Code::UnsupportedProperty,
            "automatic before and after spacing have no ODF paragraph equivalent",
        )
    } else if name.eq_ignore_ascii_case("numFmt") {
        refusal(
            Code::UnsupportedProperty,
            "numFmt is read-only, use listStyle to choose the list kind",
        )
    } else {
        refusal(Code::UnsupportedProperty, "unknown ODT paragraph property")
    }
    .with_property_wire(name.to_owned())
}

#[cold]
#[inline(never)]
pub(super) fn unavailable(name: &str) -> crate::Error {
    refusal(
        Code::UnsupportedProperty,
        "this ODT paragraph cannot use the requested formatting or list setting",
    )
    .with_property_wire(name)
}

fn check_body(
    body: litchi_odt::body::Body<'_>,
    seen: &mut u128,
    index: usize,
    value: &PropValue<'_>,
    supplied: &str,
) -> Result<()> {
    // Writer stores just one hard break per paragraph. Reserve one extra
    // slot for both edges, leaving the legacy checks untouched.
    if (index != 10 || !body.has_rebound_prefixes())
        && hard_break(index, value).map_err(|e| e.with_property_wire(supplied))?
    {
        check(seen, 127, value, supplied)?;
    }
    check(seen, if index == 47 { 10 } else { index }, value, supplied)
}

pub(super) fn check_add(
    body: litchi_odt::body::Body<'_>,
    kind: Kind,
    props: &Props<'_>,
) -> Result<()> {
    check_extensions(body, props)?;
    let mut seen = 0;
    for (key, v) in props {
        let name = spelling(key.as_str());
        let index = spec::SPEC.elements[kind as usize]
            .props
            .iter()
            .position(|s| s.access.add && s.name.eq_ignore_ascii_case(name))
            .ok_or_else(|| unsupported(name))?;
        check_body(body, &mut seen, index, v, key.as_str())?;
    }
    Ok(())
}

/// Compare typed input as well as the printed length and tab-list forms.
#[inline(never)]
pub(super) fn equal(
    v: &PropValue<'_>,
    ty: super::ValueType,
    held: &crate::node::Value<'_>,
) -> Result<bool> {
    use super::Scalar;
    let current = held.as_scalar();
    v.with_coerced(ty, |value| {
        Ok(match (value, current) {
            (Some(Scalar::Length(new)), Scalar::Length(old)) if new.emu() % 127 == 0 => {
                use crate::value::LengthStyle;
                new.display(LengthStyle::Points) == old.display(LengthStyle::Points)
            },
            (Some(Scalar::Text("")), Scalar::List(items)) => items.is_empty(),
            (Some(Scalar::Text(text)), Scalar::List(items)) => text
                .split(',')
                .map(str::trim)
                .eq(items.iter().map(String::as_str)),
            _ => value == Some(current),
        })
    })
}

/// All comparisons use the original target. Changing the style in this
/// assignment means even an equal inherited value needs a direct override.
pub(super) struct Assignments<'a> {
    current: crate::format::odt::StyledProperties<'a>,
    seen: u128,
    same_style: bool,
    replacing: bool,
}

impl<'a> Assignments<'a> {
    pub(super) fn new(props: &Props<'_>, node: Option<&super::Node<'a>>) -> Self {
        let mut current = crate::format::odt::StyledProperties::default();
        let style = super::find_prop(props, "style");
        let same_style = style.and_then(PropValue::as_text).is_some_and(|name| {
            node.and_then(|n| current.get(n, 1))
                .is_some_and(|v| v.as_scalar() == super::Scalar::Text(name))
        });
        Self {
            current,
            seen: 0,
            same_style,
            replacing: style.is_some() && !same_style,
        }
    }

    #[inline(never)]
    pub(super) fn stage(
        &mut self,
        staged: &mut super::Staged,
        node: Option<&super::Node<'a>>,
        index: usize,
        assignment: (&str, &PropValue<'_>),
        props: &Props<'_>,
        body: litchi_odt::body::Body<'_>,
    ) -> Result<bool> {
        let (supplied, value) = assignment;
        let before = self.seen;
        check_body(body, &mut self.seen, index, value, supplied)?;
        if matches!(index, 42..=44 | 46) {
            staged.reads_paragraph = true;
            if before & (23 << 42) == 0 {
                staged.paragraph_properties.numbering = super::lists::request(
                    props,
                    node,
                    supplied,
                    body,
                    &mut staged.paragraph_properties.list_index,
                )?;
            }
            return Ok(true);
        }
        if !matches!(index, 1 | 10 | 11 | 26..=41 | 47 | 48)
            || index == 10 && body.has_rebound_prefixes()
        {
            return Ok(false);
        }
        staged.reads_paragraph = true;
        if index == 1 {
            return Ok(self.same_style);
        }
        let spec = &spec::HEADING_PROPS[index];
        if !self.replacing
            && let Some(held) = node.and_then(|n| self.current.get(n, index))
            && equal(value, spec.ty, &held)?
            && !self.current.conflicting(index)
        {
            return Ok(true);
        }
        if hard_break(index, value)?
            && !self.replacing
            && let Some(leaf) = node.and_then(|n| n.leaf())
            && let Some(style) = leaf
                .style_name()
                .and_then(|name| leaf.formatting_style(&name))
            && style.resolved_properties().0.has_hard_break(index != 48)
        {
            return Err(unavailable(supplied));
        }
        if index == 27 {
            if !self.replacing
                && node
                    .and_then(|n| n.leaf()?.automatic_style())
                    .is_some_and(litchi_odt::body::Style::has_foreign_tab_stops)
            {
                return Err(foreign_tabs(supplied));
            }
            staged.paragraph_properties.tab_stops = Some(super::tabs::parse(value, supplied)?);
            return Ok(true);
        }
        Ok(false)
    }
}

/// A flat edit can only replace existing top-level sections. Give the
/// automatic styles a slot once, retaining the original handle for undo.
pub(super) fn prepare(file: &super::Odt, props: &Props<'_>) -> Result<Option<super::Odt>> {
    let Some(flat) = file.flat() else {
        return Ok(None);
    };
    if file.body()?.has_automatic_styles()
        || !(has_layout(props)
            || props.iter().any(|(key, _)| {
                matches_any(key.as_str(), "align direction")
                    || spec::RUN_PROPS[2..]
                        .iter()
                        .any(|p| p.name.eq_ignore_ascii_case(key.as_str()))
            }))
    {
        return Ok(None);
    }
    flat.with_automatic_style_container()
        .map_err(super::core_error)?
        .map(|doc| super::Odt::from_flat_document(doc, file.origin().cloned()))
        .transpose()
}

pub(super) fn has_layout(props: &Props<'_>) -> bool {
    props.iter().any(|(k, _)| {
        let key = spelling(k.as_str());
        key.eq_ignore_ascii_case("shading")
            || spec::PARAGRAPH_PROPS[26..]
                .iter()
                .any(|p| p.name.eq_ignore_ascii_case(key))
    })
}

#[cold]
pub(super) fn foreign_tabs(supplied: &str) -> super::Error {
    refusal(
        Code::UnsupportedProperty,
        "the style's tab stops use an alternate namespace prefix",
    )
    .with_property_wire(supplied)
}
