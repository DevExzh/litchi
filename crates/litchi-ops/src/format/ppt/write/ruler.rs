use super::{
    Kind, LimitKind, Node, Operation, Plan, Position, Props, Result, Scalar, SemanticLimits, bound,
    invalid_geometry, master_from_emu, text_edit_error, unsupported_target,
};
use crate::format::ppt::{elements, spec};

/// Ruler offsets are shared by a paragraph level. Keep the ordinary text
/// formatting span separate so it can never emit master-only PF masks.
pub(super) fn ruler_plans<'a>(
    nodes: &[Node<'_>],
    requested: &'a Props<'_>,
    plans: &mut Vec<Plan>,
    limits: &SemanticLimits,
) -> Result<Props<'a>> {
    let (
        other,
        Ruler {
            margin,
            indent,
            tabs,
        },
    ) = parse(nodes, requested)?;
    if let Some((key, stops)) = tabs {
        if other.iter().any(|(k, _)| k.eq_ignore_ascii_case("text")) {
            return Err(crate::Error::new(
                crate::Code::UnsupportedProperty,
                "PPT tabs require a separate text edit",
            )
            .with_property_wire(key));
        }
        for node in nodes {
            let target = node.native_shape_target().ok_or_else(|| {
                crate::Error::new(
                    crate::Code::UnsupportedProperty,
                    "tabs require a direct slide shape",
                )
                .with_property_wire(key)
            })?;
            let index = node.paragraph_index().ok_or_else(|| {
                crate::Error::new(crate::Code::UnsupportedProperty, "missing paragraph")
                    .with_property_wire(key)
            })?;
            plans.push(Plan::Tabs(target, Position::new(index), stops.clone()));
        }
    }
    if indent.is_some() || margin.is_some() {
        if other.iter().any(|(k, _)| k.eq_ignore_ascii_case("text")) {
            return Err(invalid_geometry("set text and ruler offsets separately"));
        }
        bound(
            LimitKind::StagedBytes,
            nodes.len().saturating_mul(size_of::<Plan>()),
            limits.max_staged_bytes(),
        )?;
        for node in nodes {
            let target = node
                .native_shape_target()
                .ok_or_else(|| unsupported_target("ruler edits need a direct slide shape"))?;
            elements::shape_runs(node).map_err(text_edit_error)?;
            plans.push(Plan::Ruler {
                target,
                paragraph: node.paragraph_index().map(Position::new),
                margin,
                indent,
            });
        }
    }
    Ok(other)
}

pub(super) struct Ruler<'a> {
    pub(super) margin: Option<i16>,
    pub(super) indent: Option<i16>,
    pub(super) tabs: Option<(&'a str, Box<[litchi_ppt::TextTabStop]>)>,
}

pub(super) fn parse<'a>(
    nodes: &[Node<'_>],
    requested: &'a Props<'_>,
) -> Result<(Props<'a>, Ruler<'a>)> {
    let mut other = Props::new();
    let mut margin = None;
    let mut indent = None;
    let mut tabs = None;
    for (key, value) in requested.iter() {
        if key.eq_ignore_ascii_case("tabs")
            && nodes.iter().all(|n| n.property_kind() == Kind::Paragraph)
        {
            let (_, entry) = spec::PARAGRAPH_FORMAT_TABLE.resolve("tabs")?;
            let stops = entry
                .prepare(Operation::Set, value, |(), v| parse_tabs(v))
                .map_err(|e| e.with_property_wire(key.as_str()))?;
            if tabs
                .replace((key.as_str(), stops))
                .is_some_and(|(_, old)| tabs.as_ref().is_some_and(|(_, new)| old != *new))
            {
                return Err(crate::Error::new(
                    crate::Code::UnsupportedProperty,
                    "the tab stops were assigned different values",
                )
                .with_property_wire(key.as_str()));
            }
            continue;
        }
        if !key.eq_ignore_ascii_case("marginLeft") && !key.eq_ignore_ascii_case("indent") {
            other.push(key.reborrow(), value.reborrow());
            continue;
        }
        if nodes.iter().any(|node| {
            !matches!(
                node.property_kind(),
                Kind::Shape | Kind::Placeholder | Kind::Paragraph
            )
        }) {
            return Err(unsupported_target(
                "a text ruler requires a shape or paragraph",
            ));
        }
        let (_, entry) = spec::PARAGRAPH_FORMAT_TABLE.resolve(key.as_str())?;
        entry.prepare(Operation::Set, value, |(), scalar| {
            let Some(Scalar::Length(len)) = scalar else {
                return Err(invalid_geometry("a ruler offset requires a length"));
            };
            let n = i16::try_from(master_from_emu(len.emu(), entry.spec.name)?)
                .map_err(|_| invalid_geometry("ruler offset exceeds signed master units"))?;
            let slot = if entry.spec.name == "indent" {
                &mut indent
            } else {
                &mut margin
            };
            if slot.replace(n).is_some() {
                return Err(invalid_geometry("duplicate ruler offset"));
            }
            Ok(())
        })?;
    }
    Ok((
        other,
        Ruler {
            margin,
            indent,
            tabs,
        },
    ))
}

fn parse_tabs(value: Option<Scalar<'_>>) -> Result<Box<[litchi_ppt::TextTabStop]>> {
    let mut out = Vec::new();
    for (emu, alignment) in crate::format::presentation_values::tab_stops(value)? {
        let position = i16::try_from(master_from_emu(i64::from(emu), "tabs")?)
            .map_err(|_| invalid_geometry("tab position exceeds signed master units"))?;
        if out
            .last()
            .is_some_and(|s: &litchi_ppt::TextTabStop| s.position == position)
        {
            return Err(crate::Error::new(
                crate::Code::UnsupportedProperty,
                "these tab stops coincide after rounding to PPT master units",
            ));
        }
        out.push(litchi_ppt::TextTabStop {
            position,
            alignment,
        });
    }
    Ok(out.into_boxed_slice())
}
