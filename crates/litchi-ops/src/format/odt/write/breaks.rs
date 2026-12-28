//! Hard breaks on the two boundaries of a paragraph.
use super::{
    Code, Coerced, Edit, Kind, LeafNode, NodeId, ParagraphPropertyUpdate, Props, Result, coerce,
    refusal,
};
use crate::format::odt::node::Part;
use crate::value::{Tokens, ValueType};

static TYPES: Tokens = Tokens::new(
    "break type",
    &["page", "column", "textWrapping", "line"],
    &[],
);
pub(in crate::format::odt) static HARD: Tokens =
    Tokens::new("paragraph break", &["page", "column"], &[]);

pub(in crate::format::odt) fn positions(parent: LeafNode<'_>, writing: bool) -> [Option<Part>; 2] {
    let mut result = [None; 2];
    if let Some(style) = parent
        .style_name()
        .and_then(|name| parent.formatting_style(&name))
    {
        let paragraph = style.resolved_properties().0;
        for (slot, after) in result.iter_mut().zip([false, true]) {
            if let Some(column) = paragraph.column_break(after) {
                if !writing && parent.body().has_rebound_prefixes() {
                    return [None; 2];
                }
                *slot = Some(Part::Break(parent.id(), after, column));
            }
        }
    }
    result
}

pub(super) fn check(body: litchi_odt::body::Body<'_>, props: &Props<'_>, kind: &str) -> Result<()> {
    if body.has_rebound_prefixes() {
        let name = props
            .iter()
            .find(|(key, _)| {
                key.eq_ignore_ascii_case("type") || key.eq_ignore_ascii_case("breakType")
            })
            .or_else(|| props.iter().next())
            .map_or(kind, |(key, _)| key.as_str());
        return Err(super::comment::rebound(name));
    }
    Ok(())
}

fn parse(props: &Props<'_>, add: bool) -> Result<bool> {
    let mut kind = None;
    for (key, value) in props {
        let key = key.as_str();
        let unsupported = || {
            refusal(
                Code::UnsupportedProperty,
                "ODT hard breaks use page or column",
            )
            .with_property_wire(key)
        };
        if !(key.eq_ignore_ascii_case("breakType") || add && key.eq_ignore_ascii_case("type")) {
            return Err(unsupported());
        }
        let token = coerce(value, ValueType::Token(&TYPES), "breakType")
            .map_err(|e| e.with_property_wire(key))?;
        let column = match token {
            Some(Coerced::Token("page")) => false,
            Some(Coerced::Token("column")) => true,
            _ => return Err(unsupported()),
        };
        if kind.replace(column).is_some() {
            return Err(refusal(
                Code::UnsupportedProperty,
                "specify either type or breakType once",
            )
            .with_property_wire(key));
        }
    }
    Ok(kind.unwrap_or(false))
}

fn change(edit: &mut Edit, id: NodeId, after: bool, column: bool) -> Result<()> {
    let mut update = ParagraphPropertyUpdate::default();
    update.set_hard_break(after, column);
    edit.set_paragraph_properties(id, &update)
        .map_err(super::staging_error)?;
    Ok(())
}

pub(super) fn set(
    edit: &mut Edit,
    id: NodeId,
    after: bool,
    held: bool,
    props: &Props<'_>,
) -> Result<usize> {
    let column = parse(props, false)?;
    if held == column || props.is_empty() {
        return Ok(0);
    }
    change(edit, id, after, column)?;
    Ok(1)
}

pub(super) fn add(
    file: &super::Odt,
    parent: &super::Node<'_>,
    node: &super::NewNode<'_>,
    limits: &super::SemanticLimits,
) -> Result<(super::Commit, super::Path<'static>)> {
    check(file.body()?, node.props(), node.kind_name())?;
    let column = parse(node.props(), true)?;
    let after = match node.placement() {
        None | Some(super::Placement::End | super::Placement::Into(_, None)) => true,
        Some(super::Placement::Start) => false,
        Some(super::Placement::Position(pos)) if pos.get() == 0 => false,
        _ => {
            return Err(refusal(
                Code::UnsupportedCapability,
                "ODT breaks go at the start or end of a paragraph",
            ));
        },
    };
    if !matches!(parent.kind, Kind::Paragraph | Kind::Heading) {
        return Err(refusal(
            Code::UnsupportedType,
            "add a break under an ODT paragraph or heading",
        ));
    }
    let paragraph = super::leaf(parent)?;
    let style = paragraph
        .style_name()
        .and_then(|name| paragraph.formatting_style(&name));
    let layout = style.map(|style| style.resolved_properties().0);
    // An unfamiliar forced break still owns its paragraph boundary.
    if layout.is_some_and(|p| p.has_hard_break(true) || p.has_hard_break(false)) {
        return Err(refusal(
            Code::UnsupportedCapability,
            "the paragraph already has a break, set its breakType",
        ));
    }
    super::bound(super::LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = file.body_edit()?;
    change(&mut edit, paragraph.id(), after, column)?;
    let commit = super::finish(file, edit, 1, limits)?;
    Ok((commit, super::child_path(parent, Kind::Break, 0)))
}
