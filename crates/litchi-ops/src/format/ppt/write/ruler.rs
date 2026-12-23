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
    let mut other = Props::new();
    let mut margin = None;
    let mut indent = None;
    for (key, value) in requested.iter() {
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
