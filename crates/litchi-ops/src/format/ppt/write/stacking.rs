//! Address a drawing before changing its position. All other changes still
//! use the original ordinals, including links and text ranges.
use super::{
    Code, Error, FileFormat, NativeTarget, Node, Plan, Position, Ppt, Prepared, Props, Result,
    SemanticLimits, admit_shape_props, elements::Action, ordinary,
};

pub(super) fn plan(
    file: &Ppt,
    nodes: &[Node<'_>],
    props: &Props<'_>,
    masks: &[u128],
    limits: &SemanticLimits,
) -> Result<Prepared> {
    let Some((key, _)) = props.iter().find(|(k, _)| k.eq_ignore_ascii_case("zorder")) else {
        return ordinary(file, nodes, props, masks, limits);
    };
    let [node] = nodes else {
        return Err(unsupported(
            key.as_str(),
            "select one drawing for a stacking position",
        ));
    };
    let kind = node.property_kind();
    if !super::super::capability_props(kind.name())
        .is_some_and(|table| table.iter().any(|spec| spec.name == "zorder"))
    {
        return ordinary(file, nodes, props, masks, limits);
    }
    let mut prepared = Prepared {
        fonts: Default::default(),
        plans: Vec::new(),
        spans: Vec::new(),
    };
    let selected = super::Assignments { props, masks };
    if let Some(item) = node.shape_item().filter(|item| item.path.len() > 1) {
        let active = selected.at(0);
        let values = admit_shape_props(&active, kind, limits)?;
        if values.has_geometry()
            || values.text.is_some()
            || values.source.is_some()
            || values.flips != [None; 2]
        {
            for (key, value) in active.iter() {
                let mut one = Props::new();
                one.push(key.reborrow(), value.reborrow());
                let v = admit_shape_props(&one, kind, limits)?;
                if v.order.is_none()
                    && v.drawing.is_empty()
                    && super::remaining(node, &one, limits)? != 0
                {
                    return Err(unsupported(
                        key.as_str(),
                        "set ungroup=true on the enclosing group before changing this member",
                    ));
                }
            }
        }
        let group = NativeTarget::new(Position::new(item.slide), Position::new(item.path[0]));
        prepared.plans.push(Plan::Element(Action::Member(
            group,
            item.path.clone(),
            values.drawing,
            values.order,
        )));
        return Ok(prepared);
    }
    let target = node.native_shape_target().ok_or_else(|| {
        unsupported(
            key.as_str(),
            "repair the drawing's slide reference before moving it",
        )
    })?;
    let mut order = Props::new();
    let mut other = Props::new();
    let active = selected.at(0);
    for (k, v) in active.iter() {
        if k.eq_ignore_ascii_case("zorder") {
            order.push(k.reborrow(), v.reborrow());
        } else {
            other.push(k.reborrow(), v.reborrow());
        }
    }
    if !other.is_empty() {
        prepared = ordinary(file, nodes, &other, &[u128::MAX], limits)?;
    }
    if !order.is_empty()
        && let Some(to) = admit_shape_props(&order, kind, limits)?.order
    {
        prepared
            .plans
            .push(Plan::Element(Action::Order(target, to)));
    }
    Ok(prepared)
}

fn unsupported(key: &str, reason: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, reason)
        .with_format(FileFormat::Ppt)
        .with_property_wire(key)
}
