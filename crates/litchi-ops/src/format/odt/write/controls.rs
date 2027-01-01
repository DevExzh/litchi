//! Validate all the requested values before publishing any control changes.
use super::{
    Code, Coerced, Commit, Kind, LimitKind, Node, Odt, Props, Result, SemanticLimits, bound,
    coerce, finish, refusal, spec, text_error,
};
use crate::format::odt::node::Part;
use litchi_odt::body::controls::{Update, Value};

pub(super) fn is_control(node: &Node<'_>) -> bool {
    matches!(node.part(), Some(Part::Control(_)))
}

pub(super) fn modify(
    file: &Odt,
    nodes: &[Node<'_>],
    props: Option<&Props<'_>>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let mut edit = file.body_edit()?;
    let operations = nodes
        .len()
        .saturating_mul(props.map_or(1, |p| p.iter().len()));
    bound(LimitKind::Operations, operations, limits.max_operations())?;
    let mut bytes = 0usize;
    let body = file.body()?;
    let controls = body.controls().map_err(super::core_error)?;
    for node in nodes {
        let Some(Part::Control(i)) = node.part() else {
            return Err(refusal(
                Code::InvalidSelector,
                "select only Writer controls",
            ));
        };
        let Some(props) = props else {
            edit.edit_control(i as usize, None).map_err(text_error)?;
            continue;
        };
        let mut update = Update::default();
        let mut key = None;
        let mut name_key = "";
        for (k, v) in props.iter() {
            let wire = k.as_str();
            let unsupported = || {
                refusal(
                    Code::UnsupportedProperty,
                    "use the value or name of this Writer control",
                )
                .with_property_wire(wire)
            };
            let Some((slot, prop)) = spec::SPEC.elements[node.kind as usize]
                .props
                .iter()
                .enumerate()
                .find(|(_, p)| {
                    p.access.set
                        && (p.name.eq_ignore_ascii_case(wire)
                            || node.kind == Kind::FormField
                                && p.name == "text"
                                && wire.eq_ignore_ascii_case("value"))
                })
            else {
                return Err(unsupported());
            };
            let repeated = || {
                refusal(
                    Code::InvalidArgument,
                    "specify a control name and a single value at most once",
                )
                .with_property_wire(wire)
            };
            let scalar = coerce(v, prop.ty, prop.name).map_err(|e| e.with_property_wire(wire))?;
            bytes = bytes.saturating_add(v.as_text().map_or(0, str::len));
            bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
            let value = match (slot, scalar) {
                (1, Some(Coerced::Text(name))) => {
                    if node.kind == Kind::FormField
                        && controls[i as usize].name.as_ref() != Some(&name)
                    {
                        let fields = body
                            .control_range(litchi_odt::body::NodeId::BODY)
                            .map_err(super::core_error)?;
                        if nodes.len() > 1
                            || controls[fields]
                                .iter()
                                .any(|c| c.name.as_ref() == Some(&name))
                        {
                            return Err(refusal(
                                Code::UnsupportedProperty,
                                "give each Writer form field a distinct name",
                            )
                            .with_property_wire(wire));
                        }
                    }
                    if update.name.replace(name).is_some() {
                        return Err(repeated());
                    }
                    name_key = wire;
                    continue;
                },
                (2, Some(Coerced::Text(s))) => Value::Text(s),
                (3, Some(Coerced::Bool(b))) => Value::Checked(b),
                (5, Some(Coerced::Int(n))) => Value::Result(usize::try_from(n).map_err(|_| {
                    refusal(Code::InvalidValue, "select a non-negative result index")
                        .with_property_wire(wire)
                })?),
                _ => return Err(unsupported()),
            };
            let kind = controls[i as usize].kind;
            if (slot == 3) != (kind == "checkbox") || slot == 5 && kind != "dropdown" {
                return Err(refusal(
                    Code::UnsupportedProperty,
                    "use checked on a check box, result on a drop-down or text on a text field",
                )
                .with_property_wire(wire));
            }
            if key.replace(wire).is_some() {
                return Err(repeated());
            }
            update.value = Some(value);
        }
        edit.edit_control(i as usize, Some(&update))
            .map_err(|error| {
                let error = match error {
                    litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(_)) => {
                        super::odf_error(error).caused_by_argument(Code::UnsupportedProperty)
                    },
                    other => text_error(other),
                };
                error.with_property_wire(key.unwrap_or(name_key))
            })?;
    }
    finish(file, edit, operations, limits)
}
