//! Resolve each reference against the pre-edit drawing, including both
//! ends of a swap. Explicit frame coordinates take precedence on insertion.
use super::super::spec::CONNECTOR_FRAME;
use super::{
    Code, Error, NativeTarget, Nav, Node, Operation, Position, Ppt, Props, Result, Scalar,
    SemanticLimits, ShapeValues, admit_shape_props_from_table, invalid_geometry, master_from_emu,
};
use litchi_ppt::slide_order::{ConnectionSite as Site, DrawingChange};
use litchi_ppt::writer::ShapeKind;

#[derive(Default)]
pub(super) struct Request {
    targets: [Option<String>; 2],
    indices: [Option<u32>; 2],
    sides: [Option<Site>; 2],
    pub(super) preset: Option<ShapeKind>,
}

#[derive(Clone, Debug)]
pub(super) struct Binding {
    ends: [Option<(u32, Site)>; 2],
    axes: [Option<i32>; 4],
    flips: [Option<bool>; 2],
}

impl Binding {
    pub(super) fn stage(
        self,
        edit: &mut litchi_ppt::package::edit::Edit,
        target: NativeTarget,
    ) -> std::result::Result<(), litchi_ppt::package::edit::Error> {
        edit.set_connector(target, self.ends, self.axes, self.flips)
    }
}

fn named(props: &Props<'_>, name: &str, error: Error) -> Error {
    let key = props.iter().find(|(key, _)| {
        CONNECTOR_FRAME
            .lookup(key.as_str())
            .is_some_and(|(_, entry)| entry.spec.name == name)
    });
    error
        .with_format(litchi_core::FileFormat::Ppt)
        .with_property_wire(key.map_or(name, |(k, _)| k.as_str()))
}

// Native failures can occur after other keys have been staged. Report the
// specific request so warning mode can retry the rest of the command.
pub(super) fn annotate(error: Error, props: &Props<'_>) -> Error {
    use litchi_ppt::{
        package::edit::Error::Native,
        slide_order::{Error::Refused, Refusal},
    };
    use std::error::Error as _;
    if let Some(Native(Refused(Refusal::UnsupportedElement { element, reason }))) = error
        .source()
        .and_then(|e| e.downcast_ref::<litchi_ppt::package::edit::Error>())
        && matches!(*element, "from" | "to" | "connector")
        && let Some((key, _)) = props.iter().find(|(k, _)| {
            CONNECTOR_FRAME.lookup(k.as_str()).is_some_and(|(_, e)| {
                !e.spec.access.get && (*element == "connector" || e.spec.name.starts_with(*element))
            })
        })
    {
        return Error::new(Code::UnsupportedProperty, *reason)
            .with_format(litchi_core::FileFormat::Ppt)
            .with_property_wire(key.as_str());
    }
    super::text::authored_key(error, props)
}

pub(super) fn parse(
    props: &Props<'_>,
    operation: Operation,
    limits: &SemanticLimits,
) -> Result<(ShapeValues, Request)> {
    let mut request = Request::default();
    let mut rest = Props::new();
    let mut seen = 0u64;
    for (key, value) in props.iter() {
        let (index, entry) = CONNECTOR_FRAME
            .resolve(key.as_str())
            .map_err(|e| super::text::property_error(key.as_str(), e))?;
        if seen & (1 << index) != 0 {
            return Err(Error::new(
                Code::InvalidArgument,
                "a connector property was assigned twice",
            )
            .with_property_wire(key.as_str()));
        }
        seen |= 1 << index;
        let field = entry.spec.name;
        if !matches!(
            field,
            "shape" | "from" | "to" | "fromIdx" | "toIdx" | "fromSide" | "toSide"
        ) {
            let mut input = value.reborrow();
            if field == "lineDash"
                && let Some(text) = value.as_text()
            {
                for (alias, token) in [
                    ("longdash", "lgDash"),
                    ("longdashdot", "lgDashDot"),
                    ("dashDotDot", "sysDashDotDot"),
                ] {
                    if text.eq_ignore_ascii_case(alias) {
                        input = token.into();
                    }
                }
            }
            rest.push(crate::Key::canonical(field), input);
            continue;
        }
        let i = usize::from(field.starts_with("to"));
        entry
            .prepare(operation, value, |_, v| {
                match v {
                    Some(Scalar::Token(name)) if field == "shape" => {
                        request.preset = Some(match name {
                            "straightConnector1" => ShapeKind::Connector,
                            "bentConnector3" => ShapeKind::BentConnector,
                            "curvedConnector3" => ShapeKind::CurvedConnector,
                            _ => return Err(invalid_geometry("invalid connector preset")),
                        })
                    },
                    Some(Scalar::Token(side)) => {
                        request.sides[i] = Some(match side {
                            "top" => Site::Top,
                            "left" => Site::Left,
                            "bottom" => Site::Bottom,
                            "right" => Site::Right,
                            _ => Site::Center,
                        })
                    },
                    Some(Scalar::Int(idx)) => request.indices[i] = Some(idx as u32),
                    Some(Scalar::Text(s)) => request.targets[i] = Some(s.to_owned()),
                    None => request.targets[i] = Some(String::new()),
                    _ => return Err(invalid_geometry("invalid connector endpoint")),
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(key.as_str()))?;
    }
    let mut values = if rest.is_empty() {
        ShapeValues::default()
    } else {
        admit_shape_props_from_table(&rest, &CONNECTOR_FRAME, limits).map_err(|e| {
            if let Some(name) = e
                .property_wire()
                .and_then(|name| CONNECTOR_FRAME.lookup(name))
                .map(|(_, p)| p.spec.name)
            {
                named(props, name, e)
            } else {
                e
            }
        })?
    };
    if matches!(operation, Operation::Set)
        && let Some(kind) = request.preset
    {
        values
            .drawing
            .push(DrawingChange::Preset(kind.to_escher_type()));
    }
    Ok((values, request))
}

impl Request {
    pub(super) fn resolve(
        &self,
        file: &Ppt,
        slide: Position,
        node: Option<&Node<'_>>,
        props: &Props<'_>,
        values: &ShapeValues,
    ) -> Result<Option<Binding>> {
        let manual = self.targets.iter().all(Option::is_none)
            && self.indices == [None; 2]
            && self.sides.iter().all(Option::is_none);
        if manual
            && (!values.has_geometry()
                || node.is_none_or(|n| n.element() != super::Kind::Connector))
        {
            return Ok(None);
        }
        let page = file
            .reader()?
            .slide_at(slide.get())?
            .ok_or_else(|| invalid_geometry("missing slide"))?;
        let shapes = page.shapes()?;
        let own = node.and_then(Node::shape).map(|s| s.id());
        let mut old = [None; 2];
        if let Some(id) = own
            && let Some(c) = page.connector_rule(id)?
        {
            old = [
                (c.start_shape_id(), c.start_connection_site()),
                (c.end_shape_id(), c.end_connection_site()),
            ]
            .map(|(id, idx)| (!matches!(id, 0 | u32::MAX)).then_some((id, idx)));
        }
        if manual
            && (old == [None; 2]
                || old.iter().flatten().any(|(id, _)| {
                    !shapes
                        .iter()
                        .any(|s| s.id() == *id && s.as_line().is_none())
                }))
        {
            return Ok(None);
        }
        let mut ends = old.map(|end| end.map(|(id, idx)| (id, Site::Fixed(idx))));
        let mut changed = None;
        let explicit = values.geometry.iter().all(Option::is_some);
        for i in 0..2 {
            let key = ["from", "to"][i];
            let side = ["fromSide", "toSide"][i];
            let index = ["fromIdx", "toIdx"][i];
            let invalid = || {
                named(
                    props,
                    key,
                    invalid_geometry("expected a different drawing on this slide"),
                )
            };
            let unsupported = |key| {
                named(
                    props,
                    key,
                    Error::new(
                        Code::UnsupportedProperty,
                        "a connector site needs one attached target and one site selector",
                    ),
                )
            };
            if self.sides[i].is_some() && self.indices[i].is_some() {
                return Err(unsupported(side));
            }
            let target = match self.targets[i].as_deref().map(str::trim) {
                Some(v)
                    if v.is_empty()
                        || v.eq_ignore_ascii_case("none")
                        || v.eq_ignore_ascii_case("clear") =>
                {
                    None
                },
                Some(v) => {
                    let id = if let Ok(id) = v.parse::<u32>() {
                        shapes
                            .iter()
                            .find(|s| s.id() == id)
                            .or_else(|| shapes.get(id.checked_sub(1)? as usize))
                            .ok_or_else(invalid)?
                            .id()
                    } else {
                        let path = crate::path::raw::path(v).map_err(|_| invalid())?;
                        let n = crate::path::resolve::get(&Nav::new(file), &path)
                            .map_err(|_| invalid())?;
                        if n.slide() != Some(slide) {
                            return Err(invalid());
                        }
                        if let Some(target) = n.native_shape_target() {
                            shapes.get(target.shape().get()).ok_or_else(invalid)?.id()
                        } else if matches!(
                            n.element(),
                            super::Kind::Shape
                                | super::Kind::Picture
                                | super::Kind::Group
                                | super::Kind::Table
                        ) {
                            n.shape().ok_or_else(invalid)?.id()
                        } else {
                            return Err(invalid());
                        }
                    };
                    if Some(id) == own {
                        return Err(invalid());
                    }
                    Some(id)
                },
                None => old[i].map(|e| e.0),
            };
            let Some(id) = target else {
                if self.sides[i].is_some() {
                    return Err(unsupported(side));
                }
                if self.indices[i].is_some() {
                    return Err(unsupported(index));
                }
                ends[i] = None;
                continue;
            };
            let different = old[i].is_none_or(|e| e.0 != id);
            if different {
                changed = Some(i);
            }
            let idx = self.indices[i].or_else(|| old[i].map(|e| e.1));
            let site = if let Some(side) = self.sides[i] {
                side
            } else if !different && idx == old[i].map(|e| e.1) || node.is_none() && explicit {
                Site::Fixed(idx.unwrap_or(0))
            } else {
                match (self.indices[i], old[i]) {
                    (Some(n), _) => Site::Index(n),
                    (None, Some((_, n))) => Site::Carried(n),
                    _ => Site::Auto,
                }
            };
            ends[i] = Some((id, site));
        }
        if let Some(i) = changed {
            let key = ["from", "to"][i];
            if ends[0].map(|v| v.0) == ends[1].map(|v| v.0) {
                return Err(named(
                    props,
                    key,
                    invalid_geometry("a connector needs distinct targets"),
                ));
            }
            if node.is_none() && ends[1 - i].is_none() && !explicit {
                return Err(named(
                    props,
                    key,
                    invalid_geometry("one attached end requires x, y, width and height"),
                ));
            }
        }
        if ends.iter().enumerate().all(|(i, e)| match e {
            None => old[i].is_none(),
            Some((id, Site::Fixed(idx))) => old[i] == Some((*id, *idx)),
            _ => false,
        }) && !values.has_geometry()
            && values.flips == [None; 2]
        {
            return Ok(None);
        }
        let mut axes = [None; 4];
        for (i, value) in values.geometry.into_iter().enumerate() {
            if let Some(n) = value {
                axes[i] = Some(
                    i32::try_from(master_from_emu(n, ["x", "y", "width", "height"][i])?).map_err(
                        |_| invalid_geometry("connector bounds exceed native coordinates"),
                    )?,
                );
            }
        }
        Ok(Some(Binding {
            ends,
            axes,
            flips: values.flips,
        }))
    }
}

pub(super) fn remove(
    file: &Ppt,
    nodes: &[Node<'_>],
    limits: &SemanticLimits,
) -> Result<super::WriteCommit> {
    let mut selected = Vec::with_capacity(nodes.len());
    for node in nodes {
        let target = node
            .native_shape_target()
            .ok_or_else(|| super::unsupported_target("remove a direct slide drawing"))?;
        let shape = node
            .shape()
            .ok_or_else(|| super::unsupported_target("missing drawing"))?;
        selected.push((target.slide(), shape.id()));
    }
    selected.sort_unstable();
    selected.dedup();
    super::admit_structural_targets(selected.len(), limits)?;
    let native = super::stage_structural(file, selected.len(), limits, |edit| {
        for (slide, id) in selected {
            edit.remove_drawing(slide, id)?;
        }
        Ok(())
    })?;
    file.check_source_for_write()?;
    super::finish_commit(file, native, limits)
}
