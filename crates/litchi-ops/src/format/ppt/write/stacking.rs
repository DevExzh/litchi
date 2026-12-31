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
    if let [node] = nodes
        && matches!(node.item(), super::super::node::Item::Shape(_))
        && let Some(item) = node.shape_item().filter(|i| i.path.len() > 1)
    {
        let assignments = super::Assignments { props, masks };
        return member(file, node, item, &assignments.at(0), limits);
    }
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

#[derive(Debug, Clone)]
pub(super) struct Member {
    group: NativeTarget,
    path: std::sync::Arc<[usize]>,
    pub(super) values: super::ShapeValues,
    style: litchi_ppt::text_edit::TextStyle,
    language: Option<litchi_ppt::text_edit::TextLanguage>,
    text_key: Option<String>,
    frame_key: Option<String>,
    preset_key: Option<String>,
}

fn member(
    file: &Ppt,
    node: &Node<'_>,
    item: &super::super::node::ShapeItem,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Prepared> {
    use super::super::spec::{self, Kind};
    let mut fonts = Default::default();
    let kind = node.property_kind();
    let first = |wanted: &dyn Fn(&str) -> bool| {
        let mut keys = props.iter().map(|(k, _)| k);
        keys.find(|k| wanted(k.as_str()))
            .map(|k| k.as_str().to_owned())
    };
    let any = |key: &str, names: &[&str]| names.iter().any(|n| key.eq_ignore_ascii_case(n));
    if let Some(key) = first(&spec::is_link_key) {
        return Err(unsupported(
            &key,
            "ungroup the drawing before editing its links",
        ));
    }
    const FRAME: [&str; 7] = ["x", "y", "width", "height", "rotation", "flipH", "flipV"];
    let frame_key = if kind == Kind::Table {
        first(&|k| any(k, &["rowHeight", "colWidths"])).or_else(|| first(&|k| any(k, &FRAME)))
    } else {
        first(&|k| any(k, &FRAME))
    };
    let preset_key = first(&|k| !any(k, &FRAME[..4]) && !any(k, &["zorder"]));
    let mut text_key = first(&|k| kind == Kind::Shape && spec::is_character_key(k));
    let body = if text_key.is_some() {
        Some(
            super::elements::body_values(
                file,
                &[],
                super::Operation::Set,
                props,
                limits,
                &mut fonts,
            )
            .map_err(|e| super::text::authored_key(e, props))?,
        )
    } else {
        None
    };
    let rest = body.as_ref().map_or(props, |v| &v.0);
    let mut values = if rest.is_empty() {
        Default::default()
    } else if kind == Kind::Connector {
        let (v, _) = super::connector::parse(rest, super::Operation::Set, limits)?;
        for (k, _) in rest.iter() {
            if spec::CONNECTOR_FRAME
                .lookup(k.as_str())
                .is_some_and(|(_, entry)| {
                    entry.spec.name.starts_with("from") || entry.spec.name.starts_with("to")
                })
            {
                return Err(unsupported(
                    k.as_str(),
                    "ungroup the connector before changing its endpoints",
                ));
            }
        }
        v
    } else {
        admit_shape_props(rest, kind, limits)?
    };
    if kind == Kind::Table {
        use litchi_ppt::slide_order::DrawingChange::*;
        for change in &mut values.drawing {
            match change {
                RowHeight(height) => *height = super::table::local_size(node, true, *height)?,
                ColumnWidths(widths) => {
                    for width in widths {
                        *width = super::table::local_size(node, false, *width)?;
                    }
                },
                _ => {},
            }
        }
    }
    if values.source.is_some() {
        super::picture::check_frame(node, props)?;
    }
    if values.text.is_some() {
        text_key = Some("text".into());
    }
    if let Some(key) = &text_key {
        let id = node
            .shape()
            .ok_or_else(|| super::unsupported_target("missing group member"))?
            .id();
        super::check_shape_text(file, item.slide, id)
            .map_err(|e| super::presentation::named_error(e, key))?;
    }
    let (_, style, language) = body.unwrap_or_default();
    let action = Member {
        group: NativeTarget::new(Position::new(item.slide), Position::new(item.path[0])),
        path: item.path.clone(),
        values,
        style,
        language,
        text_key,
        frame_key,
        preset_key,
    };
    Ok(Prepared {
        fonts,
        plans: vec![Plan::Member(Box::new(action))],
        spans: Vec::new(),
    })
}

impl Member {
    pub(super) fn stage(&self, edit: &mut litchi_ppt::package::edit::Edit) -> Result<()> {
        let path = &self.path[1..];
        let v = &self.values;
        if let Some(key) = &self.text_key {
            edit.set_group_member_text(
                self.group,
                path,
                v.text.as_deref(),
                &self.style,
                self.language,
            )
            .map_err(|err| {
                let e = super::native_edit_error(err);
                if e.code() == Code::UnsupportedType {
                    return unsupported(
                        key,
                        "add text to the shape before setting its text format",
                    );
                }
                super::presentation::named_error(e, key)
            })?;
        }
        if v.has_geometry() || v.flips != [None; 2] || !v.drawing.is_empty() || v.order.is_some() {
            edit.change_group_member(self.group, path, v.geometry, v.flips, &v.drawing, v.order)
                .map_err(|err| {
                    if let litchi_ppt::package::edit::Error::Native(
                        litchi_ppt::slide_order::Error::Refused(
                            litchi_ppt::slide_order::Refusal::UnsupportedElement {
                                element: "group member preset",
                                reason,
                            },
                        ),
                    ) = &err
                        && let Some(key) = &self.preset_key
                    {
                        return unsupported(key, reason);
                    }
                    let e = super::native_edit_error(err);
                    if e.code() == Code::UnsupportedCapability
                        && let Some(key) = &self.frame_key
                    {
                        return super::presentation::named_error(e, key);
                    }
                    e
                })?;
        }
        Ok(())
    }
}
