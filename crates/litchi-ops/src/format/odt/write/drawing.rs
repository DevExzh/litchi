//! Translate Office picture and text box properties to their ODF frame.
use super::{
    Code, Coerced, Edit, Error, Kind, LeafKind, LeafNode, LimitKind, Location, Node, Odt, Path,
    Position, Predicate, Props, Result, SemanticLimits, Step, bound, child_path, coerce, refusal,
    required, spec, staging_error, wrong,
};
use crate::{
    format::{odf_picture, odf_units::odf_length},
    node::Value,
};
use litchi_odt::body::{Attribute, FrameProperty as P, FrameTarget, FrameUpdate};

static AXES: [(P, P, &str); 2] = [
    (P::X, P::Horizontal, "from-left"),
    (P::Y, P::Vertical, "from-top"),
];
type Mapping = (P, &'static [(&'static str, &'static str)]);
static MAPPINGS: &[Mapping] = &[
    (
        P::Wrap,
        &[
            ("square", "parallel"),
            ("topAndBottom", "none"),
            ("none", "run-through"),
        ],
    ),
    (
        P::HorizontalRel,
        &[
            ("page", "page"),
            ("margin", "page-content"),
            ("column", "paragraph-content"),
            ("character", "char"),
        ],
    ),
    (
        P::VerticalRel,
        &[
            ("page", "page"),
            ("margin", "page-content"),
            ("paragraph", "paragraph"),
            ("line", "line"),
        ],
    ),
    (
        P::Horizontal,
        &[("left", "left"), ("center", "center"), ("right", "right")],
    ),
    (
        P::Vertical,
        &[("top", "top"), ("center", "middle"), ("bottom", "bottom")],
    ),
];

fn floating(frame: LeafNode<'_>) -> bool {
    frame.attribute(Attribute::AnchorType).as_deref() != Some("as-char")
}

#[inline(never)]
pub(in crate::format::odt) fn value(child: LeafNode<'_>, index: usize) -> Option<Value<'_>> {
    let frame = child.parent().filter(|n| n.kind() == LeafKind::Frame)?;
    let prop = |key| frame.frame_property(key);
    let length = |key| super::super::props::length(prop(key).as_deref());
    Some(match index {
        1 => length(P::Width)?,
        2 => length(P::Height)?,
        3 => Value::Text(frame.frame_alt()?),
        4 => Value::Bool(floating(frame)),
        _ if !floating(frame) => return None,
        5..=9 => {
            let (key, map) = MAPPINGS[index - 5];
            let raw = prop(key)?;
            Value::from(map.iter().find(|(_, odf)| *odf == raw)?.0)
        },
        10 | 11 => {
            let (offset, mode, absolute) = AXES[index - 10];
            if prop(mode).is_some_and(|s| s != absolute) {
                return None;
            }
            length(offset)?
        },
        12 => Value::Bool(
            prop(P::Wrap).as_deref() == Some("run-through")
                && prop(P::Layer).as_deref() == Some("background"),
        ),
        13 => Value::from(prop(P::Z)?.parse::<u32>().ok()?),
        _ => return None,
    })
}

#[cold]
fn unsupported(key: &str) -> Error {
    refusal(
        Code::UnsupportedProperty,
        "the requested property cannot be applied to this ODT frame",
    )
    .with_property_wire(key)
}

#[inline(never)]
fn assign(update: &mut FrameUpdate, key: P, value: String) {
    update.properties.push((key, value));
}

#[cold]
#[inline(never)]
fn prepare(
    file: &Odt,
    kind: Kind,
    child: Option<LeafNode<'_>>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<FrameUpdate> {
    let specs = spec::SPEC.elements[kind as usize].props;
    let mut result = FrameUpdate::default();
    let frame = child
        .and_then(LeafNode::parent)
        .filter(|n| n.kind() == LeafKind::Frame);
    let protection = frame.and_then(|n| n.frame_property(P::Protect));
    let mut anchor = frame.map_or(kind == Kind::TextBox, floating);
    let mut seen = 0u32;
    let mut placement = None;
    let mut wrap = None;
    let mut behind = None;
    let mut source = None;
    let mut size = [None, None];
    let mut bytes = 0usize;
    for (key, v) in props.iter() {
        let supplied = key.as_str();
        let name = if supplied.eq_ignore_ascii_case("anchor.x") {
            "hPosition"
        } else if supplied.eq_ignore_ascii_case("anchor.y") {
            "vPosition"
        } else {
            supplied
        };
        let (i, spec) = specs
            .iter()
            .enumerate()
            .find(|(_, s)| s.name.eq_ignore_ascii_case(name))
            .ok_or_else(|| unsupported(supplied))?;
        let i = if kind == Kind::TextBox {
            (i + 1) % 14
        } else {
            i
        };
        let mask = 1 << i;
        if seen & mask != 0 {
            return Err(unsupported(supplied));
        }
        seen |= mask;
        let key = spec.name;
        let val = required(
            coerce(v, spec.ty, key).map_err(|e| e.with_property_wire(supplied))?,
            key,
        )?;
        if protection.as_deref().is_some_and(|s| {
            s.split_ascii_whitespace().any(|word| {
                word == match i {
                    0 | 3 => "content",
                    1 | 2 => "size",
                    _ => "position",
                }
            })
        }) {
            return Err(unsupported(supplied));
        }
        if let Coerced::Text(text) = &val {
            bytes = bytes.saturating_add(text.len());
        }
        if child.is_some() && frame.is_none() && !(kind == Kind::TextBox && i == 0) {
            return Err(unsupported(supplied));
        }
        if (5..=12).contains(&i)
            && let Some(f) = frame
            && let Some(name) = f.style_name()
            && f.body().style_in_family(&name, "graphic").is_none()
        {
            return Err(unsupported(supplied));
        }
        let old = child.and_then(|n| value(n, i));
        if i >= 5 {
            placement = Some(supplied);
        }
        match (i, val) {
            (0, Coerced::Text(text)) if kind == Kind::TextBox => {
                if child.and_then(|n| n.text().ok()).as_deref() != Some(&text) {
                    result.text = Some(text);
                }
            },
            (0, Coerced::Text(src)) => {
                if let Some(path) = src.strip_prefix("odf:Pictures/")
                    && child.is_none()
                {
                    result.existing = Some(format!("Pictures/{path}"));
                } else if child.and_then(|n| n.attribute(Attribute::Href)).as_deref() != Some(&src)
                {
                    source = Some((src, supplied));
                }
            },
            (1 | 2, Coerced::Length(n)) => {
                if n.emu() <= 0 {
                    return Err(wrong(key));
                }
                if !matches!(old, Some(Value::Length(held)) if held == n)
                    || frame.is_some_and(|f| f.relative_extent(i == 1))
                {
                    size[i - 1] = Some(odf_length(n));
                }
            },
            (3, Coerced::Text(alt)) => {
                if !matches!(old, Some(Value::Text(ref s)) if *s == alt) {
                    result.alt = Some(alt);
                }
            },
            (4, Coerced::Bool(b)) => anchor = b,
            (5..=9, Coerced::Text(s)) => {
                let (k, map) = MAPPINGS[i - 5];
                let Some(&(wire, raw)) = map.iter().find(|(wire, _)| wire.eq_ignore_ascii_case(&s))
                else {
                    if super::paragraph::matches_any(
                        &s,
                        match i {
                            5 => "tight through",
                            6 => "leftMargin rightMargin insideMargin outsideMargin",
                            7 => "topMargin bottomMargin insideMargin outsideMargin",
                            _ => "inside outside",
                        },
                    ) {
                        return Err(unsupported(supplied));
                    }
                    return Err(wrong(key));
                };
                if i == 5 {
                    wrap = Some(raw);
                }
                if !matches!(old, Some(Value::Text(ref s)) if s==wire) {
                    assign(&mut result, k, raw.into());
                }
            },
            (10 | 11, Coerced::Length(n)) => {
                if !matches!(old, Some(ref held) if super::paragraph::equal(v,spec.ty,held)?) {
                    let (offset, mode, absolute) = AXES[i - 10];
                    assign(&mut result, offset, odf_length(n));
                    assign(&mut result, mode, absolute.into());
                }
            },
            (12, Coerced::Bool(b)) => behind = Some((b, supplied)),
            (13, Coerced::Int(n)) => {
                let z = u32::try_from(n).map_err(|_| wrong(key))?;
                if !matches!(old, Some(Value::Int(held)) if held == i64::from(z)) {
                    assign(&mut result, P::Z, z.to_string());
                }
            },
            _ => return Err(wrong(key)),
        }
    }
    bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
    if let Some(key) = placement
        && !anchor
    {
        return Err(unsupported(key));
    }
    for (a, b) in [(8, 10), (9, 11)] {
        if seen & (1 << a) != 0 && seen & (1 << b) != 0 {
            return Err(wrong(spec::PICTURE_PROPS[b].name));
        }
    }
    if result.properties.iter().any(|(key, raw)| {
        matches!(key, P::HorizontalRel | P::VerticalRel) && matches!(raw.as_str(), "char" | "line")
    }) {
        assign(&mut result, P::Anchor, "char".into());
    } else if frame.is_none_or(|f| floating(f) != anchor) {
        assign(
            &mut result,
            P::Anchor,
            if anchor { "paragraph" } else { "as-char" }.into(),
        );
    }
    if let Some((b, key)) = behind {
        if b && wrap.is_some_and(|w| w != "run-through") {
            return Err(unsupported(key));
        }
        let layer = if b { "background" } else { "foreground" };
        if b && wrap.is_none()
            && frame.and_then(|f| f.frame_property(P::Wrap)).as_deref() != Some("run-through")
        {
            assign(&mut result, P::Wrap, "run-through".into());
        }
        if (b
            || wrap == Some("run-through")
            || frame.and_then(|f| f.frame_property(P::Wrap)).as_deref() == Some("run-through"))
            && frame
                .and_then(|f| f.frame_property(P::Layer))
                .as_deref()
                .unwrap_or("foreground")
                != layer
        {
            assign(&mut result, P::Layer, layer.into());
        }
    }
    let mut extent = [1_800_000, 900_000];
    if let Some((src, key)) = source {
        let (data, _, pixels) = odf_picture::payload(
            &src,
            limits.max_staged_bytes(),
            litchi_core::FileFormat::Odt,
        )
        .map_err(|e| e.with_property_wire(key))?;
        extent = odf_picture::natural(&data, pixels);
        if child.is_none_or(|c| image_data(file, c).as_deref() != Some(&data)) {
            result.picture = Some(data);
        }
    } else if child.is_none() && kind == Kind::Picture && result.existing.is_none() {
        return Err(super::missing("src", "a picture needs a source"));
    }
    if child.is_none() {
        let [width, height] = size;
        let [_, _, w, h] = odf_picture::geometry([None, None, width, height], extent);
        size = [Some(w), Some(h)];
    }
    for (key, v) in [P::Width, P::Height].into_iter().zip(size) {
        if let Some(raw) = v {
            assign(&mut result, key, raw);
        }
    }
    Ok(result)
}

pub(crate) fn picture_data(node: &Node<'_>) -> Option<Vec<u8>> {
    image_data(node.odt, node.leaf()?)
}
fn image_data(file: &Odt, child: LeafNode<'_>) -> Option<Vec<u8>> {
    if let Some(src) = child.attribute(Attribute::Href) {
        let path = litchi_odf_common::package::resolve_package_path(&src).ok()?;
        if path.starts_with("Pictures/") {
            return file.member(&path).ok()?;
        }
    }
    child.inline_picture()
}

#[cold]
#[inline(never)]
pub(super) fn insert(
    edit: &mut Edit,
    parent: &Node<'_>,
    kind: Kind,
    props: &Props<'_>,
    at: Location,
    ordinal: usize,
    limits: &SemanticLimits,
) -> Result<Path<'static>> {
    let update = prepare(parent.odt, kind, None, props, limits)?;
    let mut path = child_path(parent, Kind::Frame, ordinal);
    path.push(
        Step::new(if kind == Kind::Picture {
            "picture"
        } else {
            "textbox"
        })
        .with(Predicate::Index(Position::new(0))),
    )
    .map_err(|_| refusal(Code::OutOfRange, "frame nesting exceeds the path limit"))?;
    edit.update_frame(FrameTarget::Insert(at), update)
        .map_err(staging_error)?;
    Ok(path)
}

#[cold]
#[inline(never)]
pub(super) fn set(
    file: &Odt,
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<super::Commit> {
    let mut edit = file.body_edit()?;
    bound(LimitKind::Operations, nodes.len(), limits.max_operations())?;
    let mut last_frame = None;
    let mut bytes = 0usize;
    for n in nodes {
        let child = super::leaf(n)?;
        let mut update = prepare(file, n.kind, Some(child), props, limits)?;
        // Alternatives in one frame share geometry, style and description.
        if let Some(parent) = child.parent()
            && last_frame.replace(parent.id()) == Some(parent.id())
        {
            update.properties.clear();
            update.alt = None;
        }
        bytes = bytes
            .saturating_add(update.picture.as_ref().map_or(0, Vec::len))
            .saturating_add(update.text.as_ref().map_or(0, String::len))
            .saturating_add(update.alt.as_ref().map_or(0, String::len));
        bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
        if !update.properties.is_empty()
            || update.text.is_some()
            || update.picture.is_some()
            || update.alt.is_some()
        {
            edit.update_frame(FrameTarget::Existing(child.id()), update)
                .map_err(staging_error)?;
        }
    }
    super::finish(file, edit, nodes.len(), limits)
}

#[cold]
#[inline(never)]
pub(super) fn add(
    file: &Odt,
    path: &super::PathArg<'_>,
    kind: Kind,
    node: &super::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(super::Commit, Path<'static>)> {
    let parent = super::body_node(
        file,
        match node.placement() {
            Some(super::Placement::Into(at, _)) => at,
            _ => path,
        },
    )?;
    let target = super::leaf(&parent)?;
    if !litchi_odt::body::admits(target.kind(), LeafKind::Frame) {
        return Err(refusal(
            Code::UnsupportedType,
            "add a picture or text box to an ODT paragraph",
        ));
    }
    let (placement, ordinal) =
        super::placement_in(file, &parent, Kind::Frame, node.placement(), None)?;
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = file.body_edit()?;
    let path = insert(
        &mut edit,
        &parent,
        kind,
        node.props(),
        Location::new(target.id(), placement),
        ordinal,
        limits,
    )?;
    Ok((super::finish(file, edit, 1, limits)?, path))
}
