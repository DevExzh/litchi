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
use litchi_odt::body::{Attribute, FrameProperty as P, FrameStyle, FrameTarget, FrameUpdate};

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
pub(in crate::format::odt) fn value<'a>(
    child: LeafNode<'a>,
    style: &FrameStyle<'a>,
    index: usize,
) -> Option<Value<'a>> {
    let frame = child.parent().filter(|n| n.kind() == LeafKind::Frame)?;
    let prop = |key: P| {
        if key as u8 >= P::Wrap as u8 {
            style.get(key)
        } else {
            frame.frame_property(key)
        }
    };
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

/// The properties with which `add` puts this frame at its place in its size,
/// and whether formatting without a property remains. `None` for a frame that
/// would come back in another place, size or structure. The properties share
/// one lookup of the style.
pub(crate) fn dump_format<'a>(node: &Node<'a>) -> Option<(crate::node::Format<'a>, bool)> {
    let child = node.leaf()?;
    let frame = child.parent()?;
    if frame.needs_frame_context()
        || (node.kind == Kind::TextBox && !child.plain_box())
        || frame.relative_extent(true)
        || frame.relative_extent(false)
    {
        return None;
    }
    let style = frame.frame_style();
    if style.missing {
        return None;
    }
    // The standard text frame has a border and padding, so a value without
    // effect on another box is a difference as well.
    let mut partial = if node.kind == Kind::TextBox {
        !style.standard
    } else {
        style.extra
    } || style.get(P::Protect).is_some_and(|p| p != "none");
    let inline = match frame.attribute(Attribute::AnchorType).as_deref() {
        Some("as-char") => true,
        Some("page" | "frame") => return None,
        Some("char") => {
            partial = true;
            false
        },
        _ => false,
    };
    for (key, map) in MAPPINGS {
        let raw = style.get(*key);
        if inline {
            // Only the position on the line counts, and the baseline is its default.
            partial |= match key {
                P::Vertical => raw.is_some_and(|s| s != "top"),
                P::VerticalRel => raw.is_some_and(|s| s != "baseline"),
                _ => false,
            };
        } else if *key == P::HorizontalRel && raw.as_deref() == Some("paragraph") {
            // The default of a picture. A text box starts at the text of the
            // paragraph, which differs where the paragraph has an indent.
            partial |= node.kind == Kind::TextBox;
        } else if let Some(raw) = raw
            && !(map.iter().any(|(_, odf)| *odf == raw)
                || AXES
                    .iter()
                    .any(|(_, k, absolute)| k == key && *absolute == raw))
        {
            return None;
        }
    }
    let props = spec::SPEC.elements[node.kind as usize].props;
    let source = super::super::Props::Drawing(child, Box::new(style));
    let format = crate::node::Format::new(props, crate::node::Source::Odt(source));
    Some((format.without(&["text"]), partial))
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
fn assign(update: &mut FrameUpdate, key: P, value: &str) {
    update.properties.push((key, value.to_owned()));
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
    let normalized = crate::batch::inline_text_props(props);
    let props = normalized.as_ref();
    let specs = spec::SPEC.elements[kind as usize].props;
    let mut result = FrameUpdate::default();
    let frame = child
        .and_then(LeafNode::parent)
        .filter(|n| n.kind() == LeafKind::Frame);
    let style = if kind == Kind::TextBox
        && props.len() == 1
        && props.iter().any(|(k, _)| k.eq_ignore_ascii_case("text"))
    {
        FrameStyle::default()
    } else {
        frame.map(LeafNode::frame_style).unwrap_or_default()
    };
    let protection = style.get(P::Protect);
    let mut anchor = frame.map_or(kind == Kind::TextBox, floating);
    let mut seen = 0u32;
    let mut placement = None;
    let mut wrap = None;
    let mut behind = None;
    let mut alias_layer = None;
    let mut source = None;
    let mut size = [None, None];
    let mut offsets = [None; 2];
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
        if let Coerced::Text(text) = &val {
            bytes = bytes.saturating_add(text.len());
        }
        if child.is_some() && frame.is_none() && !(kind == Kind::TextBox && i == 0) {
            return Err(unsupported(supplied));
        }
        let old = child.and_then(|n| value(n, &style, i));
        let equal = match (&old, &val) {
            (Some(held @ Value::Length(_)), _) if matches!(i, 10 | 11) => {
                super::paragraph::equal(v, spec.ty, held)?
            },
            (Some(Value::Length(held)), Coerced::Length(n)) => held == n,
            (Some(Value::Bool(held)), Coerced::Bool(b)) => held == b,
            (Some(Value::Text(held)), Coerced::Text(s)) => {
                held.as_ref() == s || (5..=9).contains(&i) && held.eq_ignore_ascii_case(s)
            },
            (Some(Value::Int(held)), Coerced::Int(n)) => held == n,
            (_, Coerced::Text(src)) if i == 0 && kind == Kind::Picture => {
                child.and_then(|c| c.attribute(Attribute::Href)).as_deref() == Some(src)
            },
            _ => false,
        };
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
                } else if !equal {
                    source = Some((src, supplied));
                }
            },
            (1 | 2, Coerced::Length(n)) => {
                if !equal && n.emu() <= 0 {
                    return Err(wrong(key));
                }
                if !equal || frame.is_some_and(|f| f.relative_extent(i == 1)) {
                    size[i - 1] = Some(odf_length(n));
                }
            },
            (3, Coerced::Text(alt)) => {
                if !equal {
                    result.alt = Some(alt);
                }
            },
            (4, Coerced::Bool(b)) => anchor = b,
            (5..=9, Coerced::Text(s)) => {
                let s = if i == 5 && kind == Kind::TextBox {
                    if super::paragraph::matches_any(&s, "behind front infront") {
                        alias_layer = Some((s.eq_ignore_ascii_case("behind"), supplied));
                        "none"
                    } else if s.eq_ignore_ascii_case("topbottom") {
                        "topAndBottom"
                    } else {
                        &s
                    }
                } else {
                    &s
                };
                let (k, map) = MAPPINGS[i - 5];
                let Some(&(_, raw)) = map.iter().find(|(wire, _)| wire.eq_ignore_ascii_case(s))
                else {
                    if super::paragraph::matches_any(
                        s,
                        match i {
                            5 => "tight through",
                            6 => "leftMargin rightMargin insideMargin outsideMargin",
                            7 => "topMargin bottomMargin insideMargin outsideMargin",
                            _ => "inside outside",
                        },
                    ) {
                        return Err(unsupported(supplied));
                    }
                    return Err(refusal(
                        Code::InvalidValue,
                        "invalid ODT wrapping, alignment or reference area",
                    )
                    .with_property_wire(supplied));
                };
                if i == 5 {
                    wrap = Some(raw);
                }
                if style.get(k).as_deref() != Some(raw) {
                    assign(&mut result, k, raw);
                }
            },
            (10 | 11, Coerced::Length(n)) => {
                offsets[i - 10] = Some(supplied);
                if !equal {
                    let (offset, mode, absolute) = AXES[i - 10];
                    assign(&mut result, offset, &odf_length(n));
                    assign(&mut result, mode, absolute);
                }
            },
            (12, Coerced::Bool(b)) => behind = Some((b, supplied)),
            (13, Coerced::Int(n)) => {
                let z = u32::try_from(n).map_err(|_| wrong(key))?;
                if !equal {
                    assign(&mut result, P::Z, &z.to_string());
                }
            },
            _ => return Err(wrong(key)),
        }
        if !(equal || kind == Kind::TextBox && i == 0)
            && protection.as_deref().is_some_and(|s| {
                s.split_ascii_whitespace().any(|word| {
                    word == match i {
                        0 | 3 => "content",
                        1 | 2 => "size",
                        _ => "position",
                    }
                })
            })
        {
            return Err(unsupported(supplied));
        }
        if !equal
            && (5..=12).contains(&i)
            && (style.missing || file.is_flat() && !file.body()?.has_automatic_styles())
        {
            return Err(unsupported(supplied));
        }
    }
    bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
    if let Some(key) = placement
        && !anchor
    {
        return Err(refusal(
            Code::UnsupportedProperty,
            "frame placement requires anchor=true",
        )
        .with_property_wire(key));
    }
    for (axis, offset) in offsets.into_iter().enumerate() {
        // An alignment and an offset set the same position.
        if let Some(key) = offset.filter(|_| seen & (1 << (8 + axis)) != 0) {
            return Err(unsupported(key));
        }
    }
    if result.properties.iter().any(|(key, raw)| {
        matches!(key, P::HorizontalRel | P::VerticalRel) && matches!(raw.as_str(), "char" | "line")
    }) {
        assign(&mut result, P::Anchor, "char");
    } else if frame.is_none_or(|f| floating(f) != anchor) {
        assign(
            &mut result,
            P::Anchor,
            if anchor { "paragraph" } else { "as-char" },
        );
    }
    if let Some((alias, key)) = alias_layer
        && behind.is_some_and(|(value, _)| value != alias)
    {
        return Err(unsupported(key));
    }
    if let Some((b, key)) = behind.or(alias_layer) {
        if b && wrap.is_some_and(|w| w != "run-through") {
            return Err(unsupported(key));
        }
        let layer = if b { "background" } else { "foreground" };
        if b && wrap.is_none() && style.get(P::Wrap).as_deref() != Some("run-through") {
            assign(&mut result, P::Wrap, "run-through");
        }
        if (b
            || wrap == Some("run-through")
            || style.get(P::Wrap).as_deref() == Some("run-through"))
            && style.get(P::Layer).as_deref().unwrap_or("foreground") != layer
        {
            assign(&mut result, P::Layer, layer);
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
            assign(&mut result, key, &raw);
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

pub(super) fn bytes(update: &FrameUpdate) -> usize {
    update.picture.as_ref().map_or(0, Vec::len)
        + update.alt.as_ref().map_or(0, String::len)
        + update
            .properties
            .iter()
            .map(|(_, v)| v.len())
            .sum::<usize>()
}

// Plan against the whole frame, since the alternatives in it have one
// position, style and description. Only their payloads are independent.
#[inline(never)]
pub(super) fn plan(
    node: &Node<'_>,
    child: LeafNode<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
    shared: bool,
) -> Result<super::BodyPlan> {
    let mut update = prepare(node.odt, node.kind, Some(child), props, limits)?;
    if shared {
        update.properties.clear();
        update.alt = None;
    }
    let text = update.text.take();
    let wire_name = if text.is_some() {
        props
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case("text"))
            .map(|(k, _)| k.as_str().into())
    } else {
        None
    };
    let frame = (!update.properties.is_empty() || update.alt.is_some() || update.picture.is_some())
        .then(|| Box::new(update));
    Ok(super::BodyPlan {
        id: child.id(),
        range: child.parent().unwrap_or(child).range(),
        staged: super::Staged {
            text,
            wire_name,
            frame,
            ..Default::default()
        },
    })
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
    let mut staged_bytes = 0usize;
    for node in nodes {
        let child = super::leaf(node)?;
        let shared = child
            .parent()
            .is_some_and(|parent| last_frame.replace(parent.id()) == Some(parent.id()));
        let mut planned = plan(node, child, props, limits, shared)?;
        staged_bytes = staged_bytes.saturating_add(planned.staged_bytes());
        bound(
            LimitKind::StagedBytes,
            staged_bytes,
            limits.max_staged_bytes(),
        )?;
        planned.stage(&mut edit)?;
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

impl Node<'_> {
    pub(crate) fn content(&self) -> Result<Option<crate::extract::Content>> {
        if let Some(super::super::node::Part::Object(i)) = self.part() {
            return self.object_content(i);
        }
        let Some(child) = self.leaf() else {
            return Ok(None);
        };
        let source = child.attribute(Attribute::Href);
        let bytes = if let Some(href) = source.as_deref()
            && let Ok(path) = litchi_odf_common::package::resolve_package_path(href)
        {
            self.odt.member(&path)?
        } else {
            child.inline_picture()
        };
        Ok(bytes.map(|b| crate::extract::Content::new(b, source.as_deref())))
    }
}
