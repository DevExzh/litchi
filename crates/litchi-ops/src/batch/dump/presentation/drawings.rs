//! Replay siblings in paint order. Connections use the target's replay
//! path because its native drawing ID is allocated by the new deck.
use super::{Command, ElementKind, Node, Omissions, Out, Props, Result, children};
use crate::Key;
use crate::format::group_space::{self, GroupSpace};
use litchi_pptx::shape::Bounds;
use std::collections::HashMap;

// Connectors may be horizontal or vertical. A picture, shape or group
// with a zero extent would be refused by its add command.
pub(super) fn has_frame(node: &Node<'_>) -> bool {
    node.kind() == ElementKind::Connector
        || super::frame(node)
            .and_then(|frame| frame.bounds())
            .is_some_and(|b| b.width() > 0 && b.height() > 0)
}

// A placeholder text replacement cannot also change its frame. Keep
// the replayable text and report precisely which local overrides it loses.
pub(super) fn placeholder_frame(out: &mut Out, node: &Node<'_>, props: &mut Props<'_>) {
    props.retain(&mut |key, _| {
        let (key, what) = match key {
            "margin" => ("margin", "margins"),
            "valign" => ("valign", "vertical anchor"),
            _ => return true,
        };
        super::warn(
            out,
            litchi_core::FileFormat::Pptx,
            Some(key),
            format!(
                "dump omitted the {what} of the placeholder at {}",
                node.positional_path()
            ),
        );
        false
    });
}

#[derive(Default)]
pub(super) struct Siblings {
    connectors: usize,
    groups: usize,
    base_groups: usize,
    refit: Vec<(usize, Bounds)>,
    address: String,
    ids: HashMap<u32, String>,
    ends: Vec<(usize, [u32; 4], String)>,
    pub(super) connected: bool,
}

pub(super) fn place(out: &mut Out, order: Option<i64>) {
    if let Some(order) = order
        && let Some(props) = out
            .items
            .iter_mut()
            .rev()
            .find(|i| i.kind.is_some())
            .and_then(|i| i.props.as_mut())
    {
        props.push(Key::wire("zorder"), order);
    }
}

impl Siblings {
    pub(super) fn drawings(&self) -> usize {
        self.groups + self.connectors
    }

    pub(super) fn placeholders(&mut self, targets: &[(u32, usize, usize)]) {
        if self.connected {
            for &(id, slot, _) in targets {
                self.ids.insert(id, format!("shape[{slot}]"));
            }
        }
    }

    pub(super) fn record(&mut self, node: &Node<'_>, index: usize) {
        if self.connected
            && let Some(id) = super::shape_id(node)
        {
            self.ids.insert(id, format!("{}[{index}]", node.kind()));
        }
    }

    pub(super) fn connector(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        path: &str,
        loss: &mut Omissions,
    ) -> Result<()> {
        let mut props = super::shape_props(
            out,
            loss,
            node,
            ElementKind::Connector,
            Command::Add,
            &["zorder"],
        )?;
        // The line writer accepts RGB. An unstyled connector already
        // has the theme's text colour.
        props.retain(&mut |key, value| {
            if key == "color"
                && let Some(color) = value.as_text()
                && !color.starts_with('#')
                && color != "none"
            {
                if color != "text1" {
                    loss.note(node, "line color");
                }
                return false;
            }
            true
        });
        if let Some(frame) = super::frame(node) {
            let preset = props.get(Key::wire("shape")).and_then(|v| v.as_text());
            if reroutes(preset, frame) {
                loss.note(node, "path of the line");
            }
            // A connector has no writable click property. Inspect its own
            // non-visual tag, including a relationship-free slide action.
            if !matches!(litchi_pptx::hyperlinks::Click::of_shape(frame), Ok(None)) {
                loss.note(node, "click action");
            }
        }
        loss.frame(
            node,
            &mut props,
            "",
            format_args!("{path}/connector[{}]", self.connectors + 1),
        );
        let mut ends = [0; 4];
        for prop in node.view().format()? {
            if let Some(i) = ["startShape", "startIdx", "endShape", "endIdx"]
                .iter()
                .position(|n| *n == prop.key())
            {
                ends[i] = prop.to_string().parse().unwrap_or_default();
            }
        }
        out.add(path, ElementKind::Connector, props);
        self.connectors += 1;
        if ends[0] != 0 || ends[2] != 0 {
            self.ends
                .push((self.connectors, ends, node.positional_path().to_string()));
        }
        Ok(())
    }

    pub(super) fn attach(&mut self, out: &mut Out, path: &str, loss: &mut Omissions) {
        for (index, ends, original) in &self.ends {
            let mut detached = false;
            let mut props = Props::new();
            for (i, reference, site) in [(0, "from", "fromIdx"), (2, "to", "toIdx")] {
                let id = ends[i];
                if id == 0 {
                    continue;
                }
                let Some(target) = self.ids.get(&id) else {
                    detached = true;
                    continue;
                };
                if i == 2 && id == ends[0] {
                    detached = true;
                    continue;
                }
                props.push(Key::wire(reference), format!("{path}/{target}"));
                props.push(Key::wire(site), i64::from(ends[i + 1]));
            }
            if detached {
                loss.record(ElementKind::Connector, "connections", original);
            }
            out.set(&format!("{path}/connector[{index}]"), props);
        }
    }

    // A group takes the position of its last member. Build a nested group
    // while its members still have ordinary slide paths.
    pub(super) fn group(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        path: &str,
        shapes: usize,
        other: usize,
        loss: &mut Omissions,
    ) -> Result<bool> {
        let prefix = if self.address.is_empty() {
            path
        } else {
            &self.address
        };
        let mut inner = Self {
            address: format!("{prefix}/group[{}]", self.groups - self.base_groups + 1),
            base_groups: self.groups,
            connectors: self.connectors,
            groups: self.groups,
            connected: true,
            ..Self::default()
        };
        let first = other + self.groups + self.connectors + 1;
        let mut count = shapes;
        let mut members = String::new();
        let mut retained = Vec::new();
        for child in children(node) {
            if let Some(child) = loss.visible(child?)? {
                // The group writer cannot add a zoom or its picture fallback.
                // Keep the other members in their original relative order.
                let handle = child.as_pptx().and_then(|s| s.shape());
                if handle.is_some_and(|h| h.model3d().is_some()) {
                    loss.record(
                        ElementKind::Model3d,
                        "3D model inside a group",
                        &child.positional_path().to_string(),
                    );
                    continue;
                }
                if handle.is_some_and(|h| h.zoom().is_some()) {
                    loss.record(
                        ElementKind::Zoom,
                        "zoom inside a group",
                        &child.positional_path().to_string(),
                    );
                    if child.kind() == ElementKind::Picture {
                        continue;
                    }
                }
                retained.push(child);
            }
        }
        // A frame the replay cannot build inside a group need not take
        // its siblings with it. Count only the drawings actually emitted.
        let supported = |child: &Node<'_>| {
            matches!(
                child.kind(),
                ElementKind::Shape | ElementKind::Connector | ElementKind::Group
            )
        };
        if retained.iter().filter(|c| supported(c)).take(2).count() < 2 {
            return Ok(false);
        }
        retained.retain(|child| {
            if supported(child) {
                true
            } else {
                loss.note(child, "drawing inside a group");
                false
            }
        });
        for (n, child) in retained.iter().enumerate() {
            if !has_frame(child) {
                return Ok(false);
            }
            match child.kind() {
                ElementKind::Shape => {
                    count += 1;
                    inner.record(child, count);
                    super::add_shape(
                        out,
                        loss,
                        child,
                        path,
                        count,
                        None,
                        (&inner.address, count - shapes),
                    )?;
                },
                ElementKind::Connector => inner.connector(out, child, path, loss)?,
                ElementKind::Group => {
                    if !inner.group(out, child, path, count, other + count - shapes, loss)? {
                        return Ok(false);
                    }
                },
                _ => return Ok(false),
            }
            if n > 0 {
                members.push(',');
            }
            members.push_str(&(first + n).to_string());
        }
        inner.attach(out, path, loss);
        let Some(frame) = super::frame(node) else {
            return Ok(false);
        };
        let mut props = super::shape_props(
            out,
            loss,
            node,
            ElementKind::Group,
            Command::Add,
            &["zorder"],
        )?;
        let mut space = GroupSpace::IDENTITY;
        if let Some((bounds, local)) =
            frame.regrouped_bounds(&mut retained.iter().filter_map(super::frame))
            && bounds.width() > 0
            && bounds.height() > 0
            && let Some(mut outer) = frame.bounds()
        {
            if bounds != outer {
                loss.note(node, "normalized child transform");
                if self.address.is_empty() {
                    outer = bounds;
                    props.retain(&mut |key, _| !matches!(key, "x" | "y" | "width" | "height"));
                    placement(&mut props, bounds, GroupSpace::IDENTITY);
                } else {
                    // Form the parent around the authored frames first. A
                    // refitted child must not resize the parent's child space.
                    self.refit
                        .push((self.groups - self.base_groups + 1, bounds));
                }
            }
            space = GroupSpace::of_group(coords(outer), coords(local));
        } else {
            loss.note(node, "unrepresentable child transform");
        }
        loss.frame(node, &mut props, "", format_args!("{}", inner.address));
        props.push(Key::wire("shapes"), members);
        out.add(path, ElementKind::Group, props);
        self.groups += 1;
        for (index, bounds) in inner.refit {
            let mut props = Props::new();
            placement(&mut props, bounds, space);
            out.set(
                &format!("{path}/group[{}]/group[{index}]", self.groups),
                props,
            );
        }
        self.record(node, self.groups);
        Ok(true)
    }
}

/// Whether the writer gives a connector other bends. It has no form with a
/// single bend, and places the bends of the others halfway.
fn reroutes(preset: Option<&str>, frame: litchi_pptx::shape::Shape<'_>) -> bool {
    use litchi_pptx::shape::appearance::{Appearance, Attribute};
    let bends = match preset {
        Some("line" | "straightConnector1") => return false,
        Some(name) => name.starts_with(['b', 'c']) && !name.ends_with('2'),
        None => false,
    };
    let moved = |attribute: &Attribute| {
        matches!(attribute, Attribute::Adjustments(guides)
            if guides.iter().any(|(_, formula)| formula.trim() != "val 50000"))
    };
    !bends || Appearance::of_shape(frame).is_ok_and(|look| look.attributes.iter().any(moved))
}

fn coords(b: Bounds) -> [i64; 4] {
    [b.x(), b.y(), b.width(), b.height()]
}

fn placement(props: &mut Props<'static>, bounds: Bounds, space: GroupSpace) {
    for (key, value) in ["x", "y", "width", "height"]
        .into_iter()
        .zip(space.map_box(coords(bounds)))
    {
        props.push(Key::wire(key), format!("{}emu", group_space::round(value)));
    }
}

pub(super) struct Loss {
    kind: ElementKind,
    reason: &'static str,
    first: String,
    count: usize,
}

impl Omissions {
    // Read only the indexed cNvPr tag. A hidden descendant does not hide
    // its enclosing group, and a title is distinct from a description.
    pub(super) fn visible<'f>(&mut self, mut node: Node<'f>) -> Result<Option<Node<'f>>> {
        loop {
            let Some(shape) = node.as_pptx().and_then(|n| n.shape()) else {
                return Ok(Some(node));
            };
            let view = shape.view();
            let identity = view.non_visual().ok();
            if identity
                .as_ref()
                .is_none_or(|info| info.hidden() == Some(true))
            {
                self.note(
                    &node,
                    if node.kind() == ElementKind::Picture {
                        "hidden picture"
                    } else {
                        "hidden"
                    },
                );
                return Ok(None);
            }
            if identity
                .as_ref()
                .and_then(|v| v.title())
                .is_some_and(|s| !s.is_empty())
                && node.kind() != ElementKind::Table
            {
                self.note(&node, "accessibility title");
            }
            drop(identity);
            // A sole visible member of an identity group can stay in place
            // without its wrapper. Other groups still need two drawings.
            if node.kind() != ElementKind::Group
                || !view
                    .xml()
                    .is_ok_and(|xml| xml.windows(6).any(|s| s == b"hidden"))
                || !view.transform().ok().flatten().is_some_and(|t| {
                    t.rotation().value() == 0
                        && !t.flip_horizontal()
                        && !t.flip_vertical()
                        && t.offset() == t.child_offset()
                        && t.extent() == t.child_extent()
                })
            {
                return Ok(Some(node));
            }
            let mut kept = None;
            let mut removed = Vec::new();
            for member in children(&node) {
                let member = member?;
                if super::frame(&member)
                    .is_some_and(|frame| matches!(frame.hidden(), Ok(Some(true))))
                {
                    removed.push(member);
                } else if kept.replace(member).is_some() {
                    return Ok(Some(node));
                }
            }
            let Some(only) = kept else {
                return Ok(Some(node));
            };
            for member in removed {
                self.note(&member, "hidden");
            }
            self.note(&node, "single visible member");
            node = only;
        }
    }
}

impl Omissions {
    pub(super) fn note(&mut self, node: &Node<'_>, reason: &'static str) {
        self.record(node.kind(), reason, &node.positional_path().to_string());
    }

    pub(super) fn record(&mut self, kind: ElementKind, reason: &'static str, path: &str) {
        if let Some(loss) = self
            .losses
            .iter_mut()
            .find(|l| l.kind == kind && l.reason == reason)
        {
            loss.count += 1;
        } else {
            self.losses.push(Loss {
                kind,
                reason,
                first: path.to_owned(),
                count: 1,
            });
        }
    }
}

impl Loss {
    pub(super) fn warn(&self, out: &mut Out) {
        let Self {
            kind,
            reason,
            first,
            count,
        } = self;
        let plural = if *count == 1 { "" } else { "s" };
        out.warnings.push(
            super::Error::new(
                super::Code::UnsupportedProperty,
                format!(
                    "dump omitted content from {count} {kind}{plural} ({reason}), first at {first}"
                ),
            )
            .with_property_wire(if *reason == "unsupported shape geometry" {
                "geometry"
            } else {
                kind.as_str()
            }),
        );
    }
}

// Inspect only picture markup. Resolve a payload after visibility has
// been established, and only for images that can be replayed.
pub(super) fn picture(
    node: &Node<'_>,
    props: &mut Props<'static>,
    loss: &mut Omissions,
) -> Option<bool> {
    use quick_xml::events::Event;
    let shape = super::frame(node)?;
    let mut reader = quick_xml::Reader::from_reader(shape.xml().ok()?);
    let (mut media, mut svg, mut effects) = (false, false, false);
    let mut blip = false;
    let (mut mask, mut outline) = (false, false);
    loop {
        let event = reader.read_event().ok()?;
        let open = matches!(event, Event::Start(_));
        let tag = match event {
            Event::Start(t) | Event::Empty(t) => t,
            Event::End(t) if t.local_name().as_ref() == b"blip" => {
                blip = false;
                continue;
            },
            Event::Eof => break,
            _ => continue,
        };
        match tag.local_name().as_ref() {
            b"audioFile" | b"videoFile" | b"wavAudioFile" | b"audioCd" | b"quickTimeFile"
            | b"media" => media = true,
            b"svgBlip" => svg = true,
            b"prstGeom" => {
                mask |= tag
                    .try_get_attribute("prst")
                    .ok()
                    .flatten()
                    .is_none_or(|v| v.value.as_ref() != b"rect")
            },
            b"custGeom" | b"gd" => mask = true,
            b"ln" | b"lnRef" => outline = true,
            b"blip" => blip = open,
            b"extLst" | b"ext" | b"useLocalDpi" => {},
            b"alphaModFix" => effects |= props.get(Key::wire("opacity")).is_none(),
            b"lum" => {
                effects |= props.get(Key::wire("brightness")).is_none()
                    && props.get(Key::wire("contrast")).is_none()
            },
            b"outerShdw" => effects |= props.get(Key::wire("shadow")).is_none(),
            b"glow" => effects |= props.get(Key::wire("glow")).is_none(),
            b"reflection" | b"softEdge" | b"blur" | b"innerShdw" | b"prstShdw" => effects = true,
            _ => effects |= blip,
        }
    }
    if mask {
        loss.note(node, "picture geometry");
    }
    if outline {
        loss.note(node, "picture outline");
    }
    if media {
        loss.note(node, "media");
        if props.get(Key::wire("link")).and_then(|v| v.as_text()) == Some("ppaction://media") {
            props.retain(&mut |k, _| !matches!(k, "link" | "tooltip"));
        }
    }
    if effects {
        loss.note(node, "unsupported effects");
    }
    Some(svg)
}
