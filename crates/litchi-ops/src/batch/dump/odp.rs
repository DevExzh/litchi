//! Replay top-level ODP drawings. Shape references must point at the new
//! slide's positions, since its XML identifiers are allocated on attachment.
mod content;
mod fallback;
mod pictures;
pub(super) mod replay;
mod stack;
use super::{Code, ElementKind, Error, Out, Props, Result};
use crate::{
    Key, PropValue,
    format::odp::{Node, connector, placement},
    node::Value,
    value::{Length, compare::DIMENSION_TOLERANCE},
};
use fallback::Fallback;
use litchi_odp::scene::{FrameContent, Object, ObjectKind, parts::ConnectorRouting};
use std::collections::HashMap;

#[inline(never)]
fn put(props: &mut Props<'static>, key: &'static str, value: PropValue<'static>) {
    props.push(Key::canonical(key), value);
}

fn note_omissions(lost: &mut [bool; 7], effects: [bool; 5]) {
    let [dash, head, tail, shadow, opacity] = effects;
    lost[0] |= dash;
    lost[1] |= head || tail;
    lost[2] |= shadow;
    lost[3] |= opacity;
}

fn is_connector(object: &Object) -> bool {
    matches!(object.kind(), ObjectKind::Line | ObjectKind::Connector)
}

// Only emitted boxes can be attachment targets. IDs index the compact
// list of rectangles, independently of the slide's original drawing order.
#[derive(Default)]
struct Targets<'a> {
    ids: HashMap<&'a str, usize>,
    boxes: Vec<(usize, [i64; 4])>,
}

impl<'a> Targets<'a> {
    fn insert(&mut self, id: &'a str, ordinal: usize, rect: [i64; 4]) {
        self.ids.insert(id, self.boxes.len());
        self.boxes.push((ordinal, rect));
    }

    #[inline(never)]
    fn resolve(
        &self,
        id: &str,
        route: &ConnectorRouting,
        end: usize,
        coords: &[i64; 4],
    ) -> Option<(usize, Option<[i64; 2]>)> {
        let (ordinal, rect) = self.boxes[*self.ids.get(id)?];
        let point = match route.sites[end] {
            Some(i) => Some(*connector::glue_points(rect).get(i as usize)?),
            None if route.targets[1 - end].is_none() => automatic_end(rect, coords, end),
            None => None,
        };
        Some((ordinal, point))
    }
}

// The corners of the box before its turn.
fn turned_box(object: &Object, picture: bool) -> Option<[i64; 4]> {
    if !object.children().is_empty()
        || object.table().is_some()
        || !picture && object.href().is_some()
    {
        return None;
    }
    let [x, y] = placement::turned_position(object)?.map(Length::emu);
    let [w, h] = [object.width()?, object.height()?].map(|s| Length::parse(s).ok());
    Some([x, y, x.checked_add(w?.emu())?, y.checked_add(h?.emu())?])
}

// Moving a shape leaves the old SVG coordinates in place. For one
// automatic attachment, keep the free end and use a current site to
// orient the replay box only when the stored attachment is stale.
fn automatic_end(rect: [i64; 4], coords: &[i64; 4], end: usize) -> Option<[i64; 2]> {
    if rect[0] >= rect[2] || rect[1] >= rect[3] {
        return None;
    }
    let sites = connector::glue_points(rect);
    let attached = 2 * end;
    let free = 2 - attached;
    let close = |a: i64, b: i64| i128::from(a.abs_diff(b)) <= DIMENSION_TOLERANCE;
    if sites
        .iter()
        .any(|&[x, y]| close(x, coords[attached]) && close(y, coords[attached + 1]))
    {
        return None;
    }
    sites.into_iter().min_by_key(|[x, y]| {
        x.abs_diff(coords[free])
            .saturating_add(y.abs_diff(coords[free + 1]))
    })
}

#[inline(never)]
fn put_end(props: &mut Props<'static>, index: usize, target: usize, site: Option<u32>) {
    put(props, ["from", "to"][index], target.to_string().into());
    if let Some(site) = site {
        put(
            props,
            ["fromIdx", "toIdx"][index],
            PropValue::Int(i64::from(connector::reverse(site))),
        );
    }
}

pub(super) fn presentation(out: &mut Out, root: &Node<'_>) -> Result<()> {
    replay::presentation(out, root)
}

fn project(
    out: &mut Out,
    root: &Node<'_>,
    mut fallback: Option<&mut Fallback>,
    content: &mut content::Content,
    extend: bool,
) -> Result<()> {
    let base = fallback.is_some();
    let file = root.file();
    file.check_source()?;
    let scene = root.scene();
    if scene.pages().is_empty() {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "replaying an empty ODP deck retains the template slide",
        ));
        return file.check_source();
    }
    let xml = file.content_xml()?;
    let mut pictures = if content.only_sizes {
        pictures::Pictures::sizes()
    } else {
        pictures::Pictures::default()
    };
    let mut names = std::collections::HashSet::new();
    // One overflow item proves the full list cannot fit. It is discarded
    // together with the rest of that projection before building the fallback.
    let limit = crate::transaction::SemanticLimits::default().max_operations();
    let decorations = connector::Decorations::default();
    let has_styles = memchr::memmem::find(xml.as_bytes(), b":style-name").is_some();
    let mut paint_flags = None;
    let transitions = memchr::memmem::find(xml.as_bytes(), b":transition-style").is_some()
        || memchr::memmem::find(xml.as_bytes(), b":type=").is_some();
    for (index, page) in scene.pages().iter().enumerate() {
        if out.items.len() > limit {
            return file.check_source();
        }
        let path = format!("/slide[{}]", index + 1);
        let mut lost = [false; 7];
        let mut styled_text = false;
        let mut styled_shape = false;
        let mut lost_fill = false;
        let mut last_style = None;
        let mut paint = Props::new();
        let mut omitted = page.style_name().is_some();
        let mut placeholders = false;
        let mut missing = Missing::default();
        let mut picture_text = false;
        let mut lost_crop = false;
        let role_start = content.items.len();
        let label_start = content.labels.len();
        let mut lost_labels = false;
        let mut inherited = false;
        let mut props = Props::new();
        if let Some(name) = page
            .name()
            .filter(|s| !s.is_empty() && names.insert((*s).to_owned()))
        {
            if index != 0 || name != "page1" {
                put(&mut props, "name", name.to_owned().into());
            }
        } else {
            let mut name = format!("Slide {}", index + 1);
            while names.contains(name.as_str()) {
                name.push('_');
            }
            names.insert(name.clone());
            put(&mut props, "name", name.into());
            omitted = true;
        }
        if let Some(plan) = &mut fallback
            && !plan.admit(out, &props, true)
        {
            break;
        }
        if index == 0 {
            out.set(&path, props)
        } else {
            out.add("/", ElementKind::Slide, props)
        }
        let mut targets = Targets::default();
        let mut stack = stack::Stack::new(scene, xml, page.objects(), base, extend, &path, content);
        let group_labels = content.labels.len() - label_start;
        if let Some(plan) = &fallback
            && stack.fit_groups(limit.saturating_sub(out.items.len() + plan.additions.len()))
        {
            fallback::warn_groups(out, index);
        }
        let mut runs = [0usize; 2];
        let mut group_start = None;
        if base {
            // Required objects are emitted in source order within each kind.
            // Optional groups follow all required boxes and connectors.
            let mut previous = 0;
            for object in page.objects() {
                let kind = match object.kind() {
                    ObjectKind::Group => 2,
                    ObjectKind::Line | ObjectKind::Connector => 1,
                    _ => 0,
                };
                if object.z_index().is_some() || kind < previous {
                    warn(out, "stacking order beyond replay limits", &path);
                    break;
                }
                previous = kind;
            }
        }
        let len = stack.leaves.len();
        let mut prefix = vec![0usize; len + 1];
        let mut late = Vec::new();
        let mut number = 0;
        let mut connectors = 0;
        let mut moves = Vec::new();
        for step in 0..len * 2 {
            let i = if step < len {
                step
            } else if let Some(&slot) = late.get(step - len) {
                slot
            } else {
                break;
            };
            let (object, owner) = stack.leaves[i];
            let grouped = owner != 0;
            let required = base && !grouped;
            if base && grouped {
                group_start.get_or_insert(out.items.len());
            }
            if out.items.len() > limit {
                if base {
                    break;
                }
                return file.check_source();
            }
            // The scene already indexes these references. Reading the style
            // definitions here would make plain text dumps pay for formatting.
            styled_text = styled_text
                || object.text_style_name().is_some()
                || has_styles
                    && object.story().is_some_and(|story| {
                        story.paragraphs().iter().any(|p| {
                            p.style_name().is_some()
                                || p.runs().iter().any(|r| {
                                    r.style_name().is_some()
                                        || r.link_text_style_name().is_some()
                                        || r.has_nested_styles()
                                })
                        })
                    });

            if matches!(
                object.content(),
                FrameContent::Object | FrameContent::Plugin
            ) || !object.children().is_empty()
            {
                missing.note(root, xml, object);
            }
            let picture = object.content() == FrameContent::Image;
            let line = is_connector(object);
            // Frames with unusable geometry also lose their fills.
            let shape_style = !line && object.style_name().is_some();
            let mut ends = [None; 2];
            let mut reverse_markers = false;
            let mut shape = None;
            let points = if line {
                let route = scene.connector_routing(xml, object);
                // A forward attachment needs its target on the slide first.
                // Defer just this connector and return it to its own slot
                // before any group consumes positional references.
                if !required
                    && step < len
                    && route
                        .targets
                        .iter()
                        .flatten()
                        .any(|id| !targets.ids.contains_key(id.as_str()))
                {
                    late.push(i);
                    continue;
                }
                lost[4] |= route.kind.as_deref() == Some("lines");
                lost[5] |= route.skew;
                shape = connector::preset(object, route.kind.as_deref());
                let Some(mut coords) = connector::points(scene, xml, object) else {
                    note_omissions(&mut lost, decorations.get(file, scene, xml, object));
                    omitted = true;
                    continue;
                };
                for (i, id) in route.targets.iter().enumerate() {
                    let Some(id) = id else { continue };
                    let Some((n, point)) = targets.resolve(id, &route, i, &coords) else {
                        omitted = true;
                        continue;
                    };
                    if ends[0].is_some_and(|(first, _)| n == first) {
                        omitted = true;
                        continue;
                    }
                    ends[i] = Some((n, route.sites[i]));
                    if let Some(point) = point {
                        coords[2 * i..2 * i + 2].copy_from_slice(&point);
                    }
                }
                let [x, y, u, v] = coords;
                // Bounds replay starts at the upper left. When both axes
                // run backwards (or one is flat), only the ends trade places.
                reverse_markers = ends == [None; 2] && x >= u && y >= v && (x != u || y != v);
                lost[6] |= ends == [None; 2] && (x > u || y > v);
                Some(coords)
            } else if object.children().is_empty()
                && object.table().is_none()
                && (object.href().is_none() || extend && picture)
            {
                connector::rectangle(object)
            } else {
                None
            };
            let turned = (!line)
                .then(|| turned_box(object, extend && picture))
                .flatten();
            let bounds = turned.or(points).and_then(connector::bounds);
            let bounds = if let Some(bounds) = bounds {
                bounds
            } else if !base
                && !grouped
                && !content.skip_inherited
                && let Some(role) = object
                    .class()
                    .and_then(crate::format::odp::write::placeholder)
                && object.story().is_some()
                && object.transform().is_none()
                && object.kind() == ObjectKind::Frame
                && object.href().is_none()
                && (object.width().is_none() || object.height().is_none())
            {
                // Use the same box as slide insertion when only the layout
                // supplies a position. The original list gets priority at limits.
                inherited = true;
                content.inherited = true;
                let cm = 360_000;
                if role == "title" {
                    [cm, cm, 22 * cm, 3 * cm]
                } else {
                    [cm, 5 * cm, 22 * cm, 12 * cm]
                }
            } else {
                missing.pictures |= picture;
                placeholders |= object.class().is_some();
                lost_fill |= shape_style;
                omitted = true;
                continue;
            };
            if object.transform().is_some() && turned.is_none()
                || bounds[2..].iter().any(|v| *v > i64::from(i32::MAX))
            {
                missing.pictures |= picture;
                placeholders |= object.class().is_some();
                lost_fill |= shape_style;
                omitted = true;
                continue;
            }
            if picture {
                // Impress can draw a paragraph over the raster. Check the
                // indexed frame only, including paragraphs inside draw:image.
                picture_text |= object.story().is_some_and(|s| !s.paragraphs().is_empty())
                    || xml[object.range()].contains(":p>");
                if extend && let Some(props) = pictures.props(root, object, bounds, &mut lost_crop)
                {
                    number += 1;
                    prefix[i + 1] = 1;
                    if let (Some(id), Some(rect)) = (object.id(), points) {
                        targets.insert(id, number, rect);
                    }
                    out.add(&path, ElementKind::Picture, props);
                    content.extended = true;
                    content.pictures = true;
                    stack.record(owner, stack::PICTURE, object, content);
                    styled_shape |= shape_style;
                    continue;
                }
                missing.pictures = true;
                // Preserve the old text-box projection of inline frames.
                if object.href().is_some() {
                    continue;
                }
            }
            let direct = if object.style_name().or(object.text_style_name()).is_some()
                && let (outlines, fills) = *paint_flags.get_or_insert_with(|| {
                    let has =
                        |needle: &[u8]| memchr::memmem::find(xml.as_bytes(), needle).is_some();
                    (
                        has(b":stroke") || has(b":marker-"),
                        has(b":fill") || has(b":opacity"),
                    )
                })
                && (line || outlines || fills)
                && let Some(family) = scene.graphic_family(xml, object)
            {
                // Cache the reference pair before resolving either style.
                // A graphic and a presentation style can share a name.
                let source = (
                    line,
                    required,
                    family,
                    object.style_name(),
                    object.text_style_name(),
                );
                if last_style != Some(source) {
                    paint = Props::new();
                    let mut effects = if line {
                        decorations.get(file, scene, xml, object)
                    } else {
                        [false; 5]
                    };
                    if let Ok(styles) = file.automatic_styles()
                        && let Some(style) = scene.graphic_properties(xml, styles, object)
                    {
                        lost_fill |= crate::format::odp::dump_graphic(
                            file,
                            &style,
                            &mut paint,
                            outlines || required && line,
                            fills && !line,
                            required && shape_style,
                            line.then_some(&mut effects),
                        );
                        styled_shape |= shape_style
                            && !object
                                .style_name()
                                .and_then(|n| styles.get(family, n))
                                .is_some_and(|base| style.only_paint(xml, base));
                    } else {
                        lost_fill |= shape_style;
                    }
                    if line {
                        note_omissions(&mut lost, effects);
                    }
                    last_style = Some(source);
                }
                Some(&paint)
            } else {
                if line && lost[..4].contains(&false) {
                    note_omissions(&mut lost, decorations.get(file, scene, xml, object));
                }
                styled_shape |= shape_style;
                None
            };
            // Reserve the actual projection. A marker or dash pattern can
            // otherwise double the storage of every item in a large dump.
            let label = object.text();
            let mut props = Props::with_capacity(
                4 + direct.map_or(0, Props::len)
                    + usize::from(!label.is_empty())
                    + usize::from(object.name().is_some())
                    + usize::from(turned.is_some())
                    + usize::from(shape.is_some())
                    + ends
                        .iter()
                        .flatten()
                        .map(|(_, site)| 1 + usize::from(site.is_some()))
                        .sum::<usize>(),
            );
            for (key, v) in ["x", "y", "width", "height"].into_iter().zip(bounds) {
                put(&mut props, key, PropValue::Length(Length::from_emu(v)));
            }
            if let Some(name) = object.name().filter(|s| !s.is_empty()) {
                put(&mut props, "name", name.to_owned().into());
            }
            if !label.is_empty() {
                put(&mut props, "text", label.into());
            }
            if turned.is_some()
                && let Some(Value::Number(angle)) = placement::read(file, object, None, 0)
            {
                put(&mut props, "rotation", PropValue::Number(angle));
            }
            let mut extra = Props::new();
            if let Some(direct) = direct {
                for (key, value) in direct.iter() {
                    if required && line && matches!(key.as_str(), "color" | "lineWidth") {
                        continue;
                    }
                    let key = if reverse_markers {
                        match key.as_str() {
                            "headEnd" => Key::canonical("tailEnd"),
                            "tailEnd" => Key::canonical("headEnd"),
                            "headEndWidth" => Key::canonical("tailEndWidth"),
                            "tailEndWidth" => Key::canonical("headEndWidth"),
                            _ => key.clone(),
                        }
                    } else {
                        key.clone()
                    };
                    if required
                        && (line
                            || !shape_style
                            || matches!(
                                key.as_str(),
                                "fill"
                                    | "pattern"
                                    | "gradient"
                                    | "opacity"
                                    | "headEndWidth"
                                    | "tailEndWidth"
                                    | "lineDashPattern"
                            ))
                    {
                        extra.push(key, value.clone());
                    } else {
                        props.push(key, value.clone());
                    }
                }
            }
            if required && let Some(plan) = &mut fallback {
                let count = &mut runs[usize::from(line)];
                // Charge the same properties at the same point as the
                // original writer, before attaching connector metadata.
                if !plan.admit(out, &props, *count < 2) {
                    return file.check_source();
                }
                *count += 1;
                plan.paint(&path, line, *count, extra);
            }
            if line {
                if let Some(Value::Text(t)) = shape {
                    put(&mut props, "shape", PropValue::Text(t));
                }
                // The original connector add puts color and width between
                // the preset and endpoints. Reuse the resolved stroke.
                if required
                    && object.style_name().is_some()
                    && let Some(paint) = direct
                {
                    for key in ["color", "lineWidth"] {
                        if let Some(value) = paint.get(Key::canonical(key)) {
                            put(&mut props, key, value.clone());
                        }
                    }
                }
                for (i, end) in ends.into_iter().enumerate() {
                    if let Some((n, site)) = end {
                        put_end(&mut props, i, n, site);
                    }
                }
            }
            number += 1;
            prefix[i + 1] = 1;
            if line {
                connectors += 1;
                if step >= len {
                    moves.push((i, connectors));
                }
                out.add(&path, ElementKind::Connector, props);
            } else {
                if let (Some(id), Some(rect)) = (object.id(), points) {
                    targets.insert(id, number, rect);
                }
                omitted |= object.kind() != ObjectKind::Frame;
                out.add(&path, ElementKind::Shape, props);
                let shapes = stack.record(owner, stack::SHAPE, object, content);
                if let Some(class) = object.class() {
                    placeholders |= grouped || !content.role(&path, shapes, class);
                }
            }
        }
        // A deferred connector regains its original position before
        // grouping. Count lines in their final sibling order.
        for i in 0..len {
            let (object, owner) = stack.leaves[i];
            if is_connector(object) {
                if prefix[i + 1] != 0 {
                    stack.record(owner, stack::CONNECTOR, object, content);
                } else {
                    lost_labels |= object.title().is_some() || object.description().is_some();
                }
            }
            prefix[i + 1] += prefix[i];
        }
        for (i, ordinal) in moves {
            if out.items.len() > limit {
                if base {
                    break;
                }
                return file.check_source();
            }
            let mut item = super::BatchItem::new("move");
            item.path = Some(format!("{path}/connector[{ordinal}]").into());
            item.index = Some(prefix[i] as i32);
            out.items.push(item);
        }
        // Picture indices are read-only. Reapplying only their neighbours'
        // indices could reorder a mixed slide in Impress.
        let has_pictures = stack.has_pictures();
        if has_pictures && stack.indexed {
            warn(out, "explicit stacking indices", &path);
        }
        if !base && !has_pictures && stack.keep_indices(&prefix) {
            // Publish explicit indices only after every insertion and move.
            // An index on an earlier add could change later member positions.
            let mut counts = [0; 2];
            for (i, &(object, _)) in stack.leaves.iter().enumerate() {
                if prefix[i] == prefix[i + 1] {
                    continue;
                }
                let line = is_connector(object);
                counts[usize::from(line)] += 1;
                let Some(z) = object.z_index().and_then(|v| v.trim().parse::<u32>().ok()) else {
                    continue;
                };
                let value = PropValue::Int(i64::from(z));
                if out.items.len() > limit {
                    return file.check_source();
                }
                let kind = if line { "connector" } else { "shape" };
                let mut props = Props::new();
                put(&mut props, "zorder", value);
                out.set(
                    &format!("{path}/{kind}[{}]", counts[usize::from(line)]),
                    props,
                );
            }
        }
        // Keep the established priority of top-level labels at a limit.
        content.labels[label_start..].rotate_left(group_labels);
        lost_labels |= stack.lost_labels;
        let wrapper = stack.wrapper;
        let incomplete = stack.close(&path, &prefix, out, limit);
        if let (Some(plan), Some(start)) = (&mut fallback, group_start) {
            plan.groups(out, start, index, incomplete);
        } else {
            omitted |= incomplete;
        }
        for (skip, what) in lost.into_iter().zip([
            "connector dash patterns",
            "connector arrowheads",
            "connector shadow",
            "connector stroke opacity",
            "connector draw:type=lines routing",
            "connector draw:line-skew",
            "connector free line direction",
        ]) {
            if skip {
                warn(out, what, &path);
            }
        }
        // An incomplete group leaves its children among the top-level
        // shapes. Its later siblings no longer have their projected slots.
        if incomplete && !base {
            content.retry |= !content.skip_wrappers
                && wrapper
                && extend
                && (content.items.len() != role_start || content.labels.len() != label_start);
            placeholders |= content.items.len() != role_start;
            content.items.truncate(role_start);
            lost_labels |= content.labels.len() != label_start;
            content.labels.truncate(label_start);
        }
        content.page(out, root, page, index, &path, transitions);
        // One diagnostic per slide keeps styled decks from emitting a second
        // generic warning for every page that also carries a drawing style.
        let mut what = String::new();
        for (lost, label) in [
            (
                missing.charts,
                "chart type, data, titles, colours and position",
            ),
            (missing.embedded, "embedded objects"),
            (missing.media, "audio and video data and position"),
            (missing.pictures, "pictures"),
            (picture_text, "picture text"),
            (lost_crop, "picture crop"),
            (wrapper, "extra group wrapper content"),
            (styled_text, "text formatting"),
            (styled_shape, "shape styles"),
            (lost_fill, "fills"),
            (inherited, "inherited placeholder geometry"),
            (placeholders, "placeholder roles"),
            (lost_labels, "shape titles and descriptions"),
            (omitted, "other unsupported content"),
        ] {
            if lost {
                if !what.is_empty() {
                    what.push_str(", ");
                }
                what.push_str(label);
            }
        }
        if !what.is_empty() {
            warn(out, &what, &path);
        }
    }
    content.finish();
    file.check_source()
}

#[derive(Default)]
struct Missing {
    charts: bool,
    embedded: bool,
    media: bool,
    pictures: bool,
}

impl Missing {
    fn note(&mut self, root: &Node<'_>, xml: &str, object: &Object) {
        match object.content() {
            FrameContent::Object if root.file().chart_frame(xml, object) == Some(true) => {
                self.charts = true
            },
            FrameContent::Object => self.embedded = true,
            FrameContent::Plugin => self.media = true,
            FrameContent::Image => self.pictures = true,
            _ => {},
        }
        // A group on the leaf list could not be opened for replay. Its
        // children will not pass through the main drawing loop.
        for child in object.children() {
            self.note(root, xml, child);
        }
    }
}

#[inline(never)]
fn warn(out: &mut Out, what: &str, path: &str) {
    out.warnings.push(Error::new(
        Code::UnsupportedProperty,
        format!("ODP dump omitted {what} on {path}"),
    ));
}
