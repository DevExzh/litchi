//! Restore shapes, connectors and groups on a slide. Every
//! item is tried on a slide of its own first, so that a replay accepts it and
//! a value that it does not restore gives a warning.
use super::history::{self, History};
use super::losses::{Kept, Loss, Losses};
use super::placeholder::{Command, Placed, push, text_bytes};
use super::{ElementKind, File, FileFormat, Layout, Out, Props, Result, click_props};
use crate::batch::BatchItem;
use crate::batch::dump::{Command as Verb, children};
use crate::format::ppt::is_connector;
use crate::format::ppt::write::add_slide::{GROUP, GROUP_TEXT};
use crate::{NewNode, node::Node, transaction::SemanticLimits};
use litchi_ppt::shapes::ShapeEnum;
use litchi_ppt::text_edit::TextRuns;
use litchi_ppt::{Presentation, Slide, odraw};
use std::collections::BTreeMap;

/// What `get` reports, without the values that depend on the deck.
type Format = BTreeMap<String, String>;

/// Group commands in replay order, with slide numbers.
type Groups = Vec<(usize, Props<'static>)>;

/// An `add` below the slide of this number.
type Item = (usize, &'static str, Props<'static>);

/// A drawing of a replayed slide, in stacking order.
struct Stacked {
    /// Its position on the source slide. Placeholders that the source does
    /// not have come first.
    source: Option<usize>,
    member: usize,
    id: u32,
    shape: bool,
}

pub(super) struct Drawings {
    deck: File,
    crowded: bool,
    /// What a new drawing has without any assignment, by element and by
    /// whether it has text.
    plain: Vec<((&'static str, bool), Format)>,
    tried: Vec<(Look, Fit)>,
    shapes: Vec<Item>,
    links: Vec<Command>,
    connectors: Vec<Item>,
    groups: Groups,
}

/// A kind of drawing, whether it has text, what the source reports and what
/// `add` gets. An ordinary place and an ordinary text are left out: they do
/// not change what `add` accepts.
type Look = ((&'static str, bool), Format, Props<'static>);

/// The assignments that `add` accepts, unless it cannot make the drawing, and
/// whether something of the source is lost.
type Fit = (Option<Props<'static>>, bool);

/// How many results of trials are kept.
const TRIED: usize = 256;

/// Whether `add` can make this kind of drawing.
pub(super) fn supported(shape: &ShapeEnum<'_>) -> bool {
    let simple = |s: &ShapeEnum<'_>| {
        matches!(
            s,
            ShapeEnum::TextBox(_) | ShapeEnum::AutoShape(_) | ShapeEnum::Line(_)
        )
    };
    match shape {
        ShapeEnum::Group(group) => group.children().iter().all(simple),
        _ => simple(shape),
    }
}

impl Drawings {
    pub(super) fn group_count(&self) -> usize {
        self.groups.len()
    }

    /// Without room for more fonts, drawings keep those of the new deck.
    pub(super) fn new(crowded: bool) -> Result<Self> {
        let deck = crate::create(FileFormat::Ppt)?;
        Ok(Self {
            deck: deck.add("/", NewNode::new(ElementKind::Slide))?.file,
            crowded,
            plain: Vec::new(),
            tried: Vec::new(),
            shapes: Vec::new(),
            links: Vec::new(),
            connectors: Vec::new(),
            groups: Vec::new(),
        })
    }

    /// Collects the drawings of a source slide, which is number `slide` in a
    /// replay with `placeholders` before them.
    #[allow(clippy::too_many_arguments)]
    pub(super) fn read(
        &mut self,
        out: &mut Out,
        (source, reader): (&File, &Presentation),
        (page, index): (&Slide<'_>, usize),
        slide: usize,
        placeholders: &[Option<&Placed>],
        losses: &mut Losses,
        front: Option<&mut Vec<Option<usize>>>,
    ) -> Result<()> {
        let shapes = page.shapes()?;
        if !shapes.iter().any(supported) {
            return Ok(());
        }
        let mut stack: Vec<Stacked> = placeholders
            .iter()
            .map(|place| Stacked {
                source: place.map(|place| place.source),
                member: 0,
                id: place.map_or(0, |place| place.id),
                shape: true,
            })
            .collect();
        let art = page.officeart_drawing().ok().flatten();
        let parent = source.get(&format!("/slide[{}]", index + 1))?;
        // The shapes first: the paths of connected shapes count them all.
        let mut nodes = [Vec::new(), Vec::new()];
        let mut grouped = false;
        for node in children(&parent) {
            let node = node?;
            let Some(ppt) = node.as_ppt() else { continue };
            let (Some(target), Some(shape)) = (ppt.native_shape_target(), ppt.shape()) else {
                continue;
            };
            if supported(shape) {
                let at = target.shape().get();
                let native = art.as_ref().and_then(|drawing| {
                    let records = drawing.shapes();
                    records
                        .get(at)
                        .filter(|s| s.id() == shape.id())
                        .or_else(|| records.iter().find(|s| s.id() == shape.id()))
                });
                if let Some(group) = shape.as_group() {
                    if losses.skip_groups {
                        continue;
                    }
                    let Some(native) = native else {
                        losses.add(Loss::Shapes);
                        continue;
                    };
                    // Unknown OfficeArt primitives have no typed child.
                    // Never silently regroup just the projected siblings.
                    if native.children().len() != group.children().len()
                        || group.children().len() < 2
                    {
                        if let Some(m) = native
                            .children()
                            .iter()
                            .find(|s| s.kind() == odraw::Kind::Unknown)
                        {
                            super::losses::warning(
                                out,
                                crate::Code::UnsupportedElement,
                                format!(
                                    "PPT dump skips group {} because the adjustments of drawing {} (OfficeArt type {}) cannot be restored",
                                    group.id(),
                                    m.id(),
                                    m.native_kind().raw()
                                ),
                            );
                        } else {
                            losses.add(Loss::Shapes);
                        }
                        continue;
                    }
                    if let Some(client) = native.client_data() {
                        losses.client(client.data(), false);
                    }
                    use odraw::{Flags, prop::Id};
                    let hidden = native
                        .props()
                        .get_int(Id::from(0x03bf))
                        .is_some_and(|bits| bits & 0x20002 == 0x20002);
                    if hidden
                        || native.props().get_int(Id::Rotation).unwrap_or_default() != 0
                        || native.flags().intersects(Flags::FLIP_H | Flags::FLIP_V)
                    {
                        losses.add(Loss::Shapes);
                        continue;
                    }
                    if native
                        .props()
                        .iter()
                        .any(|p| !matches!(p.raw_id(), 4 | 0x380 | 0x3bf))
                    {
                        losses.add(Loss::Drawings);
                    }
                    grouped = true;
                    let mut physical = native.children().iter();
                    for (i, child) in children(&node).enumerate() {
                        let child = child?;
                        if let Some(s) = child.as_ppt().and_then(|n| n.shape()) {
                            let connector = is_connector(s) || matches!(s, ShapeEnum::Line(_));
                            let Some(member) = physical.find(|m| m.id() == s.id()) else {
                                losses.add(Loss::Shapes);
                                continue;
                            };
                            let geometry = match adjusted(native, member) {
                                Ok(value) => value,
                                Err(error) => {
                                    super::losses::warning(
                                        out,
                                        crate::Code::UnsupportedElement,
                                        error.to_string(),
                                    );
                                    continue;
                                },
                            };
                            nodes[usize::from(connector)].push((
                                connector,
                                at,
                                i,
                                child,
                                Some(member),
                                geometry,
                            ));
                        }
                    }
                } else {
                    // A plain line becomes a straight connector without ends.
                    let connector = is_connector(shape) || matches!(shape, ShapeEnum::Line(_));
                    nodes[usize::from(connector)].push((connector, at, 0, node, native, None));
                }
            }
        }
        let mut linked = Vec::new();
        for (connector, at, member, node, native, geometry) in nodes.iter().flatten() {
            let Some(shape) = node.as_ppt().and_then(|n| n.shape()) else {
                continue;
            };
            let id = shape.id();
            let native = *native;
            let (kind, element) = match shape {
                _ if *connector => ("connector", ElementKind::Connector),
                ShapeEnum::TextBox(_) => ("textbox", ElementKind::Shape),
                _ => ("shape", ElementKind::Shape),
            };
            let warned = out.warnings.len();
            let mut props = out.props(node, element, Verb::Add, &["zorder"])?;
            if out.warnings.len() > warned {
                out.warnings.truncate(warned);
                losses.add(Loss::Drawings);
            }
            if let Some(geometry) = geometry {
                props = keep(props, &|k| k != "geometry");
                push(&mut props, "geometry", geometry.clone().into());
            }
            let runs = reader.shared_shape_text_runs(index, id).ok().flatten();
            let text = match &runs {
                Some(runs) => runs.text(),
                None => shape.paragraph_text().unwrap_or_default(),
            };
            if !*connector && !text.is_empty() {
                if history::fits(text) {
                    push(&mut props, "text", text.replace('\r', "\n").into());
                    if runs.as_ref().is_some_and(|runs| varies(runs)) {
                        losses.add(Loss::Formatting);
                    }
                } else {
                    losses.add(Loss::Text);
                }
            }
            if runs.as_ref().is_some_and(|runs| !runs.links().is_empty()) {
                losses.add(Loss::Links);
            }
            let format = format(node)?;
            let Some(mut props) =
                self.fitted(kind, props, &format, is_placed(node, *connector), losses)?
            else {
                losses.add(Loss::Shapes);
                continue;
            };
            if geometry.is_some() && props.get(crate::Key::wire("geometry")).is_none() {
                losses.add(Loss::Shapes);
                continue;
            }
            if native.is_none_or(|s| unknown(s, geometry.is_some())) {
                losses.add(Loss::Drawings);
            }
            let click = reader.shape_click(index, id).ok().flatten();
            let link = click
                .filter(|_| !*connector)
                .and_then(|click| click_props(click, reader.slide_count(), losses));
            if let Some(client) = native.and_then(|native| native.client_data()) {
                losses.client(client.data(), link.is_some());
            }
            if let Some(props) = link {
                linked.push((id, props));
            }
            if *connector {
                ends(&mut props, &format, &stack, slide, losses);
            }
            let position = stack
                .iter()
                .rposition(|below| {
                    below
                        .source
                        .is_none_or(|source| (source, below.member) < (*at, *member))
                })
                .map_or(0, |below| below + 1);
            if position < stack.len() {
                push(&mut props, "zorder", (position + 1).to_string().into());
            }
            let stacked = Stacked {
                source: Some(*at),
                member: *member,
                id,
                shape: !*connector,
            };
            stack.insert(position, stacked);
            let items = if *connector {
                &mut self.connectors
            } else {
                &mut self.shapes
            };
            items.push((slide, kind, props));
        }
        for (id, props) in linked {
            if let Some(path) = path(&stack, slide, id) {
                self.links.push((slide, path, props, Kept::Link));
            }
        }
        if grouped {
            // Number the replayed drawings without placeholders.
            // Group from front to back so earlier ordinals stay unchanged.
            let mut number = 0;
            let first = self.groups.len();
            let mut collapsed = Vec::new();
            for part in stack.chunk_by(|a, b| a.source == b.source) {
                let group = part[0].source.and_then(|at| shapes[at].as_group());
                let mut members = Vec::new();
                for obj in part {
                    if obj
                        .source
                        .is_some_and(|i| shapes[i].as_placeholder().is_none())
                    {
                        number += 1;
                        if group.is_some() {
                            members.push(number.to_string());
                        }
                    }
                }
                if let Some(group) = group {
                    if group.children().len() == members.len() {
                        let mut props = Props::new();
                        if let Some(name) = group.name().filter(|name| {
                            !name.is_empty()
                                && name.encode_utf16().count() <= 32767
                                && !name.contains('\0')
                        }) {
                            push(&mut props, "name", name.to_owned().into());
                        }
                        push(&mut props, "shapes", members.join(",").into());
                        self.groups.push((slide, props));
                        collapsed.push(part[0].source);
                        continue;
                    }
                    losses.add(Loss::Shapes);
                }
                collapsed.extend(part.iter().map(|s| s.source));
            }
            if let Some(front) = front {
                front.extend(collapsed.into_iter().rev());
            }
            self.groups[first..].reverse();
        } else if let Some(front) = front {
            front.extend(stack.iter().rev().map(|s| s.source));
        }
        Ok(())
    }

    /// The assignments that a new drawing accepts and does not have by
    /// itself. A value of the source that it then lacks is a loss.
    fn fitted(
        &mut self,
        kind: &'static str,
        props: Props<'static>,
        source: &Format,
        placed: bool,
        losses: &mut Losses,
    ) -> Result<Option<Props<'static>>> {
        let key = (kind, props.get(crate::Key::wire("text")).is_some());
        if !self.plain.iter().any(|(k, _)| *k == key) {
            let mut plain = Props::new();
            push(&mut plain, "width", "36pt".into());
            push(&mut plain, "height", "36pt".into());
            if key.1 {
                push(&mut plain, "text", "x".into());
            }
            let found = self.add(kind, &plain)?;
            self.plain.push((key, found));
        }
        let plain = self.plain.iter().find(|(k, _)| *k == key);
        let plain = plain.map_or(Format::new(), |(_, plain)| plain.clone());
        let props = keep(props, &|key| {
            is_place(key)
                || key == "text"
                || plain.get(key) != source.get(key) && !(self.crowded && key.starts_with("font"))
        });
        let text = props.get(crate::Key::wire("text"));
        let ordinary = text.and_then(|text| text.as_text()).is_some_and(|text| {
            text.len() <= 4096
                && !text.starts_with('\n')
                && !text.ends_with('\n')
                && !text.contains(|c: char| c.is_control() && !matches!(c, '\n' | '\t' | '\u{b}'))
        });
        // A turned shape can change its size by a unit.
        let placed = placed && source.get("rotation").is_none_or(|angle| angle == "0");
        let mut look = (key, source.clone(), props.clone());
        look.1.retain(|key, _| !(placed && is_place(key)));
        look.2 = keep(look.2, &|key| {
            !(placed && is_place(key) || ordinary && key == "text")
        });
        let known = self.tried.iter().find(|(tried, _)| *tried == look);
        let (accepted, lost) = match known {
            Some((_, (accepted, lost))) => (
                accepted.as_ref().map(|accepted| {
                    keep(props, &|key| accepted.get(crate::Key::wire(key)).is_some())
                }),
                *lost,
            ),
            None => {
                let fit = self.fit(key, props, source, &plain);
                if self.tried.len() < TRIED {
                    self.tried.push((look, fit.clone()));
                }
                fit
            },
        };
        if lost {
            losses.add(Loss::Drawings);
        }
        Ok(accepted)
    }

    /// Tries a drawing, without the assignments that `add` refuses.
    fn fit(
        &self,
        (kind, text): (&'static str, bool),
        mut props: Props<'static>,
        source: &Format,
        plain: &Format,
    ) -> Fit {
        let mut lost = false;
        loop {
            match self.add(kind, &props) {
                Ok(found) => {
                    let changed = |key: &str| found.get(key) != source.get(key);
                    // Another outline without a text would hide what is
                    // behind it.
                    if kind == "shape" && !text && changed("geometry") {
                        return (None, lost);
                    }
                    // A default that the source does not state is no loss.
                    lost |= source.keys().any(|key| changed(key) && !is_end(key))
                        || found
                            .iter()
                            .any(|(key, value)| changed(key) && plain.get(key) != Some(value));
                    return (Some(props), lost);
                },
                Err(error) => {
                    let refused = error.property_wire().map(str::to_owned);
                    let before = props.len();
                    props = keep(props, &|key| Some(key) != refused.as_deref());
                    if props.len() == before {
                        return (None, lost);
                    }
                    lost = true;
                },
            }
        }
    }

    fn add(&self, kind: &'static str, props: &Props<'static>) -> Result<Format> {
        let node = NewNode::wire(kind).with_props(props.clone())?;
        let added = self.deck.add("/slide[1]", node)?;
        format(&added.file.get(&added.path)?)
    }

    /// Adds the shapes, their links and then the connectors, as far as a
    /// replay has room for them.
    pub(super) fn write(
        self,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
        tables: &mut super::tables::Tables,
    ) -> (bool, Groups) {
        let mut last_bound = None;
        let mut links = Some(self.links);
        // Later items may refer to those that are left out.
        let mut full = false;
        for items in [self.shapes, self.connectors] {
            let mut items = items.into_iter().peekable();
            while let Some(first) = items.next() {
                let mut text = text_bytes(&first.2);
                let mut group = vec![first];
                while let Some(next) = items.next_if(|(_, _, props)| {
                    group.len() < GROUP && text + text_bytes(props) <= GROUP_TEXT
                }) {
                    text += text_bytes(&next.2);
                    group.push(next);
                }
                let mut slides: Vec<(usize, usize)> = Vec::new();
                for (slide, _, props) in &group {
                    // A shape record with its properties and its text in
                    // UTF-16, or a connector with its rule.
                    let bytes = 384 + 2 * text_bytes(props);
                    match slides.last_mut().filter(|(last, _)| last == slide) {
                        Some((_, sum)) => *sum += bytes,
                        None => slides.push((*slide, bytes)),
                    }
                }
                let room = SemanticLimits::default().max_operations();
                full |= out.items.len() + group.len() > room;
                if full || !history.rewrite(&slides, Some(64)) {
                    full = true;
                    losses.exceed(Kept::Drawing, group.len() + items.count());
                    break;
                }
                for (slide, kind, props) in group {
                    // Only an emitted endpoint creates a solver rule. An
                    // omitted target can leave a formerly bound line free.
                    if kind == "connector"
                        && tables.has_merged()
                        && last_bound != Some(slide)
                        && ["from", "to"]
                            .into_iter()
                            .any(|key| props.get(crate::Key::wire(key)).is_some())
                    {
                        tables.connected(slide, losses);
                        last_bound = Some(slide);
                    }
                    let mut item = BatchItem::new("add");
                    item.parent = Some(format!("/slide[{slide}]").into());
                    item.kind = Some(kind.into());
                    item.props = Some(props);
                    out.items.push(item);
                }
            }
            for link in links.take().into_iter().flatten() {
                if full {
                    losses.exceed(Kept::Link, 1);
                } else {
                    super::keep(out, history, losses, link);
                }
            }
        }
        if full {
            losses.groups += self.groups.len();
            (false, Vec::new())
        } else {
            (true, self.groups)
        }
    }
}

/// Emit the prefix covered by the history estimate. Leave the uncertain
/// tail to the shared replay check once all higher priority items are known.
pub(super) fn admit_groups(out: &mut Out, history: &mut History, groups: Groups) -> Groups {
    let mut prior = 0;
    let mut pending = Vec::new();
    for (slide, props) in groups {
        if !pending.is_empty()
            || out.items.len() >= SemanticLimits::default().max_operations()
            || !history.group(slide, 512 + 2 * text_bytes(&props), &mut prior)
        {
            pending.push((slide, props));
        } else {
            out.add(&format!("/slide[{slide}]"), ElementKind::Group, props);
        }
    }
    pending
}

/// Only at the estimated history ceiling, try the remaining groups once
/// the other commands have their places. Later commands use no stacking
/// indices when the drawing stack is incomplete.
///
/// Every group rewrites the file, so a replay takes time for the product of
/// both. A deck beyond that bound keeps the groups that the estimate admits.
pub(super) fn finish_groups(out: &mut Out, history: &History, start: usize, pending: Groups) {
    if pending.is_empty() {
        return;
    }
    let groups = out
        .items
        .iter()
        .filter(|item| item.kind.as_deref() == Some("group"))
        .count();
    if history.rewrites(groups + pending.len()) > SemanticLimits::default().max_snapshot_bytes() {
        super::losses::groups(out, pending.len());
        return;
    }
    let original = out.items.len();
    let room = SemanticLimits::default()
        .max_operations()
        .saturating_sub(original);
    let count = pending.len();
    if room == 0 {
        super::losses::groups(out, count);
        return;
    }
    let mut ranks = vec![0; start];
    for (slide, props) in pending.into_iter().take(room) {
        out.add(&format!("/slide[{slide}]"), ElementKind::Group, props);
        ranks.push((out.items.len() - original) as u32);
    }
    out.items[start..].rotate_left(original - start);
    ranks.resize(out.items.len(), 0);
    // Each additional full publication may consume up to the entire
    // budget. Its rank gives the exact prefix before a refused group.
    let limit = SemanticLimits::default().max_snapshot_bytes();
    crate::batch::dump::trial::settle_with(
        FileFormat::Ppt,
        &mut out.items,
        &mut ranks,
        true,
        true,
        &|items, _| {
            let n = items
                .skip(start)
                .take_while(|i| i.kind.as_deref() == Some("group"))
                .count();
            limit.saturating_mul(n + 1)
        },
        &mut |_, _, _| {},
    );
    super::losses::groups(out, count - (out.items.len() - original));
}

/// The placeholders that a replay adds to a slide, title first.
pub(super) fn placeholders(
    layout: Layout,
    added: [bool; 2],
    bodies: &[Option<Placed>; 2],
) -> Vec<Option<&Placed>> {
    let mut found: Vec<_> = (0..2)
        .filter(|&slot| added[slot])
        .map(|slot| bodies[slot].as_ref())
        .collect();
    if layout == Layout::TwoColumns {
        found.push(None);
    }
    found
}

/// The path of a shape among the shapes of the replayed slide.
fn path(stack: &[Stacked], slide: usize, id: u32) -> Option<String> {
    let at = stack.iter().position(|s| s.shape && s.id == id)?;
    let ordinal = stack[..=at].iter().filter(|s| s.shape).count();
    Some(format!("/slide[{slide}]/shape[{ordinal}]"))
}

/// Joins a connector to the shapes that the replay has.
fn ends(
    props: &mut Props<'static>,
    format: &Format,
    stack: &[Stacked],
    slide: usize,
    losses: &mut Losses,
) {
    let mut other = None;
    for (id, index, from, site) in [
        ("startShape", "startIdx", "from", "fromIdx"),
        ("endShape", "endIdx", "to", "toIdx"),
    ] {
        let Some(id) = format.get(id) else { continue };
        let path = id.parse().ok().and_then(|id| path(stack, slide, id));
        match path.filter(|path| other.as_ref() != Some(path)) {
            Some(path) => {
                push(props, from, path.clone().into());
                if let Some(index) = format.get(index) {
                    push(props, site, index.clone().into());
                }
                other = Some(path);
            },
            None => losses.add(Loss::Connections),
        }
    }
}

fn is_place(key: &str) -> bool {
    matches!(key, "x" | "y" | "width" | "height")
}

/// Whether a drawing has a size, and a place that a new one can take.
fn is_placed(node: &Node<'_>, connector: bool) -> bool {
    let bounds = node.as_ppt().and_then(|node| node.anchor_bounds());
    bounds.is_some_and(|(x, y, width, height)| {
        let size = [width, height];
        [x, y].iter().all(|at| (-16_000..=16_000).contains(at))
            && size.iter().all(|side| (0..=16_000).contains(side))
            && (size.iter().all(|&side| side > 0) || connector && size != [0; 2])
    })
}

fn keep(props: Props<'static>, wanted: &dyn Fn(&str) -> bool) -> Props<'static> {
    let kept = props.into_iter().filter(|(key, _)| wanted(key.as_str()));
    kept.collect()
}

/// Whether a value names an end of a connector. [`ends`] joins these.
fn is_end(key: &str) -> bool {
    matches!(key, "startShape" | "startIdx" | "endShape" | "endIdx")
}

fn format(node: &Node<'_>) -> Result<Format> {
    let mut format = Format::new();
    for prop in node.view().format()? {
        let key = prop.key();
        let value = prop.to_string();
        // Without a value, a text does not fit its shape either.
        if !matches!(key, "zorder" | "id" | "link" | "tooltip")
            && !key.starts_with("effective.")
            && (key, value.as_str()) != ("autoFit", "none")
        {
            format.insert(key.to_owned(), value);
        }
    }
    Ok(format)
}

/// Whether a text has formats that no property of its shape reports.
fn varies(runs: &TextRuns) -> bool {
    // [MS-PPT] CFMasks: bold, italic, underline, the font hint, the fonts,
    // the size, the color and the position.
    const CHARACTER: u32 = 0x006f_0027;
    // [MS-PPT] PFMasks: the bullet and its character, margin, indent,
    // alignment, spacing and direction.
    const PARAGRAPH: u32 = 0x0020_7d81;
    let end = runs.text().encode_utf16().count();
    let mut characters = runs.runs().iter().filter(|run| run.start < end);
    let first = characters.next().map(|run| &run.format);
    let mut paragraphs = litchi_ppt::text_edit::paragraphs(runs.text())
        .map(|(_, range)| runs.paragraph_style_at(range.start));
    let style = paragraphs.next().flatten();
    first.is_some_and(|format| format.masks() & !CHARACTER != 0)
        || characters.any(|run| Some(&run.format) != first)
        || style.is_some_and(|(level, format)| level != 0 || format.masks() & !PARAGRAPH != 0)
        || paragraphs.any(|other| other != style)
        || runs.has_ruler()
}

/// A replay creates the individual shapes in slide coordinates.
/// Carry their adjusted preset, including gaps in its property slots.
fn adjusted(
    parent: &odraw::Shape<'_>,
    shape: &odraw::Shape<'_>,
) -> litchi_ppt::slide_order::Result<Option<String>> {
    use litchi_ppt::slide_order::DrawingChange;
    use std::fmt::Write as _;
    let changes = DrawingChange::member_adjustments(parent, shape)?;
    if changes.is_empty() {
        return Ok(None);
    }
    let mut value = format!("ppt:{}", shape.native_kind().raw());
    for change in changes {
        if let DrawingChange::Scalar(id, n) = change {
            let _ = write!(&mut value, ",{}={n}", id.raw() - 327);
        }
    }
    Ok(Some(value))
}

/// Whether a drawing has an Office Art property that neither a value of
/// `get` nor a default covers.
fn unknown(shape: &odraw::Shape<'_>, restored: bool) -> bool {
    // [MS-ODRAW] 2.3: rotation, text box, fill, line, shadow, connector
    // style, black and white modes, name, description and the copy for
    // PowerPoint 2007.
    static KNOWN: [(u16, u16); 16] = [
        (0x0004, 0x0004),
        (0x007f, 0x0085),
        (0x0087, 0x0088),
        (0x00bf, 0x00bf),
        (0x0180, 0x0186),
        (0x018b, 0x0190),
        (0x0197, 0x019c),
        (0x01bf, 0x01c4),
        (0x01cb, 0x01ce),
        (0x01d0, 0x01d1),
        (0x01d6, 0x01d7),
        (0x01ff, 0x0206),
        (0x023f, 0x023f),
        (0x0301, 0x0306),
        (0x033f, 0x033f),
        (0x0380, 0x0381),
    ];
    let props = shape.props();
    props.iter().any(|prop| match prop.id().raw() {
        // Arrowheads of medium size.
        0x01d2..=0x01d5 => props.get_int(prop.id()) != Some(1),
        327..=336 if restored => false,
        0x0388 | 0x03a9 | 0x03bf => false,
        id => !KNOWN.iter().any(|&(a, b)| (a..=b).contains(&id)),
    })
}

#[cfg(test)]
/// Dumps a slide with `count` groups of two shapes when the estimated
/// history is nearly full.
fn groups_near_the_ceiling(count: usize) -> Out {
    let mut out = Out::new(FileFormat::Ppt);
    out.items.push(super::super::meta());
    let mut history = History::default();
    assert!(history.admits(&Props::new()));
    out.add("/", ElementKind::Slide, Props::new());
    // Simulate a large upper bound left by earlier drawing commands.
    assert!(history.revision(&[1], 60 << 20, None));
    let mut drawings = Drawings::new(false).unwrap();
    for _ in 0..2 * count {
        out.add(
            "/slide[1]",
            ElementKind::Shape,
            Props::from_wire([("width", "1in"), ("height", "1in")]),
        );
    }
    for group in (0..count).rev() {
        let shapes = format!("{},{}", 2 * group + 1, 2 * group + 2);
        drawings
            .groups
            .push((1, Props::from_wire([("shapes", shapes)])));
    }
    let mut losses = Losses::default();
    crate::batch::dump::trial::REPLAYS.set(0);
    let (_, pending) = drawings.write(&mut out, &mut history, &mut losses, &mut Default::default());
    let pending = admit_groups(&mut out, &mut history, pending);
    let start = out.items.len();
    finish_groups(&mut out, &history, start, pending);
    losses.warn(&mut out);
    out
}

#[cfg(test)]
fn groups(out: &Out) -> usize {
    let group = |i: &&BatchItem<'_>| i.kind.as_deref() == Some("group");
    out.items.iter().filter(group).count()
}

#[test]
fn a_conservative_history_estimate_keeps_groups_that_replay() {
    let out = groups_near_the_ceiling(2);
    assert_eq!(groups(&out), 2);
    assert_eq!(crate::batch::dump::trial::REPLAYS.get(), 2);
    assert!(out.warnings.is_empty());
}

#[test]
fn many_groups_near_the_ceiling_are_not_tried() {
    let out = groups_near_the_ceiling(40);
    assert_eq!(crate::batch::dump::trial::REPLAYS.get(), 0);
    assert_eq!(groups(&out), 0);
    assert_eq!(out.warnings.len(), 1, "{:?}", out.warnings);
    assert!(
        out.warnings[0].message().contains("40"),
        "{:?}",
        out.warnings
    );
}
