//! Coalesced ODP property sets for explicit transactions and batches.
//!
//! Consecutive direct-path sets on one snapshot become one list of scene
//! changes, staged by one leaf `splice_scene` call on one `Package::edit()`
//! and published by one commit. A set joins the pending run only when its
//! targets cannot observe an earlier pending set: a later set of the same
//! text target replaces the earlier one (the earlier value is never
//! visible), attribute sets merge into their start tags, and a set whose
//! text target overlaps a pending one at another granularity (a story and
//! one of its paragraphs, a paragraph and one of its runs) closes the run
//! first, so it resolves against the published result.

mod notes;
mod slides;
pub(crate) use slides::slide_box;

use std::collections::{HashMap, HashSet};

use litchi_odp::scene::{Attribute, Change, ObjectRef, StoryRef};

use super::{Plan, WriteCommit, plan_set, resolve_nodes};
use crate::error::Result;
use crate::format::odp::Odp;
use crate::props::Props;
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;

/// What one pending change writes, for overlap checks.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum Footprint {
    Story(StoryRef),
    Paragraph(StoryRef, usize),
    Run(StoryRef, usize, usize),
    Attribute(ObjectRef, Attribute),
    Graphic(ObjectRef),
    Alt(ObjectRef),
    Click(ObjectRef),
    Table(StoryRef),
    PageName(usize),
    /// Paragraph and run formatting can affect a read of the same paragraph.
    Format(StoryRef, usize),
}

impl Footprint {
    fn of(change: &Change) -> Option<Self> {
        Some(match change {
            Change::ReplaceInline {
                story,
                paragraph: None,
                ..
            }
            | Change::SetStoryText { story, .. } => Self::Story(story.clone()),
            Change::ReplaceInline {
                story,
                paragraph: Some(paragraph),
                ..
            }
            | Change::SetParagraphText {
                story, paragraph, ..
            } => Self::Paragraph(story.clone(), *paragraph),
            Change::SetRunText {
                story,
                paragraph,
                run,
                ..
            } => Self::Run(story.clone(), *paragraph, *run),
            Change::SetAttribute {
                object, attribute, ..
            } => Self::Attribute(object.clone(), *attribute),
            Change::SetPictureAlt { object, .. } | Change::SetShapeLabels { object, .. } => {
                Self::Alt(object.clone())
            },
            Change::SetShapeClick { object, .. } => Self::Click(object.clone()),
            // A connector label can expand a self-closing start tag, so a
            // later style or label edit must see it before planning.
            Change::SetConnector { object, .. } | Change::SetGraphicProperties { object, .. } => {
                Self::Graphic(object.clone())
            },
            Change::SetTableProperties { target, .. } => Self::Table(target.clone()),
            Change::SetPageLayout { page, .. }
            | Change::SetPageSettings { page, .. }
            | Change::SetPageName { page, .. } => Self::PageName(*page),
            Change::SetTextProperties {
                story, paragraph, ..
            } => Self::Format(story.clone(), *paragraph),
            _ => return None,
        })
    }
}

/// What the pending run writes inside one story.
#[derive(Default)]
struct StoryWrites {
    /// The whole story is replaced.
    whole: bool,
    /// Paragraph sets, and the run sets per paragraph.
    paragraphs: HashSet<usize>,
    runs: HashSet<usize>,
}

impl StoryWrites {
    fn touches(&self, paragraph: Option<usize>) -> bool {
        self.whole
            || paragraph.is_none_or(|p| self.paragraphs.contains(&p) || self.runs.contains(&p))
    }
}

/// The pending writes, indexed so a new set's overlap check and same-target
/// replacement cost O(1) in the run's length.
#[derive(Default)]
struct Index {
    stories: HashMap<StoryRef, StoryWrites>,
    // Page writes always close the run on overlap. Keep the wire index of
    // any item whose outcome depends on the page style alone.
    pages: HashMap<usize, Option<usize>>,
    names: HashSet<String>,
    linked: bool,
    roles: bool,
    /// Objects with a new coordinate or extent, and whether they also have a
    /// new turn or mirror.
    placed: HashMap<ObjectRef, bool>,
    /// Paragraphs with pending formatting, or a whole table cell.
    formats: HashMap<StoryRef, StoryWrites>,
    /// Positions of replaceable text and derived graphic styles.
    positions: HashMap<Footprint, usize>,
    // Existing groups before a drawing, or existing comments per slide.
    ordinals: Vec<usize>,
}

fn turns(attribute: Attribute) -> bool {
    matches!(
        attribute,
        Attribute::Transform | Attribute::MirrorHorizontal | Attribute::MirrorVertical
    )
}

impl Index {
    /// Whether `footprint` must see the result of a pending write: it
    /// overlaps one at another granularity, or renames a page twice.
    fn overlaps(&self, footprint: &Footprint) -> bool {
        let formatted = |story: &StoryRef, paragraph| {
            self.formats
                .get(story)
                .is_some_and(|f| f.touches(paragraph))
        };
        match footprint {
            Footprint::Story(story) => {
                formatted(story, None)
                    || self.stories.get(story).is_some_and(|writes| {
                        !writes.paragraphs.is_empty() || !writes.runs.is_empty()
                    })
            },
            Footprint::Paragraph(story, paragraph) => {
                formatted(story, Some(*paragraph))
                    || self
                        .stories
                        .get(story)
                        .is_some_and(|writes| writes.whole || writes.runs.contains(paragraph))
            },
            Footprint::Run(story, paragraph, _) => {
                formatted(story, Some(*paragraph))
                    || self
                        .stories
                        .get(story)
                        .is_some_and(|writes| writes.whole || writes.paragraphs.contains(paragraph))
            },
            Footprint::Attribute(object, attribute) => {
                !matches!(attribute, Attribute::Name | Attribute::ZIndex)
                    && self
                        .placed
                        .get(object)
                        .is_some_and(|turned| *turned || turns(*attribute))
            },
            // A second edit of the same object reads its new graphic style.
            // A new click listener and a new SVG label can share the
            // insertion point. Each needs to see where the other landed.
            Footprint::Alt(object) | Footprint::Click(object) => {
                self.positions.contains_key(&Footprint::Alt(object.clone()))
                    || self
                        .positions
                        .contains_key(&Footprint::Click(object.clone()))
            },
            Footprint::Graphic(_) => self.positions.contains_key(footprint),
            Footprint::Table(target) => {
                self.positions.contains_key(footprint) || self.stories.contains_key(target)
            },
            Footprint::PageName(page) => self.pages.contains_key(page),
            Footprint::Format(story, paragraph) => self
                .stories
                .get(story)
                .is_some_and(|writes| writes.touches(Some(*paragraph))),
        }
    }

    fn record(&mut self, footprint: &Footprint) {
        match footprint {
            Footprint::Story(story) => self.stories.entry(story.clone()).or_default().whole = true,
            Footprint::Paragraph(story, paragraph) => {
                self.stories
                    .entry(story.clone())
                    .or_default()
                    .paragraphs
                    .insert(*paragraph);
            },
            Footprint::Run(story, paragraph, _) => {
                self.stories
                    .entry(story.clone())
                    .or_default()
                    .runs
                    .insert(*paragraph);
            },
            Footprint::Attribute(object, attribute) => {
                if !matches!(attribute, Attribute::Name | Attribute::ZIndex) {
                    *self.placed.entry(object.clone()).or_default() |= turns(*attribute);
                }
            },
            Footprint::Alt(_) | Footprint::Click(_) | Footprint::Graphic(_) => {},
            Footprint::PageName(_) => {},
            Footprint::Table(story) => self.formats.entry(story.clone()).or_default().whole = true,
            Footprint::Format(story, paragraph) => {
                self.formats
                    .entry(story.clone())
                    .or_default()
                    .paragraphs
                    .insert(*paragraph);
            },
        }
    }
}

#[derive(Clone, Copy)]
enum Append {
    Slides(usize),
    Drawings { shapes: usize, connectors: usize },
    GroupsBefore(usize),
    Comments(usize),
    Notes,
    NoteRuns { paragraph: usize, next: usize },
    NoteLinks { paragraph: usize, run: usize },
}

/// A pending run of coalesced sets on one base snapshot.
pub(crate) struct Run {
    base: Odp,
    append: Option<(usize, Append)>,
    changes: Vec<Change>,
    index: Index,
    first_index: Option<usize>,
    last_set: Option<usize>,
    removals: Vec<&'static str>,
    staged: usize,
}

impl Odp {
    /// Plan a coalescable set: a direct positional path (never a query,
    /// `/metadata` or an identity predicate, which an earlier pending
    /// rename could change), resolved against this snapshot. `None` when the
    /// set must take the ordinary route.
    pub(crate) fn set_plan(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
        replay: bool,
    ) -> Result<Option<Plan>> {
        if crate::format::odf_metadata::is_target(target) {
            return Ok(None);
        }
        let Some(path) = target.path() else {
            return Ok(None);
        };
        let positional = path.path().steps().iter().all(|step| {
            step.predicates()
                .iter()
                .all(|predicate| matches!(predicate, litchi_core::selector::Predicate::Index(_)))
        });
        if !positional {
            return Ok(None);
        }
        let nodes = resolve_nodes(self, target, limits)?;
        // Hyperlinks and presentation settings have their own write handlers.
        if nodes.iter().any(|node| {
            matches!(
                node.element(),
                crate::format::odp::Kind::Hyperlink
                    | crate::format::odp::Kind::Comment
                    | crate::format::odp::Kind::Presentation
            )
        }) {
            return Ok(None);
        }
        let mut plan = plan_set(&nodes, props, limits, replay)?;
        // Resolve a rename separately when the link or show can reject it,
        // so warning mode can retry the remaining keys on the right item.
        if let Some((_, name)) = props.iter().find(|(k, _)| k.eq_ignore_ascii_case("name")) {
            let xml = self.content_xml()?;
            if name.as_text().is_some_and(|s| s.contains(','))
                || *self.0.reference_names.get_or_init(|| {
                    ["target=", "target ", "idref", ":begin=", ":end="]
                        .iter()
                        .any(|s| xml.contains(s))
                })
            {
                return Ok(None);
            }
        }
        plan.placeholder_path = path.path().steps().iter().any(|step| {
            step.name().eq_ignore_ascii_case("ph")
                || step.name().eq_ignore_ascii_case("placeholder")
        });
        Ok((!plan.separate && plan.cell_text.is_empty()).then_some(plan))
    }
}

impl Run {
    pub(crate) fn new(base: &Odp) -> Self {
        Self {
            base: base.clone(),
            append: None,
            changes: Vec::new(),
            index: Index::default(),
            first_index: None,
            last_set: None,
            removals: Vec::new(),
            staged: 0,
        }
    }

    /// Append consecutive text boxes or connectors to an already open slide.
    /// Preserve mixed drawing order in one splice. A reference that needs
    /// a pending object closes the run before ordinary dispatch.
    #[inline(never)]
    pub(crate) fn append(
        &mut self,
        parent: &crate::path::PathArg<'_>,
        node: &crate::NewNode<'_>,
        limits: &SemanticLimits,
        index: usize,
        replay: bool,
    ) -> Option<crate::path::Path<'static>> {
        use super::{Item, Kind, Nav, object_kind};
        if !matches!(node.placement(), None | Some(crate::Placement::End))
            || self.append.is_none() && !self.changes.is_empty()
        {
            return None;
        }
        if replay
            && (node.kind_name() == "slide" || matches!(self.append, Some((_, Append::Slides(_)))))
        {
            return self.append_slide(parent, node, limits, index);
        }
        let kind = match node.kind_name() {
            "notes" => return self.append_note(parent, node, limits, index),
            "run" | "hyperlink"
                if parent
                    .path()
                    .steps()
                    .get(1)
                    .is_some_and(|p| p.name().eq_ignore_ascii_case("notes")) =>
            {
                return self.append_note(parent, node, limits, index);
            },
            "comment" => Kind::Comment,
            "connector" => Kind::Connector,
            "group" => Kind::Group,
            "shape"
                if node.props().iter().all(|(key, _)| {
                    matches!(
                        key.as_str(),
                        "name"
                            | "x"
                            | "y"
                            | "width"
                            | "height"
                            | "text"
                            | "rotation"
                            | "fill"
                            | "opacity"
                            | "gradient"
                            | "pattern"
                    ) || super::super::graphic::PEN
                        .iter()
                        .any(|(_, s)| key.eq_ignore_ascii_case(s.name))
                        || key.eq_ignore_ascii_case("lineColor")
                }) =>
            {
                Kind::Shape
            },
            _ => return None,
        };
        let slide = crate::path::resolve::get(&Nav::new(&self.base), parent).ok()?;
        let Item::Slide(page) = *slide.item() else {
            return None;
        };
        if kind == Kind::Comment {
            let ordinal = match self.append {
                None => {
                    use litchi_odp::annotation::Position;
                    let existing = self.base.annotations().ok()?;
                    if !existing.is_empty() {
                        self.index.ordinals.resize(slide.scene().pages().len(), 0);
                        for info in existing {
                            let on = match info.anchor.position() {
                                Position::Page { index } => *index,
                                Position::Shape { page_index, .. } => *page_index,
                                _ => continue,
                            };
                            *self.index.ordinals.get_mut(on)? += 1;
                        }
                    }
                    self.index.ordinals.get(page).copied().unwrap_or(0)
                },
                Some((on, Append::Comments(n))) if page == on => n,
                Some((on, Append::Comments(_))) if page > on => {
                    self.index.ordinals.get(page).copied().unwrap_or(0)
                },
                _ => return None,
            };
            let bytes = node
                .props()
                .iter()
                .map(|(_, v)| v.as_text().map_or(0, str::len))
                .sum::<usize>();
            let staged = self.staged.checked_add(bytes)?;
            if staged > limits.max_staged_bytes() {
                return None;
            }
            let Change::WriteComment { annotation, .. } =
                super::comments::plan(&slide, node.props(), limits, replay).ok()??
            else {
                return None;
            };
            if let Some(Change::AppendComments { page: on, comments }) = self.changes.last_mut()
                && *on == page
            {
                comments.push(*annotation);
            } else {
                self.changes.push(Change::AppendComments {
                    page,
                    comments: vec![*annotation],
                });
            }
            self.first_index.get_or_insert(index);
            self.staged = staged;
            self.append = Some((page, Append::Comments(ordinal + 1)));
            return Some(super::drawing_path(&slide, kind, ordinal));
        }
        // Every insertion into an indexed list resolves its visible
        // slot before subsequent positional references are interpreted.
        if node.props().get(crate::Key::wire("zorder")).is_some()
            || self.append.is_none()
                && slide
                    .scene()
                    .page(page)?
                    .objects()
                    .iter()
                    .any(|o| o.z_index().is_some())
        {
            return None;
        }
        let objects = slide.scene().page(page)?.objects();
        let mut run = match self.append {
            Some((p, run)) if page == p => run,
            Some(_) => return None,
            None if objects.is_empty() => return None,
            None if kind == Kind::Group => {
                let mut groups = 0;
                for object in objects {
                    self.index.ordinals.push(groups);
                    groups += usize::from(object_kind(object) == kind);
                }
                Append::GroupsBefore(objects.len())
            },
            None => {
                let mut shapes = 0;
                let mut connectors = 0;
                for object in objects {
                    match object_kind(object) {
                        Kind::Shape => shapes += 1,
                        Kind::Connector => connectors += 1,
                        _ => {},
                    }
                }
                Append::Drawings { shapes, connectors }
            },
        };
        if kind == Kind::Group {
            let Append::GroupsBefore(boundary) = run else {
                return None;
            };
            // The dump closes disjoint blocks in descending order. Their
            // positions in the original list are still current.
            if !node
                .props()
                .get(crate::Key::wire("shapes"))?
                .as_text()?
                .bytes()
                .all(|b| b.is_ascii_digit() || b == b',')
            {
                return None;
            }
            let group = super::group::addition(&self.base, page, node, limits).ok()?;
            let Change::Group { members, .. } = &group else {
                return None;
            };
            let (&last, rest) = members.split_last()?;
            if last >= boundary {
                return None;
            }
            let ordinal = self.index.ordinals[last]
                - rest
                    .iter()
                    .filter(|&&i| object_kind(&objects[i]) == kind)
                    .count();
            self.first_index.get_or_insert(index);
            self.append = Some((page, Append::GroupsBefore(*members.first()?)));
            self.changes.push(group);
            return Some(super::drawing_path(&slide, kind, ordinal));
        }
        let Append::Drawings { shapes, connectors } = &mut run else {
            return None;
        };
        let count = if kind == Kind::Connector {
            connectors
        } else {
            shapes
        };
        let ordinal = *count;
        *count += 1;
        let mut area = None;
        let change = if kind == Kind::Connector {
            // A path or an ID can depend on earlier additions. A numeric
            // position either still names the same object or is out of
            // range on the snapshot, which also ends the run.
            if self.append.is_some()
                && ["from", "to"].iter().any(|k| {
                    node.props()
                        .get(crate::Key::wire(*k))
                        .and_then(|v| v.as_text())
                        .is_some_and(|s| s.parse::<usize>().is_err())
                })
            {
                return None;
            }
            super::connector::insertion(&self.base, page, node, limits)
                .ok()?
                .0
        } else {
            let v = super::admit(&self.base, None, kind, node.props(), limits).ok()?;
            area = v.area;
            let text_box =
                super::new_text_box(v.geometry, v.name, v.text.unwrap_or_default()).ok()?;
            // The planner publishes styled boxes after plain boxes. Once it
            // defers one insertion, defer subsequent boxes in the same run.
            let transform = match v.placement {
                Some(placement) => placement.of_new(&text_box.geometry).ok()?,
                None => None,
            };
            if v.graphic.is_empty()
                && v.z_index.is_none()
                && transform.is_none()
                && !matches!(
                    self.changes.last(),
                    Some(Change::InsertStyledTextBox { .. } | Change::InsertConnector { .. })
                )
            {
                Change::InsertTextBox { page, text_box }
            } else {
                Change::InsertStyledTextBox {
                    page,
                    text_box: Box::new(text_box),
                    properties: v.graphic,
                    format: v.format,
                    z_index: v.z_index,
                    transform,
                }
            }
        };
        let bytes = match &change {
            Change::InsertTextBox { text_box, .. } => text_box.text.len(),
            Change::InsertStyledTextBox { text_box, .. } => text_box.text.len(),
            Change::InsertConnector { connector, .. } => {
                connector.text.as_ref().map_or(0, String::len)
            },
            _ => return None,
        };
        let staged = self.staged.checked_add(bytes)?;
        if staged > limits.max_staged_bytes() {
            return None;
        }
        self.first_index.get_or_insert(index);
        self.staged = staged;
        if let Some(definition) = area {
            self.changes.push(*definition);
        }
        self.changes.push(change);
        self.append = Some((page, run));
        Some(super::drawing_path(&slide, kind, ordinal))
    }

    /// The snapshot the run's sets resolve against.
    pub(crate) fn base(&self) -> &Odp {
        &self.base
    }

    /// The wire index of the first staged set.
    pub(crate) fn first_index(&self) -> Option<usize> {
        self.first_index
    }

    /// Whether `plan` must see the published result of the pending run, or
    /// would exceed its staging bound.
    pub(crate) fn requires_barrier(&self, plan: &Plan, limits: &SemanticLimits) -> bool {
        if self.append.is_some()
            || self.index.roles
                && (plan.placeholder_path
                    || plan.style_read.is_some()
                    || plan
                        .changes
                        .iter()
                        .any(|c| matches!(c, Change::SetGraphicProperties { .. })))
            || self.changes.len() + plan.changes.len() > limits.max_expanded_targets()
            || self.staged.saturating_add(plan.staged) > limits.max_staged_bytes()
        {
            return !self.changes.is_empty();
        }
        if let Some((story, paragraph)) = &plan.style_read
            && (self
                .index
                .formats
                .get(story)
                .is_some_and(|w| w.touches(*paragraph))
                || self
                    .index
                    .stories
                    .get(story)
                    .is_some_and(|w| w.touches(*paragraph))
                || self
                    .index
                    .positions
                    .contains_key(&Footprint::Graphic(story.object.clone())))
        {
            return true;
        }
        // A placement is worked out from the one before.
        if let Some(object) = &plan.placement_read
            && self.index.placed.get(object) == Some(&true)
        {
            return true;
        }
        plan.changes.iter().any(|change| {
            // A slide jump uses the target's current name. A rename must
            // also see references introduced earlier in this batch.
            if matches!(change, Change::SetPageName { name, .. } if self.index.names.contains(name))
                || !self.index.names.is_empty() && matches!(change, Change::SetShapeClick { .. })
                || self.index.linked && matches!(change, Change::SetPageName { .. })
            {
                return true;
            }
            !matches!(change, Change::AreaFill { .. })
                && Footprint::of(change).is_none_or(|footprint| self.index.overlaps(&footprint))
        })
    }

    /// Stage a plan admitted by [`Self::requires_barrier`]: a set of a text
    /// target already pending replaces the pending value.
    pub(crate) fn stage(&mut self, plan: Plan, index: usize) -> Result<bool> {
        self.last_set = Some(index);
        self.removals = plan.removals;
        let mut changed = false;
        let mut slide = None;
        let mut settings = false;
        self.first_index.get_or_insert(index);
        self.staged = self.staged.saturating_add(plan.staged);
        for change in plan.changes {
            if let Change::SetPageName { name, .. } = &change {
                self.index.names.insert(name.clone());
            }
            self.index.linked |= matches!(change, Change::SetShapeClick { .. });
            self.index.roles |= matches!(
                change,
                Change::SetAttribute {
                    attribute: Attribute::Placeholder,
                    ..
                }
            );
            let Some(footprint) = Footprint::of(&change) else {
                if matches!(change, Change::AreaFill { .. }) {
                    self.changes.push(change);
                }
                continue;
            };
            match &change {
                Change::SetPageSettings { .. } => settings = true,
                Change::SetPageLayout { page, name } => {
                    changed |=
                        self.base.scene()?.page(*page).and_then(|p| p.layout()) != name.as_deref();
                },
                Change::SetPageName { page, name } => {
                    changed |= self.base.scene()?.page(*page).and_then(|p| p.name()) != Some(name);
                },
                _ if !changed => changed = self.changes_input(&footprint, &change)?,
                _ => {},
            }
            let indexed = matches!(
                footprint,
                Footprint::Attribute(_, Attribute::Name | Attribute::Placeholder)
                    | Footprint::Story(_)
                    | Footprint::Paragraph(..)
                    | Footprint::Run(..)
                    | Footprint::Graphic(_)
                    | Footprint::Click(_)
                    | Footprint::Alt(_)
                    | Footprint::Table(_)
            );
            if indexed {
                if let Some(&position) = self.index.positions.get(&footprint) {
                    self.changes[position] = change;
                    continue;
                }
                self.index
                    .positions
                    .insert(footprint.clone(), self.changes.len());
            }
            if let Footprint::PageName(page) = footprint {
                slide = Some(page);
            } else {
                self.index.record(&footprint);
            }
            self.changes.push(change);
        }
        // A second assignment on this slide always starts another run. Let
        // the planner report equality when it resolves the page style.
        if let Some(page) = slide {
            self.index
                .pages
                .insert(page, (!changed && settings).then_some(index));
        }
        Ok(changed || settings)
    }

    fn changes_input(&self, key: &Footprint, change: &Change) -> Result<bool> {
        if let Some(&i) = self.index.positions.get(key) {
            return Ok(self.changes[i] != *change);
        }
        let scene = self.base.scene()?;
        Ok(match change {
            Change::SetAttribute {
                object,
                attribute: Attribute::Name,
                value,
            } => scene.object(object).and_then(|o| o.name()) != value.as_deref(),
            Change::SetAttribute {
                object,
                attribute: Attribute::Placeholder,
                value,
            } => scene.object(object).and_then(|o| o.class()) != value.as_deref(),
            Change::SetShapeLabels { object, labels } => scene.object(object).is_none_or(|o| {
                labels
                    .iter()
                    .zip([o.title(), o.description()])
                    .any(|(value, old)| value.is_some() && value.as_deref() != old)
            }),
            Change::SetStoryText { story, text } => {
                scene.story(story).is_none_or(|s| s.text() != *text)
            },
            Change::SetParagraphText {
                story,
                paragraph,
                text,
            } => scene
                .story(story)
                .and_then(|s| s.paragraphs().get(*paragraph))
                .is_none_or(|p| p.text() != text),
            Change::SetRunText {
                story,
                paragraph,
                run,
                text,
            } => scene
                .story(story)
                .and_then(|s| s.paragraphs().get(*paragraph))
                .and_then(|p| p.runs().get(*run))
                .is_none_or(|r| r.text() != text),
            _ => true,
        })
    }

    pub(crate) fn removals(&self, index: usize) -> &[&'static str] {
        if self.last_set == Some(index) {
            &self.removals
        } else {
            &[]
        }
    }

    /// Publish the run as one leaf commit.
    pub(crate) fn commit(
        self,
        limits: &SemanticLimits,
        reported: &mut Vec<(usize, bool)>,
    ) -> Result<(Odp, WriteCommit)> {
        let mut unchanged = Vec::new();
        // Independent stories can all be replaced in one splice before
        // formatting their new paragraphs. Overlaps already closed the run.
        let commit = if matches!(self.append, Some((_, Append::Slides(_)))) {
            // All page positions are now known. Attach the boxes in input
            // order after inserting their parents in the same package edit.
            let (pages, boxes): (Vec<_>, Vec<_>) = self
                .changes
                .into_iter()
                .partition(|c| matches!(c, Change::InsertSlide { .. }));
            super::commit_reporting(&self.base, &pages, &boxes, limits, &mut unchanged)?
        } else if matches!(self.append, Some((_, Append::NoteRuns { .. })))
            || !self.index.formats.is_empty() && !self.index.stories.is_empty()
        {
            let (text, rest): (Vec<_>, Vec<_>) = self.changes.into_iter().partition(|change| {
                matches!(
                    change,
                    Change::SetStoryText { .. }
                        | Change::ReplaceInline { .. }
                        | Change::SetParagraphText { .. }
                        | Change::InsertRun { .. }
                )
            });
            super::commit_reporting(&self.base, &text, &rest, limits, &mut unchanged)?
        } else {
            super::commit_reporting(&self.base, &[], &self.changes, limits, &mut unchanged)?
        };
        if let Some(index) = self.last_set
            && Some(index) == self.first_index
            && commit.patch.is_noop()
        {
            reported.push((index, false));
        } else {
            for page in unchanged {
                if let Some(&Some(index)) = self.index.pages.get(&page) {
                    reported.push((index, false));
                }
            }
        }
        Ok((self.base, commit))
    }
}
