//! Unified native-backed writes for legacy PowerPoint presentations.
//!
//! The adapter resolves paths and scoped queries against the existing read
//! navigation, validates properties through the shared registry, and submits
//! the complete call to one native [`litchi_ppt::Package::edit`] transaction.
//! The native owner remains responsible for dependency checks and publication;
//! this module does not maintain a second presentation model or rewrite raw
//! streams itself.

pub(crate) mod add_shape;
pub(crate) mod add_slide;
pub(crate) mod add_table;
mod chart;
mod combined;
mod connector;
mod presentation;
mod remove;
mod ruler;
use add_shape::add_shape;
use presentation::{dimension_plan, master_id};
pub(crate) use remove::remove_with_limits;
use ruler::ruler_plans;
pub(crate) mod coalesce;
pub(crate) mod elements;
mod equations;
pub(crate) mod find;
pub(crate) mod fonts;
mod group;
pub(crate) mod media;
mod notes;
mod ole;
mod paragraph;
pub(crate) mod picture;
mod stacking;
use text::native_edit_error;
mod table;
mod text;

use std::collections::HashSet;
use std::mem::size_of;

use litchi_core::{FileFormat, Position};
use litchi_ppt::Anchor;
use litchi_ppt::slide_order::{
    BackgroundEdit, BackgroundTarget, ShapeTextReplacement, SlideAdvance, SlideTransitionVisual,
};
use litchi_ppt::text_edit::Target as NativeTarget;

use super::node::Node;
use super::spec::{
    Kind, NOTES_WRITE_TABLE, PARAGRAPH_WRITE_TABLE, PLACEHOLDER_WRITE_TABLE, SHAPE_WRITE_TABLE,
    SLIDE_WRITE_TABLE, ShapeSetter, SlideSetter, TextSetter,
};
use super::styles::background;
use super::{Nav, Ppt};
use crate::error::{Code, Error, Result};
use crate::path::PathArg;
use crate::path::navigate::ElementKind as _;
use crate::placement::Placement;
use crate::props::{IntoProps, Props};
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::Scalar;

/// The native proof and immutable endpoints of one unified PPT write.
/// The patch a PPT write step retains: a primary edit, or a metadata or
/// equation edit.
pub(crate) type StepPatch = crate::format::ole_metadata::StepPatch<litchi_ppt::Patch, SidePatch>;

/// A PPT write step outside the primary edit.
pub(crate) enum SidePatch {
    /// A document-property transaction.
    Metadata(litchi_ppt::package::metadata::Patch),
    Combined {
        before: Vec<u8>,
        after: Vec<u8>,
    },
    Chart {
        before: Vec<u8>,
        after: Vec<u8>,
    },
    /// An equation edit, with both package images.
    #[cfg(feature = "equation")]
    Equation {
        before: Vec<u8>,
        after: Vec<u8>,
    },
}

impl crate::format::ole_metadata::Endpoints for SidePatch {
    fn before_image(&self) -> &[u8] {
        match self {
            Self::Metadata(patch) => patch.before_bytes(),
            Self::Chart { before, .. } | Self::Combined { before, .. } => before,
            #[cfg(feature = "equation")]
            Self::Equation { before, .. } => before,
        }
    }

    fn after_image(&self) -> &[u8] {
        match self {
            Self::Metadata(patch) => patch.after_bytes(),
            Self::Chart { after, .. } | Self::Combined { after, .. } => after,
            #[cfg(feature = "equation")]
            Self::Equation { after, .. } => after,
        }
    }
}

pub(crate) struct WriteCommit {
    pub(crate) before: Ppt,
    pub(crate) after: Ppt,
    pub(crate) patch: StepPatch,
    pub(crate) operations: usize,
    pub(crate) snapshot_bytes: usize,
}

#[derive(Debug, Clone, Default)]
struct ShapeValues {
    source: Option<std::sync::Arc<str>>,
    order: Option<Position>,
    drawing: Vec<litchi_ppt::slide_order::DrawingChange>,
    text: Option<String>,
    geometry: [Option<i64>; 4],
    flips: [Option<bool>; 2],
}

impl ShapeValues {
    fn has_geometry(&self) -> bool {
        self.geometry.iter().any(Option::is_some)
    }

    fn charge(&self) -> usize {
        self.text
            .as_ref()
            .map_or(0, String::len)
            .saturating_add(if self.has_geometry() {
                4 * size_of::<i64>()
            } else {
                0
            })
            .saturating_add(if self.flips != [None; 2] {
                size_of::<[Option<bool>; 2]>()
            } else {
                0
            })
            .saturating_add(self.drawing.iter().fold(0usize, |n, d| {
                use litchi_ppt::slide_order::DrawingChange::*;
                n.saturating_add(size_of_val(d)).saturating_add(match d {
                    Name(s) | Description(s) => s.len(),
                    ColumnWidths(widths) => size_of_val(widths.as_slice()),
                    Image { data, .. } => data.len(),
                    GradientStops { stops, .. } => size_of_val(stops.as_ref()),
                    _ => 0,
                })
            }))
            .saturating_add(2 * size_of::<usize>())
    }
}

#[derive(Debug, Clone, Default)]
struct SlideValues {
    name: Option<String>,
    title: Option<String>,
    background: Option<Box<BackgroundEdit>>,
    layout: Option<litchi_ppt::writer::spec::SlideLayoutType>,
    master_id: Option<u32>,
    speed: Option<litchi_ppt::TransitionSpeed>,
    notes: Option<String>,
    hidden: Option<bool>,
    advance_click: Option<bool>,
    advance_time: Option<Option<u32>>,
    effect: Option<(litchi_ppt::TransitionType, litchi_ppt::TransitionDirection)>,
}

#[derive(Debug, Clone)]
struct ShapePlan {
    drawing: Vec<litchi_ppt::slide_order::DrawingChange>,
    target: NativeTarget,
    text: Option<String>,
    anchor: Option<Anchor>,
    flips: [Option<bool>; 2],
}

#[derive(Debug, Clone)]
struct SlidePlan {
    background: Option<Box<BackgroundEdit>>,
    insert_timing: bool,
    layout: Option<litchi_ppt::writer::spec::SlideLayoutType>,
    master_id: Option<u32>,
    position: Position,
    hidden: Option<bool>,
    advance: Option<SlideAdvance>,
    visual: Option<SlideTransitionVisual>,
}

#[derive(Debug, Clone)]
struct SlideTextPlan {
    position: Position,
    text: String,
}

#[derive(Debug, Clone)]
enum Plan {
    Ole(Box<ole::Input>),
    Media(Box<media::Input>),
    Picture(NativeTarget, std::sync::Arc<str>),
    Element(elements::Action),
    Member(Box<stacking::Member>),
    Paragraphs {
        replacement: ShapeTextReplacement,
        count: usize,
    },
    Tabs(NativeTarget, Position, Box<[litchi_ppt::TextTabStop]>),
    Ruler {
        target: NativeTarget,
        paragraph: Option<Position>,
        margin: Option<i16>,
        indent: Option<i16>,
    },
    Preferences(litchi_ppt::slide_order::Preferences),
    PhotoAlbum(Option<litchi_ppt::PhotoAlbumChange>),
    MasterBackground(u32, Box<BackgroundEdit>),
    MasterName(u32, String),
    Scheme([Option<[u8; 3]>; 8]),
    Dimensions(
        litchi_ppt::DocumentDimensions,
        Option<litchi_ppt::SlideSizeType>,
        Option<litchi_ppt::DocumentDimensions>,
    ),
    Shape(ShapePlan),
    Slide(SlidePlan),
    SlideName(SlideTextPlan),
    Title(SlideTextPlan),
    Notes(SlideTextPlan),
    NotesStyle(Position, notes::Style),
}

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum TargetIdentity {
    Master(u32),
    Theme,
    Presentation,
    Slide(usize),
    Member(usize, std::sync::Arc<[usize]>),
    Shape {
        slide: usize,
        shape: usize,
    },
    Notes(usize),
    Comment {
        slide: usize,
        index: usize,
    },
    Equation {
        slide: usize,
        shape: u32,
    },
    Column(table::Address, usize),
    Row(table::Address, usize),
    Cell(table::Address, usize, usize),
    CellRun(table::Address, (Position, Position), usize),
    Hyperlink {
        slide: usize,
        shape: usize,
        run: Option<(usize, usize)>,
    },
    Run {
        slide: usize,
        shape: usize,
        paragraph: usize,
        run: usize,
    },
    Paragraph {
        slide: usize,
        shape: usize,
        paragraph: usize,
    },
}

/// The kind of element one PPT write targets; a write's targets share one.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum TargetClass {
    Slide,
    Shape,
    Notes,
    Paragraph,
}

impl TargetClass {
    fn of(node: &Node<'_>) -> Self {
        match node.element() {
            Kind::Slide => Self::Slide,
            Kind::Notes => Self::Notes,
            Kind::Paragraph => Self::Paragraph,
            _ => Self::Shape,
        }
    }
}

/// The bounded staging charge for one selected slide position.  The native
/// edit retains the complete before/after artifacts separately; this charge
/// covers only the resolved structural target list.
const STRUCTURAL_TARGET_BYTES: usize = size_of::<usize>();

/// Set one PPT target with the snapshot budget left by an outer transaction.
/// The budget is threaded to the native editor preflight so a previous leaf
/// cannot consume the full per-transaction limit before this editor captures
/// its before image.
pub(crate) fn set_with_snapshot_budget<'p, 'v>(
    file: &Ppt,
    target: TargetArg<'p>,
    props: impl IntoProps<'v>,
    limits: &SemanticLimits,
    snapshot_budget: usize,
    pending: Option<&litchi_ppt::package::edit::SlideRemovals>,
) -> Result<WriteCommit> {
    file.admit_edit_for_write()?;
    let props = Props::from_props(props)?;
    if crate::format::ole_metadata::is_target(&target) {
        authored_charge(&props, 1, limits)?;
        return file.set_metadata(&props, limits);
    }
    let mut nodes = resolve_nodes(file, &target, limits, pending)?;
    let authored = authored_charge(&props, nodes.len(), limits)?;
    if props.get(crate::Key::wire("ungroup")).is_some() {
        return group::ungroup(file, &nodes, &props, limits, snapshot_budget);
    }
    let mixed = combined::Storage::split(&nodes, &props);
    let props = mixed.as_ref().map_or(&props, |(_, _, primary)| primary);
    if nodes.iter().any(|node| node.element() == Kind::Chart) && chart::requested(props) {
        return chart::set(file, &nodes, props, limits, snapshot_budget);
    }
    let root_metadata = matches!(nodes.as_slice(), [root] if root.element() == Kind::Presentation)
        && props.iter().any(|(key, _)| {
            super::spec::METADATA_KEYS
                .iter()
                .any(|k| key.eq_ignore_ascii_case(k))
        });
    let equations = nodes.iter().any(|node| node.element() == Kind::Equation);
    if equations && nodes.iter().any(|node| node.element() != Kind::Equation) {
        return Err(unsupported_target(
            "one PPT write cannot mix equations with other targets",
        ));
    }
    if props.len() > 1 {
        if root_metadata {
            return file.set_root_metadata(props, limits);
        }
        if equations {
            return equations::set_equations(file, &nodes, props, limits);
        }
    }
    // A matching property can still be part of an invalid combination.
    // Resolve and admit every multi-property request on every target before
    // comparing any values, without opening a mutable native transaction.
    let all = if props.len() >= 128 {
        u128::MAX
    } else {
        (1u128 << props.len()) - 1
    };
    let mut masks = vec![all; nodes.len()];
    let complete = if root_metadata || equations {
        None
    } else {
        match stacking::plan(file, &nodes, props, &masks, limits) {
            Ok(batch) => {
                admit_plans(&batch.plans, &batch.spans, authored, limits)?;
                Some(batch)
            },
            // A single projected value can have no writable encoding (for
            // example an unknown transition or a grouped run). Charge the
            // selection and require exact identity on every target. Never
            // discard a compound conflict or a resource error this way.
            Err(error)
                if mixed.is_none()
                    && props.len() == 1
                    && matches!(
                        error.code(),
                        Code::InvalidValue
                            | Code::UnsupportedCapability
                            | Code::UnsupportedType
                            | Code::OutOfRange
                    ) =>
            {
                bound(
                    LimitKind::StagedBytes,
                    authored.saturating_add(nodes.len().saturating_mul(size_of::<Plan>())),
                    limits.max_staged_bytes(),
                )?;
                for node in &nodes {
                    if remaining(node, props, limits)? != 0 {
                        return Err(error);
                    }
                }
                return identity_commit(file, limits, snapshot_budget);
            },
            Err(error) => return Err(error),
        }
    };
    for (mask, node) in masks.iter_mut().zip(&nodes) {
        *mask = remaining(node, props, limits)? & all;
    }
    let first = mixed
        .as_ref()
        .map(|(owner, side, _)| owner.apply(file, &nodes, side, limits, snapshot_budget))
        .transpose()?;
    if masks.iter().all(|&m| m == 0) {
        return match first {
            Some(commit) => Ok(commit),
            None => identity_commit(file, limits, snapshot_budget),
        };
    }
    if root_metadata {
        return file.set_root_metadata(props, limits);
    }
    let prepared = if let Some(batch) = complete.filter(|_| masks.iter().all(|&m| m == all)) {
        batch
    } else {
        let mut active = masks.iter();
        nodes.retain(|_| active.next() != Some(&0));
        masks.retain(|m| *m != 0);
        if equations {
            return equations::set_equations(file, &nodes, props, limits);
        }
        stacking::plan(file, &nodes, props, &masks, limits)?
    };
    // The prepared targets own their data. Release the query's slide and
    // shape projections before opening the native edit.
    drop(nodes);
    drop(masks);
    let input = first.as_ref().map_or(file, |commit| &commit.after);
    let native = stage_plans(
        input,
        prepared.plans,
        &prepared.spans,
        &prepared.fonts,
        limits,
        snapshot_budget,
    )
    .map_err(|e| connector::annotate(e, props))?;
    file.check_source_for_write()?;
    let last = finish_commit(input, native, limits)?;
    if let (Some((storage, _, _)), Some(first)) = (mixed, first) {
        return storage.join(first, last, snapshot_budget);
    }
    Ok(last)
}

/// Direct shape and coalesced text writes must observe the same style
/// ownership check as edits addressed through paragraph nodes.
fn check_shape_text(file: &Ppt, slide: usize, shape_id: u32) -> Result<()> {
    file.reader()?
        .shared_shape_text_runs(slide, shape_id)
        .map_err(|e| text_edit_error(e.into()))?;
    Ok(())
}

/// Keep readable display text available even when its native style table
/// cannot be edited without loss.
pub(super) fn text_edit_error(error: Error) -> Error {
    if error.code() == Code::CorruptFile {
        unsupported_target(
            "repair the unresolved native text style in PowerPoint before editing text",
        )
    } else {
        error
    }
}

/// Count every authored scalar at each target before copying it into plans.
/// Typed, fixed-width values are covered by their native actions.
fn authored_charge(props: &Props<'_>, count: usize, limits: &SemanticLimits) -> Result<usize> {
    let bytes = props
        .iter()
        .fold(0usize, |sum, (_, value)| {
            let bytes = match value {
                crate::PropValue::List(items) => {
                    let separators = items
                        .len()
                        .saturating_sub(1)
                        .saturating_mul(litchi_core::metadata::keywords::JOINER.len());
                    items
                        .iter()
                        .fold(separators, |n, item| n.saturating_add(item.len()))
                },
                _ => value.as_text().map_or(0, str::len),
            };
            sum.saturating_add(bytes)
        })
        .saturating_mul(count);
    bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
    Ok(bytes)
}

/// The complete assignment and the actual native staging use one budget.
/// Count owned payloads at least at their authored size, including any
/// extra content retained to rebuild a paragraph or an existing hyperlink.
fn admit_plans(
    plans: &[Plan],
    spans: &[elements::FormatSpan],
    authored: usize,
    limits: &SemanticLimits,
) -> Result<()> {
    use elements::Action;
    use litchi_ppt::slide_order::DrawingChange;
    let mut actions = size_of_val(plans).saturating_add(size_of_val(spans));
    let mut payload = 0usize;
    let mut previous_image = None;
    for plan in plans {
        let drawing = match plan {
            Plan::Shape(shape) => shape.drawing.as_slice(),
            Plan::Slide(SlidePlan {
                background: Some(change),
                ..
            })
            | Plan::MasterBackground(_, change) => {
                actions = actions.saturating_add(size_of::<BackgroundEdit>());
                change.paint.as_slice()
            },
            Plan::Element(Action::CellDrawing(_, _, _, drawing)) => drawing.as_slice(),
            Plan::Member(m) => {
                actions = actions.saturating_add(size_of::<stacking::Member>());
                m.values.drawing.as_slice()
            },
            _ => &[],
        };
        actions = actions.saturating_add(size_of_val(drawing));
        for value in drawing {
            if let DrawingChange::Name(s) | DrawingChange::Description(s) = value {
                payload = payload.saturating_add(s.len());
            } else if let DrawingChange::Image { data, .. } = value {
                // An expanded selection shares one admitted image between its plans.
                if !previous_image.is_some_and(|prior| std::sync::Arc::ptr_eq(prior, data)) {
                    payload = payload.saturating_add(data.len());
                    previous_image = Some(data);
                }
            } else if let DrawingChange::GradientStops { stops, .. } = value {
                actions = actions.saturating_add(size_of_val(stops.as_ref()));
            } else if let DrawingChange::ColumnWidths(widths) = value {
                actions = actions.saturating_add(size_of_val(widths.as_slice()));
            }
        }
        let text = match plan {
            Plan::Paragraphs { replacement, count } => {
                actions = actions.saturating_add(count.saturating_mul(size_of::<usize>()));
                payload = payload.saturating_add(replacement.text().len());
                None
            },
            Plan::Tabs(_, _, tabs) => {
                actions = actions.saturating_add(size_of_val(tabs.as_ref()));
                None
            },
            Plan::MasterName(_, name) => Some(name),
            Plan::Shape(shape) => shape.text.as_ref(),
            Plan::Member(m) => m.values.text.as_ref(),
            Plan::SlideName(plan) | Plan::Title(plan) | Plan::Notes(plan) => Some(&plan.text),
            Plan::Element(Action::Comment(_, _, change)) => change.text.as_ref(),
            Plan::Element(Action::Run(_, _, _, text)) => text.as_ref(),
            Plan::Element(Action::CellRun(run)) => {
                actions = actions.saturating_add(size_of_val(run.as_ref()));
                run.change.text.as_ref()
            },
            Plan::Element(Action::CellText(_, _, _, text)) => Some(text),
            Plan::Element(Action::Link(_, Some(click))) => {
                if let litchi_ppt::hyperlink::Target::Url(url) = &click.target {
                    payload = payload.saturating_add(url.len());
                }
                click.tooltip.as_ref()
            },
            _ => None,
        };
        payload = payload.saturating_add(text.map_or(0, String::len));
    }
    bound(
        LimitKind::StagedBytes,
        actions.saturating_add(authored.max(payload)),
        limits.max_staged_bytes(),
    )
}

struct Prepared {
    fonts: fonts::NewFonts,
    plans: Vec<Plan>,
    spans: Vec<elements::FormatSpan>,
}

fn ordinary(
    file: &Ppt,
    nodes: &[Node<'_>],
    props: &Props<'_>,
    masks: &[u128],
    limits: &SemanticLimits,
) -> Result<Prepared> {
    let pending = Assignments { props, masks };
    let mut fonts = fonts::NewFonts::default();
    if let Some(result) = elements::plan(file, nodes, &pending, limits, &mut fonts) {
        return Ok(Prepared {
            plans: result?,
            spans: Vec::new(),
            fonts,
        });
    }
    let class = TargetClass::of(&nodes[0]);
    if nodes.iter().any(|n| TargetClass::of(n) != class) {
        return Err(unsupported_target(
            "one PPT write cannot mix target classes",
        ));
    }
    // Format the original ranges first. Keep every text splice on the
    // same body in one replacement even if only some of its paragraphs
    // need a particular formatting change.
    let mut plans = Vec::new();
    let mut text_mask = 0;
    if class == TargetClass::Paragraph && props.len() <= 128 {
        for (i, (key, _)) in props.iter().enumerate() {
            if key.eq_ignore_ascii_case("text") {
                text_mask |= 1u128 << i;
            }
        }
        if text_mask != 0 {
            let text = pending.subset(text_mask);
            plans = build_paragraph_plans(nodes, &text, limits, Some((masks, text_mask)))?;
        }
    }
    let mut groups = std::collections::BTreeMap::<u128, Vec<Node<'_>>>::new();
    for (node, mask) in nodes.iter().zip(masks) {
        let mask = mask & !text_mask;
        if mask != 0 || text_mask == 0 {
            groups.entry(mask).or_default().push(node.clone());
        }
    }
    let mut spans = Vec::new();
    for (mask, nodes) in groups {
        let requested = pending.subset(mask);
        let requested = ruler_plans(&nodes, &requested, &mut plans, limits)?;

        let formatting = elements::body_formats(&nodes, &requested, limits, &mut plans, &mut fonts)
            .map_err(|e| text::authored_key(e, props))?;
        let ordinary = if let Some((rest, extra)) = formatting {
            spans.extend(extra);
            rest
        } else {
            requested
        };
        plans.extend(build_plans(nodes, &ordinary, limits)?);
    }
    Ok(Prepared {
        plans,
        spans,
        fonts,
    })
}

/// Add one element under a presentation, slide or drawing.
pub(crate) fn add_with_limits(
    file: &Ppt,
    parent: PathArg<'_>,
    node: crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    file.admit_edit_for_write()?;
    let parent = crate::path::resolve::get(&Nav::new(file), &parent)?;
    if node.kind_name().eq_ignore_ascii_case("shape")
        || node.kind_name().eq_ignore_ascii_case("connector")
        || node.kind_name().eq_ignore_ascii_case("connection")
        || node.kind_name().eq_ignore_ascii_case("textbox")
    {
        return add_shape(file, &parent, &node, limits);
    }
    match Kind::from_name(&node.kind_name().to_ascii_lowercase()) {
        Some(kind @ (Kind::Media | Kind::Audio | Kind::Video)) => {
            return media::add(file, &parent, &node, kind, limits).map_err(media::history_advice);
        },
        Some(Kind::Ole) => return ole::add(file, &parent, &node, limits),
        Some(Kind::Picture) => return add_shape(file, &parent, &node, limits),
        Some(Kind::Group) => return group::add(file, &parent, &node, limits),
        Some(Kind::Table) => return add_table::add(file, &parent, &node, limits),
        Some(Kind::Run | Kind::LineBreak) => {
            return elements::add_run(file, &parent, &node, limits);
        },
        Some(Kind::Paragraph) => return paragraph::add(file, &parent, &node, limits),
        _ => {},
    }
    if node.kind_name().eq_ignore_ascii_case("notes") {
        if parent.element() != Kind::Slide
            || !matches!(
                node.placement(),
                None | Some(Placement::End | Placement::Start)
            )
        {
            return Err(unsupported_target(
                "add one notes page under a slide without a position",
            ));
        }
        let slide = parent
            .slide()
            .ok_or_else(|| unsupported_target("notes target has no slide"))?;
        admit_structural_targets(1, limits)?;
        let (text, style) = notes::parse(file, node.props(), limits)?;
        let text = text.ok_or_else(|| style.missing_text(node.props()))?;
        bound(
            LimitKind::StagedBytes,
            text.len().saturating_add(size_of::<Position>()),
            limits.max_staged_bytes(),
        )?;
        let mut key = "text";
        let native = stage_structural(file, 1 + usize::from(style.present()), limits, |edit| {
            edit.add_notes_page(slide, &text)?;
            style.apply(edit, slide, &mut key)
        })
        .map_err(|error| style.error(error, key, node.props()))?;
        file.check_source_for_write()?;
        let path = crate::path::Path::from_steps([
            crate::path::Step::new("slide").with(crate::path::Predicate::Index(slide)),
            crate::path::Step::new("notes"),
        ]);
        return Ok((finish_commit(file, native, limits)?, path));
    }
    if node.kind_name().eq_ignore_ascii_case("comment") {
        return elements::add_comment(file, &parent, &node, limits);
    }
    if matches!(
        Kind::from_name(&node.kind_name().to_ascii_lowercase()),
        Some(Kind::Hyperlink)
    ) {
        return elements::add_hyperlink(file, &parent, &node, limits);
    }
    if matches!(
        Kind::from_name(&node.kind_name().to_ascii_lowercase()),
        Some(Kind::Equation)
    ) {
        return equations::add_equation(file, &parent, &node, limits);
    }
    if let Some(kind @ (Kind::Row | Kind::Col)) =
        Kind::from_name(&node.kind_name().to_ascii_lowercase())
    {
        return table::insert(file, &parent, &node, kind, limits);
    }
    if parent.element() != Kind::Presentation {
        return Err(Error::new(
            Code::UnsupportedType,
            "PPT slides can only be added under the presentation root",
        )
        .with_format(FileFormat::Ppt));
    }
    if !node.kind_name().eq_ignore_ascii_case("slide") {
        return Err(Error::new(
            Code::UnsupportedElement,
            "the PPT add verb supports slide nodes only",
        )
        .with_format(FileFormat::Ppt)
        .with_suggestion("add a slide under \"/\""));
    }
    // Charge the destination and every supplied value before coercion can
    // discard the original spelling (for example leading zeroes).
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let payload = authored_charge(node.props(), 1, limits)?;
    let staged = node.props().iter().fold(
        STRUCTURAL_TARGET_BYTES.saturating_add(payload),
        |sum, (_, value)| {
            use crate::PropValue;
            sum.saturating_add(match value {
                PropValue::Text(_) | PropValue::List(_) | PropValue::Null => 0,
                PropValue::Token(token) => token.as_str().len(),
                PropValue::Bool(v) => size_of_val(v),
                PropValue::Int(v) => size_of_val(v),
                PropValue::Unsigned(v) => size_of_val(v),
                PropValue::WideInt(v) => size_of_val(v),
                PropValue::WideUnsigned(v) => size_of_val(v),
                PropValue::Number(v) => size_of_val(v),
                PropValue::Length(v) => size_of_val(v),
                PropValue::Color(v) => size_of_val(v),
            })
        },
    );
    bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
    let slide = add_slide::Slide::parse(node.props(), limits)?;
    let count = file.slide_count()?;
    let position = match node.placement() {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(position)) => position.get(),
        Some(Placement::Before(path)) => resolve_slide_path(file, path)?,
        Some(Placement::After(path)) => resolve_slide_path(file, path)?
            .checked_add(1)
            .ok_or_else(|| out_of_range("PPT slide position overflow"))?,
        Some(Placement::Into(path, position)) => {
            let parent = crate::path::resolve::get(&Nav::new(file), path)?;
            if parent.element() != Kind::Presentation {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "PPT slides can only be added within the presentation root",
                )
                .with_format(FileFormat::Ppt));
            }
            position.map_or(count, Position::get)
        },
    };
    if position > count {
        return Err(out_of_range(
            "the PPT slide insertion position is outside the presentation",
        ));
    }
    // Skipping duplicateFrom would add an ordinary slide and lose the source content.
    let native = stage_structural(file, 1, limits, |edit| {
        slide.insert(edit, Position::new(position))
    })
    .map_err(|e| text::authored_key(e, node.props()))?;
    file.check_source_for_write()?;
    let commit = finish_commit(file, native, limits)?;
    Ok((commit, slide_path(position)))
}

pub(crate) fn slide_path(position: usize) -> crate::path::Path<'static> {
    crate::path::Path::from_steps([crate::path::Step::new("slide")
        .with(crate::path::Predicate::Index(Position::new(position)))])
}

/// Move one slide to a final sibling position or relative to another slide.
///
/// Positional destinations are interpreted after detaching the moving slide,
/// matching the common placement contract.  Relative destinations are adjusted
/// against the source position before the native transaction is staged.
pub(crate) fn move_to_with_limits<'p, 'q>(
    file: &Ppt,
    path: PathArg<'p>,
    placement: Placement<'q>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.admit_edit_for_write()?;
    let from = resolve_slide_path(file, &path)?;
    let count = file.slide_count()?;
    let destination = move_destination(file, from, count, &placement)?;
    admit_structural_targets(1, limits)?;
    let native = stage_structural(file, 1, limits, move |edit| {
        if from != destination {
            edit.move_slide(Position::new(from), Position::new(destination))?;
        }
        Ok(())
    })?;
    file.check_source_for_write()?;
    finish_commit(file, native, limits)
}

/// Exchange two slides in one native edit.
///
/// The legacy native owner exposes slide movement rather than a dedicated
/// exchange operation.  A non-adjacent exchange therefore stages two moves;
/// adjacent slides need only the first move.  Both positions are resolved
/// before staging, and selecting the same slide is an exact no-op.
pub(crate) fn swap_with_limits<'p, 'q>(
    file: &Ppt,
    left: PathArg<'p>,
    right: PathArg<'q>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.admit_edit_for_write()?;
    let left = resolve_slide_path(file, &left)?;
    let right = resolve_slide_path(file, &right)?;
    let operations = if left == right {
        0
    } else if left.abs_diff(right) == 1 {
        1
    } else {
        2
    };
    admit_structural_targets(usize::from(left != right).saturating_add(1), limits)?;
    let native = stage_structural(file, operations, limits, move |edit| {
        if left == right {
            return Ok(());
        }
        edit.move_slide(Position::new(left), Position::new(right))?;
        if left < right && left + 1 != right {
            edit.move_slide(Position::new(right - 1), Position::new(left))?;
        } else if left > right && right + 1 != left {
            edit.move_slide(Position::new(right + 1), Position::new(left))?;
        }
        Ok(())
    })?;
    file.check_source_for_write()?;
    finish_commit(file, native, limits)
}

/// A bit in the mask names an authored property, in wire order. The
/// registry already bounds shape assignments to at most 128 distinct keys.
struct Assignments<'p> {
    props: &'p Props<'p>,
    masks: &'p [u128],
}
impl Assignments<'_> {
    fn at(&self, index: usize) -> Props<'_> {
        self.subset(self.masks[index])
    }
    fn subset(&self, mask: u128) -> Props<'_> {
        let mut result = Props::new();
        for (i, (k, v)) in self.props.iter().enumerate() {
            if mask == u128::MAX || mask & (1 << i) != 0 {
                result.push(k.reborrow(), v.reborrow());
            }
        }
        result
    }
}

/// Compare each property only after admitting the complete assignment.
fn remaining(node: &Node<'_>, props: &Props<'_>, limits: &SemanticLimits) -> Result<u128> {
    let kind = node.property_kind();
    let table = super::capability_props(kind.name()).unwrap_or(kind.spec().props);
    if kind == Kind::Connector
        && node.native_shape_target().is_some()
        && props.iter().any(|(k, _)| {
            k.eq_ignore_ascii_case("shape")
                || super::spec::CONNECTOR_FRAME
                    .lookup(k.as_str())
                    .is_some_and(|(_, e)| !e.spec.access.get)
        })
    {
        return Ok(u128::MAX);
    }
    if props.is_empty() || props.len() > 128 || props.len() > table.len() {
        return Ok(u128::MAX);
    }
    let mut level = None;
    let mut dependent = 0u128;
    let mut language = 0u128;
    let mut replace_run = false;
    let mut current = None;
    let mut mask = 0;
    for (i, (key, requested)) in props.iter().enumerate() {
        if (matches!(kind, Kind::Audio | Kind::Video | Kind::Media)
            && super::spec::MEDIA_FRAME
                .lookup(key.as_str())
                .is_some_and(|(_, e)| {
                    matches!(
                        e.access,
                        crate::registry::Access::SetAndAdd(ShapeSetter::Source)
                    )
                }))
            || (kind == Kind::Ole
                && key.eq_ignore_ascii_case("progId")
                && props
                    .iter()
                    .any(|(k, _)| k.eq_ignore_ascii_case("src") || k.eq_ignore_ascii_case("path")))
            || (kind == Kind::Picture
                && (key.eq_ignore_ascii_case("path") || key.eq_ignore_ascii_case("src")))
            || (kind == Kind::Shape && key.eq_ignore_ascii_case("image"))
        {
            mask |= 1 << i;
            continue;
        }
        let Some(spec) = table
            .iter()
            .find(|s| s.access.set && key.eq_ignore_ascii_case(s.name))
        else {
            return Ok(u128::MAX);
        };
        // The projected fill can be dormant under a master. The title
        // projection does not prove exclusive text ownership. The native
        // editors check both cases before deciding whether a set is a no-op.
        if kind == Kind::Slide
            && matches!(spec.name, "title" | "layout" | "layoutType" | "masterId")
            || matches!(kind, Kind::Slide | Kind::SlideMaster)
                && spec.name.starts_with("background")
        {
            mask |= 1 << i;
            continue;
        }
        // The projected name "cut" also covers Cut Through Black. An
        // explicit cut selects the plain direction even on such a slide.
        if spec.name == "transition"
            && requested
                .as_text()
                .is_some_and(|v| v.eq_ignore_ascii_case("cut"))
        {
            mask |= 1 << i;
            continue;
        }
        if spec.name == "lang" {
            language = 1 << i;
        } else if spec.name == "level" {
            level = Some(i);
        } else if super::spec::is_character_key(spec.name) {
            dependent |= 1 << i;
        }
        if let Some(text) = requested.as_text() {
            bound(
                LimitKind::StagedBytes,
                text.len(),
                limits.max_staged_bytes(),
            )?;
        }
        if spec.name == "text"
            && let Ok(Some(text)) = node.text_member()
        {
            if requested.as_text() != Some(text.as_ref()) {
                replace_run = kind == Kind::Run;
                mask |= 1 << i;
            }
            continue;
        }
        let Some(format) = current
            .get_or_insert_with(|| {
                node.project_values(Some(props))
                    .ok()
                    .map(|v| v.collect::<Vec<_>>())
            })
            .as_ref()
        else {
            return Ok(u128::MAX);
        };
        let equal = format
            .iter()
            .find(|p| p.key() == spec.name)
            .is_some_and(|p| {
                let value = p.value();
                requested
                    .with_coerced(spec.ty, |v| Ok(v == Some(value.as_scalar())))
                    .unwrap_or(false)
                    || requested.as_text().is_some_and(|s| s == value.to_string())
            });
        if !equal
            || (spec.name == "gradient" && super::styles::stale_shade(node)?)
            || (kind == Kind::Table && spec.name == "height" && table::stale_row(node)?.is_some())
        {
            mask |= 1 << i;
        }
    }
    // The new text can cover a different set of spelling runs.
    if replace_run {
        mask |= language;
    }
    // A new level changes the source of inherited paragraph, character
    // and ruler values. Their native owners compare with the destination
    // style after resolving the level and before materializing an override.
    if level.is_some_and(|i| mask & (1 << i) != 0) {
        mask |= dependent;
    }
    Ok(mask)
}

fn resolve_nodes<'f>(
    file: &'f Ppt,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
    pending: Option<&'f litchi_ppt::package::edit::SlideRemovals>,
) -> Result<Vec<Node<'f>>> {
    let mut nodes = Vec::new();
    let mut seen = HashSet::new();
    let nav = Nav::for_edit(file, target.path().is_some(), pending);
    if let Some(path) = target.path() {
        let node = crate::path::resolve::get(&nav, path)?;
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        // One path needs no target deduplication. The owner checks native
        // editability if the requested value differs.
        nodes.push(node);
    } else if let Some(query) = target.query() {
        let walk = nav.query(query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(invalid_query());
        }
        for node in walk {
            append_node(&mut nodes, &mut seen, node?, limits)?;
        }
    } else {
        return Err(empty_target());
    }
    file.check_source_for_write()?;
    if nodes.is_empty() {
        return Err(
            Error::new(Code::ZeroMatches, "mutation selector matched no element")
                .with_format(FileFormat::Ppt),
        );
    }
    Ok(nodes)
}

/// Resolve a removal target to its nodes, in selection order. Duplicates
/// are kept; the kind-specific removal deduplicates them.
fn resolve_remove_nodes<'f>(
    file: &'f Ppt,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
    pending: Option<&'f litchi_ppt::package::edit::SlideRemovals>,
) -> Result<Vec<Node<'f>>> {
    let mut nodes = Vec::new();
    let mut nav = Nav::for_edit(file, target.path().is_some(), pending);
    nav.removing = true;
    let mut push = |node: Node<'f>| -> Result<()> {
        let count = nodes
            .len()
            .checked_add(1)
            .ok_or_else(|| expanded_limit(usize::MAX, limits.max_expanded_targets()))?;
        // A selection may name one element several times; bound the raw
        // selection at twice the expansion limit, then deduplicate.
        if count > limits.max_expanded_targets().saturating_mul(2) {
            return Err(expanded_limit(count, limits.max_expanded_targets()));
        }
        nodes
            .try_reserve(1)
            .map_err(|source| allocation(source, "PPT removal targets"))?;
        nodes.push(node);
        Ok(())
    };
    if let Some(path) = target.path() {
        push(crate::path::resolve::get(&nav, path)?)?;
    } else if let Some(query) = target.query() {
        let walk = nav.query(query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(invalid_query());
        }
        for node in walk {
            push(node?)?;
        }
    } else {
        return Err(empty_target());
    }
    file.check_source_for_write()?;
    if nodes.is_empty() {
        return Err(
            Error::new(Code::ZeroMatches, "mutation selector matched no slide")
                .with_format(FileFormat::Ppt),
        );
    }
    if nodes
        .first()
        .is_some_and(|node| node.element() == Kind::Comment)
    {
        let mut seen = HashSet::new();
        nodes.retain(|node| match node.element_item() {
            Some(super::elements::Element::Comment { slide, index, .. }) => {
                seen.insert((*slide, *index))
            },
            _ => true,
        });
        if nodes.len() > limits.max_expanded_targets() {
            return Err(expanded_limit(nodes.len(), limits.max_expanded_targets()));
        }
    }
    Ok(nodes)
}

/// The distinct slide positions of resolved removal nodes.
fn slide_targets(nodes: Vec<Node<'_>>, limits: &SemanticLimits) -> Result<Vec<usize>> {
    let mut positions = Vec::new();
    let mut seen = HashSet::new();
    for node in nodes {
        append_slide_target(&mut positions, &mut seen, node, limits)?;
    }
    Ok(positions)
}

fn append_slide_target(
    positions: &mut Vec<usize>,
    seen: &mut HashSet<usize>,
    node: Node<'_>,
    limits: &SemanticLimits,
) -> Result<()> {
    let position = resolve_slide_node(&node)?;
    if seen.contains(&position) {
        return Ok(());
    }
    let count = positions
        .len()
        .checked_add(1)
        .ok_or_else(|| expanded_limit(usize::MAX, limits.max_expanded_targets()))?;
    if count > limits.max_expanded_targets() {
        return Err(expanded_limit(count, limits.max_expanded_targets()));
    }
    positions
        .try_reserve(1)
        .map_err(|source| allocation(source, "PPT structural targets"))?;
    seen.try_reserve(1)
        .map_err(|source| allocation(source, "PPT structural target identities"))?;
    seen.insert(position);
    positions.push(position);
    Ok(())
}

fn resolve_slide_path(file: &Ppt, path: &PathArg<'_>) -> Result<usize> {
    resolve_slide_node(&crate::path::resolve::get(&Nav::new(file), path)?)
}

fn resolve_slide_node(node: &Node<'_>) -> Result<usize> {
    if node.element() != Kind::Slide {
        return Err(Error::new(
            Code::UnsupportedType,
            "PPT structural ordering requires slide targets",
        )
        .with_format(FileFormat::Ppt));
    }
    node.slide_position().ok_or_else(|| {
        Error::new(Code::InternalError, "PPT slide target has no position")
            .with_format(FileFormat::Ppt)
    })
}

fn move_destination(
    file: &Ppt,
    from: usize,
    count: usize,
    placement: &Placement<'_>,
) -> Result<usize> {
    if count == 0 {
        return Err(
            Error::new(Code::NotFound, "the PPT presentation has no slides")
                .with_format(FileFormat::Ppt),
        );
    }
    let last = count - 1;
    let destination = match placement {
        Placement::Start => 0,
        Placement::End => last,
        Placement::Position(position) => position.get(),
        Placement::Before(path) => {
            let anchor = resolve_slide_path(file, path)?;
            if from == anchor {
                from
            } else if from < anchor {
                anchor - 1
            } else {
                anchor
            }
        },
        Placement::After(path) => {
            let anchor = resolve_slide_path(file, path)?;
            if from == anchor {
                from
            } else if from < anchor {
                anchor
            } else {
                anchor
                    .checked_add(1)
                    .ok_or_else(|| out_of_range("PPT slide position overflow"))?
            }
        },
        Placement::Into(path, position) => {
            let parent = crate::path::resolve::get(&Nav::new(file), path)?;
            if parent.element() != Kind::Presentation {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "PPT slides can only be reordered within the presentation root",
                )
                .with_format(FileFormat::Ppt));
            }
            position.map_or(last, Position::get)
        },
    };
    if destination >= count {
        return Err(out_of_range(
            "the PPT slide move position is outside the presentation",
        ));
    }
    Ok(destination)
}

fn admit_structural_targets(count: usize, limits: &SemanticLimits) -> Result<()> {
    bound(
        LimitKind::ExpandedTargets,
        count,
        limits.max_expanded_targets(),
    )?;
    let staged = count.saturating_mul(STRUCTURAL_TARGET_BYTES);
    bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())
}

fn append_node<'f>(
    nodes: &mut Vec<Node<'f>>,
    seen: &mut HashSet<TargetIdentity>,
    node: Node<'f>,
    limits: &SemanticLimits,
) -> Result<()> {
    let identity = match node.element() {
        Kind::Presentation => TargetIdentity::Presentation,
        Kind::Theme => TargetIdentity::Theme,
        Kind::SlideMaster => TargetIdentity::Master(master_id(&node)?),
        Kind::Slide => TargetIdentity::Slide(
            node.slide_position()
                .ok_or_else(|| unsupported_target("slide target has no position"))?,
        ),
        Kind::Notes => TargetIdentity::Notes(
            node.slide_position()
                .ok_or_else(|| unsupported_target("notes target has no slide"))?,
        ),
        Kind::Comment => match node.element_item() {
            Some(super::elements::Element::Comment { slide, index, .. }) => {
                TargetIdentity::Comment {
                    slide: *slide,
                    index: *index,
                }
            },
            _ => return Err(unsupported_target("comment target has no comment")),
        },
        Kind::Equation => match node.element_item() {
            Some(super::elements::Element::Equation { slide, equation }) => {
                TargetIdentity::Equation {
                    slide: *slide,
                    shape: equation.shape_id(),
                }
            },
            _ => return Err(unsupported_target("equation target has no equation")),
        },
        Kind::Hyperlink => match (node.native_shape_target(), node.element_item()) {
            (Some(target), Some(super::elements::Element::Hyperlink { run, .. })) => {
                TargetIdentity::Hyperlink {
                    slide: target.slide().get(),
                    shape: target.shape().get(),
                    run: *run,
                }
            },
            _ => {
                return Err(unsupported_target(
                    "set ungroup=true on the enclosing group before changing this member",
                ));
            },
        },
        Kind::Run => match (node.native_shape_target(), node.element_item()) {
            (
                _,
                Some(super::elements::Element::Run {
                    cell: Some(cell),
                    piece,
                    ..
                }),
            ) => TargetIdentity::CellRun(table::target(&node)?, *cell, piece.start),
            (Some(target), Some(super::elements::Element::Run { paragraph, run, .. })) => {
                TargetIdentity::Run {
                    slide: target.slide().get(),
                    shape: target.shape().get(),
                    paragraph: *paragraph,
                    run: *run,
                }
            },
            _ => {
                return Err(unsupported_target(
                    "set ungroup=true on the enclosing group before changing this member",
                ));
            },
        },
        Kind::Col | Kind::Row | Kind::Cell => {
            use super::elements::Element;
            let address = table::target(&node)?;
            match node.element_item() {
                Some(Element::Column { column, .. }) => TargetIdentity::Column(address, *column),
                Some(Element::Row { row, .. }) => TargetIdentity::Row(address, *row),
                Some(Element::Cell { row, column, .. }) => {
                    TargetIdentity::Cell(address, *row, *column)
                },
                _ => {
                    return Err(unsupported_target(
                        "select a native table row, column or cell",
                    ));
                },
            }
        },
        Kind::Paragraph => {
            let (Some(target), Some(paragraph)) =
                (node.native_shape_target(), node.paragraph_index())
            else {
                return Err(unsupported_target(
                    "select the whole table cell, or ungroup the shape before editing its paragraphs",
                ));
            };
            TargetIdentity::Paragraph {
                slide: target.slide().get(),
                shape: target.shape().get(),
                paragraph,
            }
        },
        _ if let Some(item) = node.shape_item()
            && item.path.len() > 1 =>
        {
            TargetIdentity::Member(item.slide, item.path.clone())
        },
        _ => {
            let Some(target) = node.native_shape_target() else {
                return Err(unsupported_target(
                    "set ungroup=true on the enclosing group before changing this member",
                ));
            };
            TargetIdentity::Shape {
                slide: target.slide().get(),
                shape: target.shape().get(),
            }
        },
    };
    if seen.contains(&identity) {
        return Ok(());
    }
    let count = nodes
        .len()
        .checked_add(1)
        .ok_or_else(|| expanded_limit(usize::MAX, limits.max_expanded_targets()))?;
    if count > limits.max_expanded_targets() {
        return Err(expanded_limit(count, limits.max_expanded_targets()));
    }
    nodes
        .try_reserve(1)
        .map_err(|source| allocation(source, "PPT mutation targets"))?;
    seen.try_reserve(1)
        .map_err(|source| allocation(source, "PPT mutation target identities"))?;
    seen.insert(identity);
    nodes.push(node);
    Ok(())
}

fn build_plans(
    nodes: Vec<Node<'_>>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<Plan>> {
    if let [root] = nodes.as_slice()
        && matches!(root.element(), Kind::Presentation | Kind::Theme)
    {
        return dimension_plan(root, props, limits);
    }
    if nodes.iter().all(|n| n.element() == Kind::SlideMaster) {
        return presentation::master_plans(&nodes, props, limits);
    }
    if nodes
        .iter()
        .any(|n| matches!(n.element(), Kind::Media | Kind::Audio | Kind::Video))
        && media::requested(props)
    {
        return media::plans(nodes, props, limits);
    }
    if nodes.iter().any(|n| n.element() == Kind::Ole) && ole::requested(props) {
        return ole::plans(nodes, props, limits);
    }
    let class = nodes.first().map_or(TargetClass::Shape, TargetClass::of);
    if nodes.iter().any(|node| TargetClass::of(node) != class) {
        return Err(unsupported_target(
            "one PPT write cannot mix slide, shape, notes and paragraph targets",
        ));
    }
    match class {
        TargetClass::Notes => return build_notes_plans(&nodes, props, limits),
        TargetClass::Paragraph => return build_paragraph_plans(&nodes, props, limits, None),
        TargetClass::Slide | TargetClass::Shape => {},
    }
    let shape = class == TargetClass::Shape;
    if shape {
        let mut kinds = Vec::new();
        for node in &nodes {
            let kind = node.property_kind();
            if !matches!(
                kind,
                Kind::Shape
                    | Kind::Placeholder
                    | Kind::Picture
                    | Kind::Table
                    | Kind::Group
                    | Kind::Connector
                    | Kind::Chart
                    | Kind::Ole
                    | Kind::Video
                    | Kind::Audio
                    | Kind::Media
            ) {
                return Err(unsupported_target(
                    "this PPT element has no native shape anchor",
                ));
            }
            if !kinds.contains(&kind) {
                kinds.push(kind);
            }
        }
        if props.is_empty() {
            return Ok(Vec::new());
        }
        let first_kind = kinds[0];
        let (values, request) = if first_kind == Kind::Connector {
            connector::parse(props, Operation::Set, limits)?
        } else {
            (
                admit_shape_props(props, first_kind, limits)?,
                Default::default(),
            )
        };
        // A query can intentionally select both physical shapes and semantic
        // placeholders. Validate the same payload against every selected
        // registry before allocating native plans.
        for kind in kinds.into_iter().skip(1) {
            admit_shape_props(props, kind, limits)?;
        }
        use litchi_ppt::slide_order::DrawingChange;
        if values.drawing.iter().any(|change| {
            matches!(
                change,
                DrawingChange::ColumnWidths(_)
                    | DrawingChange::RowHeight(_)
                    | DrawingChange::TableBorder(..)
            )
        }) {
            let mut targets = 0usize;
            for node in &nodes {
                let grid = super::elements::table(node)?;
                if grid.has_hidden_edges()
                    && let Some((key, _)) = props.iter().find(|(key, _)| {
                        key.as_str()
                            .get(..7)
                            .is_some_and(|prefix| prefix.eq_ignore_ascii_case("border."))
                    })
                {
                    return Err(table::hidden_appearance(key.as_str()));
                }
                targets = targets.saturating_add(grid.rows().saturating_mul(grid.columns()));
            }
            bound(
                LimitKind::ExpandedTargets,
                targets,
                limits.max_expanded_targets(),
            )?;
        }
        let image = values
            .drawing
            .iter()
            .find_map(|d| match d {
                DrawingChange::Image { data, .. } => Some(data.len()),
                _ => None,
            })
            .unwrap_or(0);
        let per_target = values.charge().saturating_sub(image);
        let staged = nodes
            .len()
            .checked_mul(per_target)
            .and_then(|n| n.checked_add(image))
            .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
        if staged > limits.max_staged_bytes() {
            return Err(staged_limit(staged, limits.max_staged_bytes()));
        }
        let mut plans = Vec::new();
        plans
            .try_reserve_exact(nodes.len())
            .map_err(|source| allocation(source, "PPT shape plans"))?;
        for node in nodes {
            if values.source.is_some() {
                picture::check_frame(&node, props)?;
            }
            let target = node.native_shape_target().ok_or_else(|| {
                unsupported_target(
                    "set ungroup=true on the enclosing group before changing this member",
                )
            })?;
            if values.text.is_some()
                && let Some(shape) = node.shape()
                && super::node::has_text_body(shape)
            {
                check_shape_text(node.file(), target.slide().get(), shape.id())?;
            }
            let binding =
                request.resolve(node.file(), target.slide(), Some(&node), props, &values)?;
            let connected = binding.is_some();
            if let Some(binding) = binding {
                plans.push(Plan::Element(elements::Action::Connect(target, binding)));
            }
            let anchor = if !connected && values.has_geometry() {
                let anchor = build_anchor(&node, &values.geometry)?;
                if anchor.is_some() {
                    connector::check_free(node.file(), &node, props)?;
                }
                anchor
            } else {
                None
            };
            if let Some(source) = &values.source {
                plans.push(Plan::Picture(target, source.clone()));
            }
            let mut drawing = values.drawing.clone();
            if node.element() == Kind::Table
                && let Some(height) = values.geometry[3]
                && i64::from(super::elements::table(&node)?.height())
                    == master_from_emu(height, "height")?
                && let Some(row) = table::stale_row(&node)?
            {
                drawing.push(row);
            }
            plans.push(Plan::Shape(ShapePlan {
                target,
                text: values.text.clone(),
                drawing,
                flips: if connected { [None; 2] } else { values.flips },
                anchor,
            }));
        }
        plans.sort_by_key(|plan| match plan {
            Plan::Shape(plan) => (plan.target.slide().get(), plan.target.shape().get()),
            _ => (usize::MAX, usize::MAX),
        });
        Ok(plans)
    } else {
        if nodes
            .iter()
            .any(|node| !matches!(node.element(), Kind::Slide))
        {
            return Err(unsupported_target(
                "one PPT write cannot mix slide and shape targets",
            ));
        }
        if props.is_empty() {
            return Ok(Vec::new());
        }
        let values = admit_slide_props(&nodes, props, limits)?;
        if values.title.is_some() && props.len() != 1 {
            let error = Error::new(
                Code::UnsupportedProperty,
                "set the slide title separately from slide settings",
            )
            .with_format(FileFormat::Ppt)
            .with_property_wire("title");
            return Err(text::authored_key(error, props));
        }
        let per_target = values
            .notes
            .as_ref()
            .map_or(0, String::len)
            .saturating_add(values.name.as_ref().map_or(0, String::len))
            .saturating_add(values.title.as_ref().map_or(0, String::len))
            .saturating_add(size_of::<SlideValues>() + 2 * size_of::<usize>());
        let staged = nodes
            .len()
            .checked_mul(per_target)
            .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
        if staged > limits.max_staged_bytes() {
            return Err(staged_limit(staged, limits.max_staged_bytes()));
        }
        let mut plans = Vec::new();
        plans
            .try_reserve_exact(nodes.len())
            .map_err(|source| allocation(source, "PPT slide plans"))?;
        for node in nodes {
            let position = Position::new(
                node.slide_position()
                    .ok_or_else(|| unsupported_target("slide target has no position"))?,
            );
            if let Some(name) = &values.name {
                plans.push(Plan::SlideName(SlideTextPlan {
                    position,
                    text: name.clone(),
                }));
            }
            if let Some(title) = &values.title {
                plans.push(Plan::Title(SlideTextPlan {
                    position,
                    text: title.clone(),
                }));
                continue;
            }
            let mut advance = None;
            let mut visual = None;
            let mut insert_timing = false;
            if values.advance_click.is_some()
                || values.advance_time.is_some()
                || values.effect.is_some()
                || values.speed.is_some()
            {
                let slide = node
                    .file()
                    .reader()?
                    .slide_at(position.get())?
                    .ok_or_else(|| unsupported_target("slide not found"))?;
                let timing = slide.timing();
                insert_timing = timing.is_none();
                if insert_timing
                    && slide
                        .record()
                        .find_child(litchi_ppt::RecordType::SSSlideInfoAtom)
                        .is_some()
                {
                    return Err(unsupported_target("the slide timing record is incomplete"));
                }
                let t = timing.unwrap_or(litchi_ppt::ParsedSlideTiming {
                    advance_on_click: true,
                    auto_advance: false,
                    advance_time_ms: 0,
                    hidden: false,
                });
                if values.advance_click.is_some() || values.advance_time.is_some() {
                    let click = values.advance_click.unwrap_or(t.advance_on_click);
                    let auto = values.advance_time.map_or(t.auto_advance, |v| v.is_some());
                    let delay = values.advance_time.flatten().unwrap_or(t.advance_time_ms);
                    advance = Some(
                        SlideAdvance::new(click, auto, delay)
                            .map_err(|_| invalid_geometry("invalid slide advance delay"))?,
                    );
                }
                // Clearing an absent effect alone needs no record. An explicit
                // speed is stored even when there is no effect to play.
                if values.speed.is_some()
                    || values.effect.is_some_and(|(kind, _)| {
                        !insert_timing || kind != litchi_ppt::TransitionType::None
                    })
                {
                    let current = slide.transition()?.unwrap_or_default();
                    let (kind, default_dir) = values
                        .effect
                        .unwrap_or((current.transition_type, current.direction));
                    let dir = if current.transition_type == kind
                        && !(values.effect.is_some() && kind == litchi_ppt::TransitionType::Cut)
                    {
                        current.direction
                    } else {
                        default_dir
                    };
                    visual = Some(
                        SlideTransitionVisual::new(
                            kind,
                            dir,
                            values.speed.unwrap_or(current.speed),
                        )
                        .map_err(|_| {
                            unsupported_target("this transition has no exact binary representation")
                        })?,
                    );
                }
            }
            if let Some(text) = &values.notes {
                plans.push(Plan::Notes(SlideTextPlan {
                    position,
                    text: text.clone(),
                }));
            }
            plans.push(Plan::Slide(SlidePlan {
                insert_timing,
                position,
                layout: values.layout,
                background: values.background.clone(),
                master_id: values.master_id,
                hidden: values.hidden,
                advance,
                visual,
            }));
        }
        plans.sort_by_key(|plan| match plan {
            Plan::Slide(plan) => plan.position.get(),
            _ => usize::MAX,
        });
        Ok(plans)
    }
}

/// Admit the one `text` property of a notes or paragraph write.
pub(super) fn admit_text_prop<const N: usize, const A: usize>(
    props: &Props<'_>,
    table: &crate::registry::Table<TextSetter, N, A>,
    limits: &SemanticLimits,
) -> Result<String> {
    let mut text = None;
    for (key, value) in props.iter() {
        let (_, entry) = table.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Ppt)
                .with_property_wire(key.as_str().to_owned())
        })?;
        if text.is_some() {
            return Err(Error::new(
                Code::InvalidArgument,
                "a PPT text property was assigned more than once",
            )
            .with_format(FileFormat::Ppt)
            .with_property_wire(entry.spec.name));
        }
        entry
            .prepare(Operation::Set, value, |setter, value| match setter {
                TextSetter::Text => {
                    let value = match value {
                        Some(Scalar::Text(value)) => value,
                        None => "",
                        _ => unreachable!("PPT text coercion returned a non-text scalar"),
                    };
                    bound(
                        LimitKind::StagedBytes,
                        value.len(),
                        limits.max_staged_bytes(),
                    )?;
                    let mut owned = String::new();
                    owned
                        .try_reserve_exact(value.len())
                        .map_err(|source| allocation(source, "PPT text"))?;
                    owned.push_str(value);
                    text = Some(owned);
                    Ok(())
                },
            })
            .map_err(|error| error.with_format(FileFormat::Ppt))?;
    }
    text.ok_or_else(|| {
        Error::new(
            Code::InvalidArgument,
            "the PPT text write requires the `text` property",
        )
        .with_format(FileFormat::Ppt)
    })
}

/// One native notes replacement per selected slide.
fn build_notes_plans(
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<Plan>> {
    if props.is_empty() || nodes.is_empty() {
        return Ok(Vec::new());
    }
    let (text, style) = notes::parse(nodes[0].file(), props, limits)?;
    let staged = nodes
        .len()
        .checked_mul(
            text.as_ref()
                .map_or(0, String::len)
                .saturating_add(2 * size_of::<usize>()),
        )
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
    let mut plans = Vec::new();
    plans
        .try_reserve_exact(nodes.len())
        .map_err(|source| allocation(source, "PPT notes plans"))?;
    for node in nodes {
        let position = node
            .slide_position()
            .ok_or_else(|| unsupported_target("notes target has no slide"))?;
        let position = Position::new(position);
        if let Some(text) = &text {
            plans.push(Plan::Notes(SlideTextPlan {
                position,
                text: text.clone(),
            }));
        }
        if style.present() {
            plans.push(Plan::NotesStyle(position, style));
        }
    }
    plans.sort_by_key(|plan| match plan {
        Plan::Notes(plan) => (plan.position.get(), false),
        Plan::NotesStyle(position, _) => (position.get(), true),
        _ => (usize::MAX, false),
    });
    Ok(plans)
}

/// One final text image and a compact selection per shape. Keep the
/// original paragraph boundaries for the native annotation rewrite.
fn build_paragraph_plans(
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
    selection: Option<(&[u128], u128)>,
) -> Result<Vec<Plan>> {
    if props.is_empty() {
        return Ok(Vec::new());
    }
    let text = paragraph::text(props, limits)?;
    let mut by_shape = std::collections::BTreeMap::new();
    for (i, node) in nodes.iter().enumerate() {
        if selection.is_some_and(|(masks, text)| masks[i] & text == 0) {
            continue;
        }
        let (Some(target), Some(index)) = (node.native_shape_target(), node.paragraph_index())
        else {
            return Err(unsupported_target(
                "select the whole table cell, or ungroup the shape before editing its paragraphs",
            ));
        };
        let key = (target.slide().get(), target.shape().get());
        by_shape
            .entry(key)
            .or_insert_with(|| (target, node, Vec::new()))
            .2
            .push(index);
    }
    let mut plans = Vec::new();
    let mut staged = 0usize;
    for (target, node, mut indices) in by_shape.into_values() {
        let body = node.paragraph_source()?;
        let current = body.replacement_source().ok_or_else(|| {
            unsupported_target("select a shape with a single text body to replace paragraphs")
        })?;
        indices.sort_unstable();
        let count = indices.len();
        let replacement = ShapeTextReplacement::for_paragraphs(target, current, indices, &text)
            .ok_or_else(|| {
                Error::new(Code::InternalError, "PPT paragraph vanished from its shape")
                    .with_format(FileFormat::Ppt)
            })?;
        staged = staged
            .saturating_add(replacement.text().len())
            .saturating_add(count.saturating_mul(size_of::<usize>()));
        bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
        plans.push(Plan::Paragraphs { replacement, count });
    }
    Ok(plans)
}

fn admit_shape_props(
    props: &Props<'_>,
    kind: Kind,
    limits: &SemanticLimits,
) -> Result<ShapeValues> {
    match kind {
        Kind::Placeholder => admit_shape_props_from_table(props, &PLACEHOLDER_WRITE_TABLE, limits),
        Kind::Picture => {
            if props.iter().any(|(k, _)| k.eq_ignore_ascii_case("opacity")) {
                Err(Error::new(
                    Code::UnsupportedProperty,
                    "PPT 97–2003 picture frames cannot store picture opacity",
                )
                .with_format(FileFormat::Ppt)
                .with_property_wire("opacity"))
            } else {
                admit_shape_props_from_table(props, &super::spec::PICTURE_WRITE_TABLE, limits)
            }
        },
        Kind::Shape => admit_shape_props_from_table(props, &SHAPE_WRITE_TABLE, limits),
        Kind::Table => admit_shape_props_from_table(props, &super::spec::TABLE_FRAME, limits),
        Kind::Group => admit_shape_props_from_table(props, &super::spec::GROUP_FRAME, limits),
        Kind::Connector => {
            admit_shape_props_from_table(props, &super::spec::CONNECTOR_FRAME, limits)
        },
        Kind::Chart => admit_shape_props_from_table(props, &super::spec::CHART_FRAME, limits),
        Kind::Ole => admit_shape_props_from_table(props, &super::spec::OLE_FRAME, limits),
        Kind::Video => admit_shape_props_from_table(props, &super::spec::MEDIA_FRAME, limits),
        Kind::Audio => admit_shape_props_from_table(props, &super::spec::MEDIA_FRAME, limits),
        Kind::Media => admit_shape_props_from_table(props, &super::spec::MEDIA_FRAME, limits),
        _ => unreachable!("shape registry admission received an unsupported kind"),
    }
    .map_err(|e| text::authored_key(e, props))
}

fn admit_shape_props_from_table<const N: usize, const A: usize>(
    props: &Props<'_>,
    table: &crate::registry::Table<ShapeSetter, N, A>,
    limits: &SemanticLimits,
) -> Result<ShapeValues> {
    admit_resolved_shape_props(props, &|key| table.resolve(key), limits)
}

// The registry dimensions only affect lookup. Cell and frame edits
// share value validation, duplicate checks and staging charges.
#[inline(never)]
fn admit_resolved_shape_props<'t>(
    props: &Props<'_>,
    resolve: &dyn Fn(&str) -> Result<(usize, &'t crate::registry::Entry<ShapeSetter>)>,
    limits: &SemanticLimits,
) -> Result<ShapeValues> {
    let mut values = ShapeValues::default();
    let mut seen_properties = 0_u128;
    for (key, value) in props.iter() {
        let (index, entry) =
            resolve(key.as_str()).map_err(|error| text::property_error(key.as_str(), error))?;
        let bit = 1_u128.checked_shl(index as u32).ok_or_else(|| {
            Error::new(
                Code::InternalError,
                "PPT shape property registry has too many entries",
            )
            .with_format(FileFormat::Ppt)
        })?;
        if seen_properties & bit != 0 {
            return Err(Error::new(
                Code::InvalidArgument,
                "a PPT shape property was assigned more than once",
            )
            .with_format(FileFormat::Ppt)
            .with_property_wire(entry.spec.name));
        }
        seen_properties |= bit;
        entry
            .prepare(Operation::Set, value, |setter, value| match setter {
                ShapeSetter::Source => {
                    let Some(Scalar::Text(src)) = value else {
                        return Err(invalid_geometry("expected a picture source"));
                    };
                    values.source = Some(src.into());
                    Ok(())
                },
                ShapeSetter::Graph(_) => {
                    Err(unsupported_target("set chart properties on a chart frame"))
                },
                ShapeSetter::Order => {
                    let Some(Scalar::Int(number)) = value else {
                        return Err(invalid_geometry("expected a one-based stacking position"));
                    };
                    values.order = Some(Position::new(
                        usize::try_from(number - 1)
                            .map_err(|_| invalid_geometry("invalid stacking position"))?,
                    ));
                    Ok(())
                },
                ShapeSetter::Border(edge) => {
                    values.drawing.push(super::styles::border(edge, value)?);
                    Ok(())
                },
                ShapeSetter::Drawing => {
                    if let Some(Scalar::Text(s)) = value {
                        bound(LimitKind::StagedBytes, s.len(), limits.max_staged_bytes())?;
                    }
                    super::styles::admit(
                        &mut values.drawing,
                        entry.spec.name,
                        value,
                        limits.max_staged_bytes(),
                    )
                },
                ShapeSetter::Text => {
                    let text = match value {
                        Some(Scalar::Text(value)) => value,
                        None => "",
                        _ => unreachable!("PPT text coercion returned a non-text scalar"),
                    };
                    bound(
                        LimitKind::StagedBytes,
                        text.len(),
                        limits.max_staged_bytes(),
                    )?;
                    let mut owned = String::new();
                    owned
                        .try_reserve_exact(text.len())
                        .map_err(|source| allocation(source, "PPT shape text"))?;
                    owned.push_str(text);
                    values.text = Some(owned);
                    Ok(())
                },
                ShapeSetter::FlipH | ShapeSetter::FlipV => {
                    let Some(Scalar::Bool(value)) = value else {
                        unreachable!("PPT mirror flag requires a boolean");
                    };
                    values.flips[usize::from(matches!(setter, ShapeSetter::FlipV))] = Some(value);
                    Ok(())
                },
                ShapeSetter::X | ShapeSetter::Y | ShapeSetter::Width | ShapeSetter::Height => {
                    let Some(Scalar::Length(value)) = value else {
                        unreachable!("PPT geometry coercion returned a non-length scalar");
                    };
                    let index = match setter {
                        ShapeSetter::X => 0,
                        ShapeSetter::Y => 1,
                        ShapeSetter::Width => 2,
                        ShapeSetter::Height => 3,
                        _ => unreachable!("PPT non-geometry setter in geometry branch"),
                    };
                    values.geometry[index] = Some(value.emu());
                    Ok(())
                },
            })
            .map_err(|error| {
                error
                    .with_format(FileFormat::Ppt)
                    .with_property_wire(key.as_str())
            })?;
    }
    for change in &values.drawing {
        use litchi_ppt::slide_order::DrawingChange;
        if matches!(change, DrawingChange::ColumnWidths(_)) && values.geometry[2].is_some()
            || matches!(change, DrawingChange::RowHeight(_)) && values.geometry[3].is_some()
        {
            return Err(invalid_geometry(
                "set either the overall extent or individual band sizes",
            ));
        }
    }
    if values.drawing.is_empty()
        && values.source.is_none()
        && values.order.is_none()
        && values.text.is_none()
        && !values.has_geometry()
        && values.flips == [None; 2]
    {
        return Err(Error::new(
            Code::InvalidArgument,
            "the PPT shape write has no writable property",
        )
        .with_format(FileFormat::Ppt));
    }
    Ok(values)
}

fn admit_slide_props(
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<SlideValues> {
    if props.len() > 1 {
        crate::format::presentation_values::check_background_alpha(props)
            .map_err(|e| e.with_format(FileFormat::Ppt))?;
    }
    let mut values = SlideValues::default();
    let mut seen_properties = 0_u128;
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("background.scale") {
            value
                .with_coerced(crate::value::ValueType::Int, |v| match v {
                    Some(Scalar::Int(1..=500)) => Err::<(), _>(Error::new(
                        Code::UnsupportedProperty,
                        "PPT has no relative tile scale",
                    )),
                    _ => Err(invalid_geometry("use a background scale from 1 to 500")),
                })
                .map_err(|e| e.with_property_wire(key.as_str()))?;
        }
        let (index, entry) = SLIDE_WRITE_TABLE.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Ppt)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let bit = 1_u128.checked_shl(index as u32).ok_or_else(|| {
            Error::new(
                Code::InternalError,
                "PPT slide property registry has too many entries",
            )
            .with_format(FileFormat::Ppt)
        })?;
        // These setters accept a repeated value and refuse a different one,
        // so that warning mode can skip the key and apply the others.
        let repeatable = matches!(entry.spec.name, "background.alpha" | "background.mode")
            || entry.spec.name == "name" && nodes.iter().all(|n| n.element() == Kind::SlideMaster);
        if seen_properties & bit != 0 && !repeatable {
            return Err(Error::new(
                Code::InvalidArgument,
                "a PPT slide property was assigned more than once",
            )
            .with_format(FileFormat::Ppt)
            .with_property_wire(entry.spec.name));
        }
        seen_properties |= bit;
        entry
            .prepare(Operation::Set, value, |setter, value| match setter {
                SlideSetter::Name => {
                    let Some(Scalar::Text(text)) = value else {
                        return Err(invalid_geometry("expected a slide name"));
                    };
                    if values.name.as_ref().is_some_and(|old| old != text) {
                        return Err(Error::new(
                            Code::UnsupportedProperty,
                            "the name was assigned different values",
                        ));
                    }
                    values.name = Some(text.to_owned());
                    Ok(())
                },
                SlideSetter::Title => {
                    let Some(Scalar::Text(text)) = value else {
                        return Err(invalid_geometry("expected a slide title"));
                    };
                    // Warning mode can skip a conflicting title assignment,
                    // but a malformed value must still fail the whole call.
                    if props.len() > 1 && (text.is_empty() || text.chars().any(|c| c.is_control() && !matches!(c, '\r' | '\n' | '\t' | '\u{b}'))) {
                        return Err(invalid_geometry("expected a nonempty slide title without control characters other than tabs and line breaks"));
                    }
                    values.title = Some(text.to_owned());
                    Ok(())
                },
                SlideSetter::Background => background::assign(
                    values.background.get_or_insert_default(),
                    entry.spec.name,
                    value,
                    limits.max_staged_bytes(),
                ),
                SlideSetter::Body | SlideSetter::DuplicateFrom => {
                    return Err(invalid_geometry("duplicateFrom requires slide insertion"));
                },
                SlideSetter::Layout => {
                    let Some(Scalar::Text(name)) = value else {
                        return Err(invalid_geometry("expected a slide layout name"));
                    };
                    let layout = super::layout::parse(name)
                        .ok_or_else(|| invalid_geometry("unknown binary slide layout"))?;
                    if values
                        .layout
                        .replace(layout)
                        .is_some_and(|old| old != layout)
                    {
                        return Err(invalid_geometry("layout and layoutType must agree"));
                    }
                    Ok(())
                },
                SlideSetter::MasterId => {
                    let Some(Scalar::Int(id)) = value else {
                        return Err(invalid_geometry("expected a slide master identifier"));
                    };
                    values.master_id = Some(
                        u32::try_from(id)
                            .map_err(|_| invalid_geometry("invalid master identifier"))?,
                    );
                    Ok(())
                },
                SlideSetter::AdvanceClick => {
                    let Some(Scalar::Bool(v)) = value else {
                        unreachable!("click type")
                    };
                    values.advance_click = Some(v);
                    Ok(())
                },
                SlideSetter::AdvanceTime => {
                    values.advance_time = Some(match value {
                        Some(Scalar::Int(v)) => Some(
                            u32::try_from(v)
                                .map_err(|_| invalid_geometry("invalid advance time"))?,
                        ),
                        None => None,
                        _ => unreachable!("delay type"),
                    });
                    Ok(())
                },
                SlideSetter::Speed => {
                    use litchi_ppt::TransitionSpeed;
                    values.speed = Some(match value {
                        Some(Scalar::Token("slow")) => TransitionSpeed::Slow,
                        Some(Scalar::Token("medium")) => TransitionSpeed::Medium,
                        Some(Scalar::Token("fast")) => TransitionSpeed::Fast,
                        _ => return Err(invalid_geometry("unknown slide transition speed")),
                    });
                    Ok(())
                },
                SlideSetter::Notes => {
                    let Some(Scalar::Text(text)) = value else {
                        return Err(invalid_geometry("expected speaker notes text"));
                    };
                    bound(
                        LimitKind::StagedBytes,
                        text.len(),
                        limits.max_staged_bytes(),
                    )?;
                    values.notes = Some(text.to_owned());
                    Ok(())
                },
                SlideSetter::Transition => {
                    let Some(Scalar::Text(v)) = value else {
                        unreachable!("transition type")
                    };
                    values.effect = Some(transition_effect(v)?);
                    Ok(())
                },
                SlideSetter::Hidden => {
                    let Some(Scalar::Bool(value)) = value else {
                        unreachable!("PPT hidden coercion returned a non-boolean scalar");
                    };
                    values.hidden = Some(value);
                    Ok(())
                },
            })
            .map_err(|error| {
                error
                    .with_format(FileFormat::Ppt)
                    .with_property_wire(key.as_str())
            })?;
    }
    Ok(values)
}

fn transition_effect(
    name: &str,
) -> Result<(litchi_ppt::TransitionType, litchi_ppt::TransitionDirection)> {
    use litchi_ppt::{TransitionDirection as D, TransitionType as T};
    let supported = [
        (T::None, D::None),
        (T::Cut, D::None),
        (T::Blinds, D::Vertical),
        (T::Checkerboard, D::Horizontal),
        (T::Cover, D::FromLeft),
        (T::Dissolve, D::None),
        (T::Fade, D::None),
        (T::Uncover, D::FromLeft),
        (T::RandomBars, D::Horizontal),
        (T::Strips, D::LeftUp),
        (T::Wipe, D::FromLeft),
        (T::Box, D::Out),
        (T::Split, D::HorizontalOut),
        (T::Diamond, D::None),
        (T::Plus, D::None),
        (T::Wedge, D::None),
        (T::Push, D::FromLeft),
        (T::Comb, D::Horizontal),
        (T::Newsflash, D::None),
        (T::AlphaFade, D::None),
        (T::Wheel, D::Spokes1),
        (T::Circle, D::None),
        (T::Random, D::None),
    ];
    supported
        .into_iter()
        .find(|(kind, _)| super::node::transition(*kind).eq_ignore_ascii_case(name))
        .ok_or_else(|| invalid_geometry("unsupported binary slide transition effect"))
}

fn build_anchor(node: &Node<'_>, geometry: &[Option<i64>; 4]) -> Result<Option<Anchor>> {
    let (current_left, current_top, current_width, current_height) =
        node.anchor_bounds().ok_or_else(|| {
            Error::new(
                Code::UnsupportedCapability,
                "PPT geometry requires a shape with one editable client anchor",
            )
            .with_format(FileFormat::Ppt)
        })?;
    let left = geometry[0]
        .map(|value| master_from_emu(value, "x"))
        .transpose()?
        .unwrap_or(i64::from(current_left));
    let top = geometry[1]
        .map(|value| master_from_emu(value, "y"))
        .transpose()?
        .unwrap_or(i64::from(current_top));
    let width = geometry[2]
        .map(|value| master_from_emu(value, "width"))
        .transpose()?
        .unwrap_or(i64::from(current_width));
    let height = geometry[3]
        .map(|value| master_from_emu(value, "height"))
        .transpose()?
        .unwrap_or(i64::from(current_height));
    let right = left.checked_add(width).ok_or_else(|| {
        invalid_geometry("PPT shape width overflows the native anchor coordinate")
            .with_property_wire("width")
    })?;
    let bottom = top.checked_add(height).ok_or_else(|| {
        invalid_geometry("PPT shape height overflows the native anchor coordinate")
            .with_property_wire("height")
    })?;
    if left == i64::from(current_left)
        && top == i64::from(current_top)
        && width == i64::from(current_width)
        && height == i64::from(current_height)
    {
        // The unified Length may quantize back to the current native master
        // coordinate. Skipping the native call preserves exact bytes,
        // including the original Small versus Full anchor encoding.
        return Ok(None);
    }
    let left = i32::try_from(left)
        .map_err(|_| invalid_geometry("PPT x is outside native range").with_property_wire("x"))?;
    let top = i32::try_from(top)
        .map_err(|_| invalid_geometry("PPT y is outside native range").with_property_wire("y"))?;
    let right = i32::try_from(right).map_err(|_| {
        invalid_geometry("PPT width is outside native range").with_property_wire("width")
    })?;
    let bottom = i32::try_from(bottom).map_err(|_| {
        invalid_geometry("PPT height is outside native range").with_property_wire("height")
    })?;

    let anchor = if let (Ok(l), Ok(t), Ok(r), Ok(b)) = (
        i16::try_from(left),
        i16::try_from(top),
        i16::try_from(right),
        i16::try_from(bottom),
    ) {
        Anchor::small(l, t, r, b)
    } else {
        Anchor::full(left, top, right, bottom)
    }
    .map_err(native_anchor_error)?;
    let angle = if let (Some(shape), Some(index)) = (node.shape(), node.slide_position()) {
        let slide = node
            .file()
            .reader()?
            .slide_at(index)?
            .ok_or_else(|| unsupported_target("the slide is missing"))?;
        super::node::visual::ShapeStyle::read(&slide, shape.id(), node.file().reader()?)?.rotation
    } else {
        0
    };
    anchor
        .for_rotation(0, angle)
        .map(Some)
        .map_err(|_| unsupported_target("the rotated frame cannot represent this centre exactly"))
}

pub(super) fn master_from_emu(value: i64, property: &'static str) -> Result<i64> {
    // 576 master units per inch and 914,400 EMUs per inch. Round to the
    // nearest native unit, with exact half-way values away from zero (the
    // same policy as Rust's f64::round, without an intermediate float).
    let numerator = i128::from(value)
        .checked_mul(576)
        .ok_or_else(|| invalid_geometry("PPT length conversion overflow"))?;
    let denominator = 914_400_i128;
    let rounded = if numerator >= 0 {
        (numerator + denominator / 2) / denominator
    } else {
        -((-numerator + denominator / 2) / denominator)
    };
    i64::try_from(rounded).map_err(|_| {
        invalid_geometry("PPT length conversion overflow").with_property_wire(property)
    })
}

fn stage_structural<F>(
    file: &Ppt,
    operations: usize,
    limits: &SemanticLimits,
    stage: F,
) -> Result<litchi_ppt::Commit>
where
    F: FnOnce(
        &mut litchi_ppt::package::edit::Edit,
    ) -> std::result::Result<(), litchi_ppt::package::edit::Error>,
{
    let mut stage = Some(stage);
    commit_structural(
        file,
        operations,
        limits,
        None,
        &mut |edit| match stage.take() {
            Some(stage) => stage(edit),
            None => Ok(()),
        },
    )
}

/// The part of [`stage_structural`] that all edits share, compiled once.
fn commit_structural(
    file: &Ppt,
    operations: usize,
    limits: &SemanticLimits,
    removals: Option<(&mut litchi_ppt::package::edit::SlideRemovals, usize)>,
    stage: &mut dyn FnMut(
        &mut litchi_ppt::package::edit::Edit,
    ) -> std::result::Result<(), litchi_ppt::package::edit::Error>,
) -> Result<litchi_ppt::Commit> {
    let maximum = litchi_ppt::package::edit::MAX_OPERATIONS;
    if operations > maximum {
        return Err(native_edit_error(litchi_ppt::package::edit::Error::Limit {
            kind: litchi_ppt::package::edit::LimitKind::Operations,
            observed: operations,
            maximum,
        }));
    }
    // The before image alone is a lower bound; reject before the native edit
    // captures it. The complete before/after charge is checked after commit.
    let before_bytes = file.retained_source_len().unwrap_or(0);
    let minimum = before_bytes
        .saturating_mul(2)
        .saturating_add(size_of::<litchi_ppt::Patch>());
    if minimum > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(minimum, limits.max_snapshot_bytes()));
    }
    let package =
        file.editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
    let mut edit = package.edit().map_err(native_edit_error)?;
    stage(&mut edit).map_err(native_edit_error)?;
    match removals {
        Some((checks, item)) => checks.stage(edit, item),
        None => edit.commit(),
    }
    .map_err(native_edit_error)
}

fn stage_plans(
    file: &Ppt,
    plans: Vec<Plan>,
    spans: &[elements::FormatSpan],
    fonts: &fonts::NewFonts,
    limits: &SemanticLimits,
    snapshot_budget: usize,
) -> Result<litchi_ppt::Commit> {
    admit_plans(&plans, spans, 0, limits)?;
    let operations = plans
        .iter()
        .map(|plan| match plan {
            Plan::Shape(plan) => {
                usize::from(plan.text.is_some())
                    + usize::from(plan.anchor.is_some())
                    + usize::from(!plan.drawing.is_empty())
                    + usize::from(plan.flips != [None; 2])
            },
            Plan::Slide(plan) => {
                usize::from(plan.layout.is_some() || plan.master_id.is_some())
                    + usize::from(plan.background.is_some())
                    + usize::from(plan.hidden.is_some())
                    + usize::from(plan.advance.is_some())
                    + usize::from(plan.visual.is_some())
            },
            Plan::Ole(input) => input.targets.len(),
            Plan::Media(input) => input.targets.len(),
            Plan::Picture(..) | Plan::Paragraphs { .. } => 1,
            Plan::SlideName(_)
            | Plan::Title(_)
            | Plan::Notes(_)
            | Plan::NotesStyle(..)
            | Plan::MasterName(..)
            | Plan::MasterBackground(..)
            | Plan::Scheme(_)
            | Plan::Dimensions(..)
            | Plan::PhotoAlbum(_)
            | Plan::Preferences(_)
            | Plan::Tabs(..)
            | Plan::Ruler { .. }
            | Plan::Member(_)
            | Plan::Element(_) => 1,
        })
        .sum::<usize>()
        .saturating_add(spans.len())
        .saturating_add(fonts.len());
    let maximum = litchi_ppt::package::edit::MAX_OPERATIONS;
    if operations > maximum {
        return Err(native_edit_error(litchi_ppt::package::edit::Error::Limit {
            kind: litchi_ppt::package::edit::LimitKind::Operations,
            observed: operations,
            maximum,
        }));
    }
    // The before image alone is a lower bound; reject before the native edit
    // captures it. The complete before/after charge is checked after commit.
    let before_bytes = file.retained_source_len().unwrap_or(0);
    let minimum = before_bytes
        .saturating_mul(2)
        .saturating_add(size_of::<litchi_ppt::Patch>());
    if minimum > snapshot_budget {
        return Err(snapshot_limit(minimum, snapshot_budget));
    }
    let package = file.editable_package_for_write_with_snapshot_limit(snapshot_budget)?;
    let mut edit = package.edit().map_err(native_edit_error)?;
    fonts.stage(&mut edit).map_err(native_edit_error)?;
    picture::stage(&mut edit, &plans, limits)?;
    if plans.len() > 1 && spans.is_empty() && coalesce::stage_fills(&mut edit, &plans)? {
        return edit.commit().map_err(native_edit_error);
    }
    for &(target, start, length, format) in spans {
        edit.set_text_style(target, None, start..start + length, &format)
            .map_err(native_edit_error)?;
    }
    let paragraphs = matches!(plans.first(), Some(Plan::Paragraphs { .. }));
    let batch_shapes = plans.len() > 1
        && plans.iter().all(|plan| {
            matches!(
                plan,
                Plan::Shape(ShapePlan {
                    text: Some(_),
                    anchor: None,
                    flips: [None, None],
                    drawing,
                    ..
                }) if drawing.is_empty()
            )
        });
    let mut replacements = Vec::new();
    if paragraphs || batch_shapes {
        replacements
            .try_reserve_exact(plans.len())
            .map_err(|source| allocation(source, "PPT text batch"))?;
    }
    for plan in plans {
        match plan {
            Plan::Paragraphs { replacement, .. } => replacements.push(replacement),
            Plan::Shape(ShapePlan {
                target,
                text: Some(text),
                ..
            }) if batch_shapes => {
                replacements.push(ShapeTextReplacement::new(target, text));
            },
            Plan::Ole(input) => input.stage(file, &mut edit, limits)?,
            Plan::Media(input) => input.stage(&mut edit)?,
            Plan::Picture(..) => {},
            Plan::Element(action) => table::stage(action, &mut edit)?,
            Plan::Member(m) => m.stage(&mut edit)?,
            Plan::Shape(plan) => {
                if let Some(text) = plan.text {
                    edit.set_shape_text(plan.target, text)
                        .map_err(native_edit_error)?;
                }
                if let Some(anchor) = plan.anchor {
                    edit.set_shape_anchor(plan.target, anchor)
                        .map_err(native_edit_error)?;
                }
                if !plan.drawing.is_empty() {
                    edit.set_drawing(plan.target, None, &plan.drawing)
                        .map_err(native_edit_error)?;
                }
                if plan.flips != [None; 2] {
                    edit.set_shape_flip(plan.target, plan.flips[0], plan.flips[1])
                        .map_err(native_edit_error)?;
                }
            },
            Plan::Tabs(target, index, tabs) => edit
                .set_paragraph_tabs(target, index, &tabs)
                .map_err(|e| presentation::named_error(native_edit_error(e), "tabs"))?,
            Plan::Ruler {
                target,
                paragraph,
                margin,
                indent,
            } => edit
                .set_text_indentation(target, paragraph, margin, indent)
                .map_err(|e| {
                    let e = native_edit_error(e);
                    if paragraph.is_some() {
                        presentation::named_error(
                            e,
                            if indent.is_some() {
                                "indent"
                            } else {
                                "marginLeft"
                            },
                        )
                    } else {
                        e
                    }
                })?,
            Plan::MasterName(id, name) => edit
                .set_master_name(id, &name)
                .map_err(|e| presentation::named_error(native_edit_error(e), "name"))?,
            Plan::MasterBackground(id, change) => edit
                .set_background(BackgroundTarget::Master(id), &change)
                .map_err(|e| {
                    presentation::named_error(native_edit_error(e), background::failed_key(&change))
                })?,
            Plan::Scheme(colors) => edit.set_scheme_colors(colors).map_err(native_edit_error)?,
            Plan::PhotoAlbum(Some(change)) => {
                edit.set_photo_album(change).map_err(native_edit_error)?
            },
            Plan::PhotoAlbum(None) => edit.clear_photo_album().map_err(native_edit_error)?,
            Plan::Preferences(prefs) => edit.set_preferences(prefs).map_err(native_edit_error)?,
            Plan::Dimensions(size, preset, notes) => edit
                .set_page_dimensions(size, preset, notes)
                .map_err(native_edit_error)?,
            Plan::Slide(plan) => {
                if plan.layout.is_some() || plan.master_id.is_some() {
                    edit.set_slide_layout(plan.position, plan.layout, plan.master_id)
                        .map_err(|e| {
                            let key = if plan.master_id.is_some() {
                                "masterId"
                            } else {
                                "layout"
                            };
                            presentation::named_error(native_edit_error(e), key)
                        })?;
                }
                if let Some(change) = plan.background {
                    edit.set_background(BackgroundTarget::Slide(plan.position), &change)
                        .map_err(|e| {
                            presentation::named_error(
                                native_edit_error(e),
                                background::failed_key(&change),
                            )
                        })?;
                }
                if plan.insert_timing {
                    let advance = plan.advance.unwrap_or_else(SlideAdvance::on_click);
                    let hidden = plan.hidden.unwrap_or(false);
                    if hidden || advance != SlideAdvance::on_click() || plan.visual.is_some() {
                        edit.insert_slide_timing(plan.position, advance, plan.visual, hidden)
                            .map_err(native_edit_error)?;
                    }
                    continue;
                }
                if let Some(v) = plan.hidden {
                    edit.set_slide_hidden(plan.position, v)
                        .map_err(native_edit_error)?;
                }
                if let Some(v) = plan.advance {
                    edit.set_slide_advance(plan.position, v)
                        .map_err(native_edit_error)?;
                }
                if let Some(v) = plan.visual {
                    edit.set_slide_transition_visual(plan.position, v)
                        .map_err(native_edit_error)?;
                }
            },
            Plan::SlideName(plan) => edit
                .set_slide_name(plan.position, &plan.text)
                .map_err(native_edit_error)?,
            Plan::Title(plan) => edit
                .set_slide_title(plan.position, &plan.text)
                .map_err(|e| presentation::named_error(native_edit_error(e), "title"))?,
            Plan::NotesStyle(position, style) => {
                let mut key = "direction";
                style
                    .apply(&mut edit, position, &mut key)
                    .map_err(|e| presentation::named_error(native_edit_error(e), key))?;
            },
            Plan::Notes(plan) => edit
                .set_notes_text(plan.position, plan.text)
                .map_err(native_edit_error)?,
        }
    }
    if !replacements.is_empty() {
        let chunks = replacements
            .chunks(litchi_ppt::slide_order::MAX_SHAPE_TEXT_REPLACEMENTS)
            .collect::<Vec<_>>();
        edit.set_shape_text_chunks(&chunks).map_err(|error| {
            use litchi_ppt::{
                package::edit::Error::Native,
                slide_order::Error::Text,
                text_edit::{Error::Refused, Refusal},
            };
            if paragraphs
                && let Native(Text(cause)) = &error
                && matches!(
                    cause.as_ref(),
                    Refused(
                        Refusal::TextRangeDependency { .. }
                            | Refusal::DependencyClosure
                            | Refusal::UnsupportedDependency
                    )
                )
            {
                return presentation::named_error(native_edit_error(error), "text")
                    .with_suggestion(
                        "Check the selected paragraphs for dependent fields or links.",
                    );
            }
            native_edit_error(error)
        })?;
    }
    edit.commit().map_err(native_edit_error)
}

fn identity_commit(
    file: &Ppt,
    limits: &SemanticLimits,
    snapshot_budget: usize,
) -> Result<WriteCommit> {
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    file.preflight_snapshot_bytes(snapshot_budget, 0)?;
    let original = file.original_package_for_noop()?;
    let native = original
        .edit()
        .map_err(native_edit_error)?
        .commit()
        .map_err(native_edit_error)?;
    finish_commit(file, native, limits)
}

fn finish_commit(
    file: &Ppt,
    native: litchi_ppt::Commit,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.check_source_for_write()?;
    let changed = !native.patch().is_noop();
    let operations = native.patch().operation_count().max(usize::from(changed));
    let native_snapshot_bytes = native
        .patch()
        .before()
        .len()
        .saturating_add(native.patch().after().len())
        .saturating_add(size_of::<litchi_ppt::Patch>());
    if native_snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(
            native_snapshot_bytes,
            limits.max_snapshot_bytes(),
        ));
    }
    if 1 > limits.max_operations() {
        return Err(operation_limit(1, limits.max_operations()));
    }
    let (package, patch) =
        if !changed && file.signature() == crate::format::signature::Signature::Signed {
            // The ordinary writer edits an unsigned private package so a changed
            // publication can never carry signature streams forward.  A true
            // no-op must retain a native patch whose before image is the original
            // signed artifact; otherwise leaf replay would compare against the
            // private unsigned image and the facade would lose content identity.
            let original = file.original_package_for_noop()?;
            file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), 0)?;
            original
                .edit()
                .map_err(native_edit_error)?
                .commit()
                .map_err(native_edit_error)?
                .into_parts()
        } else {
            native.into_parts()
        };
    let snapshot_bytes = native_snapshot_bytes.max(
        patch
            .before()
            .len()
            .saturating_add(patch.after().len())
            .saturating_add(size_of::<litchi_ppt::Patch>()),
    );
    if snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(snapshot_bytes, limits.max_snapshot_bytes()));
    }
    let after = if changed {
        file.with_package(package)?
    } else {
        file.clone()
    };
    file.check_source_for_write()?;
    Ok(WriteCommit {
        before: file.clone(),
        after,
        patch: StepPatch::Primary(patch),
        operations,
        snapshot_bytes,
    })
}

fn bound(kind: LimitKind, observed: usize, maximum: usize) -> Result<()> {
    if observed > maximum {
        return Err(TransactionError::Limit {
            kind,
            observed,
            maximum,
        }
        .into());
    }
    Ok(())
}

fn allocation(source: std::collections::TryReserveError, resource: &'static str) -> Error {
    Error::from(TransactionError::Allocation { source })
        .with_format(FileFormat::Ppt)
        .with_suggestion(resource)
}

fn expanded_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::ExpandedTargets,
        observed,
        maximum,
    })
    .with_format(FileFormat::Ppt)
}

fn staged_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::StagedBytes,
        observed,
        maximum,
    })
    .with_format(FileFormat::Ppt)
}

fn snapshot_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::SnapshotBytes,
        observed,
        maximum,
    })
    .with_format(FileFormat::Ppt)
}

fn operation_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::Operations,
        observed,
        maximum,
    })
    .with_format(FileFormat::Ppt)
}

fn native_anchor_error(error: litchi_ppt::Error) -> Error {
    Error::from(error).with_format(FileFormat::Ppt)
}

fn empty_target() -> Error {
    Error::new(Code::InvalidArgument, "the mutation target is empty").with_format(FileFormat::Ppt)
}

fn invalid_query() -> Error {
    Error::new(
        Code::InvalidSelector,
        "the mutation selector contains an unsupported predicate",
    )
    .with_format(FileFormat::Ppt)
}

pub(super) fn unsupported_target(message: &'static str) -> Error {
    Error::new(Code::UnsupportedCapability, message).with_format(FileFormat::Ppt)
}

fn out_of_range(message: &'static str) -> Error {
    Error::new(Code::OutOfRange, message).with_format(FileFormat::Ppt)
}

fn invalid_geometry(message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message).with_format(FileFormat::Ppt)
}
