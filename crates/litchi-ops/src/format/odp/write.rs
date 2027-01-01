//! Unified writes for OpenDocument presentations.
//!
//! Targets resolve through the read navigator; properties are admitted by
//! the ODP write registry; the complete call becomes one list of leaf
//! `scene::Change`s staged by `litchi_odp::edit::Edit::splice_scene` on one
//! `Package::edit()` and published by its commit. Only the changed byte
//! ranges of content, line resources and metadata are rewritten;
//! every other byte and member keeps its source.

mod admission;
mod roles;
pub(crate) use roles::placeholder;
mod comments;
pub(crate) use comments::comment_too_long;
mod connector;
mod fill;
mod grid;
mod group;
mod plan;
pub(crate) use plan::plan_set;
mod add;
pub(crate) use add::add_with_limits;
mod picture;
use admission::admit;
pub(crate) mod coalesce;
pub(crate) mod find;
pub(crate) mod refresh;
mod stack;
mod story;
pub(crate) use stack::{effective, move_to_with_limits};
mod text;
use text::format_story;

use std::collections::HashSet;

use litchi_core::{FileFormat, Position};
use litchi_odp::scene::{
    Attribute, Change, NewPage, NewTextBox, Scene, Scope, StoryRef, TextPropertyUpdate,
};

use super::node::{Item, Node, object_kind};
use super::spec::Kind;
use super::{Nav, Odp, core_error, odf_error};
use crate::error::{Code, Error, Result};
use crate::path::PathArg;
use crate::placement::Placement;
use crate::props::{IntoProps, Props};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::{Base, Color, Scalar};

/// The native proof of one unified ODP write.
pub(crate) enum Patch {
    /// A primary presentation transaction.
    Edit(litchi_odp::edit::Patch),
    /// A `/metadata` commit of the metadata family.
    Metadata(litchi_odp::metadata::Patch),
    /// Both native proofs for one root set, in publication order.
    Presentation(Box<(litchi_odp::metadata::Patch, litchi_odp::edit::Patch)>),
}

impl Patch {
    pub(crate) fn is_noop(&self) -> bool {
        match self {
            Self::Edit(patch) => patch.is_noop(),
            Self::Metadata(patch) => patch.is_noop(),
            Self::Presentation(pair) => pair.0.is_noop() && pair.1.is_noop(),
        }
    }
}

/// The native proof and immutable endpoints of one unified ODP write.
pub(crate) struct WriteCommit {
    pub(crate) before: Odp,
    pub(crate) after: Odp,
    pub(crate) patch: Patch,
    pub(crate) operations: usize,
    pub(crate) snapshot_bytes: usize,
}

/// One planned write: the scene changes of one call.
#[derive(Debug, Clone, Default)]
pub(crate) struct Plan {
    // Expand an empty cell or drawing, or replace its text, before a
    // second splice addresses the resulting elements in the same edit.
    cell_text: Vec<Change>,
    // Grid extents are constrained by one call. Comparisons that elide a
    // property must also see the results of all earlier calls.
    separate: bool,
    placeholder_path: bool,
    removals: Vec<&'static str>,
    pub(crate) changes: Vec<Change>,
    /// The object whose place this plan was worked out from.
    placement_read: Option<litchi_odp::scene::ObjectRef>,
    /// A positional set can depend on the original style even when it stages no changes.
    style_read: Option<(StoryRef, Option<usize>)>,
    /// Text bytes the changes stage.
    pub(crate) staged: usize,
}

/// Values one call assigns.
#[derive(Debug, Default)]
struct Values {
    connector: Option<Box<connector::Request>>,
    members: Option<String>,
    ungroup: bool,
    comment: [Option<String>; 3],
    text: Option<String>,
    name: Option<String>,
    role: Option<String>,
    alt: Option<String>,
    labels: [Option<String>; 2],
    src: Option<String>,
    crop_key: Option<String>,
    link: Option<String>,
    page: litchi_odp::scene::PageSettings,
    slide: Option<Box<litchi_odp::scene::SlideContent>>,
    geometry: [Option<String>; 4],
    /// Character formatting (paragraphs and runs).
    format: TextPropertyUpdate,
    reads_style: bool,
    area: Option<Box<Change>>,
    graphic: Vec<(litchi_odf_common::drawing::GraphicAttribute, String)>,
    z_index: Option<u32>,
    placement: Option<Box<super::placement::Request>>,
    table: Vec<(litchi_odp::scene::TableAttribute, String)>,
    span: [Option<(u16, String)>; 2],
}

pub(crate) fn replay_text(file: &Odp, kind: Kind, props: &Props<'_>) -> Result<()> {
    if !props.is_empty() {
        admit(file, None, kind, props, &SemanticLimits::default())?;
    }
    Ok(())
}

/// An opaque colour as `#rrggbb`.
pub(super) fn rgb(color: Color) -> Result<litchi_odf_common::value::RGBColor> {
    match color.base() {
        Base::Rgb(rgba) if rgba.is_opaque() && color.transforms().is_empty() => Ok(
            litchi_odf_common::value::RGBColor::new(rgba.red(), rgba.green(), rgba.blue()),
        ),
        _ => Err(
            Error::new(Code::InvalidValue, "ODP colours are opaque #RRGGBB values")
                .with_format(FileFormat::Odp),
        ),
    }
}

/// Set properties on a path, a scoped query or `/metadata`.
pub(crate) fn set_with_limits<'p, 'v>(
    file: &Odp,
    target: TargetArg<'p>,
    props: impl IntoProps<'v>,
    limits: &SemanticLimits,
    replay: bool,
) -> Result<WriteCommit> {
    let props = Props::from_props(props)?;
    if crate::format::odf_metadata::is_target(&target) {
        return set_metadata(file, &props, limits, file.package()?.edit_metadata());
    }
    let nodes = resolve_nodes(file, &target, limits)?;
    if matches!(nodes.as_slice(), [node] if node.element() == Kind::Presentation) {
        return set_presentation(file, &props, limits);
    }
    if let [node] = nodes.as_slice()
        && node.element() == Kind::Comment
    {
        return comments::write(node, &props, limits, false);
    }
    if nodes.iter().any(|node| node.element() == Kind::Hyperlink) {
        let changes = plan_links(file, &nodes, &props)?;
        return commit_changes(file, &changes, limits);
    }
    let plan = plan_set(&nodes, &props, limits, replay)?;
    commit_scene(file, &plan.cell_text, &plan.changes, limits).map_err(|error| {
        if error.property_wire() == Some("name")
            && let Some((key, _)) = props.iter().find(|(k, _)| k.eq_ignore_ascii_case("name"))
        {
            return error.with_property_wire(key.as_str());
        }
        error
    })
}

/// Metadata and slide-show settings live in different package members.
fn set_presentation(file: &Odp, props: &Props<'_>, limits: &SemanticLimits) -> Result<WriteCommit> {
    let mut metadata = Props::new();
    let mut properties = Vec::new();
    let mut staged = 0usize;
    for (key, value) in props.iter() {
        use litchi_odp::scene::ShowAttribute::*;
        if super::spec::ROOT[1..]
            .iter()
            .any(|spec| key.eq_ignore_ascii_case(spec.name))
        {
            metadata.push(key.reborrow(), value.reborrow());
            continue;
        }
        let &(attr, spec) = super::spec::SHOW
            .iter()
            .find(|(_, p)| p.name.eq_ignore_ascii_case(key.as_str()))
            .ok_or_else(|| {
                Error::new(
                    Code::UnsupportedProperty,
                    "the presentation has no such writable property",
                )
                .with_format(FileFormat::Odp)
                .with_property_wire(key.as_str().to_owned())
            })?;
        if properties.iter().any(|(k, _)| *k == attr) {
            return Err(Error::new(
                Code::InvalidArgument,
                "duplicate slide-show setting",
            ));
        }
        let raw = value
            .with_coerced(spec.ty, |v| {
                Ok(match (attr, v) {
                    (Animations | TransitionOnClick, Some(Scalar::Bool(b))) => {
                        if b { "enabled" } else { "disabled" }.to_owned()
                    },
                    (ForceManual, Some(Scalar::Bool(b))) => (!b).to_string(),
                    (_, Some(v)) => v.to_string(),
                    _ => {
                        return Err(Error::new(
                            Code::InvalidValue,
                            "a slide-show setting requires a value",
                        ));
                    },
                })
            })
            .map_err(|e| e.with_format(FileFormat::Odp).with_property_wire(spec.name))?;
        if !file.scene()?.valid_show_value(attr, &raw) {
            let message = if attr == StartPage {
                "show.startPage must name an existing slide"
            } else {
                "show.pause requires an XML duration such as PT5S"
            };
            return Err(Error::new(Code::InvalidValue, message)
                .with_format(FileFormat::Odp)
                .with_property_wire(spec.name));
        }
        staged = staged.saturating_add(raw.len());
        bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
        properties.push((attr, raw));
    }
    if metadata.is_empty() && !properties.is_empty() {
        return commit_changes(file, &[Change::SetShow { properties }], limits);
    }
    let first = set_metadata(
        file,
        &metadata,
        limits,
        file.package()?.edit_metadata().with_content_version(),
    )?;
    if properties.is_empty() {
        return Ok(first);
    }
    // The caller sees only the final snapshot. Keep both proofs for undo.
    let mut last = commit_changes(&first.after, &[Change::SetShow { properties }], limits)?;
    if first.patch.is_noop() {
        return Ok(last);
    }
    if last.patch.is_noop() {
        return Ok(first);
    }
    let (Patch::Metadata(meta), Patch::Edit(show)) = (first.patch, last.patch) else {
        unreachable!("root writes combine metadata and a scene patch")
    };
    let size = first
        .snapshot_bytes
        .saturating_add(last.after.package()?.as_bytes().len());
    bound(LimitKind::SnapshotBytes, size, limits.max_snapshot_bytes())?;
    last.before = first.before;
    last.snapshot_bytes = size;
    last.operations += first.operations;
    last.patch = Patch::Presentation(Box::new((meta, show)));
    Ok(last)
}

/// The `link` and `tooltip` a hyperlink write assigns.
struct LinkValues {
    link: Option<String>,
    tooltip: Option<String>,
}

fn link_values(props: &Props<'_>) -> Result<LinkValues> {
    let mut values = LinkValues {
        link: None,
        tooltip: None,
    };
    for (key, value) in props.iter() {
        let slot = match key.as_str().to_ascii_lowercase().as_str() {
            "link" | "url" | "href" => &mut values.link,
            "tooltip" => &mut values.tooltip,
            _ => {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "an ODP hyperlink writes `link` and `tooltip`",
                )
                .with_format(FileFormat::Odp)
                .with_property_wire(key.as_str().to_owned()));
            },
        };
        *slot = Some(text_value(value, "link")?);
    }
    if values.link.is_none() && values.tooltip.is_none() {
        return Err(Error::new(
            Code::InvalidArgument,
            "the ODP hyperlink write has no writable property",
        )
        .with_format(FileFormat::Odp));
    }
    Ok(values)
}

fn link_refusal(message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
        .with_format(FileFormat::Odp)
        .with_property_wire("link")
}

/// The scene change that sets a shape's click to `link` (`none` removes
/// it).
fn shape_click_change(
    file: &Odp,
    object: &litchi_odp::scene::ObjectRef,
    link: &str,
) -> Result<Change> {
    let click = if link.eq_ignore_ascii_case("none") {
        None
    } else {
        let scene = file.scene()?;
        let action = super::parts::shape_action(scene, link)
            .map_err(|e| e.with_format(FileFormat::Odp).with_property_wire("link"))?;
        if let Some(shape) = scene.object(object)
            && !shape.accepts_click(file.content_xml()?, &action)
        {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "an empty ODP drawing element cannot gain a click action",
            )
            .with_format(FileFormat::Odp)
            .with_property_wire("link"));
        }
        Some(action)
    };
    Ok(Change::SetShapeClick {
        object: object.clone(),
        click,
    })
}

fn protected_link(key: &str) -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "this hyperlink contains unsupported inline content",
    )
    .with_format(FileFormat::Odp)
    .with_property_wire(key)
}

fn check_link_run(node: &Node<'_>, props: &Props<'_>) -> Result<()> {
    if let Item::RunLink(at, p, r) | Item::Run(at, p, r) = node.item()
        && let Some(run) = node
            .scene()
            .story(at)
            .and_then(|s| s.paragraphs().get(*p))
            .and_then(|p| p.runs().get(*r))
        && !run.accepts_link_edit()
    {
        return Err(protected_link(
            props.iter().next().map_or("link", |(key, _)| key.as_str()),
        ));
    }
    Ok(())
}

/// Plan hyperlink sets: a shape's click action, a link run's target and
/// title.
fn plan_links(file: &Odp, nodes: &[Node<'_>], props: &Props<'_>) -> Result<Vec<Change>> {
    let values = link_values(props)?;
    let mut changes = Vec::new();
    for node in nodes {
        match node.item() {
            Item::ShapeLink(object) => {
                if values.tooltip.is_some() {
                    return Err(Error::new(
                        Code::UnsupportedCapability,
                        "an ODP shape's click action has no tooltip; set a link run's",
                    )
                    .with_format(FileFormat::Odp)
                    .with_property_wire("tooltip"));
                }
                if let Some(link) = &values.link {
                    changes.push(shape_click_change(file, object, link)?);
                }
            },
            Item::RunLink(story, paragraph, run) => {
                check_link_run(node, props)?;
                let href = match values.link.as_deref() {
                    Some(link) if link.eq_ignore_ascii_case("none") => None,
                    Some(link) => {
                        super::parts::check_url(link).map_err(link_refusal)?;
                        Some(link.to_owned())
                    },
                    None => node
                        .scene()
                        .story(story)
                        .and_then(|story| story.paragraphs().get(*paragraph))
                        .and_then(|paragraph| paragraph.runs().get(*run))
                        .and_then(|run| run.href().map(str::to_owned)),
                };
                let title = values
                    .tooltip
                    .as_ref()
                    .map(|tooltip| (!tooltip.is_empty()).then(|| tooltip.clone()));
                changes.push(Change::SetRunLink {
                    story: story.clone(),
                    paragraph: *paragraph,
                    run: *run,
                    href,
                    title,
                });
            },
            _ => {
                return Err(Error::new(
                    Code::InvalidSelector,
                    "an ODP set cannot combine hyperlinks with other elements",
                )
                .with_format(FileFormat::Odp));
            },
        }
    }
    Ok(changes)
}

/// Set `/metadata` through the leaf metadata family.
fn set_metadata(
    file: &Odp,
    props: &Props<'_>,
    limits: &SemanticLimits,
    mut edit: litchi_odp::metadata::Edit,
) -> Result<WriteCommit> {
    let package = file.package()?;
    crate::format::odf_metadata::stage(&mut edit, props, FileFormat::Odp, limits)?;
    let (next, patch, changed) = crate::format::odf_metadata::commit(edit, FileFormat::Odp)?;
    let snapshot_bytes = package
        .as_bytes()
        .len()
        .saturating_add(next.as_bytes().len());
    if snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(snapshot_bytes, limits.max_snapshot_bytes()));
    }
    let after = if changed {
        file.with_package(next, true)?
    } else {
        file.clone()
    };
    file.check_source()?;
    Ok(WriteCommit {
        before: file.clone(),
        after,
        patch: Patch::Metadata(patch),
        operations: if changed { props.len() } else { 0 },
        snapshot_bytes,
    })
}

/// Commit `changes` as one checked splice on one leaf edit.
pub(crate) fn commit_changes(
    file: &Odp,
    changes: &[Change],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    commit_scene(file, &[], changes, limits)
}

fn commit_scene(
    file: &Odp,
    cell_text: &[Change],
    changes: &[Change],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    commit_reporting(file, cell_text, changes, limits, &mut Vec::new())
}

#[cfg(test)]
thread_local! {
    pub(crate) static SCENE_WRITES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

fn commit_reporting(
    file: &Odp,
    cell_text: &[Change],
    changes: &[Change],
    limits: &SemanticLimits,
    unchanged: &mut Vec<usize>,
) -> Result<WriteCommit> {
    #[cfg(test)]
    SCENE_WRITES.set(SCENE_WRITES.get() + 1);
    let package = file.package()?;
    check_snapshot(package, limits)?;
    let mut edit = package
        .edit()
        .map_err(|error| file.flat_refusal(odf_error(error)))?;
    let mut notices = Vec::new();
    let policy = file.odf_options().xml_limits_value();
    if !cell_text.is_empty() {
        edit.splice_scene_with_notices(cell_text, &mut Vec::new(), &mut notices, &policy)
            .map_err(leaf_error)?;
    }
    // A replacement or insertion must be visible to its style edit. Both
    // splices still belong to the same package edit and undo patch.
    let formatting = changes.iter().any(|c| {
        matches!(
            c,
            Change::SetTextProperties { .. } | Change::FormatInline { .. }
        )
    });
    let copying = matches!(changes.first(), Some(Change::TransferText { .. }));
    for group in changes.split_inclusive(|c| {
        matches!(c, Change::Reorder { .. } | Change::ReorderLists(_))
            || copying
                && matches!(
                    c,
                    Change::TransferText { .. }
                        | Change::SetRunText { .. }
                        | Change::ReplaceInline { .. }
                )
            || formatting
                && matches!(
                    c,
                    Change::InsertParagraph { .. }
                        | Change::InsertParagraphBefore { .. }
                        | Change::SetStoryText { .. }
                        | Change::SetParagraphText { .. }
                )
    }) {
        edit.splice_scene_with_notices(group, unchanged, &mut notices, &policy)
            .map_err(leaf_error)?;
    }
    let styles_changed = file.is_flat()
        && (formatting
            || cell_text.iter().chain(changes).any(|c| {
                matches!(
                    c,
                    Change::InsertConnector { .. }
                        | Change::InsertSlide { .. }
                        | Change::InsertNotes { .. }
                        | Change::InsertStyledTextBox { .. }
                        | Change::SetAttribute {
                            attribute: Attribute::Placeholder,
                            ..
                        }
                        | Change::SetPageLayout { .. }
                        | Change::SetPageSettings { .. }
                        | Change::SetGraphicProperties { .. }
                        | Change::SetTableProperties { .. }
                )
            }));
    let mut commit = finish(
        file,
        edit,
        changes.len() + cell_text.len(),
        limits,
        !styles_changed,
    )?;
    if !notices.is_empty()
        && let Some(state) = std::sync::Arc::get_mut(&mut commit.after.0)
    {
        state.repairs = notices.into_boxed_slice();
    }
    Ok(commit)
}

fn check_snapshot(package: &litchi_odp::Package, limits: &SemanticLimits) -> Result<()> {
    let before = package.as_bytes().len();
    if before > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(before, limits.max_snapshot_bytes()));
    }
    Ok(())
}

fn finish(
    file: &Odp,
    edit: litchi_odp::edit::Edit,
    operations: usize,
    limits: &SemanticLimits,
    reuse_projection: bool,
) -> Result<WriteCommit> {
    let commit = edit
        .commit()
        .map_err(|error| file.flat_refusal(odf_error(error)))?;
    let changed = commit.diagnostics().changed();
    let (package, patch) = commit.into_parts();
    let before_bytes = file.package()?.as_bytes().len();
    let snapshot_bytes = before_bytes.saturating_add(package.as_bytes().len());
    if snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(snapshot_bytes, limits.max_snapshot_bytes()));
    }
    let after = if changed {
        file.with_package(package, reuse_projection)?
    } else {
        file.clone()
    };
    file.check_source()?;
    Ok(WriteCommit {
        before: file.clone(),
        after,
        patch: Patch::Edit(patch),
        operations: if changed { operations.max(1) } else { 0 },
        snapshot_bytes,
    })
}

/// Map a leaf planning or publication refusal: capability refusals stay
/// `unsupported_capability`; a request the scene refuses (an address,
/// overlap or reference conflict) is `invalid_argument`.
fn leaf_error(error: litchi_odf_common::Error) -> Error {
    match error {
        litchi_odf_common::Error::Refused(r) if r.operation() == "odp.rename" => {
            add_property("name", r.reason())
        },
        litchi_odf_common::Error::Core(error @ litchi_core::Error::InvalidFormat(_)) => {
            core_error(error).caused_by_argument(Code::InvalidArgument)
        },
        other => odf_error(other),
    }
}

// ---------------------------------------------------------------------------
// add, remove, move, swap
// ---------------------------------------------------------------------------

fn missing_link() -> Error {
    Error::new(Code::MissingProperty, "an ODP hyperlink needs a `link`")
        .with_format(FileFormat::Odp)
        .with_property_wire("link")
}

#[inline(never)]
fn drawing_path(parent: &Node<'_>, kind: Kind, ordinal: usize) -> crate::path::Path<'static> {
    let mut steps = parent.steps().to_vec();
    steps.push(crate::node::PathStep::at(
        kind.name(),
        Position::new(ordinal),
    ));
    owned_path(&steps)
}

#[inline(never)]
fn owned_path(steps: &[crate::node::PathStep<'_>]) -> crate::path::Path<'static> {
    crate::node::NodePath::new(steps).to_path().into_owned()
}

fn add_property(key: &str, message: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, message)
        .with_format(FileFormat::Odp)
        .with_property_wire(key.to_owned())
}

fn text_value(value: &crate::props::PropValue<'_>, key: &'static str) -> Result<String> {
    value.as_text().map(str::to_owned).ok_or_else(|| {
        Error::new(Code::InvalidValue, "the property takes text")
            .with_format(FileFormat::Odp)
            .with_property_wire(key)
    })
}

/// The text box an `add` of a shape describes.
#[inline(never)]
fn new_text_box(
    geometry: [Option<String>; 4],
    name: Option<String>,
    text: String,
) -> Result<NewTextBox> {
    let [x, y, width, height] = geometry;
    let (Some(width), Some(height)) = (width, height) else {
        return Err(Error::new(
            Code::InvalidArgument,
            "a new ODP text box requires positive `width` and `height`",
        )
        .with_format(FileFormat::Odp)
        .with_suggestion("add the shape with width and height lengths such as 8cm and 2cm"));
    };
    Ok(NewTextBox {
        name,
        geometry: [
            x.unwrap_or_else(|| "0cm".to_owned()),
            y.unwrap_or_else(|| "0cm".to_owned()),
            width,
            height,
        ],
        text,
    })
}

/// Remove slides, drawing objects, paragraphs or runs.
pub(crate) fn remove_with_limits(
    file: &Odp,
    target: TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.package()?;
    let nodes = resolve_nodes(file, &target, limits)?;
    if let [node] = nodes.as_slice() {
        match node.item() {
            Item::Row(..) | Item::Cell(..) | Item::Column(..) => {
                return commit_changes(file, &[grid::remove(node)?], limits);
            },
            // Only preserve separate addresses when a selector cannot
            // also remove the adjacent runs in the same splice.
            Item::Run(story, paragraph, run) => {
                let change = Change::RemoveRunKeepingBoundaries {
                    story: story.clone(),
                    paragraph: *paragraph,
                    run: *run,
                };
                return commit_changes(file, &[change], limits);
            },
            _ => {},
        }
    }
    let scene = file.scene()?;
    let mut changes = Vec::new();
    let mut ranges: Vec<std::ops::Range<usize>> = Vec::new();
    let mut pages = 0_usize;
    for node in &nodes {
        let (change, range) = removal(scene, node)?;
        if matches!(change, Change::RemovePage { .. }) {
            pages += 1;
        }
        // A target inside another removed target goes with it.
        if ranges
            .iter()
            .any(|other| other.start <= range.start && range.end <= other.end)
        {
            continue;
        }
        ranges.retain(|other| !(range.start <= other.start && other.end <= range.end));
        changes.retain(|existing: &(std::ops::Range<usize>, Change)| {
            !(range.start <= existing.0.start && existing.0.end <= range.end)
        });
        ranges.push(range.clone());
        changes.push((range, change));
    }
    if pages > 0 && pages >= scene.pages().len() {
        return Err(Error::new(
            Code::InvalidArgument,
            "an ODP presentation must keep at least one slide",
        )
        .with_format(FileFormat::Odp));
    }
    let changes: Vec<Change> = changes.into_iter().map(|(_, change)| change).collect();
    if changes
        .iter()
        .all(|c| matches!(c, Change::RemoveObject { .. }))
    {
        let mut plan = Plan {
            cell_text: changes,
            ..Default::default()
        };
        stack::normalize(scene, file.content_xml()?, &mut plan);
        return commit_scene(file, &plan.cell_text, &plan.changes, limits);
    }
    commit_changes(file, &changes, limits)
}

fn removal(scene: &Scene, node: &Node<'_>) -> Result<(Change, std::ops::Range<usize>)> {
    let missing = || {
        Error::new(
            Code::InternalError,
            "the ODP removal target vanished from its scene",
        )
        .with_format(FileFormat::Odp)
    };
    Ok(match node.item() {
        Item::Slide(page) => (
            Change::RemovePage { page: *page },
            scene.page(*page).ok_or_else(missing)?.range(),
        ),
        Item::Object(object, _) if object.scope == Scope::Page => (
            Change::RemoveObject {
                object: object.clone(),
            },
            scene.object(object).ok_or_else(missing)?.range(),
        ),
        Item::Paragraph(story, paragraph) => (
            Change::RemoveParagraph {
                story: story.clone(),
                paragraph: *paragraph,
            },
            scene
                .story(story)
                .and_then(|story| story.paragraphs().get(*paragraph))
                .ok_or_else(missing)?
                .range(),
        ),
        Item::Run(story, paragraph, run) => (
            Change::RemoveRun {
                story: story.clone(),
                paragraph: *paragraph,
                run: *run,
            },
            scene
                .story(story)
                .and_then(|story| story.paragraphs().get(*paragraph))
                .and_then(|paragraph| paragraph.runs().get(*run))
                .ok_or_else(missing)?
                .range(),
        ),
        Item::ShapeLink(object) => {
            let shape = scene.object(object).ok_or_else(missing)?;
            if litchi_odp::scene::parts::shape_click(node.file().content_xml()?, shape).is_none() {
                return Err(unsupported_target(
                    "the ODP shape's hyperlink is its first link run's; remove that run's hyperlink",
                ));
            }
            (
                Change::SetShapeClick {
                    object: object.clone(),
                    click: None,
                },
                shape.range(),
            )
        },
        Item::RunLink(story, paragraph, run) => {
            check_link_run(node, &Props::new())?;
            (
                Change::SetRunLink {
                    story: story.clone(),
                    paragraph: *paragraph,
                    run: *run,
                    href: None,
                    title: None,
                },
                scene
                    .story(story)
                    .and_then(|story| story.paragraphs().get(*paragraph))
                    .and_then(|paragraph| paragraph.runs().get(*run))
                    .ok_or_else(missing)?
                    .range(),
            )
        },
        Item::LineBreak(story, paragraph, index) => {
            let paragraph_node = scene
                .story(story)
                .and_then(|story| story.paragraphs().get(*paragraph))
                .ok_or_else(missing)?;
            let range =
                litchi_odp::scene::parts::line_breaks(node.file().content_xml()?, paragraph_node)
                    .get(*index)
                    .cloned()
                    .ok_or_else(missing)?;
            (
                Change::RemoveLineBreak {
                    story: story.clone(),
                    paragraph: *paragraph,
                    index: *index,
                },
                range,
            )
        },
        _ => {
            return Err(unsupported_target(
                "Remove slides, drawings, paragraphs, runs, hyperlinks, line breaks or a single table row, column or cell.",
            ));
        },
    })
}

/// Exchange two elements of a compatible kind.
pub(crate) fn swap_with_limits<'p, 'q>(
    file: &Odp,
    left: PathArg<'p>,
    right: PathArg<'q>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.package()?;
    let nav = Nav::new(file);
    let left = crate::path::resolve::get(&nav, &left)?;
    let right = crate::path::resolve::get(&nav, &right)?;
    let change = match (left.item(), right.item()) {
        (Item::Paragraph(..), Item::Paragraph(..)) | (Item::Run(..), Item::Run(..)) => {
            story::swap(&left, &right)?
        },
        (Item::Row(..) | Item::Cell(..) | Item::Column(..), _) => grid::swap(&left, &right)?,
        (Item::Slide(first), Item::Slide(second)) => Change::SwapPages {
            first: *first,
            second: *second,
        },
        (Item::Object(first, _), Item::Object(second, _))
            if first.scope == Scope::Page
                && second.scope == Scope::Page
                && first.page == second.page
                && first.path.len() == second.path.len() =>
        {
            return stack::swap(file, first, second, limits);
        },
        _ => {
            return Err(unsupported_target(
                "Swap two ODP slides, drawings on one slide, paragraphs, runs, rows or columns of a table, or cells of one row.",
            ));
        },
    };
    commit_changes(file, &[change], limits)
}

// ---------------------------------------------------------------------------
// Target resolution
// ---------------------------------------------------------------------------

/// Resolve a path or a scoped query to distinct nodes.
pub(crate) fn resolve_nodes<'f>(
    file: &'f Odp,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<Node<'f>>> {
    let nav = Nav::new(file);
    if let Some(path) = target.path() {
        return Ok(vec![crate::path::resolve::get(&nav, path)?]);
    }
    let mut nodes = Vec::new();
    let mut seen = HashSet::new();
    let mut push = |node: Node<'f>| -> Result<()> {
        if !seen.insert(node.item().clone()) {
            return Ok(());
        }
        if nodes.len() >= limits.max_expanded_targets() {
            return Err(expanded_limit(
                nodes.len() + 1,
                limits.max_expanded_targets(),
            ));
        }
        nodes.push(node);
        Ok(())
    };
    if let Some(query) = target.query() {
        let walk = crate::query::run(nav, query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(Error::new(
                Code::InvalidSelector,
                "the mutation selector contains an unsupported predicate",
            )
            .with_format(FileFormat::Odp));
        }
        for node in walk {
            push(node?)?;
        }
    } else {
        return Err(
            Error::new(Code::InvalidArgument, "the mutation target is empty")
                .with_format(FileFormat::Odp),
        );
    }
    if nodes.is_empty() {
        return Err(
            Error::new(Code::ZeroMatches, "mutation selector matched no element")
                .with_format(FileFormat::Odp),
        );
    }
    Ok(nodes)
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

fn expanded_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::ExpandedTargets,
        observed,
        maximum,
    })
    .with_format(FileFormat::Odp)
}

fn snapshot_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::SnapshotBytes,
        observed,
        maximum,
    })
    .with_format(FileFormat::Odp)
}

fn unsupported_target(message: &'static str) -> Error {
    Error::new(Code::UnsupportedCapability, message).with_format(FileFormat::Odp)
}

fn out_of_range(message: &'static str) -> Error {
    Error::new(Code::OutOfRange, message).with_format(FileFormat::Odp)
}
