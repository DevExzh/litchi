//! Consecutive direct PPT shape writes over one native primary edit.
//!
//! This adapter is intentionally narrower than the ordinary PPT writer.  It
//! admits only absolute ordinal paths to top-level shapes and placeholders;
//! queries, slide targets, raw paths and structural operations are barriers
//! owned by the transaction coordinator.  A run keeps the existing native
//! presentation projection as its only read model and publishes one native
//! package edit.

use std::borrow::Cow;
use std::collections::HashSet;
use std::mem::size_of;
use std::sync::Arc;

use litchi_core::FileFormat;
use litchi_core::selector::{Path, Predicate};
use litchi_ppt::odraw::prop::Id;
use litchi_ppt::shapes::ShapeEnum;
use litchi_ppt::slide_order::DrawingChange;
use litchi_ppt::text_edit::Target as NativeTarget;

use super::{ShapeValues, admit_shape_props, allocation, native_edit_error};
use crate::format::ppt::Ppt;
use crate::format::ppt::children::physical_kind;
use crate::format::ppt::node::Node;
use crate::format::ppt::spec::Kind;
use crate::props::Props;
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::{Code, Error, Result};

struct Fill {
    check_bitmap: bool,
    inherited_stops: bool,
    paint: Option<DrawingChange>,
    opacity: Option<i32>,
}

struct Picture {
    data: Vec<u8>,
    name: Option<String>,
}

/// One slide's already parsed top-level shape array and ordinal indexes.
///
/// Ordinal paths reuse the source-backed projection. The fill and image
/// indexes are built only when a run needs them.
#[derive(Clone)]
pub(crate) struct SceneCache {
    slide: usize,
    source: Arc<[ShapeEnum<'static>]>,
    shapes: Box<[usize]>,
    placeholders: Box<[usize]>,
    pictures: Box<[Option<usize>]>,
    fills: Option<Arc<[Fill]>>,
    images: Option<Arc<litchi_ppt::presentation::PictureIndex>>,
    effects: Arc<litchi_ppt::text_edit::TextEffects>,
}

/// One direct shape or placeholder assignment admitted for a coalesced run.
pub(crate) struct Plan {
    // Only the first plan carries a cache; staging moves it into the run.
    // A box keeps this one-time transfer small in subsequent retained plans.
    scene: Option<Box<SceneCache>>,
    target: NativeTarget,
    text_owner: Option<u32>,
    text: Option<String>,
    anchor: Option<litchi_ppt::Anchor>,
    picture: Option<Box<Picture>>,
    fill: Option<Box<(DrawingChange, Option<i32>)>>,
    changed: bool,
    staged_bytes: usize,
    /// Original shape text retained for a signed cancellation proof.
    original_text: Option<String>,
    warnings: Box<[String]>,
}

impl Plan {
    pub(crate) fn with_scene(mut self, scene: Option<SceneCache>) -> Self {
        self.scene = scene.map(Box::new);
        self
    }

    fn key(&self) -> (usize, usize) {
        (self.target.slide().get(), self.target.shape().get())
    }

    fn native_operations(&self) -> usize {
        usize::from(self.text.is_some())
            + usize::from(self.anchor.is_some())
            + usize::from(self.picture.is_some() || self.fill.is_some())
    }

    fn charge(&self) -> usize {
        self.staged_bytes
    }
}

struct Item {
    plan: Plan,
    index: usize,
}

/// One native primary edit shared by consecutive direct shape paths.
pub(crate) struct Run {
    base: Ppt,
    source: litchi_ppt::Package,
    edit: litchi_ppt::package::edit::Edit,
    items: Vec<Item>,
    seen: HashSet<(usize, usize)>,
    fill_images: HashSet<Arc<[u8]>>,
    staged_bytes: usize,
    target_count: usize,
    native_operations: usize,
    max_staged_bytes: usize,
    max_expanded_targets: usize,
    limits: SemanticLimits,
    max_snapshot_bytes: usize,
    scene: Option<SceneCache>,
    allow_repeated: bool,
}

const NATIVE_MAX_OPERATIONS: usize = litchi_ppt::package::edit::MAX_OPERATIONS;

impl Run {
    /// Start a source-checked native edit and preflight the retained snapshot
    /// lower bound before the native editor captures its before image.
    pub(crate) fn new(
        base: &Ppt,
        limits: &SemanticLimits,
        remaining_snapshot: usize,
    ) -> Result<Self> {
        base.check_source_for_write()?;
        let before_bytes = base.retained_source_len().unwrap_or(0);
        let minimum = before_bytes
            .saturating_mul(2)
            .saturating_add(size_of::<litchi_ppt::Patch>());
        if minimum > remaining_snapshot {
            return Err(snapshot_limit(minimum, remaining_snapshot));
        }
        let package = if base.signature() == crate::format::signature::Signature::Signed {
            base.editable_package_for_write_with_snapshot_limit(remaining_snapshot)?
        } else {
            base.editable_package_with_snapshot_limit(remaining_snapshot)?
        };
        let edit = package.edit().map_err(native_edit_error)?;
        base.check_source_for_write()?;
        Ok(Self {
            base: base.clone(),
            source: package,
            edit,
            items: Vec::new(),
            seen: HashSet::new(),
            fill_images: HashSet::new(),
            staged_bytes: 0,
            target_count: 0,
            native_operations: 0,
            max_staged_bytes: limits.max_staged_bytes(),
            max_expanded_targets: limits.max_expanded_targets(),
            limits: *limits,
            max_snapshot_bytes: remaining_snapshot,
            scene: None,
            allow_repeated: base.signature() == crate::format::signature::Signature::Signed,
        })
    }

    /// Resolve one direct path against the run's retained scene cache.
    pub(crate) fn shape_plan(
        &mut self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        let mut plan = self
            .base
            .shape_plan_cached(target, props, limits, &mut self.scene)?;
        // Compare the admitted bytes: a path can change between assignments.
        if let Some(item) = &mut plan
            && let Some((DrawingChange::Image { data, .. }, _)) = item.fill.as_deref_mut()
            && let Some(stored) = self.fill_images.get(data)
        {
            item.staged_bytes = size_of::<super::Plan>().saturating_add(size_of::<DrawingChange>());
            *data = Arc::clone(stored);
        }
        Ok(plan)
    }

    /// The first wire index in this run, used to attribute an unrecoverable
    /// native failure.
    pub(crate) fn first_index(&self) -> Option<usize> {
        self.items.first().map(|item| item.index)
    }

    pub(crate) fn animation_warnings(&self, index: usize) -> &[String] {
        self.items
            .last()
            .filter(|item| item.index == index)
            .map_or(&[], |item| &item.plan.warnings)
    }

    /// Close the run before a repeated native target or any aggregate limit.
    pub(crate) fn requires_barrier(&self, plan: &Plan, _limits: &SemanticLimits) -> bool {
        self.items.first().is_some_and(|item| {
            item.plan.picture.is_some() != plan.picture.is_some()
                || item.plan.fill.is_some() != plan.fill.is_some()
                || (plan.fill.is_some() && item.plan.target.slide() != plan.target.slide())
        }) || self.seen.contains(&plan.key())
            && !(self.allow_repeated && plan.text.is_some() && plan.anchor.is_none())
            || self
                .target_count
                .checked_add(1)
                .is_none_or(|count| count > self.max_expanded_targets)
            || self
                .staged_bytes
                .checked_add(plan.charge())
                .is_none_or(|bytes| bytes > self.max_staged_bytes)
            || self
                .native_operations
                .checked_add(plan.native_operations())
                .is_none_or(|count| count > NATIVE_MAX_OPERATIONS)
    }

    /// Retain a plan and its exact per-item changed/no-op result.
    pub(crate) fn stage(&mut self, mut plan: Plan, index: usize) -> Result<bool> {
        if self.requires_barrier(&plan, &self.limits) {
            return Err(Error::new(
                Code::InternalError,
                "PPT shape coalescing barrier was not flushed",
            )
            .with_format(FileFormat::Ppt));
        }
        self.base.check_source_for_write()?;
        let authored = plan
            .text
            .as_ref()
            .map_or(0, |text| text.len())
            .saturating_add(plan.anchor.map_or(0, |_| size_of::<litchi_ppt::Anchor>()));
        let observed = self
            .base
            .retained_source_len()
            .unwrap_or(0)
            .saturating_mul(2)
            .saturating_add(size_of::<litchi_ppt::Patch>())
            .saturating_add(self.staged_bytes.saturating_add(plan.charge()))
            .saturating_add(authored)
            .saturating_add(size_of::<Item>());
        if observed > self.max_snapshot_bytes {
            return Err(snapshot_limit(observed, self.max_snapshot_bytes));
        }
        self.items
            .try_reserve(1)
            .map_err(|source| TransactionError::Allocation { source })?;
        self.seen
            .try_reserve(1)
            .map_err(|source| TransactionError::Allocation { source })?;
        let changed = plan.changed;
        if let Some(scene) = plan.scene.take() {
            self.scene = Some(*scene);
        }
        if let Some((DrawingChange::Image { data, .. }, _)) = plan.fill.as_deref() {
            self.fill_images.insert(Arc::clone(data));
        }
        self.seen.insert(plan.key());
        self.staged_bytes = self.staged_bytes.saturating_add(plan.charge());
        self.target_count = self.target_count.saturating_add(1);
        self.native_operations = self
            .native_operations
            .saturating_add(plan.native_operations());
        self.items.push(Item { plan, index });
        self.base.check_source_for_write()?;
        Ok(changed)
    }

    /// Publish all retained plans through one native primary edit. Text-only
    /// runs publish bounded native text chunks together; mixed text/geometry runs
    /// keep wire order so a late refusal can be attributed exactly.
    pub(crate) fn commit(self) -> Result<(Ppt, super::WriteCommit)> {
        let Self {
            base,
            source,
            mut edit,
            items,
            limits,
            max_snapshot_bytes,
            allow_repeated,
            ..
        } = self;
        let snapshot_limits = limits.with_snapshot_budget(max_snapshot_bytes);
        let logical_noop = allow_repeated && logical_noop(&items);
        // Native text/anchor setters may expand one authored command into
        // several physical operations.  The unified leaf diagnostic is the
        // authored command count, just like the XLS/XLSX/XLSB adapters; the
        // native count remains enforced by `requires_barrier` above.
        let authored_operations = items.len();
        let original = matches!(
            base.signature(),
            crate::format::signature::Signature::Signed
        )
        .then(|| base.original_package_for_noop())
        .transpose()?;
        base.check_source_for_write()?;
        // Resolve style ownership for the whole batch before staging any
        // changes. Queuing a plan only needs the ID, not a second copy of
        // the source text. Failures still identify the original command.
        for item in &items {
            if let Some(id) = item.plan.text_owner {
                super::check_shape_text(&base, item.plan.target.slide().get(), id)
                    .map_err(|error| error.with_item(item.index))?;
            }
        }
        let result = (|| {
            stage_all(&mut edit, &items)?;
            let native = edit.commit().map_err(native_edit_error)?;
            let mut commit = super::finish_commit(&base, native, &snapshot_limits)?;
            commit.operations = authored_operations;
            let staged_snapshot_bytes = commit.snapshot_bytes;
            if logical_noop {
                // Keep the staged native commit for validation, then replace
                // its changed patch with an identity patch over the original
                // signed package.  The leaf remains a real no-op, while the
                // authored operation count stays in transaction diagnostics.
                let original = original
                    .as_ref()
                    .ok_or_else(|| Error::signed(FileFormat::Ppt))?;
                base.preflight_snapshot_bytes(max_snapshot_bytes, 0)?;
                let empty = original
                    .edit()
                    .map_err(native_edit_error)?
                    .commit()
                    .map_err(native_edit_error)?;
                commit = super::finish_commit(&base, empty, &snapshot_limits)?;
                commit.operations = authored_operations;
                commit.snapshot_bytes = commit.snapshot_bytes.max(staged_snapshot_bytes);
            }
            Ok(commit)
        })();
        let freshness = base.check_source_for_write();
        match freshness.and(result) {
            Ok(commit) => Ok((commit.before.clone(), commit)),
            Err(error) => Err(locate_failure(&base, &source, &items, error)),
        }
    }
}

/// Compare the final direct text assignment for each shape with the text read
/// from the immutable run base.  Geometry and mixed plans intentionally fail
/// this proof until their complete native state is retained in the plan.
fn logical_noop(items: &[Item]) -> bool {
    let mut originals = std::collections::HashMap::<(usize, usize), String>::new();
    let mut finals = std::collections::HashMap::<(usize, usize), String>::new();
    for item in items {
        let plan = &item.plan;
        let Some(original) = plan.original_text.as_ref() else {
            return false;
        };
        if plan.anchor.is_some() {
            return false;
        }
        let key = plan.key();
        originals
            .entry((key.0, key.1))
            .or_insert_with(|| original.clone());
        let Some(text) = plan.text.as_ref() else {
            return false;
        };
        finals.insert((key.0, key.1), text.clone());
    }
    !finals.is_empty()
        && finals
            .into_iter()
            .all(|(key, value)| originals.get(&key) == Some(&value))
}

/// Admit one direct shape path. `None` is a deliberate barrier signal: the
/// ordinary writer owns queries, identities, groups, slides and all other
/// target forms.
pub(crate) fn shape_plan(
    file: &Ppt,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
    scene: &mut Option<SceneCache>,
) -> Result<Option<Plan>> {
    if props.iter().any(|(k, _)| {
        super::super::spec::is_character_key(k.as_str())
            || super::super::spec::is_link_key(k.as_str())
    }) {
        return Ok(None);
    }
    let Some(path) = target.path() else {
        return Ok(None);
    };
    // Raw paths are an explicit barrier. Their native identity semantics must
    // be handled by the ordinary writer, even when the visible path happens
    // to have the same direct slide/shape ordinal form.
    if path.raw {
        return Ok(None);
    }
    let Some((slide, kind, ordinal)) = direct_path(path.path()) else {
        return Ok(None);
    };

    if kind == DirectKind::Picture
        && (props.len() > 2
            || !props.iter().any(|(key, _)| {
                key.eq_ignore_ascii_case("src") || key.eq_ignore_ascii_case("path")
            }))
    {
        return Ok(None);
    }
    if scene.as_ref().is_none_or(|cached| cached.slide != slide) {
        let Some(selected) = file.reader()?.slide_at(slide)? else {
            return Ok(None);
        };
        let source = selected.shared_shapes()?;
        let mut shapes = Vec::new();
        let mut placeholders = Vec::new();
        let mut pictures = Vec::new();
        // Keep unsupported frames on the ordinary path so warning mode can
        // discard just the source before anything is queued for publication.
        let drawing = if kind == DirectKind::Picture {
            selected.officeart_drawing()?
        } else {
            None
        };
        shapes
            .try_reserve(source.len())
            .map_err(|source| allocation(source, "PPT coalesced shape indexes"))?;
        placeholders
            .try_reserve(source.len())
            .map_err(|source| allocation(source, "PPT coalesced placeholder indexes"))?;
        for (position, shape) in source.iter().enumerate() {
            let kind = physical_kind(shape);
            if kind == Some(Kind::Picture) {
                let linked = drawing
                    .as_ref()
                    .and_then(|d| d.shapes().get(shape.source_index()?))
                    .is_some_and(|s| {
                        let p = s.props();
                        p.get_int(Id::BlipFlags).is_some_and(|v| v & 12 != 0)
                            || p.get_int(Id::PrintBlip).is_some_and(|v| v != 0)
                    });
                pictures.push((!linked).then_some(position));
            } else if kind == Some(Kind::Shape) {
                shapes.push(position);
                if matches!(shape, ShapeEnum::Placeholder(_)) {
                    placeholders.push(position);
                }
            }
        }
        let images = scene.take().and_then(|s| s.images);
        *scene = Some(SceneCache {
            images,
            slide,
            source,
            shapes: shapes.into_boxed_slice(),
            placeholders: placeholders.into_boxed_slice(),
            pictures: pictures.into_boxed_slice(),
            fills: None,
            effects: Arc::new(litchi_ppt::text_edit::TextEffects::read(&selected)),
        });
    }
    let Some(cached) = scene.as_mut() else {
        return Err(Error::new(
            Code::InternalError,
            "PPT shape scene cache was lost during admission",
        )
        .with_format(FileFormat::Ppt));
    };
    let position = match kind {
        DirectKind::Shape => cached.shapes.get(ordinal).copied(),
        DirectKind::Placeholder => cached.placeholders.get(ordinal).copied(),
        DirectKind::Picture => cached.pictures.get(ordinal).copied().flatten(),
    };
    let Some(position) = position else {
        return Ok(None);
    };

    let shape = &cached.source[position];
    let property_kind = if kind == DirectKind::Picture {
        Kind::Picture
    } else if matches!(shape, ShapeEnum::Placeholder(_)) {
        Kind::Placeholder
    } else {
        Kind::Shape
    };
    let mut values = if props.is_empty() {
        ShapeValues::default()
    } else {
        admit_shape_props(props, property_kind, limits)?
    };
    super::bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let mut fill = None;
    let mut fill_changed = false;
    let name = if values.source.is_some() {
        if values.has_geometry() {
            return Ok(None);
        }
        match values.drawing.pop() {
            Some(DrawingChange::Name(name)) => Some(name),
            Some(_) => return Ok(None),
            None => None,
        }
    } else {
        None
    };
    if let Some((shade, alpha)) = paint_and_opacity(&values.drawing)
        && props.len() == values.drawing.len()
    {
        if !matches!(shape, ShapeEnum::TextBox(_) | ShapeEnum::AutoShape(_)) {
            return Ok(None);
        }

        if cached.fills.is_none() {
            let reader = file.reader()?;
            let Some(page) = reader.slide_at(slide)? else {
                return Ok(None);
            };
            let Some(drawing) = page.officeart_drawing()? else {
                return Ok(None);
            };
            let mut fills = Vec::with_capacity(drawing.shapes().len());
            let mut pictures = litchi_ppt::presentation::FillPictures::new(reader);
            for entry in drawing.shapes() {
                let props = entry.props();
                let defaults = reader.drawing_defaults(&page, props).unwrap_or_default();
                let paint = if defaults.stale_shade_colors(props) {
                    None
                } else {
                    DrawingChange::read_gradient(props, &defaults)
                        .or_else(|| DrawingChange::read_bitmap(props, &defaults, &mut pictures))
                };
                fills.push(Fill {
                    // Let the ordinary writer report the caller's property if
                    // a stale slot conflicts with a new allocation.
                    check_bitmap: props
                        .get_int(Id::FillBlipFlags)
                        .is_some_and(|v| v & 12 != 0)
                        || (paint.is_none() && props.get_int(Id::FillBlip).is_some()),
                    inherited_stops: defaults.has_shade_stops(props)
                        && props.get(Id::FillShadeColors).is_none(),
                    paint,
                    opacity: defaults.uniform_opacity(props),
                });
            }
            cached.fills = Some(fills.into());
        }
        // The semantic shape retains its position in the original OfficeArt
        // array, including any siblings skipped during projection.
        let Some(current) = cached
            .fills
            .as_ref()
            .and_then(|g| g.get(shape.source_index()?))
        else {
            return Ok(None);
        };
        if current.opacity.is_none()
            || current.check_bitmap
                && matches!(
                    shade,
                    DrawingChange::Pattern(..) | DrawingChange::Image { .. }
                )
            || (current.inherited_stops && matches!(shade, DrawingChange::Gradient(_)))
        {
            return Ok(None);
        }
        // Preserve a shared picture or scheme color when only opacity differs.
        let same = current.paint.as_ref() == Some(shade);
        fill_changed = !same || (alpha.is_some() && alpha != current.opacity);
        fill = Some(Box::new(match alpha {
            Some(n) if same => (DrawingChange::Scalar(Id::FillOpacity, n), None),
            _ => (shade.clone(), alpha),
        }));
    } else if values.order.is_some() || !values.drawing.is_empty() || values.flips != [None; 2] {
        return Ok(None);
    }
    let mut picture = None;
    let mut picture_changed = false;
    if let Some(src) = values.source.as_deref() {
        let Some(frame) = shape
            .as_picture()
            .filter(|p| p.frame_kind() == litchi_ppt::shapes::PictureFrameKind::Picture)
        else {
            return Ok(None);
        };
        let Some(id) = frame.blip_id() else {
            return Ok(None);
        };
        let data = super::picture::read(src, limits.max_staged_bytes())
            .map_err(|e| super::text::authored_key(e, props))?;
        litchi_ppt::writer::blip::replacement_kind(&data).map_err(|e| {
            super::text::authored_key(
                native_edit_error(litchi_ppt::slide_order::Error::Refused(e).into()),
                props,
            )
        })?;
        let index = match &mut cached.images {
            Some(index) => index,
            slot @ None => slot.insert(Arc::new(litchi_ppt::presentation::PictureIndex::new(
                file.reader()?,
            )?)),
        };
        let Some(equal) = index.matches(id, &data)? else {
            return Ok(None);
        };
        picture_changed = !equal
            || name
                .as_deref()
                .is_some_and(|n| super::super::node::shape_name(shape) != Some(n));
        picture = Some(Box::new(Picture { data, name }));
    }
    let staged_bytes = super::authored_charge(props, 1, limits)?
        .max(picture.as_ref().map_or(0, |p| {
            p.data
                .len()
                .saturating_add(p.name.as_ref().map_or(0, String::len))
        }))
        .max(if fill.is_some() { values.charge() } else { 0 })
        .saturating_add(size_of::<super::Plan>());
    super::bound(
        LimitKind::StagedBytes,
        staged_bytes,
        limits.max_staged_bytes(),
    )?;

    let has_geometry = values.has_geometry();
    let geometry = values.geometry;
    // Compare with the same projection as get before consulting the
    // native ranges. A display value can omit blank paragraphs and tabs.
    let displayed = if values.text.is_some() {
        Some(match shape {
            ShapeEnum::TextBox(textbox) => Cow::Borrowed(textbox.text()),
            ShapeEnum::AutoShape(autoshape) => Cow::Borrowed(autoshape.text()),
            _ => Cow::Owned(shape.text().map_err(Error::from)?),
        })
    } else {
        None
    };
    let timed = values.text.is_some() && cached.effects.targets(shape.id());
    let body = if timed {
        let Some(body) = file
            .reader()?
            .shared_shape_text_runs(slide, shape.id())
            .map_err(|e| super::text_edit_error(e.into()))?
        else {
            return Ok(None);
        };
        Some(body)
    } else {
        None
    };
    let native = body.as_ref().map(|body| body.text());
    let text_changed =
        values.text.as_deref() != displayed.as_deref() && values.text.as_deref() != native;
    // Coalesced commands report their results before the shared native
    // publication. Use the writer's projection on the same source text.
    let warnings = if text_changed && let Some((before, after)) = native.zip(values.text.as_deref())
    {
        cached
            .effects
            .warnings_for_text(litchi_core::Position::new(slide), shape.id(), before, after)
            .ok_or_else(|| super::text::authored_key(super::text::lost_effect(), props))?
            .into_boxed_slice()
    } else {
        Box::default()
    };
    let original_text = (file.signature() == crate::format::signature::Signature::Signed)
        .then(|| native.or(displayed.as_deref()).map(str::to_owned))
        .flatten();
    // An unchanged item can join a run containing other changes. Drop
    // its text assignment there too. A signed run can cancel an earlier
    // assignment to this shape and needs its exact original text.
    let text = if text_changed {
        values.text
    } else {
        original_text.clone()
    };
    let anchor = if has_geometry {
        let source = Arc::clone(&cached.source);
        let path = Arc::from(vec![position].into_boxed_slice());
        let node = Node::shape_node(file, &[], slide, Kind::Shape, ordinal, source, path);
        super::build_anchor(&node, &geometry)?
    } else {
        None
    };
    // direct_path admits only top-level ordinal shapes. The cache maps the
    // kind-specific ordinal to its physical index in the native array.
    let target = NativeTarget::new(
        litchi_core::Position::new(slide),
        litchi_core::Position::new(position),
    );
    let changed = text_changed || anchor.is_some() || picture_changed || fill_changed;
    Ok(Some(Plan {
        scene: None,
        picture,
        fill,
        target,
        text_owner: (text_changed && !timed && super::super::node::has_text_body(shape))
            .then(|| shape.id()),
        text,
        anchor,
        changed,
        staged_bytes,
        original_text,
        warnings,
    }))
}

/// One direct `File::set` of a shape's text through a one-item run, so a
/// single text assignment publishes through the same native chunked text
/// edit a coalesced batch uses rather than the general one-shot writer.
/// `None` keeps the ordinary writer: any target or property
/// other than one changed `text` on an unsigned handle, and any admission or
/// publication error, which the ordinary writer then reports with its own
/// diagnostics.
pub(crate) fn single_text_set(
    file: &Ppt,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
    snapshot_budget: usize,
) -> Option<super::WriteCommit> {
    if file.signature() == crate::format::signature::Signature::Signed
        || props.len() != 1
        || props.get(crate::Key::wire("text")).is_none()
        || file.admit_edit_for_write().is_err()
    {
        return None;
    }
    let mut scene = None;
    let Ok(Some(plan)) = shape_plan(file, target, props, limits, &mut scene) else {
        return None;
    };
    if !plan.changed || plan.anchor.is_some() || plan.text.is_none() {
        return None;
    }
    let mut run = Run::new(file, limits, snapshot_budget).ok()?;
    if run.requires_barrier(&plan, limits) || run.stage(plan.with_scene(scene), 0).is_err() {
        return None;
    }
    // A refusal is reported by the ordinary writer below, with the
    // diagnostics a single `set` has always given.
    run.commit().ok().map(|(_, commit)| commit)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum DirectKind {
    Shape,
    Picture,
    Placeholder,
}

fn direct_path(path: &Path<'_>) -> Option<(usize, DirectKind, usize)> {
    if !path.is_absolute() {
        return None;
    }
    let steps = path.steps();
    if steps.len() != 2 {
        return None;
    }
    let [slide_step, leaf] = steps else {
        return None;
    };
    let [Predicate::Index(slide)] = slide_step.predicates() else {
        return None;
    };
    let [Predicate::Index(ordinal)] = leaf.predicates() else {
        return None;
    };
    if !slide_step.name().eq_ignore_ascii_case("slide") {
        return None;
    }
    let kind = if leaf.name().eq_ignore_ascii_case("placeholder")
        || leaf.name().eq_ignore_ascii_case("ph")
    {
        DirectKind::Placeholder
    } else if leaf.name().eq_ignore_ascii_case("shape")
        || leaf.name().eq_ignore_ascii_case("textbox")
        || leaf.name().eq_ignore_ascii_case("title")
    {
        DirectKind::Shape
    } else if ["picture", "image", "img", "pic"]
        .iter()
        .any(|key| leaf.name().eq_ignore_ascii_case(key))
    {
        DirectKind::Picture
    } else {
        return None;
    };
    Some((slide.get(), kind, ordinal.get()))
}

fn paint_and_opacity(changes: &[DrawingChange]) -> Option<(&DrawingChange, Option<i32>)> {
    match changes {
        [paint] if paint.is_shape_fill() => Some((paint, None)),
        [paint, DrawingChange::Scalar(Id::FillOpacity, a)]
        | [DrawingChange::Scalar(Id::FillOpacity, a), paint]
            if paint.is_shape_fill() =>
        {
            Some((paint, Some(*a)))
        },
        _ => None,
    }
}

/// A scoped selection on one slide uses the same native pass as a batch
/// of ordinal paths.
pub(super) fn stage_fills(
    edit: &mut litchi_ppt::package::edit::Edit,
    plans: &[super::Plan],
) -> Result<bool> {
    let Some(super::Plan::Shape(first)) = plans.first() else {
        return Ok(false);
    };
    let slide = first.target.slide();
    let mut selected = Vec::new();
    for plan in plans {
        let super::Plan::Shape(super::ShapePlan {
            target,
            drawing,
            text: None,
            anchor: None,
            flips: [None, None],
        }) = plan
        else {
            return Ok(false);
        };
        let Some((shade, alpha)) = paint_and_opacity(drawing) else {
            return Ok(false);
        };
        if target.slide() != slide {
            return Ok(false);
        }
        selected.push((target.shape(), shade.clone(), alpha));
    }
    edit.set_shape_fills(slide, &selected)
        .map_err(native_edit_error)?;
    Ok(true)
}

fn stage_all(edit: &mut litchi_ppt::package::edit::Edit, items: &[Item]) -> Result<()> {
    if items.iter().all(|item| !item.plan.changed) {
        return Ok(());
    }

    if items
        .first()
        .is_some_and(|item| item.plan.picture.is_some())
    {
        let sources = items
            .iter()
            .filter_map(|item| {
                item.plan
                    .picture
                    .as_deref()
                    .map(|p| (item.plan.target, p.data.as_slice(), p.name.as_deref()))
            })
            .collect::<Vec<_>>();
        return edit.set_picture_frames(&sources).map_err(native_edit_error);
    }
    if let Some(first) = items.first()
        && first.plan.fill.is_some()
    {
        let fills = items
            .iter()
            .filter(|i| i.plan.changed)
            .filter_map(|i| {
                i.plan
                    .fill
                    .as_deref()
                    .map(|(shade, alpha)| (i.plan.target.shape(), shade.clone(), *alpha))
            })
            .collect::<Vec<_>>();
        return edit
            .set_shape_fills(first.plan.target.slide(), &fills)
            .map_err(native_edit_error);
    }
    let text_only = items.iter().all(|item| item.plan.anchor.is_none())
        && (!items.iter().any(|item| item.plan.original_text.is_some()) || {
            let mut targets = HashSet::new();
            items.iter().all(|item| targets.insert(item.plan.key()))
        });
    if text_only {
        let mut replacements = Vec::new();
        replacements
            .try_reserve(items.len())
            .map_err(|source| allocation(source, "PPT coalesced text replacements"))?;
        for item in items {
            if let Some(text) = item.plan.text.as_deref() {
                replacements.push(litchi_ppt::slide_order::ShapeTextReplacement::new(
                    item.plan.target,
                    text.to_owned(),
                ));
            }
        }
        let chunks = replacements
            .chunks(litchi_ppt::slide_order::MAX_SHAPE_TEXT_REPLACEMENTS)
            .collect::<Vec<_>>();
        edit.set_shape_text_chunks(&chunks)
            .map_err(native_edit_error)?;
        return Ok(());
    }

    if items.iter().all(|item| item.plan.text.is_none()) {
        let anchors = items
            .iter()
            .filter_map(|item| Some((item.plan.target, item.plan.anchor?)))
            .collect::<Vec<_>>();
        return edit.set_shape_anchors(&anchors).map_err(native_edit_error);
    }

    for item in items {
        if let Some(text) = item.plan.text.as_deref() {
            edit.set_shape_text(item.plan.target, text.to_owned())
                .map_err(native_edit_error)?;
        }
        if let Some(anchor) = item.plan.anchor {
            edit.set_shape_anchor(item.plan.target, anchor)
                .map_err(native_edit_error)?;
        }
    }
    Ok(())
}

fn stage_one(edit: &mut litchi_ppt::package::edit::Edit, plan: &Plan) -> Result<()> {
    if let Some(text) = plan.text.as_deref() {
        edit.set_shape_text(plan.target, text.to_owned())
            .map_err(native_edit_error)?;
    }
    if let Some(anchor) = plan.anchor {
        edit.set_shape_anchor(plan.target, anchor)
            .map_err(native_edit_error)?;
    }
    Ok(())
}

fn replay_prefix(source: &litchi_ppt::Package, items: &[Item]) -> Result<()> {
    let mut edit = source.edit().map_err(native_edit_error)?;
    if items
        .first()
        .is_some_and(|i| i.plan.picture.is_some() || i.plan.fill.is_some())
    {
        stage_all(&mut edit, items)?;
    } else {
        for item in items {
            stage_one(&mut edit, &item.plan).map_err(|error| error.with_item(item.index))?;
        }
    }
    edit.commit().map_err(native_edit_error).map(|_| ())
}

fn locate_failure(base: &Ppt, source: &litchi_ppt::Package, items: &[Item], error: Error) -> Error {
    let Some(first) = items.first() else {
        return error;
    };
    if matches!(
        error.code(),
        Code::IoError | Code::Cancelled | Code::DocumentProtected
    ) {
        return error.with_item(first.index);
    }
    if let Err(failure) = replay_prefix(source, items) {
        if failure.item().is_some() {
            return failure;
        }
    } else {
        return error.with_item(first.index);
    }

    let mut low = 0_usize;
    let mut high = items.len();
    let mut failure = error;
    while low + 1 < high {
        let middle = low + (high - low) / 2;
        match replay_prefix(source, &items[..middle]) {
            Ok(()) => low = middle,
            Err(candidate) if candidate.item().is_some() => return candidate,
            Err(candidate) => {
                failure = candidate;
                high = middle;
            },
        }
    }
    base.check_source_for_write()
        .map(|_| failure.with_item(items[high - 1].index))
        .unwrap_or_else(|freshness| freshness.with_item(first.index))
}

fn snapshot_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::SnapshotBytes,
        observed,
        maximum,
    })
    .with_format(FileFormat::Ppt)
}
