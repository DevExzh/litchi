//! Write the nonvisual identity, transform and outline of a slide drawing.

use litchi_core::Position;
use litchi_core::selector::{Path, Predicate, Step};
use litchi_drawingml::geom::Preset;
use litchi_pptx::opened::{
    DrawingFormat, ShapePropertiesReplacement, TextAssignment, TextProperties, TextTarget,
};
use litchi_pptx::shape::Bounds;
use litchi_pptx::shape::appearance::{Appearance, Attribute};
use litchi_pptx::shape::owned::Handle;

use super::node::Item;
use super::spec::{DrawingKey, Kind};
use super::structure::{bound, error};
use super::write::{Commit, Proof, native_snapshot_budget, opened_edit_options};
use super::{Nav, Pptx};
use crate::node::spec::PropSpec;
use crate::path::navigate::ElementKind as _;
use crate::registry::{Access, Constraint, Entry, Operation};
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, NewNode, Placement, Props, Result};

#[derive(Clone, Copy)]
enum Field {
    Name,
    Alt,
    Axis(usize),
    Preset,
    Endpoint(usize),
    Site(usize),
    Drawing(DrawingKey),
}

const fn entry(kind: Kind, spec: PropSpec) -> Option<Entry<Field>> {
    use super::spec::const_eq as eq;
    let key = spec.name;
    let bounds = matches!(
        kind,
        Kind::Group
            | Kind::Connector
            | Kind::Ole
            | Kind::SmartArt
            | Kind::Table
            | Kind::Audio
            | Kind::Video
            | Kind::Media
    );
    // A table's size is the sum of its grid columns and row heights, and a
    // diagram's size comes from its cached drawing; PowerPoint recomputes the
    // frame extent from those, so only their position is editable here.
    let sized = bounds && !matches!(kind, Kind::Table | Kind::SmartArt);
    let field = if eq(key, "name") && !matches!(kind, Kind::Table | Kind::Picture) {
        Field::Name
    } else if eq(key, "alt") && !matches!(kind, Kind::Picture) {
        Field::Alt
    } else if bounds && eq(key, "x") {
        Field::Axis(0)
    } else if bounds && eq(key, "y") {
        Field::Axis(1)
    } else if sized && eq(key, "width") {
        Field::Axis(2)
    } else if sized && eq(key, "height") {
        Field::Axis(3)
    } else if matches!(kind, Kind::Group | Kind::Connector) && eq(key, "rotation") {
        Field::Drawing(DrawingKey::Rotation)
    } else if matches!(kind, Kind::Group | Kind::Connector) && eq(key, "flipH") {
        Field::Drawing(DrawingKey::FlipH)
    } else if matches!(kind, Kind::Group | Kind::Connector) && eq(key, "flipV") {
        Field::Drawing(DrawingKey::FlipV)
    } else if matches!(kind, Kind::Connector) && eq(key, "shape") {
        Field::Preset
    } else if matches!(kind, Kind::Connector) && (eq(key, "from") || eq(key, "to")) {
        Field::Endpoint(eq(key, "to") as usize)
    } else if matches!(kind, Kind::Connector) && (eq(key, "fromIdx") || eq(key, "toIdx")) {
        Field::Site(eq(key, "toIdx") as usize)
    } else if matches!(kind, Kind::Connector) {
        Field::Drawing(if eq(key, "color") {
            DrawingKey::Line
        } else if eq(key, "lineWidth") {
            DrawingKey::LineWidth
        } else if eq(key, "lineDash") {
            DrawingKey::LineDash
        } else if eq(key, "lineJoin") {
            DrawingKey::LineJoin
        } else if eq(key, "miterLimit") {
            DrawingKey::MiterLimit
        } else if eq(key, "headEnd") {
            DrawingKey::HeadEnd
        } else if eq(key, "tailEnd") {
            DrawingKey::TailEnd
        } else {
            return None;
        })
    } else {
        return None;
    };
    Some(Entry {
        spec,
        access: if spec.access.add || matches!(kind, Kind::Connector) {
            Access::SetAndAdd(field)
        } else {
            Access::Set(field)
        },
        constraint: match field {
            Field::Name | Field::Endpoint(_) => Constraint::NotEmpty,
            Field::Site(_) => Constraint::Int {
                min: 0,
                max: u32::MAX as i64,
            },
            Field::Drawing(key) => super::spec::drawing_constraint(key),
            Field::Axis(_) => super::spec::bounds_constraint(
                key,
                if matches!(kind, Kind::Connector) {
                    0
                } else {
                    1
                },
            ),
            _ => Constraint::None,
        },
        clear: matches!(field, Field::Alt),
    })
}

pub(super) const TARGET_BYTES: usize = size_of::<(usize, Position, Option<(i64, i64, i64, i64)>)>();
pub(super) fn owns(kind: Kind, name: &str) -> bool {
    matches!(
        kind,
        Kind::Shape
            | Kind::Placeholder
            | Kind::Group
            | Kind::Connector
            | Kind::Table
            | Kind::SmartArt
            | Kind::Ole
            | Kind::Chart
            | Kind::Video
            | Kind::Audio
            | Kind::Media
    ) && kind
        .spec()
        .prop(name)
        .is_some_and(|(_, p)| entry(kind, *p).is_some())
}

pub(super) const fn properties<const N: usize>(kind: Kind, props: &[PropSpec]) -> [PropSpec; N] {
    let mut result = [props[0]; N];
    let mut i = 0;
    while i < N {
        result[i] = match entry(kind, props[i]) {
            Some(e) => e.readable(),
            None => props[i],
        };
        if super::stacking::supported(kind) && super::spec::const_eq(props[i].name, "zorder") {
            result[i].access.set = true;
            result[i].access.add = !matches!(kind, Kind::Group);
        }
        i += 1;
    }
    result
}

pub(super) fn identity(value: &str, limits: &SemanticLimits) -> Result<String> {
    super::write::validate_text(value)?;
    if value.len() > 65_536 {
        return Err(error(
            Code::InvalidValue,
            "drawing name or description exceeds 64 KiB",
        ));
    }
    bound(
        LimitKind::StagedBytes,
        value.len(),
        limits.max_staged_bytes(),
    )?;
    Ok(value.to_owned())
}

#[derive(Default)]
struct Connections {
    targets: [Option<String>; 2],
    indices: [Option<u32>; 2],
}

#[derive(Default)]
struct Endpoints {
    sites: [Option<(u32, u32)>; 2],
    targets: [Option<Handle>; 2],
}

impl Connections {
    fn resolve(&self, file: &Pptx, slide: usize, connector: Option<Position>) -> Result<Endpoints> {
        let mut endpoints = Endpoints::default();
        if self.targets.iter().all(Option::is_none) && self.indices == [None; 2] {
            return Ok(endpoints);
        }
        let scene = file
            .slide_scene(slide)?
            .ok_or_else(|| error(Code::PathNotFound, "connector slide is missing"))?;
        let mut current = [None; 2];
        if let Some(shape) = connector {
            let handle = scene
                .shape(shape)
                .ok()
                .flatten()
                .ok_or_else(|| error(Code::PathNotFound, "connector is missing"))?;
            for attr in Appearance::attributes(&handle.view().self_contained_xml()?)? {
                match attr {
                    Attribute::StartConnection(id, idx) => current[0] = Some((id, idx)),
                    Attribute::EndConnection(id, idx) => current[1] = Some((id, idx)),
                    _ => {},
                }
            }
        }
        let mut ids = current.map(|end| end.map(|site| site.0));
        let mut retargeted = None;
        for (i, previous) in current.into_iter().enumerate() {
            let invalid = || {
                error(
                    Code::InvalidValue,
                    "expected a top-level drawing on the connector's slide",
                )
                .with_property_wire(["from", "to"][i])
            };
            let reference = self.targets[i].as_deref();
            let number = reference.and_then(|s| s.trim().parse::<u32>().ok());
            let id = match (reference, number) {
                // An existing endpoint may refer into a group or to a missing
                // drawing. Its reported ID is never a positional selector.
                (_, Some(id)) if ids[i] == Some(id) => id,
                (Some(reference), number) => {
                    let handle = if let Some(n) = number {
                        let mut by_id = None;
                        for drawing in scene.iter().filter(|h| h.view().id() == Some(n)) {
                            if drawing.parent().is_some() || by_id.is_some() {
                                return Err(invalid());
                            }
                            by_id = Some(drawing);
                        }
                        if by_id.is_none() && current[1 - i].is_some_and(|(id, _)| id == n) {
                            return Err(error(
                                Code::InvalidValue,
                                "the other connector end refers to a missing drawing",
                            )
                            .with_property_wire(["from", "to"][i]));
                        }
                        // Only an unused ID can be a one-based frame position.
                        by_id
                            .or_else(|| scene.roots().nth(n.checked_sub(1)? as usize))
                            .ok_or_else(invalid)?
                    } else {
                        let path = crate::path::raw::path(reference)?;
                        let target = crate::path::resolve::get(&Nav::new(file), &path)?;
                        let Item::Tree(tree) = target.item() else {
                            return Err(invalid());
                        };
                        if tree.container.slide().map(|s| s as usize) != Some(slide)
                            || tree.handle.parent().is_some()
                        {
                            return Err(invalid());
                        }
                        tree.handle.clone()
                    };
                    if connector == Some(handle.position()) {
                        return Err(invalid());
                    }
                    let id = handle.view().id().ok_or_else(invalid)?;
                    endpoints.targets[i] = Some(handle);
                    id
                },
                (None, _) if self.indices[i].is_some() => {
                    previous
                        .ok_or_else(|| {
                            error(
                                Code::InvalidValue,
                                "the connector end is not attached to a drawing",
                            )
                            .with_property_wire(["fromIdx", "toIdx"][i])
                        })?
                        .0
                },
                (None, _) => continue,
            };
            // Reapplying the reported ID must also retain a nonzero site.
            let idx = self.indices[i]
                .or_else(|| previous.filter(|p| p.0 == id).map(|p| p.1))
                .unwrap_or(0);
            if ids[i] != Some(id) {
                ids[i] = Some(id);
                retargeted = Some(i);
            }
            if previous != Some((id, idx)) {
                if previous.is_some_and(|p| p.0 == id)
                    && !scene.iter().any(|drawing| drawing.view().id() == Some(id))
                {
                    return Err(error(
                        Code::InvalidValue,
                        "cannot change the connection site because the attached drawing is missing",
                    )
                    .with_property_wire(["fromIdx", "toIdx"][i])
                    .with_suggestion("attach the connector end to an existing drawing first"));
                }
                endpoints.sites[i] = Some((id, idx));
            }
        }
        // Check the final pair so both ends can be swapped in one request.
        if let Some(i) = retargeted
            && ids[0] == ids[1]
        {
            return Err(error(
                Code::InvalidValue,
                "a connector cannot attach both ends to the same drawing",
            )
            .with_property_wire(["from", "to"][i]));
        }
        Ok(endpoints)
    }
}

impl Endpoints {
    fn position(
        &mut self,
        indices: [Option<u32>; 2],
        drawing: &mut DrawingFormat,
    ) -> Result<(i64, i64, i64, i64)> {
        let [Some(start), Some(end)] = &self.targets else {
            return Err(error(
                Code::InvalidValue,
                "a connector with only one attached end needs explicit bounds (x, y, width and height) or a second target",
            )
            .with_property_wire(if self.targets[0].is_some() {
                "from"
            } else {
                "to"
            }));
        };
        let a = target_bounds(start, "from")?;
        let b = target_bounds(end, "to")?;
        let (x1, y1, from) = connection_point(start, a, b, indices[0]);
        let (x2, y2, to) = connection_point(end, b, a, indices[1]);
        self.sites[0] = self.sites[0].map(|(id, _)| (id, from));
        self.sites[1] = self.sites[1].map(|(id, _)| (id, to));
        if x2 < x1 {
            drawing.flip_h.get_or_insert(true);
        }
        if y2 < y1 {
            drawing.flip_v.get_or_insert(true);
        }
        Ok((x1.min(x2), y1.min(y2), (x2 - x1).abs(), (y2 - y1).abs()))
    }

    fn attach(
        &self,
        edit: &mut litchi_pptx::opened::Edit,
        slide: usize,
        shape: Position,
    ) -> Result<()> {
        if self.sites != [None; 2] {
            edit.set_connector_connections(slide, shape, self.sites)?;
        }
        Ok(())
    }
}

fn target_bounds(handle: &Handle, key: &'static str) -> Result<Bounds> {
    use litchi_drawingml::coordinate::{MAX_EMU, MIN_EMU};
    handle
        .view()
        .bounds()
        .filter(|b| {
            (MIN_EMU..=MAX_EMU).contains(&b.x())
                && (MIN_EMU..=MAX_EMU).contains(&b.y())
                && b.width() <= MAX_EMU
                && b.height() <= MAX_EMU
        })
        .ok_or_else(|| {
            error(
                Code::InvalidValue,
                "supply explicit connector bounds because the drawing has no usable bounds",
            )
            .with_property_wire(key)
        })
}

/// DrawingML preset sites start at the top and run towards the left for
/// rectangles and ellipses. The ellipse also has four diagonal sites.
fn preset_site(
    handle: &Handle,
    b: Bounds,
    index: Option<u32>,
    facing: (i64, i64),
) -> Option<(i64, i64, u32)> {
    use std::f64::consts::FRAC_1_SQRT_2 as D;
    static DIRECTIONS: [(f64, f64); 8] = [
        (0., -1.),
        (-D, -D),
        (-1., 0.),
        (-D, D),
        (0., 1.),
        (D, D),
        (1., 0.),
        (D, -D),
    ];
    let shape = handle.view();
    let geometry = Appearance::of_shape(shape).ok()?.geometry?;
    let stride = match geometry.as_str() {
        "rect"
        | "roundRect"
        | "round1Rect"
        | "diamond"
        | "flowChartProcess"
        | "flowChartDecision"
        | "flowChartTerminator" => 2,
        "ellipse" | "donut" | "flowChartConnector" => 1,
        _ => return None,
    };
    let transform = shape.transform().ok()??;
    let (sin, cos) = (f64::from(transform.rotation().value()) / 60_000.)
        .to_radians()
        .sin_cos();
    let flip_x = if transform.flip_horizontal() { -1. } else { 1. };
    let flip_y = if transform.flip_vertical() { -1. } else { 1. };
    // Map the facing direction back into the preset's local coordinates.
    // The same site determines both the stored index and the drawn endpoint.
    let index = match index {
        Some(i) => i,
        None => {
            let (x, y) = (facing.0 as f64, facing.1 as f64);
            let u = (x * cos + y * sin) * flip_x;
            let v = (y * cos - x * sin) * flip_y;
            let score = |i: usize| {
                let (dx, dy) = DIRECTIONS[i * stride];
                dx * u + dy * v
            };
            (0..DIRECTIONS.len() / stride).max_by(|&a, &b| score(a).total_cmp(&score(b)))? as u32
        },
    };
    let &(dx, dy) = DIRECTIONS.get((index as usize).checked_mul(stride)?)?;
    let (w, h) = (b.width() as f64 / 2., b.height() as f64 / 2.);
    let (dx, dy) = (dx * w * flip_x, dy * h * flip_y);
    Some((
        b.x() + (w + dx * cos - dy * sin).round() as i64,
        b.y() + (h + dx * sin + dy * cos).round() as i64,
        index,
    ))
}

fn connection_point(
    handle: &Handle,
    b: Bounds,
    other: Bounds,
    index: Option<u32>,
) -> (i64, i64, u32) {
    let x = b.x() + b.width() / 2;
    let y = b.y() + b.height() / 2;
    let dx = other.x() + other.width() / 2 - x;
    let dy = other.y() + other.height() / 2 - y;
    if dx == 0 && dy == 0 && index.is_none() {
        return (x, y, 0);
    }
    let facing = if dx.abs() >= dy.abs() {
        (dx.signum(), 0)
    } else {
        (0, dy.signum())
    };
    if let Some(point) = preset_site(handle, b, index, facing) {
        return point;
    }
    // Unknown presets and unrecognised indices use the facing edge.
    let idx = index.unwrap_or(0);
    match facing {
        (1, _) => (b.x() + b.width(), y, idx),
        (-1, _) => (b.x(), y, idx),
        (_, 1) => (x, b.y() + b.height(), idx),
        (_, -1) => (x, b.y(), idx),
        _ => (x, y, idx),
    }
}

#[derive(Default)]
struct FrameValues {
    name: Option<String>,
    alt: Option<Option<String>>,
    axes: [Option<i64>; 4],
    drawing: DrawingFormat,
    preset: Option<Preset>,
    connections: Connections,
}

impl FrameValues {
    fn stage(
        &mut self,
        field: Field,
        value: Option<Scalar<'_>>,
        limits: &SemanticLimits,
    ) -> Result<()> {
        match (field, value) {
            (Field::Endpoint(i), Some(Scalar::Text(v))) => {
                self.connections.targets[i] = Some(identity(v, limits)?)
            },
            (Field::Site(i), Some(Scalar::Int(v))) => self.connections.indices[i] = Some(v as u32),
            (Field::Name, Some(Scalar::Text(v))) => self.name = Some(identity(v, limits)?),
            (Field::Alt, Some(Scalar::Text(v))) => self.alt = Some(Some(identity(v, limits)?)),
            (Field::Alt, None) => self.alt = Some(None),
            (Field::Axis(i), Some(Scalar::Length(v))) => self.axes[i] = Some(v.emu()),
            (Field::Drawing(k), v) => k.stage(&mut self.drawing, v)?,
            (Field::Preset, Some(Scalar::Token(v))) => {
                self.preset = Some(
                    v.parse()
                        .map_err(|_| error(Code::InvalidValue, "invalid connector preset"))?,
                )
            },
            _ => return Err(error(Code::InvalidValue, "invalid drawing property")),
        }
        Ok(())
    }
}

fn drawing_properties(drawing: DrawingFormat, preset: Option<Preset>) -> TextProperties<'static> {
    let props = TextProperties::default().with_drawing_format(drawing);
    match preset {
        Some(p) => props.with_geometry(p),
        None => props,
    }
}

impl Pptx {
    pub(super) fn add_connector(
        &self,
        parent: crate::path::PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let parent = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let Item::Slide(slide) = parent.item() else {
            return Err(error(
                Code::UnsupportedType,
                "connectors require a slide parent",
            ));
        };
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "connectors require end placement",
            ));
        }
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        super::write::request::Request::for_add(Kind::Connector, node.props(), limits)?;
        let mut values = FrameValues::default();
        for (key, value) in node.props().iter() {
            let field = Kind::Connector
                .spec()
                .prop(key.as_str())
                .and_then(|(_, p)| entry(Kind::Connector, *p))
                .ok_or_else(|| {
                    error(Code::UnsupportedProperty, "unsupported connector property")
                        .with_property_wire(key.as_str().to_owned())
                })?;
            field.prepare(Operation::Add, value, |f, v| values.stage(f, v, limits))?;
        }
        let FrameValues {
            name,
            alt,
            axes,
            mut drawing,
            preset,
            connections,
        } = values;
        drawing.validate()?;
        let slide = slide.position as usize;
        let mut endpoints = connections.resolve(self, slide, None)?;
        let defaults = if axes.contains(&None) && endpoints.sites != [None; 2] {
            endpoints.position(connections.indices, &mut drawing)?
        } else {
            (0, 0, 914_400, 0)
        };
        let [x, y, width, height] = axes;
        let bounds = (
            x.unwrap_or(defaults.0),
            y.unwrap_or(defaults.1),
            width.unwrap_or(defaults.2),
            height.unwrap_or(defaults.3),
        );
        let source = self.editable_owner()?;
        let base = super::smartart::eager(&source, self.0.ooxml_limits)?;
        let mut native =
            base.edit_with_options(opened_edit_options(native_snapshot_budget(limits)))?;
        let (id, shape, ordinal) =
            native.add_connector(slide, preset.unwrap_or(Preset::StraightConnector1), bounds)?;
        endpoints.attach(&mut native, slide, shape)?;
        if let Some(name) = name {
            native.set_shape_name(slide, shape.get(), &name)?;
        }
        if let Some(Some(alt)) = alt {
            native.set_shape_description(slide, shape.get(), Some(&alt))?;
        }
        if drawing != DrawingFormat::default() {
            native.set_text_properties(
                Position::new(slide),
                &[TextAssignment::new(
                    TextTarget::Shape { shape },
                    drawing_properties(drawing, None),
                )],
            )?;
        }
        let commit = self.commit_native(source, native)?;
        let path = Path::from_steps([
            Step::new("slide").with(Predicate::Index(Position::new(slide))),
            Step::new("connector").with(Predicate::Index(ordinal)),
        ]);
        commit
            .after
            .verify_inserted_drawing(&path, Kind::Connector, id, 0)?;
        Ok((commit, path))
    }

    pub(super) fn try_set_frame(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        total: &SemanticLimits,
        request: &super::write::request::Request,
    ) -> Result<Option<Commit>> {
        let limits = &request.limits(super::write::request::Owner::Frame, total);
        let canonical = |name: &str| Kind::VOCABULARY.canonical(name).and_then(Kind::from_name);
        let kind = if let Some(path) = target.path() {
            path.path()
                .steps()
                .last()
                .and_then(|step| canonical(step.name()))
        } else if let Some(query) = target.query().and_then(|q| q.query()) {
            let mut kinds = query
                .alternatives()
                .iter()
                .map(|alt| alt.subject().element().name().and_then(canonical));
            let first = kinds.next().flatten();
            first.filter(|k| kinds.all(|other| other == Some(*k)))
        } else {
            None
        };
        let Some(kind) = kind else {
            return Ok(None);
        };
        if !matches!(
            kind,
            Kind::Shape
                | Kind::Placeholder
                | Kind::Group
                | Kind::Connector
                | Kind::Table
                | Kind::SmartArt
                | Kind::Ole
                | Kind::Chart
                | Kind::Video
                | Kind::Audio
                | Kind::Media
        ) {
            return Ok(None);
        }
        if matches!(kind, Kind::Shape | Kind::Placeholder | Kind::Chart)
            && !props.iter().any(|(key, _)| {
                key.as_str().eq_ignore_ascii_case("name")
                    || key.as_str().eq_ignore_ascii_case("alt")
            })
        {
            return Ok(None);
        }
        let table = kind.spec().props;
        let mut values = FrameValues::default();
        let mut rest = Props::new();
        let mut seen = 0_u128;
        for (key, value) in props.iter() {
            let Some((index, field)) = table
                .iter()
                .enumerate()
                .find(|(_, p)| p.name.eq_ignore_ascii_case(key.as_str()))
                .and_then(|(i, p)| entry(kind, *p).map(|field| (i, field)))
            else {
                rest.push(key.reborrow(), value.reborrow());
                continue;
            };
            let bit = 1_u128
                .checked_shl(index as u32)
                .ok_or_else(|| error(Code::InternalError, "too many frame properties"))?;
            if seen & bit != 0 {
                return Err(
                    error(Code::InvalidValue, "a frame property was assigned twice")
                        .with_property_wire(field.spec.name),
                );
            }
            seen |= bit;
            field.prepare(Operation::Set, value, |f, v| values.stage(f, v, limits))?;
        }
        let FrameValues {
            name,
            alt,
            axes,
            drawing,
            preset,
            connections,
        } = values;
        if seen == 0 {
            return Ok(None);
        }
        // The generic shape writer accepts names, coordinates and text
        // color before checking the drawing kind. Preserve the distinction
        // between an unavailable frame operation and an unsupported key.
        let frame_only = matches!(
            kind,
            Kind::Group | Kind::Connector | Kind::Ole | Kind::Media | Kind::Audio | Kind::Video
        );
        let shape_operation = frame_only
            && (name.is_some()
                || axes.iter().any(Option::is_some)
                || (kind == Kind::Connector && drawing.line_fill.is_some()));
        let unavailable = |e: litchi_pptx::Error| {
            if shape_operation
                && e.refusal().is_some_and(|reason| {
                    reason.kind() == litchi_core::edit::RefusalKind::UnsupportedProperty
                })
            {
                error(
                    Code::UnsupportedCapability,
                    "the drawing does not have an unambiguous frame for this operation",
                )
            } else {
                crate::Error::from(e)
            }
        };

        let mut targets = Vec::new();
        let mut selected = std::collections::HashSet::new();
        let independent_transforms = matches!(kind, Kind::Group)
            && (axes.iter().any(Option::is_some)
                || drawing.rotation.is_some()
                || drawing.flip_h.is_some()
                || drawing.flip_v.is_some());
        let mut ancestors = std::collections::HashSet::new();
        let geometry = |handle: &Handle| {
            let b = handle.view().bounds().ok_or_else(|| {
                error(Code::UnsupportedCapability, "the frame has no local bounds")
            })?;
            super::node::local_geometry(handle, (b.x(), b.y(), b.width(), b.height()), &axes)
        };
        let mut collect = |node: super::Node<'_>| -> Result<()> {
            let Item::Tree(tree) = node.item() else {
                return Err(error(
                    Code::UnsupportedCapability,
                    "this target has no editable drawing frame",
                ));
            };
            let slide = tree.container.slide().ok_or_else(|| {
                error(
                    Code::UnsupportedCapability,
                    "frame editing requires a slide drawing",
                )
            })? as usize;
            let shape = tree.handle.position();
            let local = axes
                .iter()
                .any(Option::is_some)
                .then(|| geometry(&tree.handle))
                .transpose()?;
            if selected.insert((slide, shape.get())) {
                if independent_transforms {
                    if ancestors.contains(&(slide, shape.get())) {
                        return Err(error(
                            Code::InvalidValue,
                            "a selection cannot transform both a group and its ancestor",
                        ));
                    }
                    let mut parent = tree.handle.parent();
                    while let Some(group) = parent {
                        let identity = (slide, group.position().get());
                        if selected.contains(&identity) {
                            return Err(error(
                                Code::InvalidValue,
                                "a selection cannot transform both a group and its ancestor",
                            ));
                        }
                        if !ancestors.insert(identity) {
                            break;
                        }
                        parent = group.parent();
                    }
                }
                let count = targets.len() + 1;
                bound(
                    LimitKind::ExpandedTargets,
                    count,
                    limits.max_expanded_targets(),
                )?;
                let charge = TARGET_BYTES
                    + name.as_ref().map_or(0, String::len)
                    + alt.as_ref().and_then(Option::as_ref).map_or(0, String::len);
                bound(
                    LimitKind::StagedBytes,
                    count.saturating_mul(charge),
                    limits.max_staged_bytes(),
                )?;
                targets.push((slide, shape, local));
            }
            Ok(())
        };
        let unreadable = |err: crate::Error| {
            // A duplicate nonvisual record can stop the scene reader
            // before there is a handle for the guarded lookup.
            if (frame_only || matches!(kind, Kind::Shape | Kind::Placeholder))
                && !shape_operation
                && (name.is_some() || alt.is_some())
                && matches!(
                    std::error::Error::source(&err)
                        .and_then(|e| e.downcast_ref::<litchi_pptx::Error>()),
                    Some(litchi_pptx::Error::Invalid(_))
                )
            {
                error(
                    Code::UnsupportedProperty,
                    "this property has no readable drawing owner",
                )
            } else {
                err
            }
        };
        let nav = Nav::new(self);
        if let Some(path) = target.path() {
            let target = crate::path::resolve::get(&nav, path).map_err(unreadable)?;
            collect(target)?;
        } else if let Some(query) = target.query() {
            let walk = crate::query::run(nav, query).map_err(unreadable)?;
            if !walk.plan().diagnostics().is_empty() {
                return Err(error(
                    Code::InvalidSelector,
                    "mutation selector contains an unsupported predicate",
                ));
            }
            for node in walk {
                collect(node.map_err(unreadable)?)?;
            }
        }
        if targets.is_empty() {
            return Err(error(
                Code::ZeroMatches,
                "mutation selector matched no drawing",
            ));
        }
        let first = if rest.is_empty() {
            None
        } else {
            Some(self.set_admitted(target.clone(), rest, total, request)?)
        };
        let file = first.as_ref().map_or(self, |c| &c.after);
        let source = file.editable_owner_for_write()?;
        let base = super::smartart::eager(&source, file.0.ooxml_limits)?;
        let limits = limits.with_snapshot_budget(
            limits
                .max_snapshot_bytes()
                .saturating_sub(first.as_ref().map_or(0, Commit::snapshot_bytes)),
        );
        let mut native =
            base.edit_with_options(opened_edit_options(native_snapshot_budget(&limits)))?;
        let count = targets.len();
        for (slide, shape, local) in targets {
            connections
                .resolve(file, slide, Some(shape))?
                .attach(&mut native, slide, shape)?;
            if let Some(name) = &name {
                native
                    .set_shape_name(slide, shape.get(), name)
                    .map_err(unavailable)?;
            }
            if let Some(alt) = &alt {
                native.set_shape_description(slide, shape.get(), alt.as_deref())?;
            }
            if let Some(mut local) = local {
                if first.is_some() {
                    let scene = file.slide_scene(slide)?.ok_or_else(|| {
                        error(Code::InternalError, "the selected slide is missing")
                    })?;
                    let handle = scene
                        .shape(shape)
                        .map_err(|e| crate::Error::new(Code::InternalError, e.to_string()))?
                        .ok_or_else(|| {
                            error(Code::InternalError, "the selected shape is missing")
                        })?;
                    local = geometry(&handle)?;
                }
                native
                    .set_shape_properties(
                        slide,
                        &[ShapePropertiesReplacement::new(shape).with_bounds(local)],
                    )
                    .map_err(unavailable)?;
            }
            if drawing != DrawingFormat::default() || preset.is_some() {
                native
                    .set_text_properties(
                        Position::new(slide),
                        &[TextAssignment::new(
                            TextTarget::Shape { shape },
                            drawing_properties(drawing, preset),
                        )],
                    )
                    .map_err(unavailable)?;
            }
        }
        let mut next = file.commit_native(source, native)?;
        next.operations = count;
        Ok(Some(match first {
            None => next,
            Some(first) => Commit::new(
                next.after,
                first.source,
                next.target,
                Proof::Combined(vec![first.proof, next.proof].into_boxed_slice()),
                first.operations.saturating_add(next.operations),
            ),
        }))
    }
}
