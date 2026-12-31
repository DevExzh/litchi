//! Write the nonvisual identity, transform and outline of a slide drawing.

mod connections;
pub(crate) mod ole;
mod placement;
mod sites;

use connections::Connections;
use litchi_core::Position;
use litchi_core::selector::Path;
use litchi_drawingml::geom::Preset;
use litchi_pptx::opened::{
    DrawingFormat, MediaPlaybackChange, ShapePropertiesReplacement, TextAssignment, TextProperties,
    TextTarget,
};
use litchi_pptx::shape::owned::Handle;

use super::node::Item;
use super::spec::{DrawingKey, Kind, Playback};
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
    KeepAspect,
    Preset,
    Endpoint(usize),
    Site(usize),
    Side(usize),
    Drawing(DrawingKey),
    Playback(Playback),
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
    if matches!(kind, Kind::Audio | Kind::Video | Kind::Media)
        && let Some((key, constraint, clear)) = super::spec::playback(key)
    {
        return Some(Entry {
            spec,
            access: Access::SetAndAdd(Field::Playback(key)),
            constraint,
            clear,
        });
    }
    let field = if eq(key, "name") && !matches!(kind, Kind::Table | Kind::Picture) {
        Field::Name
    } else if eq(key, "alt") && !matches!(kind, Kind::Picture) {
        Field::Alt
    } else if matches!(kind, Kind::Group) && eq(key, "keepAspect") {
        Field::KeepAspect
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
    } else if matches!(kind, Kind::Connector) && (eq(key, "fromSide") || eq(key, "toSide")) {
        Field::Side(eq(key, "toSide") as usize)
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
    } else if matches!(kind, Kind::Audio | Kind::Video | Kind::Media)
        && spec.access.get
        && !spec.raw
    {
        // A known media property without a setter belongs to this frame.
        // Passing it on to the shape writer would report an unknown key.
        return Some(Entry::read(spec));
    } else {
        return None;
    };
    Some(Entry {
        spec,
        access: if spec.access.add || matches!(kind, Kind::Connector | Kind::Group | Kind::Ole) {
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
        clear: matches!(field, Field::Alt | Field::Endpoint(_)),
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
            result[i].access.add = true;
        }
        i += 1;
    }
    result
}

// OPC checks the encoded value. Both frame setters use DrawingML's
// double-quoted attribute spelling, even for single-quoted source XML.
pub(crate) fn fits_attribute(value: &str) -> bool {
    let limit = litchi_opc::SourceLimits::default().max_xml_attribute_bytes();
    value.len() <= limit / 6 || attribute_bytes(value) <= limit
}

pub(crate) fn fits_property(key: &str, value: &crate::PropValue<'_>) -> bool {
    let Some(text) = value.as_text() else {
        return true;
    };
    match key {
        "font" | "font.latin" | "font.ea" | "font.cs" | "lang" => {
            !text.is_empty() && text.len() <= litchi_pptx::opened::MAX_TYPEFACE_BYTES
        },
        _ => fits_attribute(text),
    }
}

pub(crate) fn attribute_bytes(value: &str) -> usize {
    litchi_core::xml::AttributeEscapes::ALL
        .decimal()
        .pieces(value)
        .map(str::len)
        .sum()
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
struct FrameValues {
    name: Option<String>,
    alt: Option<Option<String>>,
    axes: [Option<i64>; 4],
    keep_aspect: Option<bool>,
    drawing: DrawingFormat,
    preset: Option<Preset>,
    connections: Connections,
    playback: MediaPlaybackChange,
}

impl FrameValues {
    fn prepare<'a>(
        kind: Kind,
        props: &'a Props<'_>,
        operation: Operation,
        limits: &SemanticLimits,
    ) -> Result<(Self, Props<'a>)> {
        let table = kind.spec().props;
        let mut values = FrameValues::default();
        let mut rest = Props::new();
        let mut seen = 0_u128;
        for (key, value) in props.iter() {
            let wire = super::write::request::frame_key(key.as_str());
            let Some((index, field)) = table
                .iter()
                .enumerate()
                .find(|(_, p)| p.name.eq_ignore_ascii_case(wire))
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
            field
                .prepare(operation, value, |f, v| values.stage(f, v, limits))
                .map_err(|e| e.with_property_wire(key.as_str()))?;
        }
        Ok((values, rest))
    }

    fn stage(
        &mut self,
        field: Field,
        value: Option<Scalar<'_>>,
        limits: &SemanticLimits,
    ) -> Result<()> {
        match (field, value) {
            (Field::Endpoint(i), None) => self.connections.clear[i] = true,
            (Field::Endpoint(i), Some(Scalar::Text(v))) => {
                if v.eq_ignore_ascii_case("none") || v.eq_ignore_ascii_case("clear") {
                    self.connections.clear[i] = true;
                } else {
                    self.connections.targets[i] = Some(identity(v, limits)?)
                }
            },
            (Field::Side(i), Some(Scalar::Token(v))) => self.connections.sides[i] = Some(v),
            (Field::Site(i), Some(Scalar::Int(v))) => self.connections.indices[i] = Some(v as u32),
            (Field::Name, Some(Scalar::Text(v))) => self.name = Some(identity(v, limits)?),
            (Field::Alt, Some(Scalar::Text(v))) => self.alt = Some(Some(identity(v, limits)?)),
            (Field::Alt, None) => self.alt = Some(None),
            (Field::KeepAspect, Some(Scalar::Bool(flag))) => self.keep_aspect = Some(flag),
            (Field::Axis(i), Some(Scalar::Length(v))) => self.axes[i] = Some(v.emu()),
            (Field::Playback(k), v) => k.stage(&mut self.playback, v)?,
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
        node: &NewNode<'_>,
        limits: &SemanticLimits,
        group: Option<&Handle>,
    ) -> Result<(Commit, Path<'static>)> {
        let parent = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let owner = super::node::TreeContainer::drawing_parent(parent.item())?;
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
            let wire = super::write::request::frame_key(key.as_str());
            let field = Kind::Connector
                .spec()
                .props
                .iter()
                .find(|p| p.name.eq_ignore_ascii_case(wire))
                .and_then(|p| entry(Kind::Connector, *p))
                .ok_or_else(|| {
                    error(Code::UnsupportedProperty, "unsupported connector property")
                        .with_property_wire(key.as_str().to_owned())
                })?;
            if matches!(field.access, Access::SetAndAdd(Field::Endpoint(_)))
                && value.as_text() == Some("")
            {
                continue;
            }
            field.prepare(Operation::Add, value, |f, v| values.stage(f, v, limits))?;
        }
        let FrameValues {
            name,
            alt,
            axes,
            keep_aspect: _,
            mut drawing,
            preset,
            connections,
            playback: _,
        } = values;
        drawing.validate()?;
        let mut endpoints = connections.resolve(self, owner, None, group)?;
        let defaults = if (axes.contains(&None) && endpoints.sites != [None; 2])
            || connections.sides != [None; 2]
        {
            endpoints.position(&connections, &mut drawing)?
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
        let mut native = self.native_edit(&source, limits)?;
        let slide = owner.select(&mut native)?;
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
        let path = owner.drawing("connector", ordinal)?;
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
        let (values, mut rest) = FrameValues::prepare(kind, props, Operation::Set, limits)?;
        let has_frame = rest.len() != props.len();
        let FrameValues {
            name,
            alt,
            axes,
            keep_aspect,
            drawing,
            preset,
            connections,
            playback,
        } = values;
        let object = if kind == Kind::Ole {
            let extra = ole::Input::prepare(
                &rest,
                Operation::Set,
                request
                    .limits(super::write::request::Owner::Payload, total)
                    .max_staged_bytes(),
            )?;
            rest = Props::new();
            Some(extra)
        } else {
            None
        };
        if !has_frame && object.is_none() {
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
            if kind == Kind::Group
                && let Some(reason) = e.refusal()
                && matches!(reason.operation(), "width" | "height")
            {
                // Keeping the aspect ratio can change an axis the user omitted.
                let key = match (axes[2], axes[3]) {
                    (None, _) => "height",
                    (_, None) => "width",
                    _ => reason.operation(),
                };
                return super::write::request::spelled(
                    props,
                    error(Code::UnsupportedProperty, reason.reason()).with_property_wire(key),
                );
            }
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
        if keep_aspect.is_some() && axes[2..] == [None, None] {
            return Err(error(
                Code::UnsupportedProperty,
                "keepAspect requires width or height",
            )
            .with_property_wire("keepAspect"));
        }
        let geometry = |handle: &Handle| -> Result<_> {
            let b = handle.view().bounds().ok_or_else(|| {
                if kind == Kind::Ole {
                    ole::unsupported_axis(&axes)
                } else {
                    error(Code::UnsupportedCapability, "the frame has no local bounds")
                }
            })?;
            let mut local =
                super::node::local_geometry(handle, (b.x(), b.y(), b.width(), b.height()), &axes)?;
            if keep_aspect == Some(true) {
                // Use each group's original transform, including when one
                // of two explicit dimensions equals its current value.
                let scale = |size: i64, old: i64, new: i64| {
                    let result = (i128::from(size) * i128::from(new) + i128::from(old) / 2)
                        .checked_div(i128::from(old));
                    result
                        .and_then(|v| i64::try_from(v).ok())
                        .filter(|v| (1..=litchi_drawingml::coordinate::MAX_EMU).contains(v))
                        .ok_or_else(|| {
                            error(
                                Code::UnsupportedProperty,
                                "the group has no usable aspect ratio",
                            )
                            .with_property_wire("keepAspect")
                        })
                };
                match (axes[2], axes[3]) {
                    (Some(_), None) => local.3 = scale(b.height(), b.width(), local.2)?,
                    (None, Some(_)) => local.2 = scale(b.width(), b.height(), local.3)?,
                    _ => {},
                }
            }
            Ok(local)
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
            if let Some(input) = &object {
                input.apply(
                    &mut native,
                    slide,
                    shape,
                    litchi_pptx::opened::OleFrameChange {
                        name: name.as_deref(),
                        description: alt.as_ref().map(|text| text.as_deref()),
                        axes: local.map_or([None; 4], |(x, y, w, h)| {
                            [
                                axes[0].map(|_| x),
                                axes[1].map(|_| y),
                                axes[2].map(|_| w),
                                axes[3].map(|_| h),
                            ]
                        }),
                        ..Default::default()
                    },
                )?;
                continue;
            }
            let mut drawing = drawing;
            let mut endpoints = connections.resolve(
                file,
                super::node::TreeContainer::Slide(slide as u32),
                Some(shape),
                None,
            )?;
            let mut local = local;
            if let Some(bounds) = endpoints.retarget(&connections, &mut drawing)? {
                let explicit = local.unwrap_or(bounds);
                local = Some((
                    axes[0].map_or(bounds.0, |_| explicit.0),
                    axes[1].map_or(bounds.1, |_| explicit.1),
                    axes[2].map_or(bounds.2, |_| explicit.2),
                    axes[3].map_or(bounds.3, |_| explicit.3),
                ));
            }
            endpoints.attach(&mut native, slide, shape)?;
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
            if playback != MediaPlaybackChange::default() {
                native
                    .set_media_playback(slide, shape.get(), &playback)
                    .map_err(|e| super::media::playback_error(e, props))?;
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
