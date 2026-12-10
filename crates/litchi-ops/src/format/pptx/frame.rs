//! Write the nonvisual identity, transform and outline of a slide drawing.

use litchi_core::Position;
use litchi_pptx::opened::{
    DrawingFormat, ShapePropertiesReplacement, TextAssignment, TextProperties, TextTarget,
};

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
use crate::{Code, Props, Result};

#[derive(Clone, Copy)]
enum Field {
    Name,
    Alt,
    Axis(usize),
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
    let field = if eq(key, "name") && !matches!(kind, Kind::Table | Kind::Picture) {
        Field::Name
    } else if eq(key, "alt") && !matches!(kind, Kind::Picture) {
        Field::Alt
    } else if bounds && eq(key, "x") {
        Field::Axis(0)
    } else if bounds && eq(key, "y") {
        Field::Axis(1)
    } else if bounds && eq(key, "width") {
        Field::Axis(2)
    } else if bounds && eq(key, "height") {
        Field::Axis(3)
    } else if matches!(kind, Kind::Group | Kind::Connector) && eq(key, "rotation") {
        Field::Drawing(DrawingKey::Rotation)
    } else if matches!(kind, Kind::Group | Kind::Connector) && eq(key, "flipH") {
        Field::Drawing(DrawingKey::FlipH)
    } else if matches!(kind, Kind::Group | Kind::Connector) && eq(key, "flipV") {
        Field::Drawing(DrawingKey::FlipV)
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
        access: if spec.access.add {
            Access::SetAndAdd(field)
        } else {
            Access::Set(field)
        },
        constraint: match field {
            Field::Name => Constraint::NotEmpty,
            Field::Axis(2 | 3) => Constraint::Length {
                min: crate::value::Length::from_emu(1),
                max: crate::value::Length::from_emu(i64::MAX),
            },
            _ => Constraint::None,
        },
        clear: matches!(field, Field::Alt),
    })
}

pub(super) const fn properties<const N: usize>(kind: Kind, props: &[PropSpec]) -> [PropSpec; N] {
    let mut result = [props[0]; N];
    let mut i = 0;
    while i < N {
        result[i] = match entry(kind, props[i]) {
            Some(e) => e.readable(),
            None => props[i],
        };
        i += 1;
    }
    result
}

impl Pptx {
    pub(super) fn try_set_frame(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        let Some(kind) = path
            .path()
            .steps()
            .last()
            .and_then(|s| Kind::VOCABULARY.canonical(s.name()))
            .and_then(Kind::from_name)
        else {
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
        let table = kind.spec().props;
        let mut name = None;
        let mut alt = None;
        let mut axes = [None; 4];
        let mut drawing = DrawingFormat::default();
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
            field.prepare(Operation::Set, value, |field, v| {
                match (field, v) {
                    (Field::Name | Field::Alt, Some(Scalar::Text(v))) => {
                        super::write::validate_text(v)?;
                        if v.len() > 65_536 {
                            return Err(error(
                                Code::InvalidValue,
                                "drawing name or description exceeds 64 KiB",
                            ));
                        }
                        bound(LimitKind::StagedBytes, v.len(), limits.max_staged_bytes())?;
                        if matches!(field, Field::Name) {
                            name = Some(v.to_owned());
                        } else {
                            alt = Some(Some(v.to_owned()));
                        }
                    },
                    (Field::Alt, None) => alt = Some(None),
                    (Field::Axis(i), Some(Scalar::Length(v))) => axes[i] = Some(v.emu()),
                    (Field::Drawing(k), v) => k.stage(&mut drawing, v)?,
                    _ => return Err(error(Code::InvalidValue, "invalid drawing property")),
                }
                Ok(())
            })?;
        }
        if seen == 0 {
            return Ok(None);
        }
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let first = if rest.is_empty() {
            None
        } else {
            Some(self.set_with_limits(target.clone(), rest, limits)?)
        };
        let file = first.as_ref().map_or(self, |c| &c.after);
        let node = crate::path::resolve::get(&Nav::new(file), path)?;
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
        let local = if axes.iter().any(Option::is_some) {
            let b = tree.handle.view().bounds().ok_or_else(|| {
                error(Code::UnsupportedCapability, "the frame has no local bounds")
            })?;
            Some(super::node::local_geometry(
                &tree.handle,
                (b.x(), b.y(), b.width(), b.height()),
                &axes,
            )?)
        } else {
            None
        };
        let source = file.editable_owner_for_write()?;
        let base = super::smartart::eager(&source, file.0.ooxml_limits)?;
        let limits = limits.with_snapshot_budget(
            limits
                .max_snapshot_bytes()
                .saturating_sub(first.as_ref().map_or(0, Commit::snapshot_bytes)),
        );
        let mut native =
            base.edit_with_options(opened_edit_options(native_snapshot_budget(&limits)))?;
        if let Some(name) = name {
            native.set_shape_name(slide, shape.get(), &name)?;
        }
        if let Some(alt) = alt {
            native.set_shape_description(slide, shape.get(), alt.as_deref())?;
        }
        if let Some(local) = local {
            native.set_shape_properties(
                slide,
                &[ShapePropertiesReplacement::new(shape).with_bounds(local)],
            )?;
        }
        if drawing != DrawingFormat::default() {
            native.set_text_properties(
                Position::new(slide),
                &[TextAssignment::new(
                    TextTarget::Shape { shape },
                    TextProperties::default().with_drawing_format(drawing),
                )],
            )?;
        }
        let next = file.commit_native(source, native)?;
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
