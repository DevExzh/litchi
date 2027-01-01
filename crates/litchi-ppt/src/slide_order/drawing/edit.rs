//! Select a shape and stage its drawing property changes.
use super::{
    DrawingChange, Error, Id, Position, Refusal, Replacement, Result, ShapeEnum, Target,
    Transaction, gradient, invalid, pictures, rewrite, rewrite_fill, unsupported,
};

impl Transaction {
    pub(crate) fn set_drawing(
        &mut self,
        target: Target,
        members: &[usize],
        cell: Option<(Position, Position)>,
        changes: &[DrawingChange],
    ) -> Result<()> {
        let position = target.slide();
        self.require_position(position)?;
        let persist_id = self.document.slides()?[position.get()].persist_id();
        let presentation = self.working_presentation()?;
        let source_position = self
            .working
            .document
            .slides()
            .iter()
            .position(|slide| slide.persist_id() == persist_id)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let slide = presentation
            .slide_at(source_position)?
            .ok_or(Error::Refused(Refusal::SlideNotFound { position }))?;
        let shape = super::super::stacking::selected(&slide, target, members)?;
        if !members.is_empty() {
            super::super::stacking::check_preset(shape)?;
        }
        let id = match cell {
            Some((r, c)) => self.table_cell_ids(target, r, c, true)?.0,
            None => crate::text_edit::native_shape_id(shape),
        };
        let mut grid = false;
        let mut current_name = shape.name();
        for change in changes {
            use DrawingChange::*;
            let allowed = match change {
                TableBorder(..) | ColumnWidths(_) | RowHeight(_) | ResizeRow(..)
                | ResizeColumn(..) => {
                    grid = true;
                    shape.as_table().is_some()
                        && (cell.is_none() || matches!(change, TableBorder(..)))
                },
                Name(text) if cell.is_none() => {
                    if current_name != Some(text.as_str())
                        && (matches!(shape, ShapeEnum::Placeholder(_) | ShapeEnum::Table(_))
                            || shape.as_media_frame().is_some())
                        && text.chars().any(char::is_control)
                    {
                        return Err(invalid(
                            "a placeholder, table or media name cannot contain control characters",
                        ));
                    }
                    current_name = Some(text);
                    true
                },
                Name(_) => false,
                Description(_) => cell.is_none(),
                Preset(kind) => {
                    cell.is_none()
                        && (matches!(shape, ShapeEnum::AutoShape(_))
                            || matches!(kind, 32..=40)
                                && shape.shape_type() == crate::shapes::ShapeType::Connector)
                },
                LockAspect(_) => matches!(shape, ShapeEnum::Group(_)),
                Hidden(_) => cell.is_none(),
                Shadow(_)
                | ShadowScheme(_)
                | Scalar(Id::ShadowOffsetX | Id::ShadowOffsetY | Id::ShadowOpacity, _) => {
                    cell.is_none()
                        && (matches!(
                            shape,
                            ShapeEnum::AutoShape(_) | ShapeEnum::TextBox(_) | ShapeEnum::Line(_)
                        ) || shape.as_picture().is_some_and(|p| {
                            p.frame_kind() == crate::shapes::PictureFrameKind::Picture
                        }))
                },
                FitShapeToText(_) => {
                    cell.is_none()
                        && matches!(shape, ShapeEnum::AutoShape(_) | ShapeEnum::TextBox(_))
                },
                Scalar(
                    Id::BlipCropFromLeft
                    | Id::BlipCropFromTop
                    | Id::BlipCropFromRight
                    | Id::BlipCropFromBottom
                    | Id::PictureBrightness
                    | Id::PictureContrast,
                    _,
                ) => shape
                    .as_picture()
                    .is_some_and(|p| p.frame_kind() == crate::shapes::PictureFrameKind::Picture),
                Scalar(Id::TextFlow, _) if cell.is_some() => {
                    return Err(unsupported("table cell text direction is lost on import"));
                },
                Scalar(Id::Rotation, _) => {
                    cell.is_none()
                        && !matches!(shape, ShapeEnum::Table(_))
                        && shape.as_picture().is_none_or(|p| {
                            p.frame_kind() == crate::shapes::PictureFrameKind::Picture
                        })
                },
                Line(_)
                | Scalar(
                    Id::LineWidth
                    | Id::LineStartArrowhead
                    | Id::LineEndArrowhead
                    | Id::LineDashing
                    | Id::LineOpacity
                    | Id::LineStyle
                    | Id::LineEndCapStyle
                    | Id::LineJoinStyle
                    | Id::LineMiterLimit,
                    _,
                ) => matches!(
                    shape,
                    ShapeEnum::Line(_)
                        | ShapeEnum::AutoShape(_)
                        | ShapeEnum::TextBox(_)
                        | ShapeEnum::Placeholder(_)
                ),
                _ => {
                    cell.is_some()
                        || matches!(
                            shape,
                            ShapeEnum::AutoShape(_)
                                | ShapeEnum::TextBox(_)
                                | ShapeEnum::Placeholder(_)
                        )
                },
            };
            if !allowed {
                if matches!(
                    change,
                    Pattern(..) | Image { .. } | ClearImage | ClearPattern | KeepImage
                ) {
                    return Err(Error::Refused(Refusal::UnsupportedElement {
                        element: match change {
                            Pattern(..) | ClearPattern => "pattern",
                            KeepImage => "fill",
                            _ => "image",
                        },
                        reason: "this frame cannot take a bitmap fill",
                    }));
                }
                if matches!(change, Gradient(_) | GradientStops { .. } | ClearGradient) {
                    return Err(gradient::missing());
                }
                return Err(unsupported(
                    "this property does not apply to the selected frame",
                ));
            }
        }
        let attached = changes
            .iter()
            .any(|change| matches!(change, DrawingChange::Scalar(Id::Rotation, _)))
            && slide.is_attached_connector(id)?;
        let limits = crate::odraw::limits_for_source(self.source.limits());
        let model = self.model.clone();
        let defaults = super::super::effective::Defaults::for_shape(&model, &presentation, &slide);
        if let Some(paint) = changes.iter().find(|change| change.is_bitmap()) {
            use super::super::records::{Owner, Rewrite};
            let store = pictures::FillStore::register(&presentation, &[paint])?;
            let before = presentation.record_bytes_in_snapshot(persist_id)?;
            let after = crate::hyperlink::edit::rewrite_slide_shape(before, id, &mut |shape| {
                rewrite_fill(
                    shape,
                    changes,
                    limits,
                    &defaults,
                    attached,
                    store.slot(0),
                    None,
                )
            })?;
            if after == before {
                return Ok(());
            }
            return store.publish(
                self,
                &presentation,
                Rewrite {
                    owner: Owner::Slide(Position::new(source_position)),
                    before: before.into(),
                    after: after.into(),
                },
            );
        }
        let bitmap = changes.iter().any(DrawingChange::replaces_paint)
            && pictures::has_store_fill(&presentation, persist_id);
        self.stage_records(Some(position), bitmap, |view| {
            let original = view
                .slide
                .ok_or_else(|| unsupported("the slide has no drawing"))?
                .bytes;
            let mut apply = |bytes: &[u8], edits: &[DrawingChange]| {
                rewrite(bytes, edits, limits, &defaults, attached)
            };
            let updated = if grid {
                super::super::table::format_grid(
                    original,
                    shape
                        .as_table()
                        .ok_or_else(|| unsupported("expected a table"))?,
                    cell,
                    changes,
                    &mut apply,
                )?
            } else {
                crate::hyperlink::edit::rewrite_slide_shape(original, id, &mut |bytes| {
                    apply(bytes, changes)
                })?
            };
            Ok(Replacement {
                document: pictures::release_slots(
                    &presentation,
                    view.document,
                    original,
                    &updated,
                )?,
                slide: (updated != original).then_some(updated),
            })
        })
        .map(drop)
    }
}
