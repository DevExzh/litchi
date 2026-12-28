//! Drawing properties for which the binary writer has no equivalent.

use super::{Autofit, Category, Fill, Line, Location, Result, Shape, ShapeKind, TextBody, Writer};
use crate::slide::model::{BodyProps, Dash, Opaque, TextPreset};

// Office commonly spells an ordinary, undistorted text body as textNoShape.
fn layout(mut props: BodyProps) -> BodyProps {
    if props.warp.is_some_and(|w| w.preset == TextPreset::NoShape) {
        props.warp = None;
    }
    props
}

pub(super) fn linked(body: &TextBody) -> bool {
    body.paragraphs
        .iter()
        .any(|p| p.runs.iter().any(|r| r.props.link.is_some()))
}

impl Writer<'_, '_, '_> {
    pub(super) fn drawing_location(&mut self, container: super::ShapeContainer) -> Location {
        let index = match container {
            super::ShapeContainer::Slide(slide) => {
                self.navigation.next_drawing(slide, self.next_shape)
            },
            _ => self.next_shape,
        };
        self.next_shape = index + 1;
        Location::Shape { container, index }
    }

    pub(super) fn missing_text(
        &mut self,
        body: &TextBody,
        location: Location,
        what: &str,
    ) -> Result<()> {
        for run in body.paragraphs.iter().flat_map(|p| &p.runs) {
            if let Some(link) = &run.props.link {
                self.recorder.unmapped(
                    Category::Hyperlinks,
                    location,
                    &format!("{what} {link:?}"),
                )?;
            }
        }
        Ok(())
    }

    pub(super) fn missing_links(&mut self, shape: &Shape, location: Location) -> Result<()> {
        if let Some(link) = &shape.click {
            self.recorder.unmapped(
                Category::Hyperlinks,
                location,
                &format!("omitted drawing hyperlink {link:?}"),
            )?;
        }
        if let Some(body) = &shape.text {
            self.missing_text(body, location, "omitted text hyperlink")?;
        }
        match &shape.kind {
            ShapeKind::Table(table) => {
                for cell in table.rows.iter().flat_map(|(_, cells)| cells) {
                    self.missing_text(&cell.text, location, "omitted table cell hyperlink")?;
                }
            },
            ShapeKind::Group { children, .. } => {
                for child in children {
                    let child_location = match location {
                        Location::Shape { container, .. } => self.drawing_location(container),
                        other => other,
                    };
                    self.missing_links(child, child_location)?;
                }
            },
            _ => {},
        }
        Ok(())
    }

    pub(super) fn frame_losses(
        &mut self,
        shape: &Shape,
        location: Location,
        flattened: bool,
    ) -> Result<()> {
        let kind = match &shape.kind {
            ShapeKind::Chart(_) => "chart",
            ShapeKind::Table(_) => "table",
            ShapeKind::Group { .. } => "group",
            ShapeKind::Opaque {
                payload: None,
                fallback: Some(_),
                ..
            } => return Ok(()),
            ShapeKind::Opaque {
                what: Opaque::Media,
                ..
            } => "media",
            ShapeKind::Opaque { .. } => "object",
            _ => return Ok(()),
        };
        let xfrm = shape.xfrm.unwrap_or_default();
        let media = matches!(
            shape.kind,
            ShapeKind::Opaque {
                what: Opaque::Media,
                ..
            }
        );
        let has_frame =
            !flattened && matches!(shape.kind, ShapeKind::Group { .. } | ShapeKind::Table(_));
        for (lost, name) in [
            (
                !has_frame && !media && shape.name.as_ref().is_some_and(|s| !s.is_empty()),
                "name",
            ),
            (
                !has_frame && shape.description.as_ref().is_some_and(|s| !s.is_empty()),
                "alternative text",
            ),
            (!has_frame && shape.hidden && !media, "hidden"),
            (xfrm.rotation != 0, "rotation"),
            (xfrm.flip_h, "horizontal flip"),
            (xfrm.flip_v, "vertical flip"),
            (!matches!(shape.line, Line::None | Line::Inherit), "outline"),
            (!matches!(shape.fill, Fill::None | Fill::Inherit), "fill"),
        ] {
            if lost {
                self.recorder
                    .unmapped(Category::Shapes, location, &format!("{kind} {name}"))?;
            }
        }
        let Some(link) = &shape.click else {
            return Ok(());
        };
        if has_frame {
            // PowerPoint may discard the frame action on import even when
            // the ClientData is present, while keeping all child actions.
            self.recorder.degraded(
                Category::Hyperlinks,
                location,
                crate::Reason::UnmappedSourceItem {
                    name: format!("PowerPoint may discard the {kind} hyperlink on save ({link:?})"),
                },
            )?;
        } else if media {
            // The PPT frame needs the media action to play on click.
            let name = shape.name.as_deref().unwrap_or("media");
            self.recorder.unmapped(
                Category::Media,
                location,
                &format!("{name} (click action {link:?})"),
            )?;
        } else {
            self.recorder.unmapped(
                Category::Hyperlinks,
                location,
                &format!("{kind} hyperlink {link:?}"),
            )?;
        }
        Ok(())
    }

    pub(super) fn cell_losses(
        &mut self,
        cell: &crate::slide::model::Cell,
        location: Location,
    ) -> Result<()> {
        if cell.text.is_empty() && linked(&cell.text) {
            self.missing_text(&cell.text, location, "empty table cell hyperlink")?;
        }
        if layout(cell.text.props) != BodyProps::default() && !cell.text.is_empty() {
            self.recorder
                .unmapped(Category::Tables, location, "table cell text layout")?;
        }
        let fill = match cell.fill {
            Some(Fill::Solid { alpha, .. }) if alpha != 100_000 => Some("table cell transparency"),
            Some(Fill::Gradient { .. } | Fill::Picture(_) | Fill::Pattern { .. }) => {
                Some("table cell fill")
            },
            _ => None,
        };
        if let Some(name) = fill {
            self.recorder.unmapped(Category::Tables, location, name)?;
        }
        if cell.borders.iter().flatten().any(|line| matches!(line, Line::Solid {dash,head,tail,..} if *dash != Dash::Solid || head.is_some() || tail.is_some())) {
            self.recorder.unmapped(Category::Tables, location, "table cell outline style")?;
        }
        Ok(())
    }

    pub(super) fn layout_losses(&mut self, body: &TextBody, location: Location) -> Result<()> {
        if layout(body.props).warp.is_some() {
            self.recorder
                .unmapped(Category::Shapes, location, "text warp")?;
        }
        if body.props.autofit == Some(Autofit::Normal) {
            self.recorder
                .unmapped(Category::Shapes, location, "shrink text to fit")?;
        }
        if body.is_empty() && linked(body) {
            self.missing_text(body, location, "empty text hyperlink")?;
        }
        Ok(())
    }
}
