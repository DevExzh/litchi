//! Resolve slide ordinals after the reader has identified unreadable parts.

use super::{Container, Deck, Effect, Link, Location, Reader, Shape, ShapeKind, Subject};

/// Additional slide information used when converting to binary PowerPoint.
#[derive(Debug, Default)]
pub struct DrawingActions {
    /// Source locations and descriptions of actions that could not be read.
    pub losses: Vec<(Location, String)>,
    /// Original slide ordinals in the order that survived parsing.
    pub source_slides: Vec<usize>,
}

impl Reader<'_> {
    pub(super) fn lost_action(&mut self, location: Location, name: String) {
        if let Some(actions) = self.actions.as_deref_mut() {
            actions.losses.push((location, name));
        } else {
            self.issue(Subject::Hyperlinks, Effect::Unreadable, location);
        }
    }

    pub(super) fn remap_slides(&mut self, deck: &mut Deck, retained: Vec<usize>) {
        if retained.len() != self.slide_parts.len() {
            let mut positions = vec![None; self.slide_parts.len()];
            for (output, &source) in retained.iter().enumerate() {
                positions[source] = Some(output);
            }
            for (slide, &source) in deck.slides.iter_mut().zip(&retained) {
                self.remap_shapes(&mut slide.shapes, Container::Slide(source), &positions);
            }
            for (i, master) in deck.masters.iter_mut().enumerate() {
                self.remap_shapes(&mut master.shapes, Container::Master(i), &positions);
                for (j, layout) in master.layouts.iter_mut().enumerate() {
                    self.remap_shapes(&mut layout.shapes, Container::Layout(j), &positions);
                }
            }
            for show in &mut deck.custom_shows {
                show.slides.retain_mut(|index| {
                    if let Some(new) = positions[*index] {
                        *index = new;
                        true
                    } else {
                        self.lost_action(
                            Location::Document,
                            format!(
                                "custom show {} omitted {}",
                                show.name, self.slide_parts[*index]
                            ),
                        );
                        false
                    }
                });
            }
        }
        if let Some(actions) = self.actions.as_deref_mut() {
            actions.source_slides = retained;
        }
    }

    fn remap_shapes(
        &mut self,
        shapes: &mut [Shape],
        container: Container,
        positions: &[Option<usize>],
    ) {
        for (index, shape) in shapes.iter_mut().enumerate() {
            let location = Location::Shape { container, index };
            let mut remap = |click: &mut Option<Link>| {
                if let Some(Link::Slide(target)) = click {
                    if let Some(output) = positions[*target] {
                        *target = output;
                    } else {
                        self.lost_action(
                            location,
                            format!(
                                "shape {} link to missing {}",
                                shape.id, self.slide_parts[*target]
                            ),
                        );
                        *click = None;
                    }
                }
            };
            remap(&mut shape.click);
            let mut text = |body: &mut super::TextBody| {
                for paragraph in &mut body.paragraphs {
                    for run in &mut paragraph.runs {
                        remap(&mut run.props.link);
                    }
                }
            };
            if let Some(body) = &mut shape.text {
                text(body)
            }
            match &mut shape.kind {
                ShapeKind::Group { children, .. } => {
                    self.remap_shapes(children, container, positions)
                },
                ShapeKind::Table(table) => {
                    for (_, cells) in &mut table.rows {
                        for cell in cells {
                            text(&mut cell.text)
                        }
                    }
                },
                _ => {},
            }
        }
    }
}
