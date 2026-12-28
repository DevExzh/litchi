//! Resolve slide ordinals after the reader has identified unreadable parts.

use super::{
    Container, CustomShow, Deck, Effect, Element, Link, Location, PackURI, Reader, Shape,
    ShapeKind, Subject,
};

/// Additional slide information used when converting to binary PowerPoint.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct DrawingActions {
    /// Tips keyed by the zero-based drawing ordinal in depth-first order.
    /// Repeated source drawing IDs therefore remain distinct.
    pub screen_tips: std::collections::HashMap<super::ClickSite, String>,
    /// Source locations and descriptions of actions that could not be read.
    pub losses: Vec<(Location, String)>,
    /// Original slide ordinals in the order that survived parsing.
    pub source_slides: Vec<usize>,
    /// Omitted custom show members, independent of the actions that start a show.
    pub omitted_members: Vec<String>,
    // (source slide, source drawing), in the order the reader encountered them.
    omitted: Vec<(usize, usize)>,
}

impl DrawingActions {
    /// Source position of the next retained drawing, starting at `index`.
    #[must_use]
    pub fn next_drawing(&self, slide: usize, mut index: usize) -> usize {
        while self.omitted.binary_search(&(slide, index)).is_ok() {
            index += 1;
        }
        index
    }

    fn omitted_member(&mut self, show: &str, member: &str) {
        self.omitted_members
            .push(format!("custom show {show} omitted {member}"));
    }
}

impl Element {
    /// A slide part is a complete document, so its root must declare its own namespace.
    pub(super) fn is_slide(&self) -> bool {
        use crate::namespace::{PRESENTATIONML_NAMESPACE, STRICT_PRESENTATIONML_NAMESPACE};
        self.is("sld")
            && self.attributes.iter().any(|(key, uri)| {
                let binding = if self.prefix.is_empty() {
                    key == "xmlns"
                } else {
                    key.strip_prefix("xmlns:") == Some(self.prefix.as_str())
                };
                binding
                    && matches!(
                        uri.as_bytes(),
                        PRESENTATIONML_NAMESPACE | STRICT_PRESENTATIONML_NAMESPACE
                    )
            })
    }
}

impl Reader<'_> {
    pub(super) fn omit_drawing(&mut self, location: Location) {
        if let Location::Shape {
            container: Container::Slide(slide),
            index,
        } = location
            && let Some(actions) = self.actions.as_deref_mut()
        {
            actions.omitted.push((slide, index));
        }
    }

    pub(super) fn slide_part(&self, owner: &PackURI, slide: &Element) -> Option<PackURI> {
        let (target, external, kind) = self.target(owner, slide.attr("r:id")?)?;
        if external || crate::hyperlinks::external_mode(&kind) != Some(false) {
            return None;
        }
        PackURI::new(target).ok()
    }

    pub(super) fn read_shows(&mut self, root: &Element, main: &PackURI, deck: &mut Deck) {
        let Some(list) = root.child("custShowLst") else {
            return;
        };
        let mut names = std::collections::HashMap::new();
        for show in list.children_named("custShow") {
            let name = show.attr("name").unwrap_or_default();
            let slides = show
                .child("sldLst")
                .into_iter()
                .flat_map(|list| list.children_named("sld"))
                .filter_map(|slide| {
                    let index = self.slide_part(main, slide).and_then(|target| {
                        self.slide_parts.iter().position(|p| p == target.as_str())
                    });
                    if index.is_none()
                        && let Some(actions) = self.actions.as_deref_mut()
                    {
                        actions.omitted_member(
                            name,
                            slide
                                .attr("r:id")
                                .filter(|id| !id.is_empty())
                                .unwrap_or("(missing slide ID)"),
                        );
                    }
                    index
                })
                .collect();
            let index = deck.custom_shows.len();
            if let Some(id) = show.attr("id").and_then(|id| id.parse::<u32>().ok()) {
                let mut valid = !name.is_empty();
                if let Some(previous) = names.insert(name.to_ascii_lowercase(), id) {
                    self.show_ids.insert(previous, None);
                    valid = false;
                }
                self.show_ids
                    .entry(id)
                    .and_modify(|slot| *slot = None)
                    .or_insert(valid.then_some(index));
            }
            deck.custom_shows.push(CustomShow {
                name: name.to_owned(),
                slides,
            });
        }
    }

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
                self.remap_shapes(
                    &mut slide.shapes,
                    Container::Slide(source),
                    &positions,
                    &mut 0,
                );
            }
            for (i, master) in deck.masters.iter_mut().enumerate() {
                self.remap_shapes(&mut master.shapes, Container::Master(i), &positions, &mut 0);
                for (j, layout) in master.layouts.iter_mut().enumerate() {
                    self.remap_shapes(&mut layout.shapes, Container::Layout(j), &positions, &mut 0);
                }
            }
            for show in &mut deck.custom_shows {
                show.slides.retain_mut(|index| {
                    if let Some(new) = positions[*index] {
                        *index = new;
                        true
                    } else {
                        if let Some(actions) = self.actions.as_deref_mut() {
                            actions.omitted_member(&show.name, &self.slide_parts[*index]);
                        }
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
        next: &mut usize,
    ) {
        for shape in shapes {
            if let Container::Slide(slide) = container
                && let Some(actions) = self.actions.as_deref()
            {
                *next = actions.next_drawing(slide, *next);
            }
            let location = Location::Shape {
                container,
                index: *next,
            };
            *next += 1;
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
                    self.remap_shapes(children, container, positions, next)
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
