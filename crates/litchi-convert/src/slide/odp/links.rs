//! Bind internal drawing and text actions after indexing every page.

use super::*;
use crate::{Category, Location, Reason, Result, report::Recorder};
use std::collections::HashMap;

#[derive(Default)]
pub(super) struct Pages<'a> {
    names: HashMap<&'a str, Option<usize>>,
}

impl<'a> Pages<'a> {
    pub(super) fn add(&mut self, name: &'a str, i: usize) {
        self.names
            .entry(name)
            .and_modify(|id| *id = None)
            .or_insert(Some(i));
    }

    pub(super) fn index(&self, name: &str) -> Option<usize> {
        self.names.get(name).copied().flatten()
    }

    fn resolve(
        &self,
        link: &mut Option<Link>,
        loc: Location,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let Some(Link::Url(url)) = link else {
            return Ok(());
        };
        let Some(fragment) = url.strip_prefix('#') else {
            return Ok(());
        };
        *link = match self.index(fragment) {
            Some(i) => Some(Link::Slide(i)),
            None => {
                rec.dropped(Category::Hyperlinks, loc, Reason::ReferenceNotTranslatable)?;
                None
            },
        };
        Ok(())
    }

    fn text(&self, body: &mut TextBody, loc: Location, rec: &mut Recorder<'_>) -> Result<()> {
        for p in &mut body.paragraphs {
            for run in &mut p.runs {
                self.resolve(&mut run.props.link, loc, rec)?;
            }
        }
        Ok(())
    }

    fn shapes(&self, tree: &mut [Shape], loc: Location, rec: &mut Recorder<'_>) -> Result<()> {
        let mut pending = vec![tree];
        while let Some(layer) = pending.pop() {
            for shape in layer {
                self.resolve(&mut shape.click, loc, rec)?;
                if let Some(body) = &mut shape.text {
                    self.text(body, loc, rec)?;
                }
                match &mut shape.kind {
                    ShapeKind::Group { children, .. } => pending.push(children),
                    ShapeKind::Table(t) => {
                        for (_, row) in &mut t.rows {
                            for c in row {
                                self.text(&mut c.text, loc, rec)?;
                            }
                        }
                    },
                    _ => {},
                }
            }
        }
        Ok(())
    }

    pub(super) fn bind(&self, deck: &mut Deck, rec: &mut Recorder<'_>) -> Result<()> {
        for (slide, page) in deck.slides.iter_mut().enumerate() {
            self.shapes(&mut page.shapes, Location::Slide { slide }, rec)?;
            if let Some(body) = &mut page.notes {
                self.text(body, Location::Slide { slide }, rec)?;
            }
        }
        for (index, master) in deck.masters.iter_mut().enumerate() {
            self.shapes(&mut master.shapes, Location::Master { index }, rec)?;
        }
        for master in [&mut deck.notes_master, &mut deck.handout_master]
            .into_iter()
            .flatten()
        {
            self.shapes(&mut master.shapes, Location::Document, rec)?;
        }
        Ok(())
    }
}
