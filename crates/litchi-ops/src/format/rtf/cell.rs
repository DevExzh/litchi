//! A table cell has its own paragraph and run numbers. Keep its document
//! and paths off the body walk until a caller actually descends into it.

use std::sync::{Arc, OnceLock};

use super::{
    Kind, Node, Rtf,
    node::{Item, Steps},
};
use crate::node::{NodePath, PathStep};
use crate::{Code, Error, Result};
use litchi_core::Position;

type Address = [PathStep<'static>; 6];
type RunPaths = Vec<OnceLock<Box<Address>>>;

pub(super) struct Paths {
    key: (usize, usize, usize),
    // NodePath borrows addresses longer than four steps.
    rows: OnceLock<Vec<RunPaths>>,
}

impl Paths {
    pub(super) fn path(&self, doc: &Rtf, p: usize, r: Option<usize>) -> NodePath<'_> {
        let (t, row, c) = self.key;
        let paths = self.rows.get_or_init(|| {
            doc.0
                .package
                .body()
                .paragraphs()
                .map(|p| {
                    let mut slots = Vec::new();
                    slots.resize_with(p.runs().count().max(1), OnceLock::new);
                    slots
                })
                .collect()
        });
        let j = r.unwrap_or(0);
        let steps = paths[p][j].get_or_init(|| {
            let at = |name, index| PathStep::at(name, Position::new(index));
            Box::new([
                PathStep::new("body"),
                at("tbl", t),
                at("tr", row),
                at("tc", c),
                at("p", p),
                at("r", j),
            ])
        });
        NodePath::new(&steps[..if r.is_some() { 6 } else { 5 }])
    }
}

pub(super) struct Views {
    places: litchi_rtf::edit::StoryPlaces,
    tables: Vec<Vec<Vec<OnceLock<Rtf>>>>,
}

impl Rtf {
    fn cell_views(&self) -> Result<&Views> {
        if self.0.cell_views.get().is_none() {
            let package = &self.0.package;
            let places = litchi_rtf::edit::StoryPlaces::for_cells(package)?;
            let tables = package
                .tables()
                .iter()
                .map(|table| {
                    table
                        .rows()
                        .iter()
                        .map(|row| {
                            let mut cells = Vec::new();
                            cells.resize_with(row.cell_count(), OnceLock::new);
                            cells
                        })
                        .collect()
                })
                .collect();
            _ = self.0.cell_views.set(Arc::new(Views { places, tables }));
        }
        self.0.cell_views.get().map(Arc::as_ref).ok_or_else(missing)
    }
}

fn missing() -> Error {
    Error::new(Code::PathNotFound, "the RTF cell does not exist")
}

impl<'f> Node<'f> {
    pub(super) fn cell_view(&self) -> Result<&'f Rtf> {
        let Item::Cell {
            table, row, cell, ..
        } = self.item
        else {
            return Err(missing());
        };
        let views = self.doc.cell_views()?;
        let slot = views
            .tables
            .get(table)
            .and_then(|t| t.get(row))
            .and_then(|r| r.get(cell))
            .ok_or_else(missing)?;
        if slot.get().is_none() {
            let key = (table, row, cell);
            let package = views.places.cell_document(key, false)?;
            let mut doc = self.doc.with_view(package);
            Arc::make_mut(&mut doc.0).cell = Some(Arc::new(Paths {
                key,
                rows: OnceLock::new(),
            }));
            _ = slot.set(doc);
        }
        slot.get().ok_or_else(missing)
    }

    pub(super) fn in_cell(
        doc: &'f Rtf,
        position: Position,
        p: litchi_rtf::text::Paragraph<'f>,
    ) -> Self {
        Self::under(
            doc,
            &Steps::EMPTY,
            Kind::Paragraph,
            Item::Paragraph(p),
            position,
        )
    }
}
