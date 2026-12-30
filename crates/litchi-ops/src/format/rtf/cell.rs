//! A table cell has its own paragraph and run numbers. Keep its document
//! and paths off the body walk until a caller actually descends into it.

use std::sync::{Arc, OnceLock};

use super::{
    Kind, Node, Rtf,
    node::{Item, Steps},
};
use crate::node::{NodePath, PathStep};
use litchi_core::Position;

type Address = [PathStep<'static>; 6];

pub(super) struct Paths {
    key: (usize, usize, usize),
    // NodePath borrows addresses longer than four steps.
    rows: OnceLock<Vec<Vec<Address>>>,
}

impl Paths {
    pub(super) fn path(&self, doc: &Rtf, p: usize, r: Option<usize>) -> NodePath<'_> {
        let (t, row, c) = self.key;
        let paths = self.rows.get_or_init(|| {
            let at = |name, index| PathStep::at(name, Position::new(index));
            doc.0
                .package
                .body()
                .paragraphs()
                .enumerate()
                .map(|(i, p)| {
                    (0..p.runs().count().max(1))
                        .map(|j| {
                            [
                                PathStep::new("body"),
                                at("tbl", t),
                                at("tr", row),
                                at("tc", c),
                                at("p", i),
                                at("r", j),
                            ]
                        })
                        .collect()
                })
                .collect()
        });
        let steps = &paths[p][r.unwrap_or(0)];
        NodePath::new(&steps[..if r.is_some() { 6 } else { 5 }])
    }
}

pub(super) struct Views {
    places: litchi_rtf::edit::StoryPlaces,
    cells: std::collections::BTreeMap<(usize, usize, usize), OnceLock<Option<Rtf>>>,
}

impl Rtf {
    fn cell_views(&self) -> Option<&Views> {
        if self.0.cell_views.get().is_none() {
            let package = &self.0.package;
            let places = litchi_rtf::edit::StoryPlaces::for_cells(package).ok()?;
            let mut cells = std::collections::BTreeMap::new();
            for (t, table) in package.tables().iter().enumerate() {
                for (r, row) in table.rows().iter().enumerate() {
                    for c in 0..row.cell_count() {
                        cells.insert((t, r, c), OnceLock::new());
                    }
                }
            }
            _ = self.0.cell_views.set(Arc::new(Views { places, cells }));
        }
        self.0.cell_views.get().map(Arc::as_ref)
    }
}

impl<'f> Node<'f> {
    pub(super) fn cell_view(&self) -> Option<&'f Rtf> {
        let Item::Cell {
            table, row, cell, ..
        } = self.item
        else {
            return None;
        };
        let key = (table, row, cell);
        let documents = self.doc.cell_views()?;
        documents
            .cells
            .get(&key)?
            .get_or_init(|| {
                let package = documents.places.cell_document(key, false).ok()?;
                let mut doc = self.doc.with_view(package);
                Arc::make_mut(&mut doc.0).cell = Some(Arc::new(Paths {
                    key,
                    rows: OnceLock::new(),
                }));
                Some(doc)
            })
            .as_ref()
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
