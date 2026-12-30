//! Invalidate Writer formula results in dependency order. The ODS index
//! uses the same range bucketing rule. Writer references are relative to
//! a table identity and span stored Writer cells, not worksheet addresses.

use super::{
    Body, BodyEdits, Kind, Node, NodeId, Ns, Result,
    formula::{Address, Area, Grid},
};
use std::collections::{HashMap, HashSet};

type Bucket = (NodeId, [u32; 2], [usize; 2]);

#[derive(Default)]
struct Readers {
    scales: Vec<[u32; 2]>,
    blocks: HashMap<Bucket, Vec<(Area, NodeId)>>,
}

impl Readers {
    fn add(&mut self, area: Area, id: NodeId) {
        let lo = area.first;
        let hi = area.last;
        let scale = [hi.row - lo.row, hi.col - lo.col].map(|n| usize::BITS - n.leading_zeros());
        if !self.scales.contains(&scale) {
            self.scales.push(scale);
        }
        for row in lo.row >> scale[0]..=hi.row >> scale[0] {
            for col in lo.col >> scale[1]..=hi.col >> scale[1] {
                self.blocks
                    .entry((lo.table, scale, [row, col]))
                    .or_default()
                    .push((area, id));
            }
        }
    }

    fn visit(&mut self, at: Address, hit: &mut dyn FnMut(NodeId)) {
        for &scale in &self.scales {
            let key = (at.table, scale, [at.row >> scale[0], at.col >> scale[1]]);
            if let Some(block) = self.blocks.get_mut(&key) {
                block.retain(|&(range, id)| {
                    if range.contains(at) {
                        hit(id);
                        false
                    } else {
                        true
                    }
                });
            }
        }
    }
}

fn owner(mut node: Node<'_>) -> Option<Node<'_>> {
    loop {
        match node.kind() {
            Kind::Cell => return Some(node),
            Kind::Body
            | Kind::Table
            | Kind::Row
            | Kind::Annotation
            | Kind::Footnote
            | Kind::Endnote
            | Kind::Frame
            | Kind::TextBox => return None,
            _ => node = node.parent()?,
        }
    }
}

impl BodyEdits {
    pub(in crate::body::edit) fn changed_input(&mut self, node: Node<'_>) {
        if let Some(cell) = owner(node) {
            self.sequence += 1;
            self.inputs.insert(cell.id(), self.sequence);
        }
    }

    pub(in crate::body::edit) fn refresh_results(&mut self, body: Body<'_>) -> Result<()> {
        if self.inputs.is_empty() {
            return Ok(());
        }
        // An edit of a paragraph or run supersedes the owning cell's scalar.
        for id in self.inputs.keys() {
            let cell = body.node(*id).expect("indexed cell");
            if cell.has_cell_value()
                && !self
                    .nodes
                    .get(&id.0)
                    .is_some_and(|e| e.text.is_some() || e.cell_value.is_some())
            {
                self.nodes.entry(id.0).or_default().cell_label = true;
            }
        }
        if !body.content().contains(":formula")
            && !self
                .nodes
                .values()
                .any(|e| e.cell_value.as_ref().is_some_and(|v| v.formula.is_some()))
        {
            return Ok(());
        }
        let grid = Grid::of(body);
        let mut readers = Readers::default();
        let mut stale = HashSet::new();
        let mut pending = Vec::new();
        for cell in body.nodes().filter(|c| c.kind() == Kind::Cell) {
            let id = cell.id();
            let edit = self.nodes.get(&id.0);
            let expression = if let Some(value) = edit.and_then(|e| e.cell_value.as_ref()) {
                value.formula.as_deref().map(std::borrow::Cow::Borrowed)
            } else if self.inputs.contains_key(&id) {
                None
            } else {
                cell.raw_attribute(Ns::Table, "formula")
            };
            let Some(expr) = expression else {
                continue;
            };
            let Some(at) = grid.address(id) else {
                continue;
            };

            for token in expr.split('<').skip(1) {
                if let Some((reference, _)) = token.split_once('>')
                    && let Some(area) = grid.area(at.table, reference)
                {
                    if grid.cell(area.first).is_some() && grid.cell(area.last).is_some() {
                        readers.add(area, id);
                    }
                }
            }
        }
        let mut edits = self
            .inputs
            .iter()
            .map(|(&id, &order)| (order, id))
            .collect::<Vec<_>>();
        edits.sort_unstable();
        // Newer assignments of both expression and result supersede changes
        // to their inputs earlier in the batch. Visit newest changes first.
        while let Some((order, id)) = edits.pop() {
            pending.push(id);
            while let Some(id) = pending.pop() {
                if let Some(at) = grid.address(id) {
                    readers.visit(at, &mut |next| {
                        if self.inputs.get(&next).copied().unwrap_or(0) < order
                            && stale.insert(next)
                        {
                            pending.push(next);
                        }
                    });
                }
            }
        }
        for id in stale {
            let cell = body.node(id).expect("indexed formula");
            if std::iter::successors(cell.parent(), |n| n.parent()).any(|p| {
                self.nodes
                    .get(&p.id().0)
                    .is_some_and(|e| e.replacement.is_some())
            }) {
                continue;
            }
            let edit = self.edit_mut(id);
            edit.kept = crate::body::kept::plan(cell)?;
            edit.text = Some(String::new());
            edit.stale = true;
        }
        Ok(())
    }
}
