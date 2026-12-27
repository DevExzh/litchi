//! Flatten each sibling list in visible order. Close groups from the right
//! and inside out, so a completed subtree takes exactly one member slot.
use super::{ElementKind, Layer, Object, ObjectKind, Out, Props, put};
use crate::format::odp::write::effective;
use litchi_odp::scene::Scene;
use std::ops::Range;

struct Group<'a> {
    object: &'a Object,
    leaves: Range<usize>,
}

#[derive(Default)]
pub(super) struct Stack<'a> {
    pub(super) leaves: Vec<(&'a Object, bool)>,
    levels: Vec<Vec<Group<'a>>>,
}

impl<'a> Stack<'a> {
    pub(super) fn new(scene: &Scene, xml: &str, objects: &'a [Object], layer: Layer) -> Self {
        let mut stack = Self::default();
        stack.visit(scene, xml, objects, 0, layer);
        stack
    }

    fn visit(
        &mut self,
        scene: &Scene,
        xml: &str,
        siblings: &'a [Object],
        depth: usize,
        layer: Layer,
    ) {
        for i in effective(&mut siblings.iter(), None) {
            let object = &siblings[i];
            if layer == Layer::Groups
                && object.kind() == ObjectKind::Group
                && object.children().len() >= 2
                && scene.can_ungroup(xml, object)
            {
                if depth == self.levels.len() {
                    self.levels.push(Vec::new());
                }
                let start = self.leaves.len();
                self.visit(scene, xml, object.children(), depth + 1, layer);
                self.levels[depth].push(Group {
                    object,
                    leaves: start..self.leaves.len(),
                });
            } else {
                self.leaves.push((object, depth > 0));
            }
        }
    }

    // A missing drawing can turn an in-order sparse list into one
    // that Impress would sort again. Keep XML order alone in that case.
    pub(super) fn keep_indices(&self, prefix: &[usize]) -> bool {
        if !self.levels.is_empty() {
            return false;
        }
        let count = prefix[self.leaves.len()];
        if count == self.leaves.len() {
            return true;
        }
        let mut emitted = self
            .leaves
            .iter()
            .enumerate()
            .filter_map(|(i, &(object, _))| (prefix[i] != prefix[i + 1]).then_some(object));
        effective(&mut emitted, None).into_iter().eq(0..count)
    }

    pub(super) fn close(self, path: &str, prefix: &[usize], out: &mut Out, limit: usize) -> bool {
        if self.levels.is_empty() {
            return false;
        }
        let mut omitted = false;
        let mut positions = prefix.to_vec();
        // Within a depth the member blocks are disjoint. Collect them
        // left to right, accounting for the slots each will free at the
        // next depth, then issue the commands right to left in one run.
        for level in self.levels.into_iter().rev() {
            let base = out.items.len();
            let mut removed = 0;
            let mut cursor = 0;
            for Group { object, leaves } in level {
                if out.items.len() > limit {
                    break;
                }
                if prefix[leaves.end] - prefix[leaves.start] != leaves.len() {
                    omitted = true;
                    continue;
                }
                let start = positions[leaves.start];
                for value in &mut positions[cursor..=leaves.start] {
                    *value -= removed;
                }
                cursor = leaves.end;
                removed += object.children().len() - 1;
                let mut members = (start + 1).to_string();
                for member in start + 2..=start + object.children().len() {
                    use std::fmt::Write as _;
                    let _ = write!(members, ",{member}");
                }
                let mut props = Props::new();
                put(&mut props, "shapes", members.into());
                if let Some(name) = object.name().filter(|n| !n.is_empty()) {
                    put(&mut props, "name", name.to_owned().into());
                }
                out.add(path, ElementKind::Group, props);
            }
            out.items[base..].reverse();
            for value in &mut positions[cursor..] {
                *value -= removed;
            }
        }
        omitted
    }
}
