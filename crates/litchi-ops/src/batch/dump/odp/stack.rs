//! Flatten each sibling list in visible order. Close groups from the right
//! and inside out, so a completed subtree takes exactly one member slot.
use super::{ElementKind, Layer, Object, ObjectKind, Out, Props, is_connector, put};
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
        if layer == Layer::Groups {
            stack.visit(scene, xml, objects, 0);
        } else {
            // The fallback must cost no more history than the original dump.
            for line in [false, true] {
                stack.leaves.extend(
                    objects
                        .iter()
                        .filter(|o| is_connector(o) == line)
                        .map(|o| (o, false)),
                );
            }
        }
        stack
    }

    fn visit(&mut self, scene: &Scene, xml: &str, siblings: &'a [Object], depth: usize) {
        for i in effective(siblings, None) {
            let object = &siblings[i];
            if object.kind() == ObjectKind::Group
                && object.children().len() >= 2
                && scene.can_ungroup(xml, object)
            {
                if depth == self.levels.len() {
                    self.levels.push(Vec::new());
                }
                let start = self.leaves.len();
                self.visit(scene, xml, object.children(), depth + 1);
                self.levels[depth].push(Group {
                    object,
                    leaves: start..self.leaves.len(),
                });
            } else {
                self.leaves.push((object, depth > 0));
            }
        }
    }

    pub(super) fn grouped(&self) -> bool {
        !self.levels.is_empty()
    }

    pub(super) fn close(
        self,
        path: &str,
        prefix: &[usize],
        out: &mut Out,
        optional: &mut Vec<usize>,
        limit: usize,
    ) -> bool {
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
                optional.push(out.items.len());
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
