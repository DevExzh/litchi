//! Flatten each sibling list in visible order. Close groups from the right
//! and inside out, so a completed subtree takes exactly one member slot.
use super::{ElementKind, Object, ObjectKind, Out, Props, is_connector, put};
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
    pub(super) fn new(scene: &Scene, xml: &str, objects: &'a [Object], fallback: bool) -> Self {
        let mut stack = Self::default();
        if fallback {
            // The required list uses source positions, boxes before lines.
            // Group members may follow as a separate, optional block.
            for line in [false, true] {
                for o in objects {
                    if is_connector(o) == line
                        && (o.kind() != ObjectKind::Group
                            || o.children().len() < 2
                            || !scene.can_recreate_group(xml, o))
                    {
                        stack.leaves.push((o, false));
                    }
                }
            }
        }
        stack.visit(scene, xml, objects, 0, fallback);
        stack
    }

    fn visit(
        &mut self,
        scene: &Scene,
        xml: &str,
        siblings: &'a [Object],
        depth: usize,
        fallback: bool,
    ) {
        for i in effective(&mut siblings.iter(), &[]) {
            let object = &siblings[i];
            if fallback && object.kind() != ObjectKind::Group {
                continue;
            }
            if object.kind() == ObjectKind::Group
                && object.children().len() >= 2
                && scene.can_recreate_group(xml, object)
            {
                if depth == self.levels.len() {
                    self.levels.push(Vec::new());
                }
                let start = self.leaves.len();
                self.visit(scene, xml, object.children(), depth + 1, false);
                self.levels[depth].push(Group {
                    object,
                    leaves: start..self.leaves.len(),
                });
            } else if !fallback {
                self.leaves.push((object, depth > 0));
            }
        }
    }

    // Reserve a command for every closing wrapper. Only entire optional
    // subtrees may leave the list, before any positions have been assigned.
    pub(super) fn fit_groups(&mut self, room: usize) -> bool {
        let mut groups: usize = self.levels.iter().map(Vec::len).sum();
        let mut omitted = false;
        while groups > 0 && self.leaves.len() + groups > room {
            let start = self.levels[0].last().expect("outer group").leaves.start;
            self.leaves.truncate(start);
            for level in &mut self.levels {
                while level
                    .last()
                    .is_some_and(|group| group.leaves.start >= start)
                {
                    level.pop();
                    groups -= 1;
                }
            }
            omitted = true;
        }
        omitted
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
        effective(&mut emitted, &[]).into_iter().eq(0..count)
    }

    pub(super) fn group_labels(
        &self,
        content: &mut super::content::Content,
        path: &str,
        base: bool,
    ) -> bool {
        let mut lost = false;
        for (depth, level) in self.levels.iter().enumerate() {
            for (i, group) in level.iter().enumerate() {
                if group.object.title().is_some() || group.object.description().is_some() {
                    lost |=
                        base || depth != 0 || !content.labels(path, "group", i + 1, group.object);
                }
            }
        }
        lost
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
