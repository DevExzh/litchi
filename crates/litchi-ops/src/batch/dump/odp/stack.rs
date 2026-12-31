//! Flatten each sibling list in visible order. Close groups from the right
//! and inside out, so a completed subtree takes exactly one member slot.
use super::{ElementKind, Object, ObjectKind, Out, Props, content::Content, is_connector, put};
use crate::format::odp::write::effective;
use litchi_odp::scene::Scene;
use std::fmt::Write as _;
use std::ops::Range;

struct Group<'a> {
    object: &'a Object,
    leaves: Range<usize>,
}

pub(super) const SHAPE: usize = 0;
pub(super) const CONNECTOR: usize = 1;
pub(super) const PICTURE: usize = 2;
const GROUP: usize = 3;

#[derive(Default)]
struct Parent {
    path: String,
    depth: usize,
    counts: [usize; 4],
}

#[derive(Default)]
pub(super) struct Stack<'a> {
    pub(super) leaves: Vec<(&'a Object, usize)>,
    parents: Vec<Parent>,
    levels: Vec<Vec<Group<'a>>>,
    pub(super) wrapper: bool,
    pub(super) indexed: bool,
    pub(super) lost_labels: bool,
    extend: bool,
    fallback: bool,
}

impl<'a> Stack<'a> {
    pub(super) fn new(
        scene: &Scene,
        xml: &str,
        objects: &'a [Object],
        fallback: bool,
        extend: bool,
        path: &str,
        content: &mut Content,
    ) -> Self {
        let mut stack = Self {
            parents: vec![Parent {
                path: path.to_owned(),
                ..Parent::default()
            }],
            extend,
            fallback,
            ..Self::default()
        };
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
                        stack.leaves.push((o, 0));
                    }
                }
            }
        }
        stack.visit(scene, xml, objects, 0, content);
        stack
    }

    // Count the kind actually emitted. An unreadable inline image can
    // become a text box and a deferred connector can arrive out of order.
    pub(super) fn record(
        &mut self,
        owner: usize,
        kind: usize,
        object: &Object,
        content: &mut Content,
    ) -> usize {
        let parent = &mut self.parents[owner];
        parent.counts[kind] += 1;
        let ordinal = parent.counts[kind];
        if object.title().is_some() || object.description().is_some() {
            let name = ["shape", "connector", "picture", "group"][kind];
            self.lost_labels |= self.fallback
                || owner != 0 && !self.extend
                || parent.depth + 2 > litchi_core::selector::limits::MAX_STEPS
                || !content.labels(&parent.path, name, ordinal, object);
            content.extended |= owner != 0 && self.extend;
        }
        ordinal
    }

    pub(super) fn has_pictures(&self) -> bool {
        self.parents.iter().any(|p| p.counts[PICTURE] != 0)
    }

    fn visit(
        &mut self,
        scene: &Scene,
        xml: &str,
        siblings: &'a [Object],
        owner: usize,
        content: &mut Content,
    ) {
        let depth = self.parents[owner].depth;
        let fallback = self.fallback && depth == 0;
        for i in effective(&mut siblings.iter(), &[]) {
            let object = &siblings[i];
            self.indexed |= object.z_index().is_some();
            if fallback && object.kind() != ObjectKind::Group {
                continue;
            }
            let mut group = object.kind() == ObjectKind::Group && object.children().len() >= 2;
            if group && !scene.can_recreate_group(xml, object) {
                // The new wrapper can carry its children at their original
                // positions only when the wrapper itself has no transform.
                self.wrapper = true;
                group = self.extend && !content.skip_wrappers && object.transform().is_none();
                content.extended |= group;
            }
            if group {
                if depth == self.levels.len() {
                    self.levels.push(Vec::new());
                }
                let start = self.leaves.len();
                let ordinal = self.record(owner, GROUP, object, content);
                let path = format!("{}/group[{ordinal}]", self.parents[owner].path);
                let slot = self.parents.len();
                self.parents.push(Parent {
                    path,
                    depth: depth + 1,
                    counts: [0; 4],
                });
                self.visit(scene, xml, object.children(), slot, content);
                self.levels[depth].push(Group {
                    object,
                    leaves: start..self.leaves.len(),
                });
            } else if !fallback {
                self.leaves.push((object, owner));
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
