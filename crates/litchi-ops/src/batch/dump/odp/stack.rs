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
    groups: Vec<Group<'a>>,
}

impl<'a> Stack<'a> {
    pub(super) fn new(scene: &Scene, xml: &str, objects: &'a [Object], layer: Layer) -> Self {
        let mut stack = Self::default();
        if layer == Layer::Groups {
            stack.visit(scene, xml, objects, false);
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

    fn visit(&mut self, scene: &Scene, xml: &str, siblings: &'a [Object], grouped: bool) {
        for i in effective(siblings, None) {
            let object = &siblings[i];
            if object.kind() == ObjectKind::Group
                && object.children().len() >= 2
                && scene.can_ungroup(xml, object)
            {
                let slot = self.groups.len();
                self.groups.push(Group {
                    object,
                    leaves: self.leaves.len()..0,
                });
                self.visit(scene, xml, object.children(), true);
                self.groups[slot].leaves.end = self.leaves.len();
            } else {
                self.leaves.push((object, grouped));
            }
        }
    }

    pub(super) fn grouped(&self) -> bool {
        !self.groups.is_empty()
    }

    pub(super) fn close(
        self,
        path: &str,
        prefix: &[usize],
        out: &mut Out,
        optional: &mut Vec<usize>,
        limit: usize,
    ) -> bool {
        let mut omitted = false;
        for Group { object, leaves } in self.groups.into_iter().rev() {
            if out.items.len() > limit {
                break;
            }
            let start = prefix[leaves.start];
            if prefix[leaves.end] - start != leaves.len() {
                omitted = true;
                continue;
            }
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
        omitted
    }
}
