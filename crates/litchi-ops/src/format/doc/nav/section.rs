//! The final section is addressable both in the body and at document level.
use super::{Kind, KindSet, Node};
use crate::query::{Plan, ScopePlan, Shortcut};

#[derive(Clone, Copy, Default)]
pub(super) struct BodySection {
    pub(super) visit: bool,
    scoped: bool,
    all_sections: bool,
    emitted: bool,
}

impl BodySection {
    pub(super) fn for_plan(plan: &Plan<'_>) -> Self {
        let scoped = matches!(&plan.scope, ScopePlan::Path(path) if !path.steps().is_empty());
        let mut state = Self {
            scoped,
            ..Self::default()
        };
        for &id in &plan.top {
            let chain = &plan.chains[id as usize];
            if names_section(chain.kinds) {
                // A bare section selector always yields the canonical path.
                // Keep that spelling and order even in a union.
                state.all_sections |=
                    !scoped && chain.position.is_none() && chain.shortcut == Shortcut::KindOnly;
                state.visit |= scoped || below_body(plan, id);
            }
        }
        state.visit |= plan
            .lists
            .iter()
            .any(|&id| names_section(plan.chains[id as usize].kinds));
        state
    }

    pub(super) fn accepts(&self, node: &Node<'_>, plan: &Plan<'_>, id: u32, nested: bool) -> bool {
        if !self.visit || node.kind != Kind::Section || node.top_kind() != Some(Kind::Body) {
            return true;
        }
        // The alias can satisfy a named section step in a body scope or
        // a descendant predicate. It is never an implicit or wildcard child.
        names_section(plan.chains[id as usize].kinds)
            && (nested || self.scoped || (!self.all_sections && below_body(plan, id)))
    }

    pub(super) fn duplicate(&mut self, node: &Node<'_>) -> bool {
        if !self.visit || node.kind != Kind::Section {
            return false;
        }
        // The body is visited before the document's section list. Only a
        // successful top-level match consumes the final section.
        if node.top_kind() == Some(Kind::Body) {
            self.emitted = true;
            return false;
        }
        self.emitted
            && node
                .own_position()
                .is_some_and(|p| p.get() + 1 == node.doc.parsed().sections().len())
    }
}

fn names_section(kinds: u128) -> bool {
    KindSet::from_bits(kinds) == KindSet::of(Kind::Section)
}

fn below_body(plan: &Plan<'_>, id: u32) -> bool {
    let chain = &plan.chains[id as usize];
    if chain.len < 2 {
        return false;
    }
    let parent = plan.links[chain.first as usize + 1].compound;
    KindSet::from_bits(plan.compounds[parent as usize].kinds) == KindSet::of(Kind::Body)
}
