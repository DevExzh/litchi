//! Admission for a dump replayed as one atomic batch. A command occupies
//! one slot, but commands sharing a native edit retain just one pair of
//! endpoints and one patch. Admission of a group is all or nothing.
use crate::transaction::SemanticLimits;

#[derive(Clone, Copy, Default)]
pub(super) struct Xml {
    pub bytes: usize,
    pub attributes: usize,
    pub events: usize,
}

impl Xml {
    pub(super) const fn new(bytes: usize, attributes: usize, events: usize) -> Self {
        Self {
            bytes,
            attributes,
            events,
        }
    }

    pub(super) fn fits(self, max: Self) -> bool {
        self.bytes <= max.bytes && self.attributes <= max.attributes && self.events <= max.events
    }
}

impl std::ops::Add for Xml {
    type Output = Self;
    fn add(self, rhs: Self) -> Self {
        Self::new(
            self.bytes.saturating_add(rhs.bytes),
            self.attributes.saturating_add(rhs.attributes),
            self.events.saturating_add(rhs.events),
        )
    }
}

#[derive(Clone, Copy, Default)]
pub(super) struct Cost {
    pub commands: usize,
    pub history: usize,
    pub patch: usize,
    pub staged: usize,
    pub targets: usize,
    pub xml: Xml,
}

pub(super) struct Budget {
    pub slots: usize,
    pub(super) room: usize,
    limits: SemanticLimits,
    pub part_limit: Xml,
}

impl Budget {
    pub(super) fn new(part_limit: Xml) -> Self {
        let limits = SemanticLimits::default();
        Self {
            slots: limits.max_operations(),
            room: limits.max_snapshot_bytes(),
            limits,
            part_limit,
        }
    }

    // Already scheduled commands have first claim on the replay budget.
    pub(super) fn reserve(&mut self, cost: Cost) {
        self.slots = self.slots.saturating_sub(cost.commands);
        self.room = self
            .room
            .saturating_sub(cost.history.saturating_add(cost.patch));
    }

    pub(super) fn admits(&self, part: Xml, cost: Cost) -> bool {
        cost.commands <= self.slots
            && cost.history.saturating_add(cost.patch) <= self.room
            && cost.staged <= self.limits.max_staged_bytes()
            && cost.targets <= self.limits.max_expanded_targets()
            && (part + cost.xml).fits(self.part_limit)
    }

    pub(super) fn take(&mut self, part: &mut Xml, cost: Cost) -> bool {
        if !self.admits(*part, cost) {
            return false;
        }
        self.reserve(cost);
        *part = *part + cost.xml;
        true
    }
}
