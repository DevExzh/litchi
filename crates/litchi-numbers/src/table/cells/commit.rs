use super::{Change, Commit, Edit, Error, Plan, Refusal, StagingUsage};

impl Edit<'_> {
    /// Validate and atomically publish the final batch.
    pub fn commit(mut self) -> Result<Commit, Error> {
        self.changes.sort_unstable_by_key(Change::position);
        if let Some(position) = self.changes.windows(2).find_map(|pair| {
            (pair[0].position() == pair[1].position()).then_some(pair[0].position())
        }) {
            return Err(Error::Refused(Refusal::DuplicatePosition { position }));
        }
        (self.commit)(Plan {
            source: self.source,
            path: self.path,
            dimensions: self.dimensions,
            staging_usage: StagingUsage {
                change_capacity: self.changes.capacity(),
                allocation_events: self.change_allocation_events,
                formula_nodes: self.formula_nodes,
            },
            changes: self.changes,
            owned_bytes: self.owned_bytes,
        })
    }
}
