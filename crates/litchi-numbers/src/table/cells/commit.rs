use super::{At, Change, Commit, Edit, Error, Plan, Refusal, StagingUsage};

impl Edit<'_> {
    /// Validate and atomically publish the final batch.
    pub fn commit(self) -> Result<Commit, Error> {
        self.commit_replacements(&[])
    }

    /// Publish a batch of literal text replacements. For a rich cell, pass its
    /// ordered UTF-16 match ranges so the original styles survive in the gaps.
    /// An empty list uses ordinary whole-cell assignment.
    ///
    /// # Errors
    ///
    /// As for [`Self::commit`]. Refuses inconsistent offsets or a match in a
    /// smart field.
    pub fn commit_replacements(
        mut self,
        matches: &[(At, Vec<std::ops::Range<usize>>)],
    ) -> Result<Commit, Error> {
        self.changes.sort_unstable_by_key(Change::position);
        if let Some(position) = self.changes.windows(2).find_map(|pair| {
            (pair[0].position() == pair[1].position()).then_some(pair[0].position())
        }) {
            return Err(Error::Refused(Refusal::DuplicatePosition { position }));
        }
        (self.commit)(
            Plan {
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
            },
            matches,
        )
    }
}
