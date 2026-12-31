//! Remove only the selected tracking controls and discarded text tokens.
use super::{
    Commit, Edit, Error, Package, byte_offsets, ensure_changed_publication_allowed,
    marks::inline::delimiters, run_transport, splice_body_ranges,
};
use crate::review::{
    RevisionKind as Kind,
    changes::{Detail, Role},
};

/// How to resolve a tracked change.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ReviewAction {
    /// Keep insertions and the new formatting.
    Accept,
    /// Keep deletions and restore the saved formatting.
    Reject,
}

impl Edit {
    /// Review zero-based indices in [source order](Package::tracked_changes).
    /// Either side of a named move selects both locations.
    ///
    /// # Errors
    /// Returns an error on invalid indices, protection, overlapping changes,
    /// missing previous formatting, limit violations or a failed reparse.
    pub fn review_changes(
        mut self,
        indices: &[usize],
        action: ReviewAction,
    ) -> Result<Commit, Error> {
        if self.framed() {
            return self.edit_frame(&mut |edit| edit.review_changes(indices, action));
        }
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        let package = self.source.clone();
        ensure_changed_publication_allowed(&package)?;
        let tracking = package
            .model()
            .text_provenance()
            .tracking
            .as_deref()
            .ok_or(Error::DestinationOutOfRange("revision"))?;
        let changes = package.tracked_changes()?;
        let mut selected = vec![false; changes.len()];
        let mut moves = std::collections::HashSet::new();
        for &index in indices {
            *selected
                .get_mut(index)
                .ok_or(Error::DestinationOutOfRange("revision"))? = true;
            if let Some(tag) = changes.get(index).and_then(|r| r.move_tag()) {
                moves.insert(tag);
            }
        }
        let accept = action == ReviewAction::Accept;
        let mut count = 0;
        for (select, change) in selected.iter_mut().zip(changes) {
            *select |= change.move_tag().is_some_and(|t| moves.contains(t));
            if !*select {
                continue;
            }
            if change.overlap {
                return Err(Error::unsupported_source(
                    "review overlapping RTF revisions in Word",
                ));
            }
            if change.kind == Kind::FormatChange
                && !accept
                && !matches!(change.detail.as_deref(), Some(Detail::Previous(_)))
            {
                return Err(Error::unsupported_source(
                    "the previous RTF character formatting is missing or incomplete. Review it in Word",
                ));
            }
            count += 1;
        }
        if tracking
            .open_move
            .is_some_and(|i| selected.get(i) == Some(&true))
        {
            return Err(Error::unsupported_source(
                "the RTF move has no matching end marker. Review it in Word",
            ));
        }
        self.ensure_operation_room_for(count)?;
        let bytes = package.source_bytes().ok_or(Error::PatchConflict)?;
        let mut edits = Vec::new();
        for part in &tracking.parts {
            if selected.get(part.owner as usize) != Some(&true) {
                continue;
            }
            let change = changes
                .get(part.owner as usize)
                .ok_or(Error::PatchConflict)?;
            let mut replacement = Vec::new();
            match part.role {
                Role::Text
                    if change.kind == Kind::FormatChange
                        || (accept == matches!(change.kind, Kind::Insertion | Kind::MovedTo)) =>
                {
                    continue;
                },
                Role::Previous if !accept => {
                    let Some(Detail::Previous(old)) = change.detail.as_deref() else {
                        return Err(Error::PatchConflict);
                    };
                    replacement.clone_from(old);
                    if !replacement.is_empty() && !replacement.ends_with(b" ") {
                        replacement.push(b' ');
                    }
                    self.charge_replacement(replacement.len())?;
                },
                _ => {},
            }
            edits.push((part.bytes.clone(), replacement));
        }
        if let Some(view) = run_transport(bytes)? {
            byte_offsets(
                &view,
                &mut edits
                    .iter_mut()
                    .flat_map(|(r, _)| [&mut r.start, &mut r.end]),
            )?;
        }
        let removed: Vec<_> = edits.iter().map(|(r, _)| r.clone()).collect();
        for i in delimiters(bytes, &removed) {
            if let Some((_, data)) = edits.get_mut(i)
                && data.is_empty()
            {
                data.push(b' ');
            }
        }
        let output = splice_body_ranges(bytes, &edits, package.limits())?;
        let next = Package::from_owned_bytes_with_options(output, package.options())?;
        let remaining = changes
            .iter()
            .zip(selected)
            .filter_map(|(c, selected)| (!selected).then_some(c));
        if !remaining.eq(next.tracked_changes()?) {
            return Err(Error::unsupported_source(
                "the edit would change another RTF revision. Review these changes in Word",
            ));
        }
        Ok(Commit::new(self.source, next, count, Vec::new()))
    }
}
