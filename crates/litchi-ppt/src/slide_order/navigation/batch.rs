//! Cross-item slide link checks for the unified atomic batch owner.
use super::{Change, Navigation, Position, Refusal};
use crate::package::edit::{Commit, Edit, Error, Result};
use std::collections::HashMap;

/// Deferred slide destinations in a batch. Only the final presentation
/// determines which sources survive. Best-effort edits commit separately.
#[derive(Debug, Default)]
#[must_use]
pub struct SlideRemovals {
    pub(super) links: HashMap<u32, (usize, Position)>,
    pub(in crate::slide_order) follow: bool,
    // Share the existing snapshot for each deletion that needs a check.
    // A later move or deletion can change the owner's position.
    sources: HashMap<usize, crate::Package>,
}

impl SlideRemovals {
    /// Generate a provisional step for the batch. The caller must check
    /// the final presentation before exposing any step.
    pub fn stage(&mut self, edit: Edit, item: usize) -> Result<Commit> {
        let source = edit.source().clone();
        let before = self.links.len();
        let commit = edit.commit_with(Some((self, item)), crate::slide_order::Transaction::commit);
        if self.links.len() > before {
            if commit.is_ok() && !self.follow {
                self.sources.insert(item, source);
            } else if commit.is_err() {
                self.links.retain(|_, (index, _)| *index != item);
            }
        }
        commit
    }

    pub(in crate::slide_order) fn defer(&mut self, navigation: &mut Navigation, item: usize) {
        navigation.links.retain(|&id, change| match change {
            Change::Removed(position, ordinal_id) => {
                self.links.entry(id).or_insert((item, *position));
                // Bind a live ordinal to the old ID while the deletion is
                // provisional. Its former position can already mean another
                // slide when the next item retargets or clears the link.
                if let Some(id) = *ordinal_id {
                    *change = Change::Moved(id, position.get() + 1);
                    true
                } else {
                    false
                }
            },
            Change::Moved(..) | Change::Reactivated(_) => true,
        });
    }

    /// Is this click missing its destination because of a deletion in this batch?
    #[doc(hidden)]
    pub fn pending(&self, id: u32) -> bool {
        self.links.contains_key(&id)
    }

    /// Whether any deleted slide was a possible link target.
    pub fn is_empty(&self) -> bool {
        self.links.is_empty()
    }

    /// Link numbering restarts when the last external object leaves.
    /// No pending link belongs to a subsequently created object list.
    pub fn advance(&mut self, view: &crate::Presentation) -> Result<()> {
        if !view
            .live_document_ref()?
            .children
            .iter()
            .any(|r| r.record_type == crate::RecordType::ExObjList)
        {
            self.links.clear();
            self.sources.clear();
        }
        Ok(())
    }

    /// Validate the final set of live actions, attributing a refusal to the
    /// first deletion whose destination is still needed.
    pub fn check(self, view: &crate::Presentation) -> std::result::Result<(), (usize, Error)> {
        if self.follow {
            return Ok(());
        }
        let Some(first) = self.links.values().map(|v| v.0).min() else {
            return Ok(());
        };
        let mut navigation = Navigation::default();
        for (&id, &(_, position)) in &self.links {
            navigation.links.insert(id, Change::Removed(position, None));
        }
        let live = super::super::objects::surviving_actions(view, navigation)
            .map_err(|e| (first, e.into()))?;
        let blocked = self
            .links
            .into_iter()
            .filter_map(|(id, (item, pos))| {
                let owner = live.owners.get(&id)?;
                live.links
                    .contains_key(&id)
                    .then_some((item, id, pos, *owner))
            })
            .min_by_key(|&(item, id, ..)| (item, id));
        if let Some((item, id, destination, owner)) = blocked {
            let source = self.sources[&item]
                .presentation()
                .map_err(|e| (item, e.into()))?
                .slide_directory()
                .entries()
                .iter()
                .position(|s| s.persist_id() == owner)
                .map(Position::new);
            let reason = Refusal::SlideLink {
                destination,
                source,
                id,
            };
            return Err((item, crate::slide_order::Error::Refused(reason).into()));
        }
        Ok(())
    }
}
