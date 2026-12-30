//! Review information attached to text and to structures outside runs.

use super::{Aspect, CommentDate, Context, Node, Reader, Revision, RevisionKind, parse_date};

impl Context<'_> {
    pub(super) fn deleted(self) -> bool {
        self.revision
            .is_some_and(|r| r.kind == RevisionKind::Deleted)
    }
}

pub(super) fn revision(node: Node<'_>) -> Option<Revision> {
    let kind = match node.name() {
        "del" | "moveFrom" => RevisionKind::Deleted,
        "ins" | "moveTo" => RevisionKind::Inserted,
        _ => return None,
    };
    let date = node.attr("date").and_then(|value| {
        // Word displays an explicit offset as the corresponding UTC clock.
        let Some(t) = litchi_core::metadata::Timestamp::parse_exact(value) else {
            return parse_date(value);
        };
        let t = t.clock();
        Some(CommentDate {
            year: t.year.try_into().ok()?,
            month: t.month as u8,
            day: t.day as u8,
            hour: t.hour as u8,
            minute: t.minute as u8,
        })
    });
    Some(Revision {
        kind,
        author: node.attr("author").unwrap_or_default().to_owned(),
        date,
    })
}

impl Reader<'_, '_> {
    /// A break inserted and then deleted disappears under either decision.
    /// The model can only preserve one owner, so join its neighbours now.
    pub(super) fn paragraph_mark(&self, props: Option<Node<'_>>) -> (Option<Revision>, bool) {
        let Some(props) = props else {
            return (None, false);
        };
        let mut changes = props.elements().filter_map(revision);
        let first = changes.next();
        if let Some(owner) = &first
            && changes.any(|change| change.kind != owner.kind)
        {
            self.overlapping_edits();
            return (None, true);
        }
        (first, false)
    }

    pub(super) fn overlapping_edits(&self) {
        self.ids
            .unread
            .note(Aspect::TrackedChanges, "insertions subsequently deleted");
    }

    pub(super) fn removed(&self, node: Node<'_>) -> bool {
        let removed = match node.name() {
            "tr" => node.child("trPr").and_then(|p| p.child("del")).is_some(),
            "tc" => node
                .child("tcPr")
                .and_then(|p| p.child("cellDel"))
                .is_some(),
            "del" | "moveFrom" | "delText" | "delInstrText" => true,
            _ => false,
        };
        if removed {
            self.accepted_deletion();
        }
        removed
    }

    pub(super) fn accepted_deletion(&self) {
        self.ids.unread.note(
            Aspect::TrackedChanges,
            "tracked deletions omitted from structures and embedded content",
        );
    }
}
