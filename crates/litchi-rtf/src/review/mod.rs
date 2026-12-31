//! Comments, notes, permissions, protection, and tracked revisions.

pub(crate) mod annotation;
pub(crate) mod bookmark;
pub(crate) mod changes;
mod unlisted;
pub use changes::TrackedChange;
pub use unlisted::{ChangePlace, UnlistedChange};
pub(crate) mod deletions;
pub(crate) mod editable_region;
pub(crate) mod move_bookmark;
pub(crate) mod note_options;
pub(crate) mod note_separator;
pub(crate) mod protection_range;
pub(crate) mod protection_user;
pub(crate) mod review_display;
pub(crate) mod revision_save;

pub use crate::section::Note;
pub use annotation::{
    Annotation, AnnotationType as AnnotationKind, MAX_REVISION_AUTHOR_TEXT_TOTAL_BYTES,
    MAX_REVISION_AUTHORS, Revision, RevisionAuthor, RevisionType as RevisionKind,
};
pub use deletions::{DeletedRun, DeletionStory};
pub use move_bookmark::{MoveBookmark, MoveBookmarkKind};
