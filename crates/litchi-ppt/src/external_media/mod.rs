//! Typed, inert `PowerPoint` external-media metadata.
//!
//! The model is kept separate from the record codec so callers work with
//! contextual media objects while the binary layer remains strict and
//! lossless.  Paths are metadata only: this module never resolves or opens
//! them.

mod codec;
pub(crate) use codec::MAX_EXTERNAL_MEDIA_OBJECTS;
mod edit;
mod model;
pub(crate) mod playback;
pub use playback::{Settings, Source};
mod package;
#[cfg_attr(
    not(test),
    expect(
        dead_code,
        reason = "the record-level owner behind the package-level Edit; its full surface stays exercised by the unit tests"
    )
)]
mod transaction;
mod validation;

#[cfg(test)]
mod tests;

pub use edit::Edit;
pub use model::{
    CdAudio, CdTime, Collection, EmbeddedWav, Limits, LinkedAudio, LinkedAudioKind, Media, Movie,
    MovieKind, Object, Playback, UnknownRecord, Video,
};
pub use transaction::{Change, Revision, Snapshot};

crate::scoped::family!("external-media");
