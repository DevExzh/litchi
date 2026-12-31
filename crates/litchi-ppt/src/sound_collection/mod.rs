//! Strict, inert `PowerPoint` embedded sound-collection support.
//!
//! The semantic model is kept separate from the MS-PPT record codec. Sound
//! bytes are borrowed from the presentation and are never decoded, played,
//! fetched, or otherwise activated by this owner.

mod codec;
mod model;
mod wave;

#[doc(hidden)]
pub use wave::inspect_wave;

#[cfg(test)]
mod tests;

pub(crate) use codec::audio_extension;
#[doc(hidden)]
pub use codec::wave_chunks;
pub use codec::{MAX_AGGREGATE_SOUND_BYTES, MAX_SOUND_BYTES};
pub use model::{BuiltinId, Collection, Sound};
