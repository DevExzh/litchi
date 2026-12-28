//! Declared transition attributes, independent of playback defaults and repairs.

use super::{Kind, Offset, Transition, writer};

impl Transition {
    /// Returns the speed token, omitting missing or invalid `spd` attributes.
    /// A newly constructed transition writes the medium preset by default.
    #[must_use]
    pub fn speed_token(&self) -> Option<&'static str> {
        self.speed.map(writer::speed)
    }

    /// Returns the exact custom duration unless the reader clamped it or
    /// fell back to a legacy duration after a malformed `p14:dur`.
    #[must_use]
    pub fn declared_duration(&self) -> Option<&Offset> {
        if self.repaired_duration {
            None
        } else {
            self.duration_offset()
        }
    }

    /// Returns the matching mode token for a Morph effect.
    #[must_use]
    pub fn morph_mode(&self) -> Option<&'static str> {
        match self.kind() {
            Kind::Morph(option) => Some(option.wire()),
            _ => None,
        }
    }
}
