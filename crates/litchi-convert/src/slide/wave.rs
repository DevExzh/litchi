//! WAV container and sample validation for both presentation converters.

use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};

pub(super) struct Wave {
    pub duration_ms: u32,
    known: bool,
}

impl Wave {
    pub(super) fn report(
        &self,
        name: &str,
        location: Location,
        recorder: &mut Recorder<'_>,
    ) -> Result<()> {
        if !self.known {
            recorder.degraded(
                Category::Media,
                location,
                Reason::UnmappedSourceItem {
                    name: format!("{name} (unverified WAV encoding)"),
                },
            )?;
        }
        Ok(())
    }
}

pub(super) fn inspect(bytes: &[u8]) -> Option<Wave> {
    let (duration_ms, known) = litchi_ppt::sound_collection::inspect_wave(bytes)?;
    Some(Wave { duration_ms, known })
}
