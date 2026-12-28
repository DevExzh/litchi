//! Embedded sounds and their interaction references in the live presentation.

use super::Presentation;
use crate::consts::RecordType;
use crate::package::{Error, Result};
use crate::sound_collection::Collection;

impl Presentation {
    /// Read the embedded sound collection, checking record structure and audio signatures.
    /// The raw data remains readable when a WAV declares an incorrect size.
    ///
    /// Sound bytes remain borrowed and inert. This method never decodes audio,
    /// invokes a codec, plays media, or resolves an external resource.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn embedded_sounds(&self) -> Result<Option<Collection<'_>>> {
        self.sound_record()?.map(Collection::parse).transpose()
    }

    /// List embedded sounds even when an individual audio container is damaged.
    ///
    /// Each sound retains its name, identifier and original bytes.
    /// Use [`Self::embedded_sounds`] to require recognized audio signatures.
    ///
    /// # Errors
    ///
    /// Returns an error for malformed records, ambiguous identifiers or exceeded limits.
    pub fn sound_inventory(&self) -> Result<Option<Collection<'_>>> {
        self.sound_record()?.map(Collection::inventory).transpose()
    }

    fn sound_record(&self) -> Result<Option<&crate::Record>> {
        let document = self.live_document_ref()?;
        let mut collections = document
            .children
            .iter()
            .filter(|record| record.record_type == RecordType::SoundCollection);
        let Some(collection) = collections.next() else {
            return Ok(None);
        };
        if collections.next().is_some() {
            return Err(Error::Corrupted(
                "PowerPoint document has multiple SoundCollection containers".to_string(),
            ));
        }
        Ok(Some(collection))
    }

    /// Validate every shape, text-range, and outline-text sound reference.
    ///
    /// This performs no audio decoding or playback. Null references are valid;
    /// every non-null reference must resolve in the document `SoundCollection`.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn validate_interaction_sound_references(&self) -> Result<()> {
        let sounds = self.embedded_sounds()?;
        let validate = |interaction: &crate::Interaction| -> Result<()> {
            if interaction.sound_id == 0 {
                return Ok(());
            }
            let sound_collection = sounds.as_ref().ok_or_else(|| {
                Error::Corrupted(
                    "interaction references a sound but the document has no SoundCollection"
                        .to_string(),
                )
            })?;
            interaction.validate_sound_collection(sound_collection)
        };

        for slide in self.slides()? {
            for entry in slide.shape_interactions()? {
                for interaction in &entry.interactions {
                    validate(interaction)?;
                }
            }
            for entry in slide.shape_text_interactions()? {
                for interaction in &entry.interactions {
                    validate(&interaction.interaction)?;
                }
            }
            for body in slide.outline_text_interactions() {
                for interaction in &body.interactions {
                    validate(&interaction.interaction)?;
                }
            }
        }
        Ok(())
    }
}
