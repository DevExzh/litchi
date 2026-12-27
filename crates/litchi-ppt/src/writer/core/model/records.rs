//! Typed record and snapshot planning for the PPT writer model.

use super::{Builder, SerializedHeaderFooters, WriteError};
#[cfg(feature = "encryption")]
use crate::encryption::{EncryptionEntropy, WriterEncryptionMaterial, prepare_writer_encryption};
use crate::header_footer::{
    HeaderFooter, HeaderFooterParent, HeaderFooterParentOrdinal, HeaderFooterScope,
};
use crate::modify_password::validate_value as validate_modify_password;
use crate::writer::chart::{ChartPlan, OlePlan};
use crate::writer::persist::PersistPtrBuilder;
use crate::writer::records::{RecordBuilder, record_type};

impl Builder {
    /// Remember the current drawing order before registering a shared sound.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown slide.
    pub fn media_position(&self, slide: usize) -> Result<crate::writer::MediaPosition, WriteError> {
        let s = self
            .slides
            .get(slide)
            .ok_or_else(|| WriteError::InvalidData("missing media slide".into()))?;
        Ok(crate::writer::MediaPosition([
            s.shapes.len(),
            s.tables.len(),
            s.charts.len(),
            s.ole_objects.len(),
            s.groups.len(),
        ]))
    }

    /// Place the last media frame at the captured drawing position with its poster and visibility.
    ///
    /// # Errors
    ///
    /// The frame and its picture must already be registered.
    pub fn place_last_media(
        &mut self,
        slide: usize,
        position: crate::writer::MediaPosition,
        preview: Option<crate::writer::PictureId>,
        hidden: bool,
    ) -> Result<(), WriteError> {
        let end = self.media_position(slide)?;
        if preview.is_some_and(|picture| u32::from(picture) as usize > self.blip_store.len())
            || position.0.iter().zip(end.0).any(|(a, b)| *a > b)
        {
            return Err(WriteError::InvalidData(
                "unknown media poster or position".into(),
            ));
        }
        let frame = self.slides[slide]
            .media_objects
            .last_mut()
            .ok_or_else(|| WriteError::InvalidData("missing media frame".into()))?;
        frame.preview = preview;
        frame.hidden = hidden;
        frame.position = Some(position);
        Ok(())
    }

    pub(in crate::writer::core) fn plan_media_objects(
        slides: &[super::WritableSlide],
        hyperlink_seed: u32,
        chart_count: usize,
        ole_plans: &[OlePlan],
    ) -> Result<Vec<MediaPlan>, WriteError> {
        let mut next_id =
            hyperlink_seed.saturating_add(u32::try_from(chart_count).unwrap_or(u32::MAX));
        if let Some(plan) = ole_plans.last() {
            next_id = plan.ex_obj_id;
        }
        let mut plans = Vec::new();
        for (slide_index, slide) in slides.iter().enumerate() {
            for object_index in 0..slide.media_objects.len() {
                next_id = next_id.checked_add(1).ok_or_else(|| {
                    WriteError::InvalidData("external-object ID space exhausted".into())
                })?;
                plans.push(MediaPlan {
                    slide: slide_index,
                    object: object_index,
                    ex_obj_id: next_id,
                });
            }
        }
        Ok(plans)
    }

    #[cfg(feature = "encryption")]
    pub(in crate::writer::core) fn encryption_password(&self) -> Option<&str> {
        self.encryption
            .as_ref()
            .map(|encryption| encryption.password.as_str())
    }

    #[cfg(feature = "encryption")]
    pub(in crate::writer::core) fn take_encryption_entropy(
        &mut self,
    ) -> Result<Option<EncryptionEntropy>, WriteError> {
        let encrypted = self.encryption.as_ref().is_some();
        if encrypted {
            self.encryption_entropy
                .take()
                .map(Some)
                .ok_or(WriteError::EncryptionEntropyRequired)
        } else {
            Ok(None)
        }
    }

    pub(in crate::writer::core) fn build_modify_password_atom(
        &self,
    ) -> Result<Option<Vec<u8>>, WriteError> {
        let Some(value) = &self.modify_password else {
            return Ok(None);
        };
        validate_modify_password(value.password.as_str())
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;

        let mut atom = RecordBuilder::new(0x00, 3, record_type::CSTRING);
        let atom_data = value
            .password
            .encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>();
        atom.write_data(&atom_data);
        Ok(Some(atom.build()?))
    }

    #[cfg(feature = "encryption")]
    pub(in crate::writer::core) fn prepare_encryption(
        &self,
        entropy: Option<&EncryptionEntropy>,
    ) -> Result<Option<WriterEncryptionMaterial>, WriteError> {
        self.encryption
            .as_ref()
            .map(|value| {
                let entropy = entropy.ok_or(WriteError::EncryptionEntropyRequired)?;
                prepare_writer_encryption(value.profile, value.password.as_str(), entropy)
                    .map_err(WriteError::InvalidData)
            })
            .transpose()
    }
}

#[derive(Debug, Clone, Copy)]
pub(in crate::writer::core) struct MediaPlan {
    pub slide: usize,
    pub object: usize,
    pub ex_obj_id: u32,
}

impl MediaPlan {
    pub(in crate::writer::core) fn record(
        &self,
        slides: &[super::WritableSlide],
        sound_ids: &std::collections::HashMap<u32, u32>,
    ) -> Result<Vec<u8>, WriteError> {
        // File IDs are dense and can change when more resources are registered.
        let mut object = slides[self.slide].media_objects[self.object].object.clone();
        set_media_id(&mut object, self.ex_obj_id);
        if let crate::external_media::Object::EmbeddedWav(value) = &mut object
            && let Some(id) = value.sound_id
        {
            value.sound_id = sound_ids.get(&id).copied();
        }
        object
            .to_record_bytes()
            .map_err(|error| WriteError::InvalidData(error.to_string()))
    }
}

fn set_media_id(object: &mut crate::external_media::Object, id: u32) {
    match object {
        crate::external_media::Object::Movie(value) => value.video.media.id = id,
        crate::external_media::Object::LinkedAudio(value) => value.media.id = id,
        crate::external_media::Object::CdAudio(value) => value.media.id = id,
        crate::external_media::Object::EmbeddedWav(value) => value.media.id = id,
    }
}

impl Builder {
    pub(in crate::writer::core) fn serialize_header_footers(
        &self,
    ) -> Result<SerializedHeaderFooters, WriteError> {
        let serialize = |value: Option<&HeaderFooter>, scope| {
            value
                .map(|header_footer| {
                    let mut scoped = header_footer.clone();
                    scoped.scope = scope;
                    scoped
                        .to_record_bytes()
                        .map_err(|error| WriteError::InvalidData(error.to_string()))
                })
                .transpose()
        };
        let presentation_slides = serialize(
            self.presentation_header_footer.as_ref(),
            HeaderFooterScope::PresentationSlides,
        )?;
        let notes_and_handouts = serialize(
            self.notes_and_handouts_header_footer.as_ref(),
            HeaderFooterScope::NotesAndHandouts,
        )?;
        let main_master = serialize(
            self.main_master_header_footer.as_ref(),
            HeaderFooterScope::Local {
                parent: HeaderFooterParent::MainMaster,
                parent_ordinal: HeaderFooterParentOrdinal::new(0),
            },
        )?;
        let slides = self
            .slides
            .iter()
            .enumerate()
            .map(|(index, slide)| {
                serialize(
                    slide.header_footer.as_ref(),
                    HeaderFooterScope::Local {
                        parent: HeaderFooterParent::Slide,
                        parent_ordinal: HeaderFooterParentOrdinal::new(index),
                    },
                )
            })
            .collect::<Result<Vec<_>, _>>()?;
        Ok(SerializedHeaderFooters {
            presentation_slides,
            notes_and_handouts,
            main_master,
            slides,
        })
    }
}

impl Builder {
    /// Assign external-object and persist identifiers to every chart.
    ///
    /// Chart object identifiers continue above the hyperlink identifier seed
    /// because both share the `ExObjId` namespace ([MS-PPT] 2.10.1).
    pub(in crate::writer::core) fn plan_charts(
        &self,
        persist_builder: &mut PersistPtrBuilder,
    ) -> Result<Vec<ChartPlan>, WriteError> {
        let total: usize = self.slides.iter().map(|slide| slide.charts.len()).sum();
        if total > crate::writer::chart::MAX_CHART_OBJECTS {
            return Err(WriteError::InvalidData(format!(
                "presentation exceeds {} chart objects",
                crate::writer::chart::MAX_CHART_OBJECTS
            )));
        }
        let mut next_id = self.hyperlinks.id_seed();
        let mut plans = Vec::with_capacity(total);
        for (slide_index, slide) in self.slides.iter().enumerate() {
            for chart_index in 0..slide.charts.len() {
                next_id = next_id.checked_add(1).ok_or_else(|| {
                    WriteError::InvalidData("external-object ID space exhausted".to_string())
                })?;
                plans.push(ChartPlan {
                    slide: slide_index,
                    chart: chart_index,
                    ex_obj_id: next_id,
                    persist_id: persist_builder.allocate_id(),
                });
            }
        }
        Ok(plans)
    }

    pub(in crate::writer::core) fn plan_ole_objects(
        &self,
        persist_builder: &mut PersistPtrBuilder,
        chart_count: usize,
    ) -> Result<Vec<OlePlan>, WriteError> {
        let total: usize = self
            .slides
            .iter()
            .map(|slide| slide.ole_objects.len())
            .sum();
        let mut next_id = self.hyperlinks.id_seed();
        next_id = next_id.saturating_add(u32::try_from(chart_count).unwrap_or(u32::MAX));
        let mut plans = Vec::with_capacity(total);
        for (slide_index, slide) in self.slides.iter().enumerate() {
            for object in 0..slide.ole_objects.len() {
                next_id = next_id.checked_add(1).ok_or_else(|| {
                    WriteError::InvalidData("external-object ID space exhausted".into())
                })?;
                plans.push(OlePlan {
                    slide: slide_index,
                    object,
                    ex_obj_id: next_id,
                    persist_id: persist_builder.allocate_id(),
                });
            }
        }
        Ok(plans)
    }
}
