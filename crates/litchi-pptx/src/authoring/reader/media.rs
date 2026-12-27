//! Resolve the media graph once per slide, including repeated part references.

use super::{HashMap, OpaquePayload, OpcPackage, PackURI};
use crate::authoring::MediaKind;
use crate::media_parts::{Data, Kind, Picture, package};

/// Read the selected slide content with a separate table of embedded audio and video.
///
/// Each media payload names its table entry in [`OpaquePayload::target`] and
/// has empty `bytes`. This avoids a copy per frame when a part is reused.
/// Use [`super::read_slide_content`] for a self-contained deck to write back.
///
/// # Errors
///
/// Returns an error when the presentation part cannot be read.
pub fn read_slide_content_with_media(
    package: &crate::Package,
) -> crate::Result<(crate::authoring::Deck, HashMap<String, Data>)> {
    let mut shared = HashMap::new();
    let deck = super::read_deck(package, true, Some(&mut shared))?;
    Ok((deck, shared))
}

#[derive(Default)]
pub(super) struct SlideMedia<'a> {
    pub(super) shared: Option<&'a mut HashMap<String, Data>>,
    pub(super) owner: Option<PackURI>,
    pub(super) pictures: HashMap<u32, Picture>,
}

impl SlideMedia<'_> {
    pub(super) fn payload(
        &mut self,
        opc: &OpcPackage,
        owner: &PackURI,
        shape_id: u32,
    ) -> Option<OpaquePayload> {
        if self.owner.as_ref() != Some(owner) {
            self.owner = Some(owner.clone());
            self.pictures.clear();
            let list = package::for_authoring(opc, owner).ok()?;
            self.pictures
                .extend(list.pictures.into_iter().map(|pic| (pic.shape_id, pic)));
        }
        let picture = self.pictures.remove(&shape_id)?;
        let resource = picture.resource?;
        let bytes = if let Some(shared) = &mut self.shared {
            shared
                .entry(resource.part_name.clone())
                .or_insert(resource.data);
            Vec::new()
        } else {
            resource.data.as_slice().to_vec()
        };
        Some(OpaquePayload {
            content_type: resource.content_type,
            bytes,
            media_kind: Some(match picture.kind {
                Kind::Audio => MediaKind::Audio,
                Kind::Video => MediaKind::Video,
            }),
            target: Some(resource.part_name),
        })
    }
}
