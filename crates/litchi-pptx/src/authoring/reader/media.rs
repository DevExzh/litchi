//! Resolve the media graph once per slide, including repeated part references.

use super::{HashMap, OpaquePayload, OpcPackage, PackURI};
use crate::authoring::MediaKind;
use crate::media_parts::{Kind, Picture, package};

#[derive(Default)]
pub(super) struct SlideMedia {
    owner: Option<PackURI>,
    pictures: HashMap<u32, Picture>,
}

impl SlideMedia {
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
        Some(OpaquePayload {
            content_type: resource.content_type,
            bytes: resource.data.as_slice().to_vec(),
            media_kind: Some(match picture.kind {
                Kind::Audio => MediaKind::Audio,
                Kind::Video => MediaKind::Video,
            }),
            target: Some(resource.part_name),
        })
    }
}
