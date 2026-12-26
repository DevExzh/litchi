//! Media part relationships for PresentationML audio and video pictures.

use super::{MediaKind, PartDraft, Writer, file_name, rt};

impl Writer<'_> {
    pub(super) fn media_rel(
        &mut self,
        payload: &crate::authoring::OpaquePayload,
        kind: MediaKind,
        part: &mut PartDraft,
    ) -> String {
        let rel_type = match kind {
            MediaKind::Audio => rt::AUDIO,
            MediaKind::Video => rt::VIDEO,
        };
        if payload.bytes.is_empty() {
            if let Some(target) = &payload.target {
                return part.relate(rel_type, target.clone(), true);
            }
        }
        let extension = payload
            .content_type
            .rsplit_once('/')
            .map(|(_, value)| match value {
                "mpeg" => "mp3",
                "mp4" => "mp4",
                "x-ms-wma" => "wma",
                "x-ms-wmv" => "wmv",
                "quicktime" => "mov",
                "avi" => "avi",
                "wav" => "wav",
                value => value,
            })
            .unwrap_or("bin");
        let name = format!("/ppt/media/media{}.{}", self.next_media, extension);
        self.next_media += 1;
        self.media_parts.push((
            name.clone(),
            payload.content_type.clone(),
            payload.bytes.clone(),
        ));
        part.relate(rel_type, format!("../media/{}", file_name(&name)), false)
    }
}
