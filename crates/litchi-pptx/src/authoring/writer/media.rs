//! Media part relationships for PresentationML audio and video pictures.

use super::{MediaKind, PartDraft, Writer, file_name, rt};
use crate::media_parts::{MEDIA_EXTENSION_URI, P14};

impl Writer<'_> {
    pub(super) fn media_xml(
        &mut self,
        payload: &crate::authoring::OpaquePayload,
        kind: MediaKind,
        part: &mut PartDraft,
    ) -> String {
        let (tag, rel_type) = match kind {
            MediaKind::Audio => ("audioFile", rt::AUDIO),
            MediaKind::Video => ("videoFile", rt::VIDEO),
        };
        if payload.bytes.is_empty()
            && let Some(target) = &payload.target
            && !target.starts_with("/ppt/media/")
        {
            let id = part.relate(rel_type, target.clone(), true);
            return format!(r#"<a:{tag} r:link="{id}"/>"#);
        }
        let shared = payload.target.as_ref().filter(|name| {
            payload.bytes.is_empty()
                && (self.shared.contains_key(*name) || self.waves.contains_key(*name))
        });
        let wave = kind == MediaKind::Audio
            && (shared.is_some() || !payload.bytes.is_empty())
            && matches!(payload.content_type.as_str(), "audio/wav" | "audio/x-wav");
        let target = self.media_target(payload, shared);
        let id = part.relate(rel_type, &target, false);
        if !wave {
            return format!(r#"<a:{tag} r:link="{id}"/>"#);
        }
        // Without the Office embed relationship PowerPoint opens the picture
        // but discards the sound when it saves the presentation.
        let embed = part.relate(rt::MEDIA, target, false);
        format!(
            r#"<a:audioFile r:link="{id}"/><p:extLst><p:ext uri="{MEDIA_EXTENSION_URI}"><p14:media xmlns:p14="{P14}" r:embed="{embed}"/></p:ext></p:extLst>"#
        )
    }

    fn media_target(
        &mut self,
        payload: &crate::authoring::OpaquePayload,
        shared: Option<&String>,
    ) -> String {
        let bytes = if let Some(key) = shared {
            if let Some(&index) = self.waves.get(key) {
                return format!("../media/{}", file_name(&self.media_parts[index].0));
            }
            self.waves.insert(key.clone(), self.media_parts.len());
            self.shared
                .remove(key)
                .map(|d| d.try_into_vec().unwrap_or_else(|d| d.to_vec()))
                .unwrap_or_default()
        } else {
            payload.bytes.clone()
        };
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
                "wav" | "x-wav" => "wav",
                value => value,
            })
            .unwrap_or("bin");
        let name = format!("/ppt/media/media{}.{}", self.next_media, extension);
        self.next_media += 1;
        self.media_parts
            .push((name.clone(), payload.content_type.clone(), bytes));
        format!("../media/{}", file_name(&name))
    }
}
