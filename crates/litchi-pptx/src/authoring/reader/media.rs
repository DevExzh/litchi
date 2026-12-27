//! Resolve the media graph once per slide, including repeated part references.

use super::{Element, OpaquePayload, OpcPackage, PackURI};
use crate::authoring::MediaKind;
use crate::media_parts::{Data, Kind, package};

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
) -> crate::Result<(crate::authoring::Deck, crate::authoring::MediaAssets)> {
    let mut shared = crate::authoring::MediaAssets::default();
    let deck = super::read_deck(package, true, Some(&mut shared))?;
    Ok((deck, shared))
}

#[derive(Default)]
pub(super) struct SlideMedia<'a> {
    pub(super) shared: Option<&'a mut crate::authoring::MediaAssets>,
    pub(super) owner: Option<PackURI>,
    pub(super) resources: package::Resources,
}

impl SlideMedia<'_> {
    pub(super) fn payload(
        &mut self,
        opc: &OpcPackage,
        owner: &PackURI,
        nv: &Element,
    ) -> Option<OpaquePayload> {
        if self.owner.as_ref() != Some(owner) {
            self.owner = Some(owner.clone());
            self.resources = Default::default();
        }
        let audio = nv.child("audioFile").or_else(|| nv.child("wavAudioFile"));
        let (kind, media) = match (audio, nv.child("videoFile")) {
            (Some(media), None) => (Kind::Audio, media),
            (None, Some(media)) => (Kind::Video, media),
            _ => return None,
        };
        let key = if media.name == "wavAudioFile" {
            "embed"
        } else {
            "link"
        };
        let extension = nv.descendant("media");
        let resource = self.resources.picture(
            opc,
            owner,
            package::Reference {
                kind,
                id: relationship(media, key)?,
                embed: extension.and_then(|e| relationship(e, "embed")),
                link: extension.and_then(|e| relationship(e, "link")),
            },
        )?;
        let bytes = if let Some(shared) = &mut self.shared {
            shared
                .parts
                .entry(resource.part_name.clone())
                .or_insert(resource.data);
            Vec::new()
        } else {
            resource.data.as_slice().to_vec()
        };
        Some(OpaquePayload {
            content_type: resource.content_type,
            bytes,
            media_kind: Some(match kind {
                Kind::Audio => MediaKind::Audio,
                Kind::Video => MediaKind::Video,
            }),
            target: Some(resource.part_name),
        })
    }
}

fn relationship<'a>(element: &'a Element, local: &str) -> Option<&'a str> {
    element.attributes.iter().find_map(|(key, value)| {
        let (prefix, name) = key.split_once(':')?;
        (prefix != "xmlns" && name == local).then_some(value.as_str())
    })
}

impl crate::authoring::MediaAssets {
    pub(super) fn read_cues(
        &mut self,
        opc: &OpcPackage,
        owner: &PackURI,
        slide: usize,
        node: &Element,
        shape: u32,
    ) {
        use crate::authoring::{SoundCue, SoundTrigger};
        let shape = if node.name == "cNvPr" {
            node.attr("id")
                .and_then(|id| id.parse().ok())
                .unwrap_or_default()
        } else {
            shape
        };
        for child in &node.children {
            if !matches!(child.name.as_str(), "snd" | "sndTgt") {
                self.read_cues(opc, owner, slide, child, shape);
                continue;
            }
            let trigger = match node.name.as_str() {
                "hlinkClick" if shape != 0 => SoundTrigger::Click,
                "hlinkHover" if shape != 0 => SoundTrigger::Hover,
                "stSnd" => SoundTrigger::Transition {
                    loop_sound: node.attr_bool("loop") == Some(true),
                },
                _ => SoundTrigger::Unsupported,
            };
            let target = relationship(child, "embed").and_then(|id| {
                let slide = opc.get_part(owner).ok()?;
                let rel = slide.rels().get(id)?;
                if rel.is_external()
                    || !matches!(
                        rel.reltype(),
                        litchi_opc::constants::relationship_type::AUDIO
                            | crate::media_parts::STRICT_AUDIO_REL
                    )
                {
                    return None;
                }
                let target = rel.target_partname().ok()?;
                let part = opc.get_part(&target).ok()?;
                if !part.rels().is_empty()
                    || !matches!(part.content_type(), "audio/wav" | "audio/x-wav")
                {
                    return None;
                }
                self.parts
                    .entry(target.to_string())
                    .or_insert_with(|| Data::from_shared(part.blob_arc()));
                Some(target.to_string())
            });
            let name = child
                .attr("name")
                .filter(|name| !name.is_empty())
                .or_else(|| target.as_deref()?.rsplit('/').next())
                .or_else(|| relationship(child, "embed"))
                .unwrap_or("sound")
                .to_owned();
            let cues = self.cues.entry((slide, shape)).or_default();
            // The drawing model carries a click link but no hover link or
            // stop-sound setting. Keep the sound and identify each lost action.
            let mut unsupported = |action: &str| {
                cues.push(SoundCue {
                    trigger: SoundTrigger::Unsupported,
                    name: format!("{name} ({} {action})", node.name),
                    target: None,
                })
            };
            if trigger == SoundTrigger::Hover
                && let Some(action) = node
                    .attr("action")
                    .filter(|a| !a.is_empty())
                    .or_else(|| relationship(node, "id").filter(|id| !id.is_empty()))
            {
                unsupported(action);
            }
            if node.attr_bool("endSnd") == Some(true) {
                unsupported("endSnd");
            }
            cues.push(SoundCue {
                trigger,
                name,
                target,
            });
        }
    }
}
