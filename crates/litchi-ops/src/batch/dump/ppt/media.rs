//! Restore playable frames after the existing slide, picture and file
//! commands. The sound collection holds one copy of each shared WAV.
use super::{Props, push};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_ppt::{
    Presentation, Slide,
    external_media::{Collection, Object},
};
use std::collections::HashMap;

pub(super) struct Clips<'a> {
    reader: &'a Presentation,
    media: Collection,
    sounds: Option<litchi_ppt::sound_collection::Collection<'a>>,
    page: Option<(usize, Slide<'a>)>,
    saved: HashMap<u32, String>,
}

impl<'a> Clips<'a> {
    pub(super) fn read(reader: &'a Presentation) -> Option<Self> {
        Some(Self {
            reader,
            media: reader.external_media().ok()??,
            sounds: reader.sound_inventory().ok()?,
            page: None,
            saved: HashMap::new(),
        })
    }

    pub(super) fn source(
        &mut self,
        page: usize,
        shape: u32,
        id: u32,
        props: &mut Props<'static>,
        maximum: usize,
    ) -> Option<(String, usize, Option<u32>)> {
        let object = self.media.get(id)?;
        if self.page.as_ref().is_none_or(|(i, _)| *i != page) {
            self.page = Some((page, self.reader.slide_at(page.checked_sub(1)?).ok()??))
        }
        let settings = object.settings(&self.page.as_ref()?.1, shape).ok()?;
        for (key, flag) in [
            ("autoPlay", settings.auto_play),
            ("loop", settings.loop_playback),
            ("hide", settings.hide),
            ("rewind", settings.rewind),
        ] {
            if let Some(v) = flag {
                push(props, key, if v { "true" } else { "false" }.into())
            }
        }
        if let Some(v) = settings.volume {
            let divisor = if v <= 1000 { 100_000. } else { 1000. };
            push(props, "volume", (f64::from(v) / divisor).to_string().into());
        }
        if let Some(n) = settings.slides {
            if n > 999 {
                return None;
            }
            push(props, "stopAfterSlides", n.to_string().into())
        }
        if let Object::EmbeddedWav(wav) = object {
            let id = wav.sound_id?;
            if let Some(path) = self.saved.get(&id) {
                return Some((path.clone(), 0, None));
            }
            let data = self.sounds.as_ref()?.get(id)?.data;
            if data.len() > maximum
                || litchi_ppt::sound_collection::inspect_wave(data)?.0 > i32::MAX as u32
            {
                return None;
            }
            let mut src = String::from("data:audio/wav;base64,");
            STANDARD.encode_string(data, &mut src);
            Some((src, data.len(), Some(id)))
        } else {
            let path = object.path()?;
            let movie = crate::format::ppt::write::media::linked_kind(path)?;
            if movie != matches!(object, Object::Movie(_)) {
                return None;
            }
            Some((format!("link:{path}"), 2 * path.len(), None))
        }
    }

    pub(super) fn remember(&mut self, id: u32, path: &str) {
        self.saved.insert(id, path.to_owned());
    }
}
