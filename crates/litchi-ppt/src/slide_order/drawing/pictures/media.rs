//! A media frame shares its poster store and the document's object-ID
//! namespace with OLE frames. Only the changed frame gets the new binding.
pub(in crate::slide_order) mod timing;
use super::{
    Error, FillStore, Owner, Refusal, Result, Rewrite, Target, Transaction, ole, retarget,
    unsupported, wire,
};
use crate::external_media::{
    EmbeddedWav, LinkedAudio, LinkedAudioKind, Media, Movie, MovieKind, Object, Settings, Source,
    Video,
};
use crate::package::edit::{PictureSource, slides::ObjectFrame};
use crate::slide_order::{
    Position,
    add_shape::{Host, next_id},
    blank,
    objects::filter,
};
use crate::{Presentation, RecordType as T, animation::Hash10};

fn missing() -> Error {
    unsupported("select a direct media frame with an audio or movie definition, or add a new clip")
}

fn sound(
    reader: &Presentation,
    doc: &mut Vec<u8>,
    data: &[u8],
    old: Option<&Object>,
) -> Result<(u32, u32)> {
    let duration = crate::sound_collection::inspect_wave(data)
        .filter(|wave| wave.0 <= i32::MAX as u32)
        .ok_or(Error::Refused(Refusal::InvalidElementValue {
            element: "src",
            reason: "expected a complete WAVE file with audio samples",
        }))?
        .0;
    let sounds = reader.sound_inventory()?;
    // PowerPoint can round the duration up to the next millisecond.
    // Reusing the same samples must keep that duration and sound ID.
    if let Some(Object::EmbeddedWav(wav)) = old
        && let Some(id) = wav.sound_id
        && sounds
            .as_ref()
            .and_then(|c| c.get(id))
            .is_some_and(|s| s.data == data)
    {
        return Ok((id, wav.duration_ms));
    }
    if let Some(found) = sounds
        .as_ref()
        .and_then(|c| c.sounds.iter().find(|s| s.data == data))
    {
        return Ok((found.id, duration));
    }
    let id = sounds
        .as_ref()
        .map_or(0, |s| s.sound_id_seed)
        .checked_add(1)
        .ok_or_else(missing)?;
    let item = crate::writer::build_sound_container("sound.wav", ".WAV", id, None, data)
        .map_err(|_| missing())?;
    let mut payload = wire::encode(T::SoundCollectionAtom.as_u16(), 0, 0, &id.to_le_bytes())?;
    let old = blank::find_nested(doc, &[T::SoundCollection.as_u16()])?;
    if let Some(old) = old {
        payload.extend(old.get(20..).ok_or_else(missing)?);
    }
    payload.extend(item);
    *doc = if old.is_some() {
        blank::replace_nested(doc, &[T::SoundCollection.as_u16()], &payload)?
    } else {
        let list = wire::encode(T::SoundCollection.as_u16(), 15, 5, &payload)?;
        filter(doc, &mut |r| {
            Ok((wire::record_type(r)? == T::PPDrawingGroup.as_u16())
                .then(|| [list.as_slice(), r].concat()))
        })?
        .ok_or_else(missing)?
    };
    Ok((id, duration))
}

fn definition(
    doc: &mut Vec<u8>,
    reader: &Presentation,
    old: Option<&Object>,
    source: Option<&Source>,
    settings: Settings,
    seed: u32,
) -> Result<Object> {
    let flags = match old {
        Some(Object::Movie(v)) => v.video.media,
        Some(Object::EmbeddedWav(v)) => v.media,
        Some(Object::LinkedAudio(v)) => v.media,
        Some(Object::CdAudio(v)) => v.media,
        None => Media {
            id: 0,
            unused: [0; 2],
            narration: false,
            loop_playback: false,
            rewind_after_playing: true,
        },
    };
    let media = Media {
        loop_playback: settings.loop_playback.unwrap_or(flags.loop_playback),
        rewind_after_playing: settings.rewind.unwrap_or(flags.rewind_after_playing),
        ..flags
    };
    let mut obj = match source {
        Some(Source::Wave(data)) => {
            let (id, duration_ms) = sound(reader, doc, data, old)?;
            Object::EmbeddedWav(EmbeddedWav {
                media,
                sound_id: Some(id),
                duration_ms,
            })
        },
        Some(Source::Movie(path)) => {
            let kind = if path
                .rsplit('.')
                .next()
                .is_some_and(|e| e.eq_ignore_ascii_case("avi"))
            {
                MovieKind::Avi
            } else {
                MovieKind::Mci
            };
            Object::Movie(Movie {
                kind,
                video: Video {
                    media,
                    path: Some(path.clone()),
                },
            })
        },
        Some(Source::Audio(path)) => {
            let kind =
                if path.rsplit('.').next().is_some_and(|e| {
                    e.eq_ignore_ascii_case("mid") || e.eq_ignore_ascii_case("midi")
                }) {
                    LinkedAudioKind::Midi
                } else {
                    LinkedAudioKind::Wav
                };
            Object::LinkedAudio(LinkedAudio {
                kind,
                media,
                path: Some(path.clone()),
            })
        },
        None => old.cloned().ok_or_else(missing)?,
    };
    fn fields(o: &mut Object) -> &mut Media {
        match o {
            Object::Movie(m) => &mut m.video.media,
            Object::EmbeddedWav(m) => &mut m.media,
            Object::LinkedAudio(m) => &mut m.media,
            Object::CdAudio(m) => &mut m.media,
        }
    }
    if old.is_some_and(|old| matches!(old, Object::Movie(_)) != matches!(obj, Object::Movie(_))) {
        return Err(unsupported(
            "replace a movie with a movie or a sound with a sound",
        ));
    }
    if Some(&obj) == old && media == flags {
        return Ok(obj);
    }
    let id = seed
        .checked_add(1)
        .filter(|n| *n <= i32::MAX as u32)
        .ok_or_else(missing)?;
    *fields(&mut obj) = Media { id, ..media };
    let mut payload = wire::encode(T::ExObjListAtom.as_u16(), 0, 0, &id.to_le_bytes())?;
    if let Some(list) = blank::find_nested(doc, &[T::ExObjList.as_u16()])? {
        payload.extend(list.get(20..).ok_or_else(missing)?);
    }
    payload.extend(obj.to_record_bytes()?);
    let list = wire::encode(T::ExObjList.as_u16(), 15, 0, &payload)?;
    *doc = crate::embedded::object::editor::replace_or_insert_object_list(doc, &list)?;
    Ok(obj)
}

impl Transaction {
    pub(crate) fn write_media(
        &mut self,
        slide: Position,
        frame: ObjectFrame,
        source: Option<&Source>,
        poster: Option<&PictureSource>,
        mut settings: Settings,
    ) -> Result<Target> {
        let (reader, index) = self.located(slide)?;
        let page = reader.slide_at(index)?.ok_or_else(missing)?;
        if settings.volume.is_some() {
            timing::check_volume(&page)?;
        }
        let shapes = page.shapes()?;
        let persist = self.working.document.slides()[index].persist_id();
        let before = reader.record_bytes_in_snapshot(persist)?;
        let list = reader.external_media()?;
        let (old, at, anchor) = match frame {
            ObjectFrame::Append(a) => (None, Position::new(shapes.len()), a),
            ObjectFrame::Replace(at) => {
                let p = shapes
                    .get(at.get())
                    .and_then(|s| s.as_media_frame())
                    .ok_or_else(missing)?;
                // Saving an embedded movie as PPT can leave a poster
                // with a media click action but no ExObjRefAtom.
                let obj = match p.external_object_id() {
                    Some(id) => Some(list.as_ref().and_then(|l| l.get(id)).ok_or_else(missing)?),
                    None if source.is_some() => None,
                    None => return Err(missing()),
                };
                (
                    obj,
                    at,
                    self.working
                        .shape_anchor(Target::new(Position::new(index), at))?,
                )
            },
        };
        if old.is_none() {
            settings.resolve(Settings::default());
        }
        let store = poster
            .map(|p| FillStore::for_frame(&reader, anchor, p))
            .transpose()?;
        let slot = store.as_ref().map(|s| s.slot(0).0);
        let mut doc = self.working.document.bytes().to_vec();
        let object = definition(
            &mut doc,
            &reader,
            old,
            source,
            settings,
            list.as_ref().map_or(0, |l| l.id_seed),
        )?;
        let movie = matches!(object, Object::Movie(_));
        let (mut after, id, delta) = if let Some(old) = old {
            let shape = &shapes[at.get()];
            let id = shape.id();
            let blip = shape.as_picture().and_then(|p| p.blip_id()).map(u32::from);
            let mut delta = None;
            let mut legacy = None;
            if settings != Settings::default() {
                let current = old.settings(&page, id).map_err(|_| timing::conflict())?;
                settings.resolve(current);
                let previous = timing::legacy(&page, id)?;
                // Do not turn a request to keep a manual start into a
                // request to remove its click-sequence animation.
                if settings.auto_play == current.auto_play
                    && previous
                        .as_ref()
                        .is_none_or(|a| Some(a.play && a.automatic) == current.auto_play)
                {
                    settings.auto_play = None;
                }
                let next = timing::update_legacy(previous.as_ref(), settings)?;
                if settings.changes(current) || next != previous {
                    delta = Some(
                        Hash10::media(id, previous.as_ref())? ^ Hash10::media(id, next.as_ref())?,
                    );
                    legacy = Some((previous, next));
                }
            }
            if delta.is_none() && old.id() == object.id() && (slot.is_none() || slot == blip) {
                return Ok(Target::new(slide, at));
            }
            let after = crate::hyperlink::edit::rewrite_slide_shape(before, id, &mut |bytes| {
                let mut shape = if old.id() == object.id() {
                    bytes.to_vec()
                } else {
                    ole::rebind(bytes, old.id(), object.id())?
                };
                if let Some((previous, next)) = &legacy {
                    shape = timing::animate(&shape, previous.as_ref(), next.as_ref())?
                }
                if let Some(slot) = slot
                    && Some(slot) != blip
                {
                    let mut out = Vec::new();
                    retarget(&shape, blip.ok_or_else(missing)?, slot, &mut out)?;
                    shape = out;
                }
                Ok(shape)
            })?;
            (after, id, delta)
        } else if let Some(shape) = shapes.get(at.get()) {
            let id = shape.id();
            let info = timing::update_legacy(None, settings)?;
            if timing::legacy(&page, id)?.is_some() {
                return Err(timing::conflict());
            }
            let after = crate::hyperlink::edit::rewrite_slide_shape(before, id, &mut |bytes| {
                let reference = wire::encode(
                    T::ExternalObjectRefAtom.as_u16(),
                    0,
                    0,
                    &object.id().to_le_bytes(),
                )?;
                let mut bound = filter(bytes, &mut |r| {
                    if wire::record_type(r)? != 0xf011 {
                        return Ok(None);
                    }
                    Ok(Some(wire::rebuild(
                        r,
                        &[&reference[..], wire::payload(r)?].concat(),
                    )?))
                })?
                .ok_or_else(missing)?;
                if let Some(slot) = slot {
                    let prev = shape
                        .as_picture()
                        .and_then(|p| p.blip_id())
                        .ok_or_else(missing)?;
                    let mut out = Vec::new();
                    retarget(&bound, prev.into(), slot, &mut out)?;
                    bound = out;
                }
                timing::animate(&bound, None, info.as_ref())
            })?;
            (after, id, Some(Hash10::media(id, info.as_ref())?))
        } else {
            let host = Host::read(before, self.working.limits)?;
            blank::validate_shape(&self.working, persist, host.drawing)?;
            let id;
            (doc, id) = next_id(&doc, host.drawing)?;
            let raw = ole::frame_bytes(anchor, slot, object.id(), id, true)?;
            let info = timing::update_legacy(None, settings)?;
            let shape = timing::animate(&raw, None, info.as_ref())?;
            let delta = Hash10::media(id, info.as_ref())?;
            (host.append(before, &shape, 1, id)?, id, Some(delta))
        };
        if let Some(delta) = delta {
            after = timing::rewrite(&after, id, delta, Some((movie, settings)))?;
        }
        let update = Rewrite {
            owner: Owner::Slide(Position::new(index)),
            before: before.into(),
            after: after.into(),
        };
        if let Some(store) = store
            && slot
                != shapes
                    .get(at.get())
                    .and_then(|s| s.as_picture()?.blip_id())
                    .map(u32::from)
        {
            store.publish_with_document(self, &reader, update, Some(&doc))?;
        } else {
            let mut changes = vec![update];
            if doc != self.working.document.bytes() {
                changes.push(Rewrite {
                    owner: Owner::Document,
                    before: self.working.document.bytes().into(),
                    after: doc.into(),
                });
                self.live_document_changed = true;
            }
            self.publish_pages(changes)?;
        }
        if at.get() == shapes.len() {
            self.set_slide_non_outline_data(slide, true)?
        }
        Ok(Target::new(slide, at))
    }
}
