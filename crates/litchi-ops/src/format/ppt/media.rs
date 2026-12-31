//! Lightweight media properties. Keep samples in the sound collection.
use super::{Ppt, node::Node, spec::Kind};
use crate::{Result, node::Value};
use litchi_ppt::external_media::{Collection, Object, Settings};

impl Ppt {
    pub(super) fn media(&self) -> Result<Option<&Collection>> {
        let reader = self.reader()?;
        self.0
            .media
            .get_or_init(|| Ok(reader.external_media()?))
            .as_ref()
            .map(Option::as_ref)
            .map_err(Clone::clone)
    }
}

pub(super) struct Details<'a> {
    definition: &'a Object,
    settings: Settings,
}

impl<'a> Details<'a> {
    pub(super) fn read(node: &Node<'a>) -> Result<Option<Self>> {
        if node.element() == Kind::Ole {
            return Ok(None);
        }
        let Some(id) = node
            .shape()
            .and_then(|s| s.as_media_frame()?.external_object_id())
        else {
            return Ok(None);
        };
        let Some(definition) = node.file().media()?.and_then(|c| c.get(id)) else {
            return Ok(None);
        };
        let Some(slide) = node.slide_position() else {
            return Ok(None);
        };
        let page = node
            .file()
            .reader()?
            .slide_at(slide)?
            .ok_or_else(super::node::vanished)?;
        let settings = definition
            .settings(&page, node.shape().ok_or_else(super::node::vanished)?.id())
            .unwrap_or_default();
        Ok(Some(Self {
            definition,
            settings,
        }))
    }
    pub(super) fn value(&self, key: &str) -> Option<Value<'a>> {
        let s = self.settings;
        Some(match key {
            "mediaType" => Value::Text(
                if matches!(self.definition, Object::Movie(_)) {
                    "video"
                } else {
                    "audio"
                }
                .into(),
            ),
            "linked" => Value::Bool(matches!(
                self.definition,
                Object::Movie(_) | Object::LinkedAudio(_)
            )),
            "target" => Value::Text(self.definition.path()?.into()),
            "autoPlay" => Value::Bool(s.auto_play?),
            "volume" => Value::Number(f64::from(s.volume?) / 1000.),
            "loop" => Value::Bool(s.loop_playback?),
            "rewind" => Value::Bool(s.rewind?),
            "hide" => Value::Bool(s.hide?),
            "playAcrossSlides" => Value::Bool(s.slides? > 1),
            "stopAfterSlides" => Value::Int(i64::from(s.slides?)),
            _ => return None,
        })
    }
}
