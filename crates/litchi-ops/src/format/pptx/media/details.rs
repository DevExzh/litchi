//! A picture shows its poster. A video or audio node describes the clip.
use litchi_pptx::media_parts::{self, Reference};

use super::{MediaKind, Pptx, TreeItem};
use crate::Result;
use crate::format::pptx::PptxOwner;
use crate::format::pptx::spec::{MediaKey, PICTURE_DETAILS};
use crate::node::Value;

pub(in crate::format::pptx) struct Details {
    kind: Option<MediaKind>,
    part: Option<(String, u64)>,
}

impl Details {
    pub(in crate::format::pptx) fn picture(file: &Pptx, tree: &TreeItem) -> Self {
        let shape = tree.handle.view();
        let part = Reference::picture(shape).and_then(|image| info(file, tree, image));
        // The common case is a still picture. Only media need a trim reader.
        let kind = shape
            .xml()
            .ok()
            .filter(|xml| {
                memchr::memmem::find(xml, b"File").is_some()
                    || memchr::memmem::find(xml, b"audioCd").is_some()
            })
            .and_then(|_| media_parts::summary(shape).ok().flatten())
            .map(|summary| summary.kind);
        Self { kind, part }
    }

    pub(in crate::format::pptx) fn clip(
        file: &Pptx,
        tree: &TreeItem,
    ) -> Result<(Self, media_parts::Trim)> {
        let (summary, clip) = media_parts::summary_with_reference(tree.handle.view())?;
        let details = Self {
            kind: summary.as_ref().map(|summary| summary.kind),
            part: clip.and_then(|clip| info(file, tree, clip)),
        };
        Ok((
            details,
            summary.and_then(|summary| summary.trim).unwrap_or_default(),
        ))
    }

    pub(in crate::format::pptx) fn picture_value(&self, index: usize) -> Option<Value<'static>> {
        self.value(MediaKey::at(
            MediaKey::MediaType as usize + (index - PICTURE_DETAILS),
        )?)
    }

    pub(in crate::format::pptx) fn value(&self, key: MediaKey) -> Option<Value<'static>> {
        match key {
            MediaKey::MediaType => Some(Value::Text(
                match self.kind {
                    Some(MediaKind::Video) => "video",
                    Some(MediaKind::Audio) => "audio",
                    None => "picture",
                }
                .into(),
            )),
            MediaKey::ContentType => Some(Value::Text(self.part.as_ref()?.0.clone().into())),
            MediaKey::FileSize => Some(Value::Int(i64::try_from(self.part.as_ref()?.1).ok()?)),
            _ => None,
        }
    }
}

/// Consecutive pictures can share an image. Remember one successful
/// directory lookup per immutable handle, without retaining the scene.
pub(in crate::format::pptx) struct Recent {
    owner: super::TreeContainer,
    media: Reference<'static>,
    info: (String, u64),
}

fn info(file: &Pptx, tree: &TreeItem, media: Reference<'_>) -> Option<(String, u64)> {
    if matches!(file.0.owner, PptxOwner::Eager(_)) {
        return lookup(file, tree, &media);
    }
    let cache = &file.0.related.media;
    if let Ok(last) = cache.lock()
        && let Some(last) = last.as_ref()
        && last.owner == tree.container
        && last.media == media
    {
        return Some(last.info.clone());
    }
    let info = lookup(file, tree, &media)?;
    if let Ok(mut last) = cache.lock() {
        *last = Some(Box::new(Recent {
            owner: tree.container,
            media: media.into_owned(),
            info: info.clone(),
        }));
    }
    Some(info)
}

fn lookup(file: &Pptx, tree: &TreeItem, media: &Reference<'_>) -> Option<(String, u64)> {
    use litchi_ooxml_common::embedded;
    if let (Some(revision), Some(slide)) = (&file.0.revision, tree.container.slide()) {
        return revision
            .slide_media_info(litchi_core::Position::new(slide as usize), media)
            .ok()
            .flatten();
    }
    let target = &media.target(file.picture_relationships(tree.container)?)?;
    match &file.0.owner {
        PptxOwner::Eager(package) => embedded::part_info(package.opc().ok()?, target),
        PptxOwner::Source(p) => embedded::source_part_info(p.source_backed_package(), target),
    }
    .ok()
    .flatten()
}
