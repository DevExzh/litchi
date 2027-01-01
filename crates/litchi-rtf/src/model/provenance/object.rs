//! A complete object group, including its cached result.

use crate::{
    EmbeddedObject, Package,
    parser::{Parser, SourceTextEncoding},
};
use std::{ops::Range, sync::OnceLock};

#[derive(Debug, Clone)]
pub(crate) struct Source {
    pub(crate) range: Range<usize>,
    /// The same object in the older copy of a text box.
    pub(crate) copy: Option<Range<usize>>,
    pub(crate) location: Location,
}

#[derive(Debug, Clone)]
pub(crate) enum Location {
    Body {
        index: usize,
        opaque: usize,
        markers: usize,
    },
    Story(Box<Story>),
}

#[derive(Debug, Clone)]
pub(crate) struct Story {
    pub(crate) encoding: SourceTextEncoding,
    pub(crate) skip: i32,
    pub(crate) bytes: Range<usize>,
    pub(crate) decompressed: Option<Box<[u8]>>,
    pub(crate) object: OnceLock<Option<Box<EmbeddedObject<'static>>>>,
}

impl crate::raw::Tree<'_> {
    // Only the original transport is retained. Translate disjoint groups in
    // one pass and keep their bytes if the input itself was compressed.
    pub(crate) fn object_transport(&mut self, view: &str, bytes: &[u8], compressed: bool) {
        let (mut from, mut at) = (0, 0);
        for source in &mut self.text_provenance.objects {
            if let Location::Story(story) = &mut source.location {
                for offset in [&mut story.bytes.start, &mut story.bytes.end] {
                    let Some(part) = view.get(from..*offset) else {
                        return;
                    };
                    at += part.chars().count();
                    from = *offset;
                    *offset = at;
                }
                if compressed {
                    story.decompressed = bytes.get(story.bytes.clone()).map(Into::into);
                }
            }
        }
    }
}

impl Package {
    /// Number of object destinations across all stories, including linked objects.
    ///
    /// # Errors
    /// Returns a limit error when the combined index would exceed the object limit.
    pub fn ole_count(&self) -> crate::Result<usize> {
        let index = self.raw().text_provenance();
        if index.object_overflow {
            return Err(crate::error::Ceiling::new(
                "embedded object count",
                crate::parser::MAX_OBJECTS,
            )
            .exceeded(index.objects.len() + 1));
        }
        Ok(index.objects.len())
    }

    /// Object at a zero-based source index, including cells, headers and notes.
    /// A malformed story object keeps its index but has no decoded value.
    /// Only body objects carry result pictures and a body position.
    #[must_use]
    pub fn ole_object(&self, index: usize) -> Option<&EmbeddedObject<'_>> {
        match &self.raw().text_provenance().objects.get(index)?.location {
            Location::Body { index, .. } => self.objects().get(*index),
            Location::Story(story) => story
                .object
                .get_or_init(|| Parser::read_story_object(self, story).ok().map(Box::new))
                .as_deref(),
        }
    }
}
