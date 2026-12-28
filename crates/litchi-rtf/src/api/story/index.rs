//! Sparse restart positions for random access to an immutable story.

use super::{Paragraph, Story};

const STRIDE: usize = 16;

pub(in crate::api) struct Index(Vec<[usize; 4]>);

impl Index {
    fn new(story: Story<'_>) -> Self {
        let mut paragraphs = story.paragraphs();
        let mut starts = Vec::new();
        while paragraphs.nth(STRIDE - 1).is_some() && !paragraphs.finished {
            starts.push([
                paragraphs.boundary,
                paragraphs.start,
                paragraphs.start_block,
                paragraphs.start_block_position,
            ]);
        }
        Self(starts)
    }

    pub(in crate::api) fn get<'a>(
        cache: &std::sync::OnceLock<Self>,
        story: Story<'a>,
        position: usize,
    ) -> Option<Paragraph<'a>> {
        let mut paragraphs = story.paragraphs();
        let chunk = position / STRIDE;
        if chunk > 0 {
            let index = cache.get_or_init(|| Self::new(story));
            [
                paragraphs.boundary,
                paragraphs.start,
                paragraphs.start_block,
                paragraphs.start_block_position,
            ] = *index.0.get(chunk - 1)?;
        }
        paragraphs.nth(position % STRIDE)
    }
}
