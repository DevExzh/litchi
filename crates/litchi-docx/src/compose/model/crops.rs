//! Source rectangles in the extended Word composition model.

use super::{ImageData, ImageKind};
use std::collections::HashMap;

/// Signed distances from the left, top, right and bottom source edges,
/// in thousandths of a percent. Negative values add space outside the image.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct PictureCrops {
    placements: HashMap<usize, (usize, [i32; 4])>,
    aliases: Vec<usize>,
}

impl PictureCrops {
    /// Resolve a picture index to its encoded image and crop edges.
    #[must_use]
    pub fn resolve(&self, image: usize) -> (usize, [i32; 4]) {
        self.placements
            .get(&image)
            .copied()
            .unwrap_or((image, [0; 4]))
    }

    /// Does any placement of this image use a crop? Word reuses the original
    /// dimensions of the first copy even if a later placement is cropped.
    #[must_use]
    pub fn has_cropped_placement(&self, source: usize) -> bool {
        self.placements.contains_key(&source)
    }

    /// The index used to name a media part, excluding placement-only slots.
    #[must_use]
    pub fn media_index(&self, source: usize) -> usize {
        source - self.aliases.partition_point(|&slot| slot < source)
    }

    /// Record a placement and return its picture index. Pass the number
    /// of images before looking up or adding the source. A second crop of
    /// shared media gets an empty slot pointing back to the original bytes.
    #[must_use]
    pub fn place(
        &mut self,
        images: &mut Vec<ImageData>,
        source: usize,
        previous_len: usize,
        crop: [i32; 4],
    ) -> usize {
        let (original, previous) = self.resolve(source);
        if previous == crop {
            return source;
        }
        let index = if source < previous_len {
            self.placements
                .entry(original)
                .or_insert((original, [0; 4]));
            let index = images.len();
            self.aliases.push(index);
            images.push(ImageData {
                // Without resources the writer must report this placement
                // as unsupported instead of publishing an empty media part.
                kind: ImageKind::Other,
                bytes: Vec::new(),
            });
            index
        } else {
            source
        };
        self.placements.insert(index, (original, crop));
        index
    }
}
