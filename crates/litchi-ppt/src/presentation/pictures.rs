//! Direct lookups for batches that compare many delayed pictures.
use super::Presentation;
use crate::package::Result;
use litchi_odraw::image::{Block, Delay, Id, Offset, Storage};

/// The delayed picture slots of one immutable presentation. Building the
/// index walks the store once and retains only offsets and a shared reader.
pub struct PictureIndex {
    reader: Presentation,
    offsets: Vec<Option<Offset>>,
}

impl PictureIndex {
    /// Index the embedded pictures in the presentation's Pictures stream.
    ///
    /// # Errors
    ///
    /// Returns an error when the source has changed or the store is malformed.
    pub fn new(reader: &Presentation) -> Result<Self> {
        let mut offsets = Vec::new();
        if let Some(store) = reader.image_store()? {
            offsets.reserve(usize::from(store.len()));
            for block in store.iter() {
                offsets.push(match block? {
                    Block::Entry(entry) if matches!(entry.storage()?, Storage::Delay(_)) => {
                        entry.delay_offset()
                    },
                    _ => None,
                });
            }
        }
        Ok(Self {
            reader: reader.clone(),
            offsets,
        })
    }

    /// Compare a stored picture with a standalone image. A missing, empty
    /// or inline slot returns `None`.
    ///
    /// # Errors
    ///
    /// Returns an error if the reader is stale or the BLIP cannot be decoded.
    pub fn matches(&self, id: Id, source: &[u8]) -> Result<Option<bool>> {
        self.reader.check_source()?;
        let Some(Some(offset)) = self.offsets.get(usize::from(id.get() - 1)) else {
            return Ok(None);
        };
        let Some(stream) = self.reader.pictures_bytes()? else {
            return Ok(None);
        };
        Ok(match Delay::new(stream, Default::default()).at(*offset)? {
            Block::Blip(blip) => Some(
                blip.data() == source || blip.data() == crate::writer::blip::bitmap_payload(source),
            ),
            _ => None,
        })
    }
}
