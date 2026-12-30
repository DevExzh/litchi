//! Direct lookups for batches that compare many delayed pictures.
pub(super) mod source;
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

/// Lazy store lookups for a pass over a slide's fills. An image referenced
/// by many shapes is retained once. Inline-only slides never open the store.
pub struct FillPictures<'a> {
    reader: &'a Presentation,
    slots: Option<Vec<FillSlot<'a>>>,
}

enum FillSlot<'a> {
    Unread(Block<'a>),
    Loaded(litchi_odraw::image::Kind, std::sync::Arc<[u8]>),
}

impl<'a> FillPictures<'a> {
    /// Start a fill lookup pass against an immutable presentation.
    pub fn new(reader: &'a Presentation) -> Self {
        Self {
            reader,
            slots: None,
        }
    }

    /// Resolve a one-based stored image to its native BLIP payload, once per
    /// slot. Returns `None` for missing, unsupported or damaged pictures.
    pub fn get(&mut self, id: u32) -> Option<(litchi_odraw::image::Kind, std::sync::Arc<[u8]>)> {
        use litchi_odraw::image::Context;
        let index = usize::from(Id::new(id).ok()?.get() - 1);
        let slots = self.slots.get_or_insert_with(|| {
            let Some(store) = self.reader.image_store().ok().flatten() else {
                return Vec::new();
            };
            store
                .iter()
                .map_while(std::result::Result::ok)
                .map(FillSlot::Unread)
                .collect()
        });
        let slot = slots.get_mut(index)?;
        if let FillSlot::Unread(block) = slot {
            // A pattern is an 80-byte DIB with one or two 16-byte UIDs,
            // a one-byte tag and the OfficeArt record header.
            let mut tile = [0; 121];
            let blip = match block {
                Block::Blip(b) => b.clone(),
                Block::Entry(entry)
                    if entry.win() == litchi_odraw::image::Kind::Dib
                        && matches!(entry.size(), 105 | 121)
                        && let Some(source) = &self.reader.inner.pictures_source
                        && let Storage::Delay(offset) = entry.storage().ok()? =>
                {
                    let bytes = tile.get_mut(..entry.size() as usize)?;
                    source.read_tile(offset.get(), bytes)?;
                    let blip = litchi_odraw::image::Blip::parse(bytes, Default::default()).ok()?;
                    if blip.kind() != entry.kind().ok()? {
                        return None;
                    }
                    blip
                },
                Block::Entry(entry) => {
                    let mut context = Context::new();
                    if let Some(stream) = self.reader.pictures_bytes().ok()? {
                        context = context.with_delay(Delay::new(stream, Default::default()));
                    }
                    entry.resolve(context).ok()??
                },
            };
            *slot = FillSlot::Loaded(blip.kind(), blip.data().into());
        }
        match slot {
            FillSlot::Loaded(k, data) => Some((*k, data.clone())),
            _ => None,
        }
    }
}

impl Presentation {
    /// Resolve the picture store once in slot order. An empty or damaged
    /// slot is absent without renumbering later slots.
    ///
    /// # Errors
    ///
    /// Reports an unreadable store or picture stream.
    pub fn picture_slots(&self) -> Result<Vec<Option<litchi_odraw::image::File<'_>>>> {
        let Some(store) = self.image_store()? else {
            return Ok(Vec::new());
        };
        let delay = self.pictures_bytes()?;
        Ok(store
            .iter()
            .map(|block| {
                let block = block.ok()?;
                let record = match &block {
                    Block::Entry(e) => e.record(),
                    Block::Blip(b) => b.record(),
                };
                litchi_odraw::image::record_with_delay(record, delay, store.limits()).ok()
            })
            .collect())
    }
}
