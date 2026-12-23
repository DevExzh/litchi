use crate::package::{Error, Result, SourceLimits};
use crate::scoped::Lazy;
use litchi_cfb::SharedOleFile;
use std::sync::Arc;

/// Deferred native `Pictures` stream owned by a positional presentation.
///
/// The descriptor is created from the validated CFB directory and is kept
/// independently from the payload cache.  A successful materialization is
/// published exactly once; failed reads are deliberately left retryable.
pub(in crate::presentation) struct LazyPictures {
    shared: Arc<SharedOleFile>,
    path: &'static [&'static str],
    length: usize,
    limits: SourceLimits,
    #[cfg(feature = "encryption")]
    crypto: Option<litchi_crypto::rc4::Context>,
    cache: Lazy<Vec<u8>>,
}

impl LazyPictures {
    pub(in crate::presentation) fn new(
        shared: Arc<SharedOleFile>,
        path: &'static [&'static str],
        length: usize,
        limits: SourceLimits,
        #[cfg(feature = "encryption")] crypto: Option<litchi_crypto::rc4::Context>,
    ) -> Self {
        Self {
            shared,
            path,
            length,
            limits,
            #[cfg(feature = "encryption")]
            crypto,
            cache: Lazy::new(),
        }
    }

    // A single pattern tile can share the Pictures stream with large
    // photographs. Leave the payload cache cold for a range read.
    pub(super) fn read_tile(&self, offset: u32, bytes: &mut [u8]) -> Option<()> {
        if self.length > self.limits.max_input_bytes {
            return None;
        }
        #[cfg(feature = "encryption")]
        if self.crypto.is_some() {
            let start = offset as usize;
            bytes.copy_from_slice(self.bytes().ok()?.get(start..)?.get(..bytes.len())?);
            return Some(());
        }
        self.shared
            .read_stream_range(self.path, u64::from(offset), bytes)
            .ok()
    }

    pub(in crate::presentation) fn bytes(&self) -> Result<&[u8]> {
        // This check is intentionally before the cache branch: a stale source
        // must not make a previously successful payload appear current.
        self.shared.source_version()?;
        let data = self.cache.get_or_try_init(|| -> Result<Vec<u8>> {
            if self.length > self.limits.max_input_bytes {
                return Err(Error::Limit {
                    kind: crate::SourceLimitKind::EntryBytes,
                    observed: self.length,
                    maximum: self.limits.max_input_bytes,
                });
            }
            let declared = self.shared.stream_len(self.path)?;
            let declared = usize::try_from(declared).map_err(|_error| Error::Limit {
                kind: crate::SourceLimitKind::EntryBytes,
                observed: usize::MAX,
                maximum: self.limits.max_input_bytes,
            })?;
            if declared != self.length {
                return Err(Error::Corrupted(
                    "Pictures stream length changed after positional open".to_string(),
                ));
            }
            #[cfg(feature = "encryption")]
            let mut data = self.shared.open_stream(self.path)?;
            #[cfg(not(feature = "encryption"))]
            let data = self.shared.open_stream(self.path)?;
            if data.len() != self.length {
                return Err(Error::Corrupted(
                    "Pictures stream was truncated during positional read".to_string(),
                ));
            }
            #[cfg(feature = "encryption")]
            if let Some(crypto) = &self.crypto {
                crate::encryption::decrypt_pictures(&mut data, crypto, self.limits)?;
            }
            // Check again after the potentially expensive decode/decrypt and
            // before publishing the cache entry.
            self.shared.source_version()?;
            Ok(data)
        })?;
        // A caller that waited for the loader must also see a later source change.
        self.shared.source_version()?;
        Ok(data)
    }
}

#[cfg(test)]
mod tests {
    use crate::odraw::prop::Id;
    use crate::package::edit::{Position, Target};
    use crate::presentation::FillPictures;
    use crate::slide_order::DrawingChange;

    #[test]
    fn pattern_lookup_leaves_the_picture_stream_deferred() {
        let src = include_bytes!("../../../../../test-data/ole/ppt/text_shapes.ppt");
        let package = crate::Package::from_bytes(src).unwrap();
        let mut edit = package.edit().unwrap();
        let pattern = DrawingChange::Pattern([0x88; 8], [[10, 20, 30], [40, 50, 60]]);
        edit.set_drawing(
            Target::new(Position::new(0), Position::new(2)),
            None,
            std::slice::from_ref(&pattern),
        )
        .unwrap();
        let bytes = edit.commit().unwrap().package().to_bytes().unwrap();
        let reader = crate::Package::from_bytes_with_options(
            &bytes,
            crate::OpenOptions::new().defer_pictures(true),
        )
        .unwrap()
        .presentation()
        .unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        let drawing = slide.officeart_drawing().unwrap().unwrap();
        let props = drawing
            .shapes()
            .iter()
            .find(|s| s.props().get_int(Id::FillType) == Some(1))
            .unwrap()
            .props();
        let mut pictures = FillPictures::new(&reader);
        let fill = DrawingChange::read_bitmap(props, &Default::default(), &mut pictures);
        assert_eq!(fill, Some(pattern));
        assert!(
            reader
                .inner
                .pictures_source
                .as_ref()
                .unwrap()
                .cache
                .get()
                .is_none()
        );
    }
}
