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
