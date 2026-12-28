//! Reversible publication of content types for structural and raw XML edits.

use std::sync::Arc;

use super::{PartChange, PatchError};
use crate::{OpcPackage, Result};

/// Compact manifest state. Canonical structural output is reconstructible
/// from the typed graph. Only an explicit lexical patch needs an exact digest
/// of a canonical base; producer source bytes always remain exact images.
#[derive(Debug, Clone, PartialEq, Eq)]
struct ContentTypesImage {
    retained: Option<Arc<Vec<u8>>>,
    exact_canonical: Option<[u8; 32]>,
}

impl ContentTypesImage {
    fn new(package: &OpcPackage) -> Result<Self> {
        Ok(Self {
            retained: package.retained_content_types_xml()?,
            exact_canonical: None,
        })
    }

    fn bind_exact(&mut self, package: &OpcPackage) -> Result<()> {
        use sha2::Digest as _;
        if self.retained.is_none() {
            let bytes = package.authored_content_types_xml(package.read_limits())?;
            self.exact_canonical = Some(sha2::Sha256::digest(&*bytes).into());
        }
        Ok(())
    }

    fn publication_bytes(package: &OpcPackage) -> Result<Arc<Vec<u8>>> {
        match package.retained_content_types_xml()? {
            Some(bytes) => Ok(bytes),
            None => package.authored_content_types_xml(package.read_limits()),
        }
    }

    fn matches_view(&self, package: &OpcPackage) -> Result<bool> {
        use sha2::Digest as _;
        if let Some(expected) = &self.retained {
            return Ok(*expected == Self::publication_bytes(package)?);
        }
        if let Some(expected) = self.exact_canonical {
            let bytes = Self::publication_bytes(package)?;
            let digest: [u8; 32] = sha2::Sha256::digest(&*bytes).into();
            return Ok(digest == expected);
        }
        // A structural patch composes with unrelated typed graph changes.
        // A reopened canonical artifact is equivalent to an authored view.
        match package.retained_content_types_xml()? {
            None => Ok(true),
            Some(bytes) => Ok(bytes == package.authored_content_types_xml(package.read_limits())?),
        }
    }

    fn bytes_for(&self, package: &OpcPackage) -> std::result::Result<Arc<Vec<u8>>, PatchError> {
        use sha2::Digest as _;
        if let Some(bytes) = &self.retained {
            return Ok(Arc::clone(bytes));
        }
        let bytes = package.authored_content_types_xml(package.read_limits())?;
        if let Some(expected) = self.exact_canonical {
            let digest: [u8; 32] = sha2::Sha256::digest(&*bytes).into();
            if digest != expected {
                return Err(PatchError::Conflict);
            }
        }
        Ok(bytes)
    }
}

/// The two publication views affected by a change to part types or raw XML.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ContentTypesChange {
    before: ContentTypesImage,
    after: ContentTypesImage,
    exact: bool,
}

impl ContentTypesChange {
    /// Capture changed manifests, binding a raw replacement to both exact endpoints.
    ///
    /// # Errors
    /// Propagates a failure to read or author the manifest.
    pub fn between(
        before: &OpcPackage,
        after: &OpcPackage,
        deltas: &[PartChange],
    ) -> Result<Option<Self>> {
        let changes_types = deltas
            .iter()
            .any(|delta| match (&delta.before, &delta.after) {
                (Some(before), Some(after)) => before.content_type != after.content_type,
                _ => true,
            });
        let mut content_types = if changes_types || !before.same_retained_content_types(after)? {
            let pair = (
                ContentTypesImage::new(before)?,
                ContentTypesImage::new(after)?,
            );
            (changes_types || !pair.0.matches_view(after)?).then_some(pair)
        } else {
            None
        };
        let exact_content_types = content_types.as_ref().is_some_and(|(_, image)| {
            image.retained.is_some()
                && before.content_types_source_bytes() != after.content_types_source_bytes()
        });
        if exact_content_types && let Some((old, new)) = &mut content_types {
            old.bind_exact(before)?;
            new.bind_exact(after)?;
        }
        Ok(content_types.map(|(before, after)| Self {
            before,
            after,
            exact: exact_content_types,
        }))
    }

    /// Swap the publication endpoints without reserializing them.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            before: self.after.clone(),
            after: self.before.clone(),
            exact: self.exact,
        }
    }

    /// Combined capacities of the two retained XML buffers.
    pub fn retained_bytes(&self) -> usize {
        fn capacity(image: &ContentTypesImage) -> usize {
            image.retained.as_ref().map_or(0, |bytes| bytes.capacity())
        }
        capacity(&self.before).saturating_add(capacity(&self.after))
    }

    /// Estimate the retained XML charge before materializing any exact digest.
    ///
    /// # Errors
    /// Propagates a failure to read or compare a manifest.
    pub fn estimate(before: &OpcPackage, after: &OpcPackage, changes_types: bool) -> Result<usize> {
        if changes_types || !before.same_retained_content_types(after)? {
            let before = ContentTypesImage::new(before)?;
            if changes_types || !before.matches_view(after)? {
                let after = ContentTypesImage::new(after)?;
                return Ok(Self {
                    before,
                    after,
                    exact: false,
                }
                .retained_bytes());
            }
        }
        Ok(0)
    }

    /// Preflight an explicit replacement before checking the individual parts.
    ///
    /// # Errors
    /// Reports a conflict on a different base or a manifest read failure.
    pub fn check(&self, source: &OpcPackage) -> std::result::Result<(), PatchError> {
        if self.exact && !self.before.matches_view(source)? {
            return Err(PatchError::Conflict);
        }
        Ok(())
    }

    /// Restore the target view after applying the typed part changes.
    /// Explicit replacements require the exact recorded base. Structural
    /// changes compose with unrelated additions to the package.
    ///
    /// # Errors
    /// Reports a conflict on an exact mismatch or a manifest read or write failure.
    pub fn apply_to(
        &self,
        source: &OpcPackage,
        target: &mut OpcPackage,
        policy: super::PublicationPolicy,
    ) -> std::result::Result<(), PatchError> {
        // Removing a part can invalidate a previously shared manifest
        // even though its admitted bytes have not changed.
        let needs_restore = self.exact
            || (self.after.retained.is_some()
                && self.after.retained != target.retained_content_types_xml()?);
        if needs_restore {
            if self.before.matches_view(source)? {
                let current = ContentTypesImage::publication_bytes(target)?;
                let replacement = self.after.bytes_for(target)?;
                if current != replacement
                    || (policy == super::PublicationPolicy::TrackSource
                        && self.exact
                        && self.after.retained.is_some())
                {
                    target.try_replace_content_types_bytes(
                        &current,
                        replacement,
                        target.read_limits(),
                    )?;
                }
            } else if self.exact {
                return Err(PatchError::Conflict);
            }
        }
        Ok(())
    }
}
