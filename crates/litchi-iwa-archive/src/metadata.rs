//! Properties shared by the three iWork package editors.
//!
//! Each app provides its own reader and candidate reopen. Only the named
//! document properties and, on request, the document UUID are writable.

use std::fmt;

use crate::SourceCatalog;
use crate::package::{EntryEdit, EntryInsertion};

const PROPERTIES: &str = "Metadata/Properties.plist";
const IDENTIFIER: &str = "Metadata/DocumentIdentifier";
const MAX_PROPERTIES_BYTES: usize = crate::MAX_DIRECTORY_PROPERTIES_BYTES as usize;

/// A finite resource governed while document properties are rewritten.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {
    /// Encoded bytes of the rewritten properties sidecar.
    PropertiesBytes,
    /// Bytes in one metadata scalar.
    PropertyValueBytes,
}

impl fmt::Display for LimitKind {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(match self {
            Self::PropertiesBytes => "properties bytes",
            Self::PropertyValueBytes => "property value bytes",
        })
    }
}

/// Failures returned by the shared engine, translated at the app boundary.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Error {
    /// A NUL character cannot be stored.
    InvalidValue,
    /// Keywords would not survive splitting.
    InvalidKeyword,
    /// The title belongs to the document content.
    ReadOnlyTitle,
    /// A sidecar could not be selected safely.
    InvalidSource,
    /// The encoded dictionary is too large.
    Limit { observed: u64, maximum: u64 },
    /// Reassembly failed.
    Verification,
}

/// Define an app's property errors. Only the show editor has a title refusal.
#[doc(hidden)]
#[macro_export]
macro_rules! document_metadata_errors {
    ($app:literal $(, $show:ident)?) => {
        pub use $crate::metadata::LimitKind;

        /// A failure to stage, publish or replay metadata.
        #[derive(Debug, Clone, Copy, PartialEq, Eq, ::thiserror::Error)]
        #[non_exhaustive]
        pub enum Error {
            /// The requested value cannot be stored.
            #[error(transparent)]
            Refused(#[from] self::Refusal),
            /// The existing sidecars cannot be read or rewritten.
            #[error("the {} properties sidecar cannot be edited safely", $app)]
            InvalidSource,
            /// A property or the encoded dictionary exceeded its limit.
            #[error(
                "{} document-properties {kind} limit exceeded: observed {observed}, maximum {maximum}",
                $app
            )]
            Limit {
                /// Resource that exceeded the limit.
                kind: self::LimitKind,
                /// Observed byte count.
                observed: u64,
                /// Maximum byte count.
                maximum: u64,
            },
            /// The candidate could not be verified.
            #[error("the edited {} document properties failed verification", $app)]
            Verification,
            /// The patch belongs to different source bytes.
            #[error("the {} document-properties patch does not match the exact source package", $app)]
            PatchConflict,
        }

        /// A property request that cannot be represented by the sidecar.
        #[derive(Debug, Clone, Copy, PartialEq, Eq, ::thiserror::Error)]
        #[non_exhaustive]
        pub enum Refusal {
            /// The value contains NUL.
            #[error("a {} document property cannot contain a NUL character", $app)]
            InvalidValue,
            /// A keyword would not round trip through a separated string.
            #[error("a {} keyword cannot be stored in the separated Keywords string", $app)]
            InvalidKeyword,
            $(
                /// The presentation's show title takes precedence over the sidecar.
                #[error("the title is stored in the Keynote show")]
                $show,
            )?
        }

        impl self::Refusal {
            /// The shared classification of this refusal.
            #[must_use]
            pub const fn kind(&self) -> ::litchi_core::edit::RefusalKind {
                match self {
                    $(Self::$show => ::litchi_core::edit::RefusalKind::UnsupportedProperty,)?
                    Self::InvalidValue | Self::InvalidKeyword => {
                        ::litchi_core::edit::RefusalKind::InvalidValue
                    }
                }
            }
        }
    };
}

/// A staged change of one property: keep, set, or remove.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
enum Change {
    #[default]
    Keep,
    Set(Option<String>),
}

/// The four editable properties and their plist keys.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Field {
    Title,
    Author,
    Keywords,
    Description,
}

impl Field {
    const ALL: [Self; 4] = [Self::Title, Self::Author, Self::Keywords, Self::Description];

    /// The key this library writes.
    const fn key(self) -> &'static str {
        match self {
            Self::Title => "Title",
            Self::Author => "Author",
            Self::Keywords => "Keywords",
            Self::Description => "Comments",
        }
    }

    /// Legacy keys the reader falls back to; removed on every write so the
    /// written key is authoritative.
    const fn fallbacks(self) -> &'static [&'static str] {
        match self {
            Self::Title => &["kDocumentTitleKey"],
            Self::Author => &["kDocumentAuthorKey", "kSFWPAuthorPropertyKey"],
            Self::Keywords | Self::Description => &[],
        }
    }

    /// The text slot of a text field; `None` for the keyword list.
    fn slot(self, metadata: &mut litchi_core::Metadata) -> Option<&mut Option<String>> {
        match self {
            Self::Title => Some(&mut metadata.title),
            Self::Author => Some(&mut metadata.author),
            Self::Keywords => None,
            Self::Description => Some(&mut metadata.description),
        }
    }
}

/// Staged property assignments for an immutable document.
#[derive(Default)]
pub struct Changes {
    fields: [Change; 4],
    identifier: Option<String>,
}

impl fmt::Debug for Changes {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.debug_struct("Changes").finish_non_exhaustive()
    }
}

impl Changes {
    fn stage(&mut self, field: Field, value: Option<&str>) -> Result<(), Error> {
        if value.is_some_and(|value| value.contains('\0')) {
            return Err(Error::InvalidValue);
        }
        self.fields[field as usize] = Change::Set(value.map(str::to_owned));
        Ok(())
    }

    /// Stage the title, rejecting NUL.
    pub fn set_title(&mut self, value: Option<&str>) -> Result<(), Error> {
        self.stage(Field::Title, value)
    }

    /// Stage the author, rejecting NUL.
    pub fn set_author(&mut self, value: Option<&str>) -> Result<(), Error> {
        self.stage(Field::Author, value)
    }

    /// Stage the description, rejecting NUL.
    pub fn set_description(&mut self, value: Option<&str>) -> Result<(), Error> {
        self.stage(Field::Description, value)
    }

    /// Stage the joined keywords, rejecting values that cannot round trip.
    pub fn set_keywords(&mut self, keywords: &[String]) -> Result<(), Error> {
        if keywords.iter().any(|keyword| keyword.contains('\0')) {
            return Err(Error::InvalidValue);
        }
        let value = if keywords.is_empty() {
            None
        } else {
            Some(
                litchi_core::metadata::keywords::join(keywords)
                    .map_err(|_| Error::InvalidKeyword)?,
            )
        };
        self.fields[Field::Keywords as usize] = Change::Set(value);
        Ok(())
    }

    /// Request a fresh document UUID for a separately saved copy.
    pub fn regenerate_document_identifier(&mut self) {
        let uuid = litchi_core::id::generate_guid_braced();
        self.identifier = Some(uuid[1..uuid.len() - 1].to_owned());
    }

    /// Whether this transaction requests a new document UUID.
    #[must_use]
    pub fn changes_identifier(&self) -> bool {
        self.identifier.is_some()
    }

    /// Number of properties explicitly staged, including a new identifier.
    #[must_use]
    pub fn staged(&self) -> usize {
        self.fields
            .iter()
            .filter(|change| !matches!(change, Change::Keep))
            .count()
            + usize::from(self.changes_identifier())
    }

    /// Compute the expected metadata without opening the properties dictionary.
    /// Equal keyword lists retain the source's separators. A show-owned title
    /// can only be restated, and must leave the sidecar fallback alone.
    pub fn prepare(
        &mut self,
        current: &mut litchi_core::Metadata,
        show_title: bool,
    ) -> Result<bool, Error> {
        let mut changed = false;
        for (field, change) in Field::ALL.into_iter().zip(&mut self.fields) {
            let Change::Set(value) = change else { continue };
            if let Some(slot) = field.slot(current) {
                if show_title && field == Field::Title {
                    if slot != value {
                        return Err(Error::ReadOnlyTitle);
                    }
                    *change = Change::Keep;
                } else if slot != value {
                    slot.clone_from(value);
                    changed = true;
                }
            } else {
                let list = value
                    .as_deref()
                    .map(litchi_core::metadata::keywords::split)
                    .unwrap_or_default();
                if list == current.keywords {
                    *change = Change::Keep;
                } else {
                    current.keywords = list;
                    changed = true;
                }
            }
        }
        if let Some(identifier) = &self.identifier {
            current.identifier = Some(identifier.clone());
            changed = true;
        }
        Ok(changed)
    }

    /// Apply every staged assignment in a changed transaction. In particular,
    /// clearing an unreadable value still removes its key and legacy aliases.
    pub fn write(self, mut write: impl FnMut(&str, Option<String>)) {
        for (field, change) in Field::ALL.into_iter().zip(self.fields) {
            let Change::Set(value) = change else { continue };
            for key in field.fallbacks() {
                write(key, None);
            }
            write(field.key(), value);
        }
        if let Some(identifier) = self.identifier {
            for key in ["documentUUID", "stableDocumentUUID", "shareUUID"] {
                write(key, Some(identifier.clone()));
            }
        }
    }
}

/// Borrow the properties entry by its directory name, as Pages does.
/// Apps that require matching ZIP headers validate those in their reader.
pub fn properties(source: &SourceCatalog) -> Result<Option<&[u8]>, Error> {
    let Some(entry) = source
        .package()
        .iter()
        .find(|entry| entry.name() == PROPERTIES)
    else {
        return Ok(None);
    };
    if entry.is_opaque() || entry.data().len() > MAX_PROPERTIES_BYTES {
        return Err(Error::InvalidSource);
    }
    Ok(Some(entry.data()))
}

/// Select only the canonical sidecars, within the semantic readers' byte limit.
pub fn sidecars(
    source: &SourceCatalog,
) -> Result<crate::package::PackageMetadataSidecars<'_>, Error> {
    let selected = source
        .package()
        .__semantic_metadata_sidecars()
        .map_err(|_| Error::InvalidSource)?;
    for entry in [
        selected.properties_plist(),
        selected.build_version_history_plist(),
        selected.document_identifier(),
    ]
    .into_iter()
    .flatten()
    {
        if entry.is_opaque() || entry.data().len() > MAX_PROPERTIES_BYTES {
            return Err(Error::InvalidSource);
        }
    }
    Ok(selected)
}

/// Reassemble the changed sidecars under the source package's limits.
pub fn rewrite(
    source: &SourceCatalog,
    properties: &[u8],
    identifier: Option<&str>,
) -> Result<std::sync::Arc<[u8]>, Error> {
    if properties.len() > MAX_PROPERTIES_BYTES {
        return Err(Error::Limit {
            observed: u64::try_from(properties.len()).unwrap_or(u64::MAX),
            maximum: crate::MAX_DIRECTORY_PROPERTIES_BYTES,
        });
    }
    let catalog = source.package();
    let mut edits = Vec::new();
    let mut insertions = Vec::new();
    for (name, data) in [
        (PROPERTIES, Some(properties)),
        (IDENTIFIER, identifier.map(str::as_bytes)),
    ] {
        let Some(data) = data else { continue };
        if catalog.iter().any(|entry| entry.name() == name) {
            edits.push(EntryEdit::new(name, data));
        } else {
            insertions.push(EntryInsertion::append(name, data));
        }
    }
    catalog
        .reassemble_with_changes_to_bytes(&insertions, &edits, &[], source.limits())
        .map(Into::into)
        .map_err(|_| Error::Verification)
}

/// Bind an app's package, edit, patch, errors and commit to the shared editor.
/// Each invoking module supplies source, read and reopen functions alongside
/// those types. The app crates own the property-list codec dependency.
#[doc(hidden)]
#[macro_export]
macro_rules! document_metadata_editor {
    ($($show:ident)?) => {
        impl ::core::convert::From<$crate::metadata::Error> for self::Error {
            fn from(error: $crate::metadata::Error) -> Self {
                match error {
                    $crate::metadata::Error::InvalidValue => self::Refusal::InvalidValue.into(),
                    $crate::metadata::Error::InvalidKeyword => self::Refusal::InvalidKeyword.into(),
                    $crate::metadata::Error::InvalidSource => Self::InvalidSource,
                    $crate::metadata::Error::Limit { observed, maximum } => Self::Limit {
                        kind: self::LimitKind::PropertiesBytes, observed, maximum,
                    },
                    $($crate::metadata::Error::ReadOnlyTitle => self::Refusal::$show.into(),)?
                    _ => Self::Verification,
                }
            }
        }

        impl ::core::fmt::Debug for self::Edit<'_> {
            fn fmt(&self, f: &mut ::core::fmt::Formatter<'_>) -> ::core::fmt::Result {
                f.debug_struct("Edit").field("staged", &self.changes.staged()).finish_non_exhaustive()
            }
        }

        impl ::core::fmt::Debug for self::Patch {
            fn fmt(&self, f: &mut ::core::fmt::Formatter<'_>) -> ::core::fmt::Result {
                f.debug_struct("Patch").field("is_noop", &self.is_noop()).finish_non_exhaustive()
            }
        }

        impl self::Edit<'_> {
            /// Stage the title. `None` removes it. Writing this field also
            /// removes the legacy `kDocumentTitleKey` fallback.
            ///
            /// # Errors
            ///
            /// Returns [`Refusal::InvalidValue`] for a value containing NUL.
            pub fn set_title(
                &mut self,
                value: ::core::option::Option<&str>,
            ) -> ::core::result::Result<&mut Self, self::Error> {
                self.changes.set_title(value)?;
                ::core::result::Result::Ok(self)
            }

            /// Stage the author. `None` removes it. Writing this field also
            /// removes `kDocumentAuthorKey` and `kSFWPAuthorPropertyKey`.
            ///
            /// # Errors
            ///
            /// Returns [`Refusal::InvalidValue`] for a value containing NUL.
            pub fn set_author(
                &mut self,
                value: ::core::option::Option<&str>,
            ) -> ::core::result::Result<&mut Self, self::Error> {
                self.changes.set_author(value)?;
                ::core::result::Result::Ok(self)
            }

            /// Stage the description (`Comments`). `None` removes it.
            ///
            /// # Errors
            ///
            /// Returns [`Refusal::InvalidValue`] for a value containing NUL.
            pub fn set_description(
                &mut self,
                value: ::core::option::Option<&str>,
            ) -> ::core::result::Result<&mut Self, self::Error> {
                self.changes.set_description(value)?;
                ::core::result::Result::Ok(self)
            }

            /// Stage keywords. An empty list removes the `Keywords` key.
            /// The list is joined with `, ` and split at commas and semicolons
            /// when read. An unchanged list retains its original separators.
            ///
            /// # Errors
            ///
            /// Returns [`Refusal::InvalidValue`] for NUL or [`Refusal::InvalidKeyword`]
            /// for an empty keyword, surrounding whitespace, commas or semicolons.
            pub fn set_keywords(
                &mut self,
                value: &[::std::string::String],
            ) -> ::core::result::Result<&mut Self, self::Error> {
                self.changes.set_keywords(value)?;
                ::core::result::Result::Ok(self)
            }

            /// Give a separately saved copy a new document UUID. This replaces
            /// `Metadata/DocumentIdentifier`, `documentUUID`, `stableDocumentUUID`
            /// and `shareUUID`, even if the previous sharing UUID was distinct.
            /// The revision, private UUID and IWA version remain unchanged.
            pub fn regenerate_document_identifier(&mut self) -> &mut Self {
                self.changes.regenerate_document_identifier();
                self
            }

            /// Publish the edit and verify the reopened package under its original limits.
            /// Equal values return the exact source package and a no-op patch.
            ///
            /// # Errors
            ///
            /// Fails on malformed metadata, unsupported edits, limit violations
            /// or a mismatch with the application reader.
            pub fn commit(mut self) -> ::core::result::Result<self::Commit, self::Error> {
                let catalog = self::source(self.package)?;
                let expected = if self.changes.staged() == 0 {
                    ::core::option::Option::None
                } else {
                    let (mut current, show_title) = self::read(self.package)?;
                    self.changes
                        .prepare(&mut current, show_title)?
                        .then_some(current)
                };
                let changed = expected.is_some();
                let package = if let ::core::option::Option::Some(expected) = expected {
                    let mut properties = match $crate::metadata::properties(catalog)? {
                        ::core::option::Option::Some(data) => {
                            ::plist::Value::from_reader(::std::io::Cursor::new(data))
                                .ok()
                                .and_then(::plist::Value::into_dictionary)
                                .ok_or(self::Error::InvalidSource)?
                        }
                        ::core::option::Option::None => ::plist::Dictionary::new(),
                    };
                    let new_id = self.changes.changes_identifier();
                    self.changes.write(|key, value| {
                        if let ::core::option::Option::Some(value) = value {
                            properties.insert(key.to_owned(), ::plist::Value::String(value));
                        } else {
                            properties.remove(key);
                        }
                    });
                    let mut encoded = ::std::vec::Vec::new();
                    ::plist::Value::Dictionary(properties)
                        .to_writer_binary(&mut encoded)
                        .map_err(|_| self::Error::InvalidSource)?;
                    let identifier = expected.identifier.as_deref().filter(|_| new_id);
                    let bytes = $crate::metadata::rewrite(catalog, &encoded, identifier)?;
                    let candidate = self::reopen(self.package, bytes)?;
                    if self::read(&candidate)?.0 != expected {
                        return ::core::result::Result::Err(self::Error::Verification);
                    }
                    candidate
                } else {
                    self.package.clone()
                };
                let patch = self::Patch {
                    source: catalog.source_owner(),
                    target: self::source(&package)?.source_owner(),
                };
                ::core::result::Result::Ok(self::Commit::new(
                    package,
                    patch,
                    self::Diagnostics::new(changed),
                ))
            }
        }

        impl self::Patch {
            /// Whether this patch changes nothing.
            #[must_use]
            pub fn is_noop(&self) -> bool {
                self.source == self.target
            }

            /// The patch restoring the exact original package.
            #[must_use]
            pub fn inverse(&self) -> Self {
                Self {
                    source: self.target.clone(),
                    target: self.source.clone(),
                }
            }
        }

        impl self::Package {
            /// Stage an edit of the document's metadata sidecars.
            #[must_use]
            pub fn edit_metadata(&self) -> self::Edit<'_> {
                self::Edit {
                    package: self,
                    changes: ::core::default::Default::default(),
                }
            }

            /// Replay a patch against its exact source.
            ///
            /// # Errors
            ///
            /// Returns a conflict for a different source or a verification
            /// error if the target cannot reopen under this package's limits.
            pub fn apply_metadata(
                &self,
                patch: &self::Patch,
            ) -> ::core::result::Result<self::Commit, self::Error> {
                if self::source(self)?.source_owner() != patch.source {
                    return ::core::result::Result::Err(self::Error::PatchConflict);
                }
                let changed = !patch.is_noop();
                let package = if changed {
                    self::reopen(self, patch.target.as_slice().into())?
                } else {
                    self.clone()
                };
                ::core::result::Result::Ok(self::Commit::new(
                    package,
                    patch.clone(),
                    self::Diagnostics::new(changed),
                ))
            }
        }
    };
}
