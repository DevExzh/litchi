//! Properties shared by the three iWork package editors.
//!
//! Each app provides its own reader and candidate reopen. Only the named
//! document properties and, on request, the document UUID are writable.

use std::fmt;

use thiserror::Error as ThisError;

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
}

impl fmt::Display for LimitKind {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(match self {
            Self::PropertiesBytes => "properties bytes",
        })
    }
}

/// An error raised while staging or publishing document properties.
///
/// Diagnostics never carry the property values.
#[derive(Debug, Clone, Copy, PartialEq, Eq, ThisError)]
#[non_exhaustive]
pub enum Error {
    /// A well-formed request this route refuses; [`Refusal::kind`] classifies it.
    #[error(transparent)]
    Refused(Refusal),
    /// The existing properties sidecar cannot be read or rewritten.
    #[error("the iWork properties sidecar cannot be edited safely")]
    InvalidSource,
    /// A finite transaction resource ceiling was exceeded.
    #[error(
        "iWork document-properties {kind} limit exceeded: observed {observed}, maximum {maximum}"
    )]
    Limit {
        /// Resource category that exceeded its limit.
        kind: LimitKind,
        /// Observed or requested amount.
        observed: u64,
        /// Configured maximum.
        maximum: u64,
    },
    /// The reopened candidate did not reproduce the requested properties.
    #[error("the edited iWork document properties failed verification")]
    Verification,
    /// The patch does not belong to this exact immutable package artifact.
    #[error("the iWork document-properties patch does not match the exact source package")]
    PatchConflict,
}

/// A well-formed request this family's route refuses, classified by
/// [`Refusal::kind`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, ThisError)]
#[non_exhaustive]
pub enum Refusal {
    /// A value holds a NUL character, which a property list cannot carry.
    #[error("an iWork document property cannot contain a NUL character")]
    InvalidValue,
    /// A show title in the presentation takes precedence over the sidecar.
    #[error("the title is stored in the Keynote show")]
    ShowTitle,
    /// A keyword holds `;` or `,`, or surrounding whitespace, which the
    /// one `Keywords` string cannot keep apart from its neighbours
    /// (`litchi_core::metadata::keywords::join`).
    #[error("an iWork keyword cannot be stored in the separated Keywords string")]
    InvalidKeyword,
}

impl Refusal {
    /// The shared refusal kind litchi-ops classifies this reason by.
    #[must_use]
    pub const fn kind(&self) -> litchi_core::edit::RefusalKind {
        use litchi_core::edit::RefusalKind;
        match self {
            Self::ShowTitle => RefusalKind::UnsupportedProperty,
            Self::InvalidValue { .. } | Self::InvalidKeyword { .. } => RefusalKind::InvalidValue,
        }
    }
}

impl From<Refusal> for Error {
    fn from(refusal: Refusal) -> Self {
        Self::Refused(refusal)
    }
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
            return Err(Refusal::InvalidValue.into());
        }
        self.fields[field as usize] = Change::Set(value.map(str::to_owned));
        Ok(())
    }

    pub fn set_title(&mut self, value: Option<&str>) -> Result<(), Error> {
        self.stage(Field::Title, value)
    }

    pub fn set_author(&mut self, value: Option<&str>) -> Result<(), Error> {
        self.stage(Field::Author, value)
    }

    pub fn set_description(&mut self, value: Option<&str>) -> Result<(), Error> {
        self.stage(Field::Description, value)
    }

    pub fn set_keywords(&mut self, keywords: &[String]) -> Result<(), Error> {
        if keywords.iter().any(|keyword| keyword.contains('\0')) {
            return Err(Refusal::InvalidValue.into());
        }
        let value = if keywords.is_empty() {
            None
        } else {
            Some(
                litchi_core::metadata::keywords::join(keywords)
                    .map_err(|_| Refusal::InvalidKeyword)?,
            )
        };
        self.fields[Field::Keywords as usize] = Change::Set(value);
        Ok(())
    }

    pub fn regenerate_document_identifier(&mut self) {
        let uuid = litchi_core::id::generate_guid_braced();
        self.identifier = Some(uuid[1..uuid.len() - 1].to_owned());
    }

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
                        return Err(Refusal::ShowTitle.into());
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

pub fn rewrite(
    source: &SourceCatalog,
    properties: &[u8],
    identifier: Option<&str>,
) -> Result<std::sync::Arc<[u8]>, Error> {
    if properties.len() > MAX_PROPERTIES_BYTES {
        return Err(Error::Limit {
            kind: LimitKind::PropertiesBytes,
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

/// The property-list codec lives in the app crates. Bind their package types
/// and readers to the same transaction without exposing raw ZIP access.
#[doc(hidden)]
#[macro_export]
macro_rules! document_metadata_editor {
    ($source:ident, $read:ident, $reopen:ident) => {
        impl Edit<'_> {
            /// Set the title, or remove it with `None`. NUL is refused.
            pub fn set_title(&mut self, value: Option<&str>) -> Result<&mut Self, Error> {
                self.changes.set_title(value)?;
                Ok(self)
            }

            /// Set the author, or remove it with `None`. NUL is refused.
            pub fn set_author(&mut self, value: Option<&str>) -> Result<&mut Self, Error> {
                self.changes.set_author(value)?;
                Ok(self)
            }

            /// Set the description, or remove it with `None`. NUL is refused.
            pub fn set_description(&mut self, value: Option<&str>) -> Result<&mut Self, Error> {
                self.changes.set_description(value)?;
                Ok(self)
            }

            /// Set keywords, or remove them with an empty list. Empty keywords,
            /// surrounding whitespace, commas, semicolons and NUL are refused.
            pub fn set_keywords(&mut self, value: &[String]) -> Result<&mut Self, Error> {
                self.changes.set_keywords(value)?;
                Ok(self)
            }

            /// Give a separately saved copy a new document UUID. The revision,
            /// private UUID and IWA version remain unchanged.
            pub fn regenerate_document_identifier(&mut self) -> &mut Self {
                self.changes.regenerate_document_identifier();
                self
            }

            /// Publish the edit and verify the reopened package under its original limits.
            ///
            /// # Errors
            ///
            /// Fails on malformed metadata, unsupported edits, limit violations
            /// or a mismatch with the application reader.
            pub fn commit(mut self) -> Result<Commit, Error> {
                let catalog = $source(self.package)?;
                let expected = if self.changes.staged() == 0 {
                    None
                } else {
                    let (mut current, show_title) = $read(self.package)?;
                    self.changes
                        .prepare(&mut current, show_title)?
                        .then_some(current)
                };
                let changed = expected.is_some();
                let package = if let Some(expected) = expected {
                    let mut properties = match $crate::metadata::properties(catalog)? {
                        Some(data) => plist::Value::from_reader(std::io::Cursor::new(data))
                            .ok()
                            .and_then(plist::Value::into_dictionary)
                            .ok_or(Error::InvalidSource)?,
                        None => plist::Dictionary::new(),
                    };
                    let new_id = self.changes.changes_identifier();
                    self.changes.write(|key, value| {
                        if let Some(value) = value {
                            properties.insert(key.to_owned(), plist::Value::String(value));
                        } else {
                            properties.remove(key);
                        }
                    });
                    let mut encoded = Vec::new();
                    plist::Value::Dictionary(properties)
                        .to_writer_binary(&mut encoded)
                        .map_err(|_| Error::InvalidSource)?;
                    let identifier = expected.identifier.as_deref().filter(|_| new_id);
                    let bytes = $crate::metadata::rewrite(catalog, &encoded, identifier)?;
                    let candidate = $reopen(self.package, bytes)?;
                    if $read(&candidate)?.0 != expected {
                        return Err(Error::Verification);
                    }
                    candidate
                } else {
                    self.package.clone()
                };
                let patch = Patch {
                    source: catalog.source_owner(),
                    target: $source(&package)?.source_owner(),
                };
                Ok(Commit::new(package, patch, Diagnostics::new(changed)))
            }
        }

        impl Patch {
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

        impl Package {
            /// Stage an edit of the document's metadata sidecars.
            #[must_use]
            pub fn edit_metadata(&self) -> Edit<'_> {
                Edit {
                    package: self,
                    changes: Default::default(),
                }
            }

            /// Replay a patch against its exact source.
            ///
            /// # Errors
            ///
            /// Returns a conflict for a different source or a verification
            /// error if the target cannot reopen under this package's limits.
            pub fn apply_metadata(&self, patch: &Patch) -> Result<Commit, Error> {
                if $source(self)?.source_owner() != patch.source {
                    return Err(Error::PatchConflict);
                }
                let changed = !patch.is_noop();
                let package = if changed {
                    $reopen(self, patch.target.as_slice().into())?
                } else {
                    self.clone()
                };
                Ok(Commit::new(
                    package,
                    patch.clone(),
                    Diagnostics::new(changed),
                ))
            }
        }
    };
}
