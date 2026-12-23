//! Document property assignments through the ODT metadata transaction.

use super::{
    Code, Commit, Kind, LimitKind, MetadataField, Odt, Patch, Props, Result, SemanticLimits, bound,
    coerce_text, metadata_error, odf_error, refusal, spec, wrong,
};
use crate::PropValue;
use crate::format::odt::{OdtOwner, document};

/// Writable prefix of the shared document and metadata property table.
static TEXT_FIELDS: [MetadataField; 6] = [
    MetadataField::Title,
    MetadataField::Subject,
    MetadataField::Description,
    MetadataField::Author,
    MetadataField::LastModifiedBy,
    MetadataField::Language,
];

pub(super) fn set(
    file: &Odt,
    kind: Kind,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    if props.is_empty() {
        return Err(refusal(
            Code::InvalidArgument,
            "a metadata set needs at least one property",
        ));
    }
    bound(LimitKind::Operations, props.len(), limits.max_operations())?;
    let mut values = [None; TEXT_FIELDS.len() + 1];
    let mut bytes = 0usize;
    for (key, value) in props.iter() {
        let name = key.as_str();
        let index = spec::METADATA_PROPS
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(name))
            .filter(|i| kind == Kind::Metadata || document::INDICES.contains(i));
        let Some(slot) = index.and_then(|i| values.get_mut(i)) else {
            let error = if index.is_some() && kind == Kind::Metadata {
                refusal(
                    Code::UnsupportedCapability,
                    "the ODT metadata property is read-only",
                )
            } else {
                refusal(
                    Code::UnsupportedProperty,
                    "the property is not writable in ODT metadata",
                )
                .with_suggestion(
                    "use title, subject, description, author, lastModifiedBy or keywords",
                )
            };
            return Err(error.with_property_wire(name.to_owned()));
        };
        if slot.replace(value).is_some() {
            return Err(refusal(
                Code::InvalidArgument,
                "a metadata property was assigned more than once",
            )
            .with_property_wire(name.to_owned()));
        }
        if kind == Kind::Document {
            bytes = match value {
                PropValue::Text(text) => bytes.saturating_add(text.len()),
                PropValue::List(items) => {
                    items.iter().fold(bytes, |n, s| n.saturating_add(s.len()))
                },
                _ => bytes,
            };
            bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
        }
    }

    // Keep /metadata available for repairs even if the full projection
    // cannot be decoded.
    let document = kind == Kind::Document;
    let original = if document {
        let owner = file.owner();
        owner
            .finish(match owner {
                OdtOwner::Eager(doc) => doc.odf_metadata(),
                #[cfg(any(unix, windows))]
                OdtOwner::Source(doc) => doc.odf_metadata(),
            })?
            .unwrap_or_default()
    } else {
        Default::default()
    };

    let mut edit = file.package()?.edit_metadata();
    if let Some(value) = values[TEXT_FIELDS.len()] {
        let keywords = match value {
            PropValue::List(items) if document => items.to_vec(),
            _ => crate::props::keyword_list(value).ok_or_else(|| wrong("keywords"))?,
        };
        if !document || keywords != original.keywords {
            if document && keywords.iter().any(String::is_empty) {
                return Err(
                    refusal(Code::InvalidValue, "an ODT keyword cannot be empty")
                        .with_property_wire("keywords"),
                );
            }
            edit.set_keywords(&keywords).map_err(metadata_error)?;
        }
    }

    // Resolve both assignments against the original fields. An inferred
    // author needs an explicit element when the editor changes.
    let mut text = [const { None }; TEXT_FIELDS.len()];
    for (i, slot) in text.iter_mut().enumerate() {
        if let Some(value) = values[i] {
            *slot = Some(coerce_text(value, spec::METADATA_PROPS[i].name)?);
        }
    }
    let final_editor = text[4].as_ref().unwrap_or(&original.creator);
    if document && text[3] == Some(None) && final_editor.is_some() {
        return Err(refusal(
            Code::InvalidValue,
            "clear lastModifiedBy as well to remove the fallback author",
        )
        .with_property_wire("author"));
    }
    let author = if &original.creator == final_editor {
        original
            .initial_creator
            .as_ref()
            .or(original.creator.as_ref())
    } else {
        original.initial_creator.as_ref()
    };
    let current = [
        original.title.as_ref(),
        original.subject.as_ref(),
        original.description.as_ref(),
        author,
        original.creator.as_ref(),
        original.language.as_ref(),
    ];
    for ((field, value), old) in TEXT_FIELDS.iter().zip(text).zip(current) {
        if let Some(value) = value
            && (!document || value.as_ref() != old)
        {
            edit.set(*field, value.as_deref()).map_err(metadata_error)?;
        }
    }
    let native = edit.commit().map_err(odf_error)?;
    let changed = native.diagnostics().changed();
    let (package, patch) = native.into_parts();
    let snapshot_bytes = if changed { package.as_bytes().len() } else { 0 };
    bound(
        LimitKind::SnapshotBytes,
        snapshot_bytes,
        limits.max_snapshot_bytes(),
    )?;
    let after = if changed {
        file.adopt(package)?
    } else {
        file.clone()
    };
    file.check_source()?;
    Ok(Commit {
        before: file.clone(),
        after,
        patch: Patch::Metadata(patch),
        operations: props.len(),
        snapshot_bytes,
    })
}
