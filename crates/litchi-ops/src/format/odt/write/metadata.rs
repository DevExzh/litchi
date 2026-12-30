//! Document property assignments through the ODT metadata transaction.

use super::{
    Code, Commit, Kind, LimitKind, MetadataField, Odt, Patch, Props, Result, SemanticLimits, bound,
    coerce_text, metadata_error, odf_error, refusal, spec, wrong,
};
use crate::format::odt::{OdtOwner, document};
use crate::{Error, PropValue};
use litchi_odt::metadata::Edit;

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
    replay: bool,
) -> Result<Commit> {
    if props.is_empty() {
        return Err(refusal(
            Code::InvalidArgument,
            "a metadata set needs at least one property",
        ));
    }
    bound(LimitKind::Operations, props.len(), limits.max_operations())?;
    if kind == Kind::Metadata {
        crate::node::metadata::check_keys(props, file.format())?;
    }
    let mut page = super::page::Page::default();
    let mut defaults = super::defaults::Assignments::new(replay);
    let has = |table: &[crate::node::spec::PropSpec]| {
        kind == Kind::Document
            && props.iter().any(|(k, _)| {
                table
                    .iter()
                    .any(|p| p.name.eq_ignore_ascii_case(k.as_str()))
            })
    };
    let mut prepared = None;
    let page_keys = has(document::PAGE_PROPS);
    if has(document::DEFAULT_PROPS) || (page_keys && !file.is_flat()) {
        if let Some(flat) = file.flat() {
            if let Some(expanded) = flat.with_style_container().map_err(super::core_error)? {
                prepared = Some(Odt::from_flat_document(expanded, file.origin().cloned())?);
            }
        } else if let Some(expanded) = file.package()?.with_style_container().map_err(odf_error)? {
            prepared = Some(file.adopt(expanded)?);
        }
    }
    if page_keys
        && let Some(flat) = prepared.as_ref().unwrap_or(file).flat()
        && let Some(expanded) = flat.with_page_containers().map_err(super::core_error)?
    {
        prepared = Some(Odt::from_flat_document(expanded, file.origin().cloned())?);
    }
    let source = prepared.as_ref().unwrap_or(file);
    let mut edit = if source.is_flat() {
        Edit::for_flat_projection(source.package()?)
    } else {
        source.package()?.edit_metadata()
    };
    let mut values = [None; TEXT_FIELDS.len() + 1];
    let mut bytes = 0usize;
    for (key, value) in props.iter() {
        let name = key.as_str();
        if kind == Kind::Document && (page.accept(name, value)? || defaults.accept(name, value)?) {
            continue;
        }
        let index = spec::METADATA_PROPS
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(name))
            .filter(|i| kind == Kind::Metadata || document::INDICES.contains(i));
        let Some(i) = index.filter(|&i| i < values.len()) else {
            let error = if name.eq_ignore_ascii_case("docDefaults.font.hAnsi") {
                refusal(
                    Code::UnsupportedProperty,
                    "ODT uses one Western font for ASCII and high ANSI text",
                )
            } else if index.is_some() && kind == Kind::Metadata {
                refusal(
                    Code::UnsupportedCapability,
                    "the ODT metadata property is read-only",
                )
            } else {
                refusal(
                    Code::UnsupportedProperty,
                    "the property is not writable in ODT metadata",
                )
                .with_suggestion(if kind == Kind::Metadata {
                    "use title, subject, description, author, lastModifiedBy, language or keywords"
                } else {
                    "use title, subject, description, author, lastModifiedBy or keywords"
                })
            };
            return Err(error.with_property_wire(name.to_owned()));
        };
        let key = spec::METADATA_PROPS[i].name;
        if kind == Kind::Metadata {
            // This path validates every assignment in order. The leaf
            // retains the last value for each field, including keywords.
            if let Some(&field) = TEXT_FIELDS.get(i) {
                let text = coerce_text(value, key)?;
                edit.set(field, text.as_deref())
                    .map_err(|e| field_error(e, key))?;
            } else {
                let words = crate::props::keyword_list(value).ok_or_else(|| wrong(key))?;
                edit.set_keywords(&words).map_err(|e| field_error(e, key))?;
            }
            continue;
        }
        if values[i].replace(value).is_some() {
            return Err(refusal(
                Code::InvalidArgument,
                "a metadata property was assigned more than once",
            )
            .with_property_wire(name.to_owned()));
        }
        bytes = match value {
            PropValue::Text(text) => bytes.saturating_add(text.len()),
            PropValue::List(items) => items.iter().fold(bytes, |n, s| n.saturating_add(s.len())),
            _ => bytes,
        };
        bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())
            .map_err(|error| error.with_property_wire(key))?;
    }
    if kind == Kind::Document {
        if values.iter().any(Option::is_some) {
            stage_document(file, &mut edit, values)?;
        }
        defaults.stage(source, &mut edit)?;
        page.stage(source, &mut edit)?;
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
        source.adopt(package)?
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

fn field_error(mut error: litchi_odf_common::Error, key: &'static str) -> Error {
    if let litchi_odf_common::Error::Core(litchi_core::Error::InvalidFormat(message)) = &mut error {
        *message = format!("{key} — {message}");
    }
    metadata_error(error).with_property_wire(key)
}

fn stage_document(
    file: &Odt,
    edit: &mut Edit,
    values: [Option<&PropValue<'_>>; TEXT_FIELDS.len() + 1],
) -> Result<()> {
    let owner = file.owner();
    let original = owner
        .finish(match owner {
            OdtOwner::Eager(doc) => doc.odf_metadata(),
            #[cfg(any(unix, windows))]
            OdtOwner::Source(doc) => doc.odf_metadata(),
        })?
        .unwrap_or_default();
    if let Some(value) = values[TEXT_FIELDS.len()] {
        let keywords = match value {
            PropValue::List(items) => items.to_vec(),
            _ => crate::props::keyword_list(value).ok_or_else(|| wrong("keywords"))?,
        };
        if keywords != original.keywords {
            if keywords.iter().any(String::is_empty) {
                return Err(
                    refusal(Code::InvalidValue, "an ODT keyword cannot be empty")
                        .with_property_wire("keywords"),
                );
            }
            edit.set_keywords(&keywords)
                .map_err(|e| field_error(e, "keywords"))?;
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
    if text[3] == Some(None) && final_editor.is_some() {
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
    for (i, ((field, value), old)) in TEXT_FIELDS.iter().zip(text).zip(current).enumerate() {
        if let Some(value) = value
            && value.as_ref() != old
        {
            edit.set(*field, value.as_deref())
                .map_err(|e| field_error(e, spec::METADATA_PROPS[i].name))?;
        }
    }
    Ok(())
}
