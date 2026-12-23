//! Document property assignments through the ODT metadata transaction.

use super::{
    Code, Commit, LimitKind, MetadataField, Odt, Patch, Props, Result, SemanticLimits, bound,
    coerce_text, metadata_error, odf_error, refusal, spec, wrong,
};

/// The `/metadata` keys and the fields they write.
const METADATA_KEYS: [(&str, MetadataField); 7] = [
    ("title", MetadataField::Title),
    ("subject", MetadataField::Subject),
    ("description", MetadataField::Description),
    ("author", MetadataField::Author),
    ("lastModifiedBy", MetadataField::LastModifiedBy),
    ("language", MetadataField::Language),
    ("keywords", MetadataField::Keywords),
];

/// Commit `/metadata` assignments through the leaf metadata family.
pub(super) fn set_metadata(file: &Odt, props: &Props<'_>, limits: &SemanticLimits) -> Result<Commit> {
    if props.is_empty() {
        return Err(refusal(
            Code::InvalidArgument,
            "a metadata set needs at least one property",
        ));
    }
    bound(LimitKind::Operations, props.len(), limits.max_operations())?;
    let mut edit = file.package()?.edit_metadata();
    for (key, value) in props.iter() {
        let name = key.as_str();
        let Some((key, field)) = METADATA_KEYS
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case(name))
        else {
            let readable = spec::METADATA_PROPS
                .iter()
                .any(|spec| spec.name.eq_ignore_ascii_case(name));
            return Err(if readable {
                refusal(
                    Code::UnsupportedCapability,
                    "the ODT metadata property is read-only",
                )
            } else {
                refusal(
                    Code::UnsupportedProperty,
                    "the metadata key is not an ODT document property",
                )
                .with_suggestion(
                    "use title, subject, description, author, lastModifiedBy, language or keywords",
                )
            }
            .with_property_wire(name.to_owned()));
        };
        if *field == MetadataField::Keywords {
            let keywords = crate::props::keyword_list(value).ok_or_else(|| wrong(key))?;
            edit.set_keywords(&keywords).map_err(metadata_error)?;
            continue;
        }
        let value = coerce_text(value, key)?;
        edit.set(*field, value.as_deref()).map_err(metadata_error)?;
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
