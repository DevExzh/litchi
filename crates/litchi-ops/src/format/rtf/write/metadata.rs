//! The `/metadata` set path of the RTF adapter over the native typed
//! information-group edit (`litchi_rtf::Package::edit_info`).
//!
//! `set("/metadata", props)` stages each key on one native edit and commits
//! once: the leaf rewrites only the `\info` members whose value changes and
//! keeps every other byte, including members it does not interpret. The keys
//! are the root-metadata spellings the OLE and OOXML formats accept (matched
//! ASCII case-insensitively): `title`, `subject`, `author`, `manager`,
//! `company`, `lastModifiedBy` (`\operator`), `category`, `description`
//! (`\doccomm`), `keywords` (a list, or text split at `;` and `,`, stored
//! joined with `, `), `created` (`\creatim`), `modified` (`\revtim`),
//! `lastPrinted` (`\printim`), `revisionNumber` (`\version`) and `version`
//! (`\vern`). Timestamps take RFC 3339 or zone-less ISO 8601 text; RTF times
//! carry no zone, so an instant is stored as its UTC clock reading. `null`
//! removes a member. Keys the information group has no member for are a
//! typed `unsupported_capability`; an unknown key is `unsupported_property`.
//! A set never stamps `modified`.

use litchi_core::FileFormat;
use litchi_rtf::edit::{InfoEdit, InfoNumber, InfoText, InfoTime};
use litchi_rtf::metadata::Timestamp;

use super::{Commit, patch_snapshot_bytes};
use crate::error::{Code, Error, Result};
use crate::format::rtf::Rtf;
use crate::props::{PropValue, Props};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};

/// Whether `target` is exactly the `/metadata` path.
pub(super) fn is_target(target: &TargetArg<'_>) -> bool {
    target.path().is_some_and(|path| {
        let path = path.path();
        path.is_absolute()
            && matches!(path.steps(), [step]
                if step.predicates().is_empty() && step.name().eq_ignore_ascii_case("metadata"))
    })
}

/// The information-group member a key writes.
#[derive(Debug, Clone, Copy)]
enum Member {
    Text(InfoText),
    Keywords,
    Time(InfoTime),
    Number(InfoNumber),
}

/// The keys and the members they write.
const KEYS: [(&str, Member); 16] = [
    ("author", Member::Text(InfoText::Author)),
    ("category", Member::Text(InfoText::Category)),
    ("company", Member::Text(InfoText::Company)),
    ("created", Member::Time(InfoTime::Creation)),
    ("description", Member::Text(InfoText::DocumentComment)),
    ("extended.company", Member::Text(InfoText::Company)),
    ("extended.manager", Member::Text(InfoText::Manager)),
    ("keywords", Member::Keywords),
    ("lastModifiedBy", Member::Text(InfoText::Operator)),
    ("lastPrinted", Member::Time(InfoTime::Print)),
    ("manager", Member::Text(InfoText::Manager)),
    ("modified", Member::Time(InfoTime::Revision)),
    ("revisionNumber", Member::Number(InfoNumber::Version)),
    ("subject", Member::Text(InfoText::Subject)),
    ("title", Member::Text(InfoText::Title)),
    ("version", Member::Number(InfoNumber::InternalVersion)),
];

/// Root-metadata keys of the other formats that the information group has
/// no member for.
const UNOWNED: [&str; 6] = [
    "application",
    "contentStatus",
    "contentType",
    "extended.template",
    "language",
    "template",
];

fn member(name: &str) -> Result<Member> {
    if let Some((_, member)) = KEYS.iter().find(|(key, _)| key.eq_ignore_ascii_case(name)) {
        return Ok(*member);
    }
    let unowned = UNOWNED.iter().any(|key| key.eq_ignore_ascii_case(name))
        || name
            .get(..7)
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case("custom."));
    if unowned {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "the RTF information group has no member for this metadata key",
        )
        .with_property_wire(name.to_owned())
        .with_format(FileFormat::Rtf));
    }
    Err(Error::new(
        Code::UnsupportedProperty,
        "the metadata key is not supported by the RTF information group",
    )
    .with_property_wire(name.to_owned())
    .with_format(FileFormat::Rtf)
    .with_suggestion("use a root-metadata key such as `title` or `author`"))
}

fn wrong_kind(name: &str, expected: &str) -> Error {
    Error::new(
        Code::InvalidValue,
        format!("the metadata property requires {expected}"),
    )
    .with_property_wire(name.to_owned())
    .with_format(FileFormat::Rtf)
}

fn native(error: litchi_rtf::edit::Error, name: &str) -> Error {
    Error::from(error)
        .with_property_wire(name.to_owned())
        .with_format(FileFormat::Rtf)
}

fn timestamp(name: &str, value: &PropValue<'_>) -> Result<Option<Timestamp>> {
    use chrono::{Datelike, Timelike};
    let text = match value {
        PropValue::Null => return Ok(None),
        PropValue::Text(text) => text,
        _ => return Err(wrong_kind(name, "RFC 3339 or ISO 8601 date-time text")),
    };
    let clock = litchi_core::metadata::Timestamp::parse(text)
        .map_err(|_| wrong_kind(name, "RFC 3339 or ISO 8601 date-time text"))?
        .naive();
    let component = |value: u32| i32::try_from(value).ok();
    Ok(Some(Timestamp {
        year: Some(clock.year()),
        month: component(clock.month()),
        day: component(clock.day()),
        hour: component(clock.hour()),
        minute: component(clock.minute()),
        second: component(clock.second()),
    }))
}

fn number(name: &str, value: &PropValue<'_>) -> Result<Option<u32>> {
    match value {
        PropValue::Null => Ok(None),
        PropValue::Int(value) => u32::try_from(*value)
            .map(Some)
            .map_err(|_| wrong_kind(name, "a non-negative integer")),
        PropValue::Unsigned(value) => u32::try_from(*value)
            .map(Some)
            .map_err(|_| wrong_kind(name, "a non-negative integer")),
        PropValue::Text(text) => text
            .trim()
            .parse()
            .map(Some)
            .map_err(|_| wrong_kind(name, "a non-negative integer")),
        _ => Err(wrong_kind(name, "a non-negative integer")),
    }
}

fn stage(edit: &mut InfoEdit, name: &str, value: &PropValue<'_>) -> Result<()> {
    match member(name)? {
        Member::Text(member) => {
            let text = match value {
                PropValue::Null => None,
                PropValue::Text(text) => Some(text.as_ref()),
                _ => return Err(wrong_kind(name, "text")),
            };
            edit.set_text(member, text)
                .map_err(|error| native(error, name))?;
        },
        Member::Keywords => {
            use litchi_core::metadata::keywords;
            let list = crate::props::keyword_list(value)
                .ok_or_else(|| wrong_kind(name, "text or a list"))?;
            let joined = if list.is_empty() {
                None
            } else {
                Some(keywords::join(&list).map_err(|_| {
                    Error::new(
                        Code::InvalidValue,
                        "a keyword holds ';' or ',' or surrounding whitespace, which the RTF keyword text cannot keep",
                    )
                    .with_property_wire(name.to_owned())
                    .with_format(FileFormat::Rtf)
                })?)
            };
            edit.set_text(InfoText::Keywords, joined.as_deref())
                .map_err(|error| native(error, name))?;
        },
        Member::Time(member) => {
            edit.set_time(member, timestamp(name, value)?)
                .map_err(|error| native(error, name))?;
        },
        Member::Number(member) => {
            edit.set_number(member, number(name, value)?)
                .map_err(|error| native(error, name))?;
        },
    }
    Ok(())
}

/// Apply `props` to the information group through one native edit.
pub(super) fn set(file: &Rtf, props: &Props<'_>, limits: &SemanticLimits) -> Result<Commit> {
    if props.is_empty() {
        return Err(Error::new(
            Code::InvalidArgument,
            "a metadata set needs at least one property",
        )
        .with_format(FileFormat::Rtf));
    }
    if props.len() > limits.max_operations() {
        return Err(TransactionError::Limit {
            kind: LimitKind::Operations,
            observed: props.len(),
            maximum: limits.max_operations(),
        }
        .into());
    }
    let mut edit = file.0.package.edit_info();
    for (key, value) in props.iter() {
        stage(&mut edit, key.as_str(), value)?;
    }
    let native = edit.commit().map_err(Error::from)?;
    let changed = native.diagnostics().changed();
    let (package, patch) = native.into_parts();
    let snapshot_bytes = patch_snapshot_bytes(&patch);
    if snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(TransactionError::Limit {
            kind: LimitKind::SnapshotBytes,
            observed: snapshot_bytes,
            maximum: limits.max_snapshot_bytes(),
        }
        .into());
    }
    let after = if changed {
        file.with_package(package)
    } else {
        file.clone()
    };
    file.check_source()?;
    Ok(Commit {
        before: file.clone(),
        after,
        patch,
        operations: props.len(),
        snapshot_bytes,
    })
}
