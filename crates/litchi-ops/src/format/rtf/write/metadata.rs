//! The `/` and `/metadata` set paths of the RTF adapter over the native typed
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
//! typed `unsupported_capability` on `/metadata` and `unsupported_property` on `/`.
//! A set never stamps `modified`.

use litchi_core::FileFormat;
use litchi_rtf::edit::{InfoEdit, InfoNumber, InfoText, InfoTime};
use litchi_rtf::metadata::{Info, Timestamp};

use super::appearance::unsupported;
use crate::format::rtf::document::{self, KEYS, Member};
use crate::format::rtf::timestamp_to_naive;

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

static EXTRA: [(&str, Member); 4] = [
    ("company", Member::Text(InfoText::Company)),
    ("manager", Member::Text(InfoText::Manager)),
    ("lastPrinted", Member::Time(InfoTime::Print)),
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

fn member(name: &str, root: bool) -> Result<Member> {
    let aliases = if root { &EXTRA[..2] } else { &EXTRA[..] };
    if let Some((_, member)) = KEYS
        .iter()
        .chain(aliases)
        .find(|(key, _)| key.eq_ignore_ascii_case(name))
    {
        return Ok(*member);
    }
    let unowned = UNOWNED.iter().any(|key| key.eq_ignore_ascii_case(name))
        || name
            .get(..7)
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case("custom."));
    if !root && unowned {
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

fn timestamp(name: &str, value: &PropValue<'_>, root: bool) -> Result<Option<Timestamp>> {
    let text = match value {
        PropValue::Null => return Ok(None),
        PropValue::Text(text) => text,
        _ => return Err(wrong_kind(name, "RFC 3339 or ISO 8601 date-time text")),
    };
    let clock = litchi_core::metadata::Timestamp::parse(text)
        .map_err(|_| wrong_kind(name, "RFC 3339 or ISO 8601 date-time text"))?
        .clock();
    if root && (clock.second > 59 || clock.nanosecond != 0) {
        return Err(unsupported(
            name,
            "Word stores RTF document timestamps to the minute",
        ));
    }
    Ok(Some(Timestamp {
        year: Some(clock.year),
        month: Some(clock.month.into()),
        day: Some(clock.day.into()),
        hour: Some(clock.hour.into()),
        minute: Some(clock.minute.into()),
        second: Some(clock.second.min(59).into()),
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

fn set_text(
    edit: &mut InfoEdit,
    member: InfoText,
    name: &str,
    text: Option<&str>,
    root: bool,
) -> Result<()> {
    if root && text.is_some_and(|s| s.chars().any(char::is_control)) {
        return Err(unsupported(
            name,
            "RTF information text cannot contain control characters",
        ));
    }
    // Word truncates the displayed document comment at 256 UTF-16
    // units and the other information strings at 255.
    let limit = if member == InfoText::DocumentComment {
        256
    } else {
        255
    };
    if root && text.is_some_and(|s| s.encode_utf16().nth(limit).is_some()) {
        return Err(unsupported(
            name,
            "Word would truncate this RTF document property",
        ));
    }
    edit.set_text(member, text).map_err(|e| native(e, name))?;
    Ok(())
}

fn stage(
    edit: &mut InfoEdit,
    name: &str,
    value: &PropValue<'_>,
    field: Member,
    info: &Info<'_>,
    root: bool,
) -> Result<()> {
    match field {
        Member::Text(member) => {
            let number;
            let text = match value {
                PropValue::Null => None,
                PropValue::Text(text) => Some(text.as_ref()),
                PropValue::Int(_) | PropValue::Unsigned(_) if root => {
                    number = value.to_string();
                    Some(number.as_str())
                },
                _ => return Err(wrong_kind(name, "text")),
            };
            let prior = document::text(info, member);
            if prior == text
                || (!root
                    && member == InfoText::DocumentComment
                    && prior.is_none()
                    && text == info.comment.as_deref())
            {
                return Ok(());
            }
            set_text(edit, member, name, text, root)?;
        },
        Member::Keywords => {
            use litchi_core::metadata::keywords;
            let list = crate::props::keyword_list(value)
                .ok_or_else(|| wrong_kind(name, "text or a list"))?;
            if let Some(raw) = info.keywords.as_deref()
                && !list.is_empty()
                && keywords::split(raw) == list
            {
                return Ok(());
            }
            let joined = if list.is_empty() {
                None
            } else {
                Some(keywords::join(&list).map_err(|_| {
                    Error::new(
                        if root { Code::UnsupportedProperty } else { Code::InvalidValue },
                        "a keyword holds ';' or ',' or surrounding whitespace, which the RTF keyword text cannot keep",
                    )
                    .with_property_wire(name.to_owned())
                    .with_format(FileFormat::Rtf)
                })?)
            };
            set_text(edit, InfoText::Keywords, name, joined.as_deref(), root)?;
        },
        Member::Time(member) => {
            let time = timestamp(name, value, root)?;
            if let Some(clock) = time {
                let old = match member {
                    InfoTime::Creation => info.creation_timestamp,
                    InfoTime::Revision => info.revision_timestamp,
                    InfoTime::Print => info.print_timestamp,
                    _ => None,
                };
                // The producer may have omitted trailing zero components.
                if let Some(stored) = timestamp_to_naive(old)
                    && Some(stored) == timestamp_to_naive(time)
                {
                    return Ok(());
                }
                if root
                    && (clock.second != Some(0)
                        || !clock.year.is_some_and(|y| (1900..=2411).contains(&y)))
                {
                    return Err(unsupported(
                        name,
                        "Word stores RTF dates from 1900 through 2411 to the minute",
                    ));
                }
            }
            edit.set_time(member, time)
                .map_err(|error| native(error, name))?;
        },
        Member::Number(member) => {
            let number = number(name, value)?;
            // Word opens a file with \version31682 at revision 1.
            if member == InfoNumber::Version
                && number.is_some_and(|n| !(1..=31681).contains(&n))
                && info.version != number
            {
                return Err(wrong_kind(name, "a revision number from 1 to 31681"));
            }
            edit.set_number(member, number)
                .map_err(|error| native(error, name))?;
        },
    }
    Ok(())
}

/// Start with the same information-group transaction as a set on a blank
/// file. No input field may disappear when converting to RTF's clock.
pub(in crate::format::rtf) fn create(file: Rtf, mut data: litchi_core::Metadata) -> Result<Rtf> {
    use crate::node::{Value, metadata};
    let format = FileFormat::Rtf;
    let unsupported = || {
        Error::new(
            Code::UnsupportedCapability,
            "supply only fields stored in the RTF information group and use whole seconds",
        )
        .with_format(format)
    };
    if [data.created, data.modified, data.last_printed]
        .into_iter()
        .flatten()
        .any(|time| time.clock().nanosecond != 0 || time.clock().second > 59)
    {
        return Err(unsupported());
    }
    let mut props = Props::new();
    for (i, field) in metadata::fields(format).iter().enumerate() {
        let value = match metadata::take(&mut data, format, i) {
            Some(Value::Text(s)) => PropValue::Text(s),
            Some(Value::List(list)) => PropValue::List(list),
            None => continue,
            _ => return Err(unsupported()),
        };
        props.push(crate::Key::wire(field.name), value);
    }
    if data.has_data() {
        return Err(unsupported());
    }
    if props.is_empty() {
        return Ok(file);
    }
    Ok(set(&file, &props, &SemanticLimits::default(), false)?.after)
}

/// Apply `props` to the information group through one native edit.
pub(super) fn set(
    file: &Rtf,
    props: &Props<'_>,
    limits: &SemanticLimits,
    root: bool,
) -> Result<Commit> {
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
    let current = file.document().info();
    let mut seen = Vec::new();
    // Validate aliases before a refused value can be removed by warning mode.
    for (key, _) in props.iter() {
        let name = key.as_str();
        let field = member(name, root)?;
        if seen.contains(&field) {
            return Err(Error::new(
                Code::InvalidArgument,
                "a document property was assigned more than once",
            )
            .with_property_wire(name)
            .with_format(FileFormat::Rtf));
        }
        seen.push(field);
    }
    for ((key, value), field) in props.iter().zip(&seen) {
        stage(&mut edit, key.as_str(), value, *field, current, root)?;
    }
    let native = edit.commit().map_err(|error| {
        if root && let litchi_rtf::edit::Error::Refused(reason) = &error {
            // A source-dependent refusal may affect only one destination.
            // Isolate it on the original input so warning mode keeps the rest.
            for ((key, value), field) in props.iter().zip(seen) {
                let mut single = file.package().edit_info();
                if stage(&mut single, key.as_str(), value, field, current, root).is_ok()
                    && single.commit().is_err()
                {
                    return unsupported(key.as_str(), reason.reason());
                }
            }
        }
        Error::from(error)
    })?;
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

/// Check the same value admission as a set on a new document. No source
/// bytes are scanned, and a bad member cannot hide its neighbours.
pub(crate) fn filter_replay(file: &Rtf, props: &mut Props<'_>) -> bool {
    let info = file.document().info();
    if let Some(revision) = info.revision {
        props.push(crate::Key::wire("version"), revision.to_string());
    }
    if let Some(time) = timestamp_to_naive(info.print_timestamp) {
        props.push(crate::Key::wire("lastPrinted"), time.to_string());
    }
    let mut omitted = (info.print_timestamp.is_some()
        && timestamp_to_naive(info.print_timestamp).is_none())
        || (info.creation_timestamp.is_some() && props.get(crate::Key::wire("created")).is_none())
        || (info.revision_timestamp.is_some() && props.get(crate::Key::wire("modified")).is_none());
    if !props.is_empty() {
        let mut edit = file.package().edit_info();
        let blank = Info::default();
        props.retain(&mut |name, value| {
            let valid = member(name, false)
                .and_then(|field| stage(&mut edit, name, value, field, &blank, true))
                .is_ok();
            omitted |= !valid;
            valid
        });
    }
    omitted
}
