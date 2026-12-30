//! DOCX assignments that may be omitted on retry after a typed refusal.
//! Only the warning policy calls this after rolling back the entire attempt.

use super::{layout, section};
use crate::{BatchItem, Code, Error, Props};

pub(crate) fn retry<'a>(
    item: &BatchItem<'a>,
    error: &Error,
    index: usize,
    warnings: &mut Vec<Error>,
) -> Option<Props<'a>> {
    let props = item.props.as_ref()?;
    let refused = error.property_wire()?;
    let skip: fn(&str) -> bool = match error.code() {
        Code::UnsupportedCapability if refused.eq_ignore_ascii_case("alias") => {
            |k| k.eq_ignore_ascii_case("alias")
        },
        Code::UnsupportedCapability if refused.eq_ignore_ascii_case("tag") => {
            |k| k.eq_ignore_ascii_case("tag")
        },
        _ if item.path.as_deref() != Some("/") || !layout::is_key(refused) => return None,
        Code::DocumentProtected | Code::UnsupportedType | Code::UnsupportedCapability => {
            layout::is_key
        },
        // Page dimensions and orientation are one geometry. Retrying
        // either half on its own could silently turn or resize the page.
        Code::InvalidValue if refused.eq_ignore_ascii_case("orientation") => |k| {
            ["orientation", "pageWidth", "pageHeight"]
                .iter()
                .any(|name| k.eq_ignore_ascii_case(name))
        },
        Code::InvalidValue if refused.eq_ignore_ascii_case("columns.equalWidth") => {
            |k| k.eq_ignore_ascii_case("columns.equalWidth")
        },
        _ => return None,
    };
    // Leave duplicate assignments and malformed values as strict errors.
    if error.code() == Code::InvalidValue {
        let mut matching = props
            .iter()
            .filter(|(key, _)| key.eq_ignore_ascii_case(refused));
        let (key, value) = matching.next()?;
        if matching.next().is_some() || !section::valid_input(key.as_str(), value) {
            return None;
        }
    }
    let before = warnings.len();
    let mut rest = Props::new();
    for (key, value) in props.iter() {
        if skip(key.as_str()) {
            warnings.push(
                Error::new(Code::UnsupportedProperty, error.message().to_owned())
                    .with_format(litchi_core::FileFormat::Docx)
                    .with_property_wire(key.as_str())
                    .with_item(index),
            );
        } else {
            rest.push(key.clone(), value.clone());
        }
    }
    (warnings.len() != before).then_some(rest)
}

/// A retry with different metadata could take ownership of an insertion
/// or silently turn a tracked command into an ordinary one.
pub(crate) fn blocked_tracking(
    item: &BatchItem<'_>,
    error: &Error,
    index: usize,
    warnings: &mut Vec<Error>,
) -> bool {
    use super::structure::tracked::revision;
    if error.code() != Code::UnsupportedProperty || !error.property_wire().is_some_and(revision) {
        return false;
    }
    // A review action on an existing marker is independent of any
    // read-only metadata the caller also supplied.
    if item
        .path
        .as_deref()
        .and_then(|p| crate::PathArg::parse(p).ok())
        .is_some_and(|p| super::review::selection::is_review(&p))
    {
        return false;
    }
    let Some(props) = &item.props else {
        return false;
    };
    let before = warnings.len();
    for (key, _) in props.iter().filter(|(k, _)| revision(k.as_str())) {
        warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                format!("The tracked edit was not applied. {}", error.message()),
            )
            .with_property_wire(key.as_str())
            .with_format(litchi_core::FileFormat::Docx)
            .with_item(index),
        );
    }
    warnings.len() != before
}
