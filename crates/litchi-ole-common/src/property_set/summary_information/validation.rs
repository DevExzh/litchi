//! PIDSI validation layered over the generic MS-OLEPS validator.
//!
//! A section read from a file only has to satisfy the structural rules it
//! needs to be serialized again ([`validate_structure`]): real producers
//! write thumbnails in clipboard formats outside the [MS-OSHARED] profile,
//! `VT_LPWSTR` strings under a byte code page, revision numbers that are not
//! numbers and sections without a `CodePage`, and every reference reader
//! (Windows, Office, LibreOffice, POI) keeps such values. The typed PIDSI
//! rules apply to what litchi writes: [`validate_changes`] checks every
//! property an edit added or changed, and the section-wide rules whenever
//! the section changed at all.

use super::super::codec::validate_section as validate_generic;
use super::super::model::{CodePage, Section, Stream, Value, invalid};
use super::model::{
    APP_NAME, AUTHOR, CHARACTER_COUNT, COMMENTS, CREATE_DTM, DOC_SECURITY, EDIT_TIME, KEYWORDS,
    LAST_AUTHOR, LAST_PRINTED, LAST_SAVE_DTM, MAX_TEXT_BYTES, MAX_THUMBNAIL_BYTES, PAGE_COUNT,
    REVISION_NUMBER, SUBJECT, TEMPLATE, THUMBNAIL, TITLE, ThumbnailRef, WORD_COUNT,
};
use litchi_cfb::OleError;

/// The rules every `SummaryInformation` section satisfies, read or written:
/// its format identifier and the generic grammar.
pub(super) fn validate_structure(section: &Section) -> Result<(), OleError> {
    if section.format_identifier != super::super::model::SUMMARY_INFORMATION_FMTID {
        return Err(invalid(
            "SummaryInformation format identifier does not match",
        ));
    }
    validate_generic(section, Stream::VERSION_0)
}

/// Every PIDSI rule for every property of an authored section.
pub(super) fn validate_section(section: &Section) -> Result<(), OleError> {
    validate_changes(section, None)
}

/// The PIDSI rules for an edit of `source` (`None` for an authored
/// section): structure always; the section-wide rules (no dictionary, a
/// `CodePage`) when the section differs from its source; and the typed rules
/// for every property that differs from the source's value. A property kept
/// unchanged from the source is preserved as it was read.
pub(super) fn validate_changes(
    section: &Section,
    source: Option<&Section>,
) -> Result<(), OleError> {
    validate_structure(section)?;
    if source.is_some_and(|source| source == section) {
        return Ok(());
    }
    if section.named_properties().next().is_some()
        && source.is_none_or(|source| source.dictionary != section.dictionary)
    {
        return Err(invalid(
            "SummaryInformation must not contain a Dictionary property",
        ));
    }
    let page = section
        .page()
        .ok_or_else(|| invalid("SummaryInformation must contain a CodePage property"))?;
    validate_representable(section, page)?;
    // A changed code page reinterprets every string, so the LPWSTR rule then
    // covers the preserved strings too.
    let page_changed = source.is_none_or(|source| effective_page(source) != page);
    let value_changed = |identifier: u32| {
        source.and_then(|source| source.property(identifier)) != section.property(identifier)
    };

    for identifier in section.property_ids() {
        let Some(value) = section.property(identifier) else {
            continue;
        };
        let changed = value_changed(identifier);
        if (changed || page_changed)
            && matches!(value, Value::Lpwstr(_))
            && page != CodePage::Utf16Le
        {
            return Err(invalid(
                "LPWSTR SummaryInformation strings require CP_WINUNICODE",
            ));
        }
        if !changed {
            continue;
        }
        match identifier {
            TITLE | SUBJECT | AUTHOR | KEYWORDS | COMMENTS | TEMPLATE | LAST_AUTHOR
            | REVISION_NUMBER | APP_NAME => validate_string(value, identifier, page)?,
            EDIT_TIME | LAST_PRINTED | CREATE_DTM | LAST_SAVE_DTM => {
                if !matches!(value, Value::Filetime(_)) {
                    return Err(invalid(format!(
                        "SummaryInformation property {identifier} must be VT_FILETIME"
                    )));
                }
            },
            PAGE_COUNT | WORD_COUNT | CHARACTER_COUNT => validate_count(value, identifier)?,
            THUMBNAIL => validate_thumbnail(value)?,
            DOC_SECURITY => validate_security(value)?,
            _ => {},
        }
    }
    Ok(())
}

/// The code page the parser decoded the section's strings with: PID 1, or
/// Windows-1252 when it is absent.
pub(super) fn effective_page(section: &Section) -> CodePage {
    section.page().unwrap_or(CodePage::WINDOWS_1252)
}

/// Checks that `page` can encode every byte-string value and dictionary
/// name of `section`, as serializing it under `page` requires.
pub(super) fn validate_representable(section: &Section, page: CodePage) -> Result<(), OleError> {
    for identifier in section.property_ids() {
        if let Some(Value::Lpstr(text)) = section.property(identifier) {
            validate_text_for_page(text, page, "Property Set string")?;
        }
    }
    for (name, _) in section.named_properties() {
        validate_text_for_page(name, page, "Property Set dictionary name")?;
    }
    Ok(())
}

pub(super) fn validate_text_for_page(
    value: &str,
    page: CodePage,
    field: &str,
) -> Result<(), OleError> {
    if value.len() > MAX_TEXT_BYTES || value.contains('\0') {
        return Err(invalid(format!("{field} exceeds the typed string limit")));
    }
    let encoded_len = match page {
        CodePage::Utf16Le => value
            .encode_utf16()
            .count()
            .checked_add(1)
            .and_then(|units| units.checked_mul(2))
            .ok_or_else(|| invalid(format!("{field} length overflows")))?,
        CodePage::Mbcs(mbcs) => mbcs
            .encode(value)
            .map_err(|error| {
                invalid(format!(
                    "{field} is not representable in its code page: {error}"
                ))
            })?
            .len()
            .checked_add(1)
            .ok_or_else(|| invalid(format!("{field} length overflows")))?,
    };
    if encoded_len > MAX_TEXT_BYTES {
        return Err(invalid(format!("{field} exceeds the encoded string limit")));
    }
    Ok(())
}

fn validate_string(property: &Value, identifier: u32, page: CodePage) -> Result<(), OleError> {
    let text = if let Value::Lpstr(text) = property {
        text
    } else if let Value::Lpwstr(text) = property {
        if page != CodePage::Utf16Le {
            return Err(invalid(format!(
                "SummaryInformation property {identifier} LPWSTR requires CP_WINUNICODE"
            )));
        }
        text
    } else {
        return Err(invalid(format!(
            "SummaryInformation property {identifier} must be a VtString"
        )));
    };
    validate_text_for_page(text, page, "SummaryInformation string")?;
    if identifier == REVISION_NUMBER && (text.is_empty() || text.parse::<u64>().is_err()) {
        return Err(invalid(
            "SummaryInformation revision number must be a nonnegative whole number".to_string(),
        ));
    }
    Ok(())
}

fn validate_count(property: &Value, identifier: u32) -> Result<(), OleError> {
    if let Value::I4(count) = property {
        if *count >= 0 {
            Ok(())
        } else {
            Err(invalid(format!(
                "SummaryInformation count property {identifier} must be nonnegative"
            )))
        }
    } else {
        Err(invalid(format!(
            "SummaryInformation property {identifier} must be VT_I4"
        )))
    }
}

fn validate_thumbnail(value: &Value) -> Result<(), OleError> {
    let thumbnail = ThumbnailRef::from_value(value)?;
    if thumbnail.data().len() > MAX_THUMBNAIL_BYTES {
        return Err(invalid(
            "SummaryInformation thumbnail exceeds the safety limit",
        ));
    }
    Ok(())
}

fn validate_security(value: &Value) -> Result<(), OleError> {
    if matches!(value, Value::I4(_)) {
        Ok(())
    } else {
        Err(invalid("SummaryInformation DocSecurity must be VT_I4"))
    }
}
