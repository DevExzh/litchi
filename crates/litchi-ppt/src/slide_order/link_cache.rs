//! Match the optional Office hyperlink cache to the live ExObjList order.
//! Some importers pair cached destinations and hyperlink IDs by position.
use super::{Error, Refusal, Result};
use crate::record_wire as wire;
use crate::{Record, RecordType, SourceLimits};
use litchi_ole_common::property_set::{
    Stream, USER_DEFINED_PROPERTIES_FMTID,
    user_defined::{Edit, Hyperlink, Hyperlinks, Limits, Properties},
};

pub(super) const STREAM: &str = "\x05DocumentSummaryInformation";

fn ambiguous() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "hyperlink",
        reason: "the Office hyperlink cache cannot be matched to the live definitions",
    })
}

fn definitions(document: &[u8]) -> Result<Vec<&[u8]>> {
    let mut result = Vec::new();
    for child in wire::children(document)? {
        let child = child?;
        if wire::record_type(child)? != RecordType::ExObjList as u16 {
            continue;
        }
        for entry in wire::children(child)? {
            let entry = entry?;
            if wire::record_type(entry)? == RecordType::ExternalHyperlink as u16 {
                result.push(entry);
            }
        }
    }
    Ok(result)
}

/// Keep the cached data for surviving links when a deletion removes
/// definitions anywhere in the list. An inverse can insert them again.
pub(super) fn update(
    summary: &[u8],
    before: &[u8],
    after: &[u8],
    limits: &SourceLimits,
) -> Result<Option<Vec<u8>>> {
    let old = definitions(before)?;
    let new = definitions(after)?;
    if old == new {
        return Ok(None);
    }
    let result = reconcile(summary, &old, &new, limits);
    // Some Office files have an unrelated or already stale cache. Preserve
    // that opaque section when removing links or correcting an existing
    // slide ordinal. Adding a link still needs a known insertion position.
    if new.len() <= old.len() && matches!(result, Err(Error::Refused(_))) {
        return Ok(None);
    }
    result
}

fn reconcile(
    summary: &[u8],
    old: &[&[u8]],
    new: &[&[u8]],
    limits: &SourceLimits,
) -> Result<Option<Vec<u8>>> {
    let mut stream = Stream::parse(summary).map_err(|_| ambiguous())?;
    let last = stream
        .sections
        .last()
        .is_some_and(|s| s.format_identifier == USER_DEFINED_PROPERTIES_FMTID);
    let Some(section) = stream.section_mut(USER_DEFINED_PROPERTIES_FMTID) else {
        return Ok(None);
    };
    let bounds = Limits::default();
    let Some(cache) = Properties::new(section, bounds)
        .and_then(|p| p.hyperlinks())
        .map_err(|_| ambiguous())?
    else {
        return Ok(None);
    };
    let parse = |data: &[u8]| -> Result<crate::hyperlink::Hyperlink> {
        Record::parse(data, 0, limits)
            .and_then(|(record, _)| crate::Hyperlink::parse(&record, limits))
            .map_err(|error| match error {
                crate::Error::Corrupted(_) | crate::Error::InvalidFormat(_) => ambiguous(),
                other => other.into(),
            })
    };
    if old.len() != cache.len() {
        return Err(ambiguous());
    }
    for (data, entry) in old.iter().zip(cache.iter()) {
        let link = parse(data)?;
        if link.target.as_deref().unwrap_or_default() != entry.target()
            || link.location.as_deref().unwrap_or_default() != entry.location()
        {
            return Err(ambiguous());
        }
    }
    let mut links = Vec::with_capacity(new.len());
    let prior: std::collections::HashMap<_, _> = old.iter().copied().zip(cache.iter()).collect();
    for &data in new {
        if let Some(&entry) = prior.get(data) {
            links.push(entry.clone());
        } else {
            let link = parse(data)?;
            // PowerPoint link, no associated OfficeArt ID, normal hyperlink.
            links.push(
                Hyperlink::new(
                    6,
                    0,
                    7,
                    link.target.unwrap_or_default(),
                    link.location.unwrap_or_default(),
                )
                .map_err(|_| ambiguous())?,
            );
        }
    }
    let original = Stream::new(section.clone())
        .to_bytes()
        .map_err(|_| ambiguous())?;
    Edit::new(section, bounds)
        .and_then(|mut edit| edit.set_hyperlinks(Hyperlinks::new(links)))
        .map_err(|_| ambiguous())?;
    // Preserve the document summary section and any allocation padding.
    // Only splice the final section when the shared codec reproduces it
    // exactly. A single-section stream has a 28-byte header followed by
    // one 20-byte FMTID/offset entry ([MS-OLEPS] 2.21).
    let updated = Stream::new(section.clone())
        .to_bytes()
        .map_err(|_| ambiguous())?;
    let section_data = |bytes: &[u8]| bytes.iter().rposition(|&b| b != 0);
    const HEADER: usize = 28 + 20;
    let old = &original[HEADER..];
    let new = &updated[HEADER..];
    let Some(start) = section_data(summary)
        .and_then(|end| end.checked_sub(section_data(old)?))
        .filter(|&start| last && summary.get(start + 4..start + old.len()) == Some(&old[4..]))
    else {
        return Err(ambiguous());
    };
    // Some readers bound a property by the section size minus its stream
    // offset. Reserve a zero-filled tail inside the section so they see
    // the entire vector. Offsets of unrelated properties stay unchanged.
    let size = start
        .checked_add(new.len())
        .and_then(|n| u32::try_from(n).ok())
        .ok_or_else(ambiguous)?;
    let total = start
        .checked_add(size as usize)
        .ok_or_else(ambiguous)?
        .max(summary.len());
    if total > limits.max_package_bytes {
        return Err(ambiguous());
    }
    let mut bytes = Vec::new();
    bytes.try_reserve_exact(total).map_err(|_| ambiguous())?;
    bytes.extend_from_slice(&summary[..start]);
    bytes.extend_from_slice(&size.to_le_bytes());
    bytes.extend_from_slice(&new[4..]);
    bytes.resize(total, 0);
    if Stream::parse(&bytes).map_err(|_| ambiguous())? != stream {
        return Err(ambiguous());
    }
    Ok(Some(bytes))
}
