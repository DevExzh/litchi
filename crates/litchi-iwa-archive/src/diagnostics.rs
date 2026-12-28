//! Member diagnostics for validation after ordinary package admission failed.

use crate::{Error, Limits, Result, catalog::parse_component, package::Catalog, zip::is_iwa_name};

/// Locate the first malformed component in a package with a recognized root.
///
/// # Errors
/// Physical envelope and resource failures retain their original error.
pub fn malformed_component(bytes: Vec<u8>, limits: Limits) -> Result<Option<String>> {
    let catalog = Catalog::from_owned_bytes_with_limits(bytes, limits)?;
    let mut total = 0;
    for entry in catalog.iter().filter(|entry| is_iwa_name(entry.name())) {
        match parse_component(entry.name(), entry.data(), limits) {
            Ok(Some((_, size))) => total = limits.charge_iwa_total_bytes(total, size)?,
            Ok(None) => {},
            Err(Error::Iwa(
                litchi_iwa_core::Error::InvalidArchive { .. }
                | litchi_iwa_core::Error::Snappy { .. }
                | litchi_iwa_core::Error::HeaderCodec { .. },
            )) => return Ok(Some(entry.name().to_owned())),
            Err(error) => return Err(error),
        }
    }
    Ok(None)
}

/// Recover only the stored application root when the central directory
/// is cut short. Walk consecutive local headers, never arbitrary payload
/// matches, and decline encryption, data descriptors and unknown sizes.
pub fn stored_document(mut bytes: &[u8], limits: Limits) -> Option<&[u8]> {
    if bytes.len() as u64 > limits.max_input_bytes() {
        return None;
    }
    let mut root = None;
    let mut metadata = false;
    for _ in 0..limits.max_entries() {
        if bytes.starts_with(b"PK\x01\x02") {
            return root.filter(|_| metadata);
        }
        let header = bytes.get(..30)?;
        let word = |i: usize| u16::from_le_bytes([header[i], header[i + 1]]);
        if !header.starts_with(b"PK\x03\x04") || word(6) & 9 != 0 {
            return None;
        }
        let size = u32::from_le_bytes(header[18..22].try_into().ok()?);
        if u64::from(size) > limits.max_entry_bytes() {
            return None;
        }
        let end = 30 + usize::from(word(26));
        let name = bytes.get(30..end)?;
        let data = bytes.get(end + usize::from(word(28))..)?;
        let member = data.get(..size as usize)?;
        if name == b"Index/Document.iwa" {
            if word(8) != 0 || header[18..22] != header[22..26] || root.replace(member).is_some() {
                return None;
            }
        }
        metadata |= name == b"Index/Metadata.iwa";
        bytes = &data[member.len()..];
    }
    None
}
