//! Keep the document summary in the same order as the live ExHyperlink records.

use crate::writer::{HyperlinkCollection, WriteError};
use litchi_ole_common::property_set::{
    CodePage, Section, Stream, USER_DEFINED_PROPERTIES_FMTID,
    user_defined::{Edit, Hyperlink, Hyperlinks, Limits},
};

pub(super) fn with_links(
    summary: &[u8],
    definitions: &HyperlinkCollection,
) -> Result<Vec<u8>, WriteError> {
    let mut stream = Stream::parse(summary).map_err(WriteError::Ole)?;
    let mut section = stream
        .remove_section(USER_DEFINED_PROPERTIES_FMTID)
        .unwrap_or_else(|| {
            let mut section = Section::new(USER_DEFINED_PROPERTIES_FMTID);
            section.set_page(CodePage::WINDOWS_1252);
            section
        });
    let mut entries = Vec::with_capacity(definitions.len());
    for link in definitions.iter() {
        let (_, address, kind) = definitions.details(link);
        let (target, location) = if kind == 0x10 {
            (address, String::new())
        } else {
            (String::new(), address)
        };
        entries.push(Hyperlink::new(6, 0, 7, target, location).map_err(WriteError::Properties)?);
    }
    Edit::new(&mut section, Limits::default())
        .and_then(|mut edit| edit.set_hyperlinks(Hyperlinks::new(entries)))
        .map_err(WriteError::Properties)?;
    stream.add_section(section).map_err(WriteError::Ole)?;
    let mut bytes = stream.to_bytes().map_err(WriteError::Ole)?;
    // Some readers subtract the absolute stream offset from the section
    // length. Allow for it within the final section as in slide-order edits.
    // The second FMTID/offset pair starts at 28 + 20 ([MS-OLEPS] 2.21).
    let start = u32::from_le_bytes(
        bytes[64..68]
            .try_into()
            .expect("two serialized property sets"),
    ) as usize;
    let size = u32::try_from(bytes.len())
        .map_err(|_| WriteError::InvalidData("document summary too large".into()))?;
    bytes[start..start + 4].copy_from_slice(&size.to_le_bytes());
    bytes.resize(start + size as usize, 0);
    Ok(bytes)
}

impl crate::writer::Builder {
    /// Whether the last build omitted the optional link cache, for example
    /// because the destinations exceeded its property-set limits.
    pub fn hyperlink_cache_omitted(&self) -> bool {
        self.hyperlinks.cache_omitted
    }
}
