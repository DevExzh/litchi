//! The style splice writers address attributes by the spelling of their
//! qualified names. An alternate prefix can otherwise make an insertion
//! duplicate an existing attribute with the same expanded name.

use crate::namespace::{DRAWNS, FONS, PRESENTATIONNS, STYLENS};
use litchi_core::{
    Error, Result,
    edit::{Refusal, RefusalKind},
};
use quick_xml::{Reader, XmlVersion, events::Event};

/// Verify that each namespace used for style edits has a single spelling
/// in the XML part. Check once per style plan, before comparing overrides.
///
/// # Errors
/// Returns an unsupported-operation refusal for competing bindings and
/// an invalid-format error for malformed XML.
pub fn check_prefixes(xml: &str) -> Result<()> {
    let mut reader = Reader::from_str(xml);
    let mut names: [Option<String>; 4] = Default::default();
    let mut root = true;
    loop {
        match reader
            .read_event()
            .map_err(|e| Error::InvalidFormat(e.to_string()))?
        {
            Event::Start(tag) | Event::Empty(tag) => {
                if memchr::memmem::find(tag.as_ref(), b"xmlns:").is_some() {
                    for attr in tag.attributes().with_checks(false) {
                        let attr = attr.map_err(|e| Error::InvalidFormat(e.to_string()))?;
                        let Some(prefix) = attr.key.as_ref().strip_prefix(b"xmlns:") else {
                            continue;
                        };
                        let uri = attr
                            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                            .map_err(|e| Error::InvalidFormat(e.to_string()))?;
                        for (slot, expected) in
                            names
                                .iter_mut()
                                .zip([STYLENS, DRAWNS, PRESENTATIONNS, FONS])
                        {
                            let binds = uri == expected;
                            if let Some(name) = slot {
                                if binds != (name.as_bytes() == prefix) {
                                    return Err(Error::Refused(Refusal::new(
                                        RefusalKind::UnsupportedOperation,
                                        "odf.style",
                                        "style editing requires one consistent prefix per ODF style, drawing, presentation and formatting namespace",
                                    )));
                                }
                            } else if binds {
                                *slot = Some(String::from_utf8_lossy(prefix).into_owned());
                            }
                        }
                    }
                }
                if root {
                    // Ordinary producers put all declarations on the root.
                    if memchr::memmem::find(reader.get_ref(), b"xmlns:").is_none() {
                        return Ok(());
                    }
                    root = false;
                }
            },
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}
