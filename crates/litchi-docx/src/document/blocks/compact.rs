//! Standalone fragments for replaying many independent blocks.
use super::{IndexedBlock, Result, self_contained};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;

impl IndexedBlock {
    /// Like [`Self::self_contained_xml`], copying only namespace bindings used
    /// by element and attribute names or compatibility prefix lists.
    ///
    /// # Errors
    ///
    /// Returns an error on malformed markup or a namespace rewrite limit.
    pub fn compact_xml(&self) -> Result<Vec<u8>> {
        let xml = self.xml_bytes();
        let mut reader = quick_xml::Reader::from_reader(xml);
        let mut used = std::collections::HashSet::new();
        let mut remember = |prefix: &[u8]| {
            if !used.contains(prefix) {
                used.insert(prefix.to_vec());
            }
        };
        loop {
            match reader.read_event()? {
                Event::Start(t) | Event::Empty(t) => {
                    remember(t.name().prefix().map_or(&[], |p| p.into_inner()));
                    for a in t.checked_attributes() {
                        let a = a.map_err(quick_xml::Error::from)?;
                        if let Some(prefix) = a.key.prefix() {
                            remember(prefix.as_ref());
                        }
                        if matches!(
                            a.key.local_name().as_ref(),
                            b"Ignorable"
                                | b"Requires"
                                | b"ProcessContent"
                                | b"PreserveAttributes"
                                | b"PreserveElements"
                        ) {
                            for word in a.value.split(u8::is_ascii_whitespace) {
                                if let Some(prefix) = word.split(|b| *b == b':').next() {
                                    remember(prefix);
                                }
                            }
                        }
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        self_contained(xml, &self.entry.namespaces, &|prefix| used.contains(prefix))
    }
}
