//! Composition of audited fragments and source-owned elements.
use super::AuthoredXmlFragment;

impl AuthoredXmlFragment {
    /// Join independently audited tags at the same source offset.
    /// The assembled part still undergoes full well-formedness validation.
    #[doc(hidden)]
    pub fn append(&mut self, tag: Self) {
        self.bytes.extend(tag.bytes);
    }
}

impl AuthoredXmlFragment {
    /// Copy a balanced source element with checked changes inside its range.
    /// Only inserted bytes are authored. The containing publication still
    /// validates the completed document with its inherited namespaces.
    #[doc(hidden)]
    pub fn copy_with_edits(
        part: &super::XmlSourcePart,
        range: std::ops::Range<usize>,
        edits: &mut [(std::ops::Range<usize>, Self)],
    ) -> litchi_core::Result<Self> {
        let source = part
            .bytes()
            .get(range.clone())
            .ok_or_else(|| super::invalid_error("XML copy outside source"))?;
        super::verify_balanced(source)?;
        edits.sort_by_key(|(r, _)| (r.start, r.end));
        let mut cursor = range.start;
        let mut bytes = Vec::new();
        for (r, fragment) in edits {
            if r.start < cursor || r.end < r.start || r.end > range.end {
                return super::invalid("overlapping or out-of-bounds XML copy edit");
            }
            if bytes.len() + (r.start - cursor) + fragment.bytes.len() > super::MAX_PART_BYTES {
                return super::invalid("XML copy exceeds the part limit");
            }
            bytes.extend_from_slice(&part.bytes()[cursor..r.start]);
            bytes.extend_from_slice(&fragment.bytes);
            cursor = r.end;
        }
        if bytes.len() + (range.end - cursor) > super::MAX_PART_BYTES {
            return super::invalid("XML copy exceeds the part limit");
        }
        bytes.extend_from_slice(&part.bytes()[cursor..range.end]);
        super::verify_balanced(&bytes)?;
        Ok(Self { bytes })
    }
}
