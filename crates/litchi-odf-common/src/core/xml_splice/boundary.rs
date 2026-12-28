//! Composition of audited fragments and source-owned elements.
use super::AuthoredXmlFragment;

impl AuthoredXmlFragment {
    /// Join independently audited tags at the same source offset.
    /// The assembled part still undergoes full well-formedness validation.
    #[doc(hidden)]
    pub fn append(&mut self, tag: Self) {
        self.bytes.extend(tag.bytes);
    }

    /// Copy a balanced source element with checked changes inside its range.
    /// Only inserted bytes are authored. The containing publication still
    /// validates the completed document with its inherited namespaces.
    #[doc(hidden)]
    pub fn copy_with_edits(
        part: &super::XmlSourcePart,
        range: std::ops::Range<usize>,
        edits: &mut [(std::ops::Range<usize>, Self)],
    ) -> litchi_core::Result<Self> {
        let Self { mut bytes } = Self::relocated(part, range.clone())?;
        bytes.clear();
        edits.sort_by_key(|(r, _)| (r.start, r.end));
        let mut cursor = range.start;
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

#[test]
fn copying_a_source_element_keeps_the_same_boundaries_as_relocation() -> litchi_core::Result<()> {
    let part = super::XmlSourcePart {
        archive: Default::default(),
        bytes: std::sync::Arc::new(b"<r><x a = '1'> </x ></r>".to_vec()),
        media_type: "text/xml".into(),
        path: "content.xml".into(),
    };
    let copy = AuthoredXmlFragment::copy_with_edits;
    let edit = (11..12, AuthoredXmlFragment::text("2")?);
    assert_eq!(
        copy(&part, 3..20, &mut [edit.clone()])?.bytes(),
        b"<x a = '2'> </x >"
    );
    assert!(copy(&part, 3..20, &mut [edit.clone(), edit]).is_err());
    assert!(copy(&part, 3..20, &mut [(0..1, AuthoredXmlFragment::deletion())]).is_err());
    assert!(copy(&part, 14..15, &mut []).is_err());
    Ok(())
}
