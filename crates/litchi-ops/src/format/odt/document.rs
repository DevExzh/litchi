//! Document properties visible at the root. Language and generator
//! remain available on the dedicated metadata node.

use std::borrow::Cow;

use super::spec::METADATA_PROPS;
use super::{Node, OdtOwner};
use crate::Result;
use crate::node::spec::PropSpec;

/// Indices into the metadata projection in document property order.
pub(super) const INDICES: [usize; 9] = [0, 1, 2, 3, 4, 6, 7, 8, 10];

pub(super) static PROPS: &[PropSpec] = &{
    let mut props = [METADATA_PROPS[0]; INDICES.len()];
    let mut i = 0;
    while i < props.len() {
        props[i] = METADATA_PROPS[INDICES[i]];
        i += 1;
    }
    props
};

impl Node<'_> {
    /// Borrow the metadata already retained at open for dump planning.
    pub(crate) fn metadata_xml(&self) -> Result<Option<Cow<'_, [u8]>>> {
        let owner = self.odt.owner();
        owner.finish(match owner {
            OdtOwner::Eager(doc) => doc.member_bytes("meta.xml"),
            #[cfg(any(unix, windows))]
            OdtOwner::Source(doc) => doc
                .meta_xml()
                .map(|part| part.map(|xml| Cow::Borrowed(xml.as_bytes()))),
        })
    }
}
