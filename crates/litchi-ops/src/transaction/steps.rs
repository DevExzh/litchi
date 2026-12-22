//! The native comparison behind a transaction's change verdict: one step per
//! native commit, folded into the first and the latest endpoint.

use super::Error;
use crate::{File, Result};

pub(super) struct Step {
    pub(super) before: File,
    pub(super) after: File,
    pub(super) leaf: Leaf,
    pub(super) leaf_operations: usize,
    pub(super) snapshot_bytes: usize,
}

pub(super) enum Leaf {
    #[cfg(any(feature = "doc", feature = "xls", feature = "ppt", feature = "xlsb"))]
    Images { before: Box<[u8]>, after: Box<[u8]> },

    #[cfg(feature = "doc")]
    Doc(Box<crate::format::doc::StepPatch>),
    #[cfg(feature = "xlsb")]
    Xlsb(Box<crate::format::xlsb::write::Patch>),
    #[cfg(feature = "xls")]
    Xls(Box<crate::format::xls::write::StepPatch>),
    #[cfg(feature = "ppt")]
    Ppt(Box<crate::format::ppt::write::StepPatch>),
    #[cfg(feature = "pptx")]
    Pptx(Box<PptxLeaf>),
    #[cfg(feature = "docx")]
    Docx(Box<litchi_docx::document::Changes>),
    #[cfg(any(
        feature = "rtf",
        feature = "odt",
        feature = "ods",
        feature = "odp",
        odf_objects,
        iwork_adapter
    ))]
    Direct { changed: bool },
    #[cfg(feature = "xlsx")]
    Xlsx(Box<XlsxLeaf>),
}

#[cfg(any(feature = "doc", feature = "xls", feature = "ppt", feature = "xlsb"))]
impl Leaf {
    fn images(&self) -> (&[u8], &[u8]) {
        match self {
            #[cfg(feature = "doc")]
            Self::Doc(patch) => (patch.before(), patch.after()),
            #[cfg(feature = "xlsb")]
            Self::Xlsb(patch) => (patch.before(), patch.after()),
            #[cfg(feature = "xls")]
            Self::Xls(patch) => (patch.before(), patch.after()),
            #[cfg(feature = "ppt")]
            Self::Ppt(patch) => (patch.before(), patch.after()),
            Self::Images { before, after } => (before, after),
            #[allow(unreachable_patterns)]
            _ => unreachable!("a byte-image edit has a native patch"),
        }
    }
}

#[cfg(feature = "pptx")]
pub(super) struct PptxLeaf {
    pub(super) source: crate::format::pptx::Editable,
    pub(super) target: crate::format::pptx::Editable,
}

#[cfg(feature = "xlsx")]
pub(super) struct XlsxLeaf {
    pub(super) check_settings_ownership: bool,
    pub(super) source: litchi_xlsx::Package,
    pub(super) target: litchi_xlsx::Package,
}

/// An edit needs one native comparison from the original to the current
/// candidate. Isolated commands build their own comparison and join it only
/// on success, so rollback never needs an intermediate document history.
#[derive(Default)]
pub(super) struct Steps {
    pub(super) count: usize,
    pub(super) leaf_operations: usize,
    pub(super) last: Option<Step>,
}

impl Steps {
    pub(super) fn push(&mut self, step: Step) {
        self.append(Self {
            count: 1,
            leaf_operations: step.leaf_operations,
            last: Some(step),
        });
    }

    pub(super) fn append(&mut self, next: Self) {
        let Some(mut last) = next.last else { return };
        self.count += next.count;
        self.leaf_operations = self.leaf_operations.saturating_add(next.leaf_operations);
        if let Some(previous) = self.last.take() {
            last.before = previous.before;
            match (previous.leaf, &mut last.leaf) {
                #[cfg(feature = "xlsx")]
                (Leaf::Xlsx(first), Leaf::Xlsx(end)) => {
                    end.source = first.source;
                    end.check_settings_ownership |= first.check_settings_ownership;
                },
                #[cfg(feature = "pptx")]
                (Leaf::Pptx(first), Leaf::Pptx(end)) => end.source = first.source,
                #[cfg(any(
                    feature = "rtf",
                    feature = "odt",
                    feature = "ods",
                    feature = "odp",
                    odf_objects,
                    iwork_adapter
                ))]
                (Leaf::Direct { .. }, _) => {},
                #[cfg(feature = "docx")]
                (Leaf::Docx(mut first), Leaf::Docx(end)) => {
                    std::mem::swap(&mut first, end);
                    end.append(*first);
                },
                #[cfg(any(feature = "doc", feature = "xls", feature = "ppt", feature = "xlsb"))]
                (first, end) => {
                    let before = match first {
                        Leaf::Images { before, .. } => before,
                        _ => first.images().0.into(),
                    };
                    *end = Leaf::Images {
                        before,
                        after: end.images().1.into(),
                    };
                },
                #[allow(unreachable_patterns)]
                _ => unreachable!("a transaction keeps its format"),
            }
        }
        self.last = Some(last);
    }

    pub(super) fn changed(&self) -> Result<bool> {
        let Some(last) = &self.last else {
            return Ok(false);
        };
        match &last.leaf {
            #[cfg(any(
                feature = "rtf",
                feature = "odt",
                feature = "ods",
                feature = "odp",
                odf_objects,
                iwork_adapter
            ))]
            Leaf::Direct { changed } => {
                if self.count == 1 {
                    return Ok(*changed);
                }
                let (before, after) = (&last.before, &last.after);
                #[cfg(odf_objects)]
                if let (Some(before), Some(after)) = (before.odf_tree(), after.odf_tree()) {
                    return Ok(!before.same_content(after));
                }
                #[cfg(iwork_adapter)]
                if let (Some(before), Some(after)) = (before.iwork(), after.iwork()) {
                    return Ok(!before.same_content(after)?);
                }
                #[cfg(feature = "odt")]
                if let (Some(before), Some(after)) = (before.odt_family(), after.odt_family()) {
                    return Ok(!before.same_content(after)?);
                }
                match (before, after) {
                    #[cfg(feature = "ods")]
                    (File::Ods(before), File::Ods(after)) => Ok(!before.same_content(after)?),
                    #[cfg(feature = "odp")]
                    (File::Odp(before), File::Odp(after)) => Ok(!before.same_content(after)?),
                    #[cfg(feature = "rtf")]
                    (File::Rtf(before), File::Rtf(after)) => Ok(!before.same_content(after)?),
                    _ => Err(Error::PatchConflict.into()),
                }
            },
            #[cfg(feature = "pptx")]
            Leaf::Pptx(pair) => Ok(!pair.source.same_content(&pair.target)?),
            #[cfg(feature = "docx")]
            Leaf::Docx(parts) => {
                Ok(parts.changed() || docx_metadata_changed(&last.before, &last.after)?)
            },
            #[cfg(feature = "xlsx")]
            Leaf::Xlsx(pair) => Ok(!pair.source.same_content(&pair.target)?),
            #[cfg(any(feature = "doc", feature = "xls", feature = "ppt", feature = "xlsb"))]
            leaf => {
                let (before, after) = leaf.images();
                Ok(before != after)
            },
            #[allow(unreachable_patterns)]
            _ => Err(Error::PatchConflict.into()),
        }
    }
}

/// Whether two DOCX endpoints carry different core properties, or
/// different application or custom properties.
#[cfg(feature = "docx")]
fn docx_metadata_changed(before: &File, after: &File) -> Result<bool> {
    match (before, after) {
        (File::Docx(before), File::Docx(after)) => {
            if before.same_snapshot(after) {
                return Ok(false);
            }
            if before.metadata()? != after.metadata()? {
                return Ok(true);
            }
            Ok(
                match (before.property_part_bytes()?, after.property_part_bytes()?) {
                    (Some(before), Some(after)) => before != after,
                    // Unreadable parts prove no property change (a metadata
                    // write always publishes a readable eager owner).
                    _ => false,
                },
            )
        },
        #[allow(unreachable_patterns)]
        _ => Ok(false),
    }
}
