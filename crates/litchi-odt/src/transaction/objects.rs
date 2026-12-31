//! A body object owns its frame, including the fallback images. Only the
//! package's reference check can decide which detached members may go.
use super::{Edit, FamilyResult};
use crate::body::{Kind, NodeId};
use crate::package::resource_gc::EmbeddedResourceGcCandidate as Candidate;
use litchi_core::Error;
use litchi_odf_common::package::resolve_package_path;

impl Edit {
    #[doc(hidden)]
    pub fn remove_object_frames(&mut self, frames: &[NodeId]) -> FamilyResult<&mut Self> {
        let doc = self.source.document()?;
        let package = doc.transaction_package().package()?;
        let body = doc.body()?;
        let mut candidates = Vec::new();
        let mut seen = std::collections::HashSet::new();
        for &id in frames {
            let frame = body
                .node(id)
                .filter(|n| n.kind() == Kind::Frame)
                .ok_or_else(|| Error::InvalidFormat("missing ODT object frame".into()))?;
            for (href, preview) in frame.object_paths()? {
                if preview && litchi_odf_common::package::is_linked_href(&href) {
                    continue;
                }
                let path = resolve_package_path(href.trim_end_matches('/'))?;
                let candidate = if preview {
                    // Some writers keep the reference without saving a preview.
                    if !path.starts_with("ObjectReplacements/") || !package.has_file(&path) {
                        continue;
                    }
                    Candidate::package_file(path)
                } else if package.has_file(&path) {
                    Candidate::package_file(path)
                } else {
                    Candidate::package_subdocument(path)
                };
                if seen.insert(candidate.path().to_owned()) {
                    candidates.push(candidate);
                }
            }
        }
        for &id in frames {
            self.remove(id)?;
        }
        if let Some(edits) = self.body.as_deref_mut() {
            edits.detached_objects(candidates);
        }
        Ok(self)
    }
}
