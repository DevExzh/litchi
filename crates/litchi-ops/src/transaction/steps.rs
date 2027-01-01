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
    /// The first and the latest patch of several commits. XLSB patches
    /// serialize the whole workbook on demand, so only the comparison at the
    /// end may ask for their bytes.
    Ends(Box<(Leaf, Leaf)>),

    #[cfg(feature = "doc")]
    Doc(Box<crate::format::doc::StepPatch>),
    #[cfg(feature = "xlsb")]
    Xlsb(Box<crate::format::xlsb::write::Patch>),
    #[cfg(feature = "xls")]
    Xls(Box<crate::format::xls::write::StepPatch>),
    /// A successful XLS input group. The step owns both files. Only the
    /// original length is needed to account for the next group.
    #[cfg(feature = "xls")]
    XlsInputs(usize),
    #[cfg(feature = "ppt")]
    Ppt(Box<crate::format::ppt::write::StepPatch>),
    #[cfg(feature = "pptx")]
    Pptx(Box<PptxLeaf>),
    #[cfg(feature = "docx")]
    Docx {
        parts: Box<litchi_docx::document::Changes>,
        /// Charge for a complete main-part replacement, excluding insert deltas.
        main: usize,
    },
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
    fn before(&self) -> &[u8] {
        match self {
            #[cfg(feature = "doc")]
            Self::Doc(patch) => patch.before(),
            #[cfg(feature = "xlsb")]
            Self::Xlsb(patch) => patch.before(),
            #[cfg(feature = "xls")]
            Self::Xls(patch) => patch.before(),
            #[cfg(feature = "ppt")]
            Self::Ppt(patch) => patch.before(),
            Self::Ends(ends) => ends.0.before(),
            #[allow(unreachable_patterns)]
            _ => unreachable!("a byte-image edit has a native patch"),
        }
    }

    fn after(&self) -> &[u8] {
        match self {
            #[cfg(feature = "doc")]
            Self::Doc(patch) => patch.after(),
            #[cfg(feature = "xlsb")]
            Self::Xlsb(patch) => patch.after(),
            #[cfg(feature = "xls")]
            Self::Xls(patch) => patch.after(),
            #[cfg(feature = "ppt")]
            Self::Ppt(patch) => patch.after(),
            Self::Ends(ends) => ends.1.after(),
            #[allow(unreachable_patterns)]
            _ => unreachable!("a byte-image edit has a native patch"),
        }
    }
}

#[cfg(feature = "pptx")]
pub(super) struct PptxLeaf {
    pub(super) warnings: Box<[String]>,
    pub(super) source: crate::format::pptx::Editable,
    pub(super) target: crate::format::pptx::Editable,
}

#[cfg(feature = "xlsx")]
pub(super) struct XlsxLeaf {
    pub(super) skipped_anchors: bool,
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

#[cfg(feature = "xlsx")]
impl super::Edit {
    pub(crate) fn skipped_sort_anchors(&self) -> bool {
        self.steps
            .last
            .as_ref()
            .is_some_and(|step| matches!(&step.leaf, Leaf::Xlsx(pair) if pair.skipped_anchors))
    }
}

#[cfg(feature = "odp")]
impl super::Edit {
    pub(crate) fn odp_removals(&self, index: usize) -> &[&'static str] {
        match &self.pending {
            super::RunState::Odp(run) => run.removals(index),
            _ => &[],
        }
    }

    pub(crate) fn odp_repairs(&self) -> &[&'static str] {
        match &self.current {
            File::Odp(handle) => handle.repairs(),
            _ => &[],
        }
    }
}

#[cfg(feature = "pptx")]
impl super::Edit {
    pub(crate) fn drawing_warnings(&self) -> &[String] {
        match self.steps.last.as_ref().map(|step| &step.leaf) {
            Some(Leaf::Pptx(step)) => &step.warnings,
            _ => &[],
        }
    }
}

#[cfg(feature = "ppt")]
impl super::Edit {
    // A joined set owns its plan's warnings. An isolated item has
    // already published a patch, including any exact find matches.
    pub(crate) fn animation_warnings(&self, joined: Option<usize>) -> &[String] {
        use crate::format::ppt::write::StepPatch;
        if let Some(index) = joined {
            return match &self.pending {
                super::RunState::PptShapes(run) => run.animation_warnings(index),
                _ => &[],
            };
        }
        let Some(step) = self.steps.last.as_ref() else {
            return &[];
        };
        let leaf = match &step.leaf {
            Leaf::Ends(ends) => &ends.1,
            other => other,
        };
        if let Leaf::Ppt(patch) = leaf
            && let StepPatch::Primary(patch) = patch.as_ref()
        {
            return patch.animation_warnings();
        }
        &[]
    }

    pub(crate) fn attachment_notice(&self) -> Option<&'static str> {
        use crate::format::ppt::write::StepPatch;
        let step = self.steps.last.as_ref()?;
        let leaf = match &step.leaf {
            Leaf::Ends(ends) => &ends.1,
            single => single,
        };
        if let Leaf::Ppt(patch) = leaf
            && let StepPatch::Primary(patch) = patch.as_ref()
        {
            return patch.attachment_notice();
        }
        None
    }

    /// Warning about a stale slide picture after the latest native edit.
    /// A deferred operation only replaces this result once it runs.
    #[must_use]
    pub fn preview_warning(&self) -> Option<&'static str> {
        use crate::format::ppt::write::{SidePatch, StepPatch};
        let step = self.steps.last.as_ref()?;
        let leaf = match &step.leaf {
            Leaf::Ends(ends) => &ends.1,
            single => single,
        };
        matches!(leaf, Leaf::Ppt(patch) if matches!(patch.as_ref(), StepPatch::Metadata(SidePatch::Chart{..})))
            .then_some("The embedded chart changed. The slide still shows its old preview. Open and save the chart in Microsoft Graph to refresh it.")
    }
}

#[cfg(feature = "doc")]
impl super::Edit {
    pub(crate) fn retained_doc_object(&self) -> bool {
        let Some(step) = &self.steps.last else {
            return false;
        };
        let leaf = match &step.leaf {
            Leaf::Ends(ends) => &ends.1,
            other => other,
        };
        matches!(leaf,Leaf::Doc(patch) if matches!(patch.as_ref(),crate::format::doc::StepPatch::Primary(p) if p.retained_object()))
    }
}

#[cfg(feature = "xls")]
impl super::Edit {
    /// How many rows the latest XLS command left out of a filter, because it
    /// depends on formulas without a stored result.
    pub(crate) fn unfiltered_rows(&self) -> Option<usize> {
        use crate::format::xls::write::StepPatch;
        let leaf = match &self.steps.last.as_ref()?.leaf {
            Leaf::Ends(ends) => &ends.1,
            single => single,
        };
        match leaf {
            Leaf::Xls(patch) => match patch.as_ref() {
                StepPatch::Filtered(_, rows) => Some(*rows),
                _ => None,
            },
            _ => None,
        }
    }
}

#[cfg(feature = "xlsb")]
impl super::Edit {
    /// What the latest XLSB command had to drop.
    pub(crate) fn dropped_warning(&self) -> Option<&'static str> {
        use crate::format::xlsb::write::Patch;
        let leaf = match &self.steps.last.as_ref()?.leaf {
            Leaf::Ends(ends) => &ends.1,
            single => single,
        };
        match leaf {
            Leaf::Xlsb(patch) => match patch.as_ref() {
                Patch::Feature(images) => images.warning(),
                _ => None,
            },
            _ => None,
        }
    }
}

#[cfg(feature = "odt")]
impl super::Edit {
    pub(crate) fn kept_index_entries(&self) -> bool {
        self.steps
            .last
            .as_ref()
            .and_then(|step| step.after.odt_family())
            .is_some_and(|file| file.kept_index_entries())
    }
}

#[cfg(feature = "rtf")]
impl super::Edit {
    pub(crate) fn edit_warning(&self) -> Option<&crate::Error> {
        match &self.steps.last.as_ref()?.after {
            File::Rtf(file) => file.edit_warning(),
            #[allow(unreachable_patterns)]
            _ => None,
        }
    }
}

#[cfg(feature = "ods")]
impl super::Edit {
    pub(crate) fn lost_drawings(&self) -> &[String] {
        match self.steps.last.as_ref().map(|step| &step.after) {
            Some(File::Ods(file)) => file.cache().lost_drawings.get().map_or(&[], Box::as_ref),
            _ => &[],
        }
    }

    pub(crate) fn calc_only_rule(&self) -> Option<&str> {
        let File::Ods(file) = &self.steps.last.as_ref()?.after else {
            return None;
        };
        file.cache().calc_only.get().map(String::as_str)
    }
}

/// The last full publication at a read boundary. `Steps::append` drops
/// intermediate endpoints, keeping only the original and current proof.
#[derive(Default)]
pub(crate) struct ReadHistory {
    commits: usize,
    replaceable: usize,
}

impl super::Edit {
    pub(crate) fn batch_revision(&mut self, history: &mut ReadHistory) -> Result<&File> {
        self.read_candidate()?;
        if self.steps.count > history.commits
            && let Some(last) = &self.steps.last
        {
            history.commits = self.steps.count;
            // Keep the initial proof. Only a subsequent full publication
            // can replace a charge, never a no-op or a delta-only edit.
            let full = match &last.leaf {
                #[cfg(feature = "docx")]
                Leaf::Docx { main, .. } => *main,
                #[cfg(feature = "xlsx")]
                Leaf::Xlsx(pair) => {
                    // The native transition buffers have been dropped. Data
                    // bars may have charged just the growth of the workbook.
                    self.snapshot_bytes = self.snapshot_bytes.min(
                        pair.source
                            .retained_bytes()
                            .saturating_add(pair.target.retained_bytes()),
                    );
                    0
                },
                #[cfg(any(feature = "doc", feature = "xls", feature = "ppt", feature = "xlsb"))]
                Leaf::Ends(_) => last.snapshot_bytes,
                #[cfg(any(feature = "rtf", feature = "ods"))]
                Leaf::Direct { .. }
                    if matches!(
                        self.current.format(),
                        Some(litchi_core::FileFormat::Rtf | litchi_core::FileFormat::Ods)
                    ) =>
                {
                    last.snapshot_bytes
                },
                #[allow(unreachable_patterns, reason = "format variants depend on features")]
                _ => 0,
            };
            if self.steps.count > 1 && full != 0 {
                self.snapshot_bytes -= history.replaceable;
                history.replaceable = full;
            }
        }
        Ok(&self.current)
    }
}

impl Steps {
    pub(super) fn push(&mut self, step: Step) {
        #[cfg(feature = "xls")]
        if step.snapshot_bytes == 0 && matches!(step.leaf, Leaf::Xls(_)) {
            return;
        }
        self.append(Self {
            count: 1,
            leaf_operations: step.leaf_operations,
            last: Some(step),
        });
    }

    #[allow(unreachable_code, reason = "a build without formats has no edits")]
    pub(super) fn append(&mut self, next: Self) {
        let Some(mut last) = next.last else { return };
        self.count += next.count;
        self.leaf_operations = self.leaf_operations.saturating_add(next.leaf_operations);
        if let Some(previous) = self.last.take() {
            last.before = previous.before;
            last.leaf = match (previous.leaf, last.leaf) {
                #[cfg(feature = "xlsx")]
                (Leaf::Xlsx(first), Leaf::Xlsx(mut end)) => {
                    end.source = first.source;
                    end.check_settings_ownership |= first.check_settings_ownership;
                    Leaf::Xlsx(end)
                },
                #[cfg(feature = "pptx")]
                (Leaf::Pptx(first), Leaf::Pptx(mut end)) => {
                    end.source = first.source;
                    Leaf::Pptx(end)
                },
                #[cfg(any(
                    feature = "rtf",
                    feature = "odt",
                    feature = "ods",
                    feature = "odp",
                    odf_objects,
                    iwork_adapter
                ))]
                (Leaf::Direct { .. }, end) => end,
                #[cfg(feature = "docx")]
                (Leaf::Docx { mut parts, .. }, Leaf::Docx { parts: end, main }) => {
                    parts.append(*end);
                    Leaf::Docx { parts, main }
                },
                #[cfg(any(feature = "doc", feature = "xls", feature = "ppt", feature = "xlsb"))]
                (first, end) => {
                    let end = match end {
                        Leaf::Ends(ends) => ends.1,
                        leaf => leaf,
                    };
                    Leaf::Ends(match first {
                        Leaf::Ends(mut ends) => {
                            ends.1 = end;
                            ends
                        },
                        leaf => Box::new((leaf, end)),
                    })
                },
                #[allow(unreachable_patterns)]
                _ => unreachable!("a transaction keeps its format"),
            };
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
            Leaf::Pptx(pair) => {
                // A later step can cancel the edits that filled the source batch.
                let resumed =
                    self.count > 1 && matches!(&last.after, File::Pptx(after) if after.resumed());
                Ok(!pair.source.same_content(&pair.target, resumed)?)
            },
            #[cfg(feature = "docx")]
            Leaf::Docx { parts, .. } => {
                Ok(parts.changed() || docx_metadata_changed(&last.before, &last.after)?)
            },
            #[cfg(feature = "xlsx")]
            Leaf::Xlsx(pair) => Ok(!pair.source.same_content(&pair.target)?),
            // A later input or ordinary command can restore the original
            // bytes. Use the same streaming comparison as reopened undo.
            #[cfg(feature = "xls")]
            Leaf::XlsInputs(_) => {
                Ok(self.count == 1 || !super::same_content(&last.before, &last.after)?)
            },
            #[cfg(feature = "xls")]
            Leaf::Ends(pair) if matches!(pair.0, Leaf::XlsInputs(_)) => {
                Ok(!super::same_content(&last.before, &last.after)?)
            },
            #[cfg(any(feature = "doc", feature = "xls", feature = "ppt", feature = "xlsb"))]
            leaf => Ok(leaf.before() != leaf.after()),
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

#[cfg(all(test, feature = "xlsb"))]
mod tests {
    #![allow(
        clippy::expect_used,
        clippy::unwrap_used,
        reason = "fixture setup and assertion failures should panic in tests"
    )]

    use super::{Leaf, Steps};
    use crate::{File, Key, NewNode, Props};

    /// Whether the first and the latest patch hold a serialized package
    /// from before and after their commit.
    fn built(steps: &Steps) -> [(bool, bool); 2] {
        let Some(Leaf::Ends(ends)) = steps.last.as_ref().map(|step| &step.leaf) else {
            panic!("several commits keep their first and latest patch")
        };
        [&ends.0, &ends.1].map(|leaf| match leaf {
            Leaf::Xlsb(patch) => patch.built_images(),
            _ => panic!("an XLSB edit has XLSB patches"),
        })
    }

    fn unbuilt(steps: &Steps) -> bool {
        built(steps) == [(false, false); 2]
    }

    fn workbook() -> File {
        crate::create(litchi_core::FileFormat::Xlsb).unwrap()
    }

    #[test]
    fn xlsb_feature_edits_do_not_serialize_the_workbook_per_step() {
        let file = workbook();
        let commit = file
            .edit(|edit| {
                for row in 1..=4 {
                    edit.add(
                        "/sheet[1]",
                        NewNode::wire("hyperlink")
                            .prop(Key::wire("ref"), format!("A{row}"))
                            .prop(Key::wire("link"), "https://example.com/"),
                    )?;
                    edit.flush_pending()?;
                    assert_eq!(edit.steps.count, row);
                    assert!(row == 1 || unbuilt(&edit.steps));
                }
                assert!(edit.steps.changed()?);
                assert_eq!(built(&edit.steps), [(true, false), (false, true)]);
                Ok(())
            })
            .unwrap();
        assert!(commit.diagnostics().changed());
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
    }

    #[test]
    fn xlsb_metadata_edits_do_not_serialize_the_workbook_per_step() {
        let commit = workbook()
            .edit(|edit| {
                for title in ["one", "two", "three"] {
                    edit.set("/", Props::from_wire([("title", title)]))?;
                }
                edit.flush_pending()?;
                assert_eq!(edit.steps.count, 3);
                assert!(unbuilt(&edit.steps));
                Ok(())
            })
            .unwrap();
        assert!(commit.diagnostics().changed());
    }
}
