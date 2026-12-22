//! Atomic replay of the fully specified paragraph and run additions in a dump.
//! Partial run additions inherit a neighbour and keep the ordinary scalar path.

use super::{
    Commit, EditOptions, NativeLimits, NewNode, ParagraphLayoutPatch, Path, PathArg, Position,
    Result, Rtf, RunTables, SemanticLimits, coalesce,
};
use crate::transaction::LimitKind;
use crate::{ElementKind, Key};
use litchi_rtf::edit::RunTextInsertion;

pub(crate) struct Appends {
    pub(crate) first: usize,
    base: Rtf,
    tables: RunTables,
    paragraphs: Vec<(Option<litchi_rtf::Alignment>, ParagraphLayoutPatch)>,
    runs: Vec<RunTextInsertion>,
    ordinal: usize,
    bytes: usize,
}

fn paragraph(parent: &PathArg<'_>, node: &NewNode<'_>) -> bool {
    !parent.raw
        && parent.is_absolute()
        && matches!(parent.path().steps(), [s] if coalesce::body_step(s))
        && node.kind() == Some(ElementKind::Paragraph)
        && matches!(node.placement(), None | Some(super::Placement::End))
        && node.props().get(Key::wire("align")).is_some()
        && node.props().get(Key::wire("text")).is_none()
}

impl Appends {
    pub(crate) fn start(
        base: &Rtf,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        first: usize,
    ) -> Result<Option<Self>> {
        if !paragraph(parent, node) || base.0.package.paragraph_count() != 0 {
            return Ok(None);
        }
        base.admit_edit()?;
        Ok(Some(Self {
            first,
            base: base.clone(),
            tables: RunTables::new(&base.0.package),
            paragraphs: Vec::new(),
            runs: Vec::new(),
            ordinal: 0,
            bytes: 0,
        }))
    }

    pub(crate) fn push(
        &mut self,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Path<'static>>> {
        let path = if paragraph(parent, node) {
            let fields = super::paragraph_properties(node.props())?;
            let position = self.paragraphs.len();
            self.paragraphs
                .push((fields.alignment, fields.layout.unwrap_or_default()));
            self.ordinal = 0;
            self.bytes = self.bytes.saturating_add(size_of::<ParagraphLayoutPatch>());
            super::paragraph_path(position)
        } else if node.kind() == Some(ElementKind::Run)
            && matches!(node.placement(), None | Some(super::Placement::End))
            && !parent.raw
            && let Some(coalesce::Target::Paragraph(p)) = coalesce::direct_target(parent.path())
            && p.get().checked_add(1) == Some(self.paragraphs.len())
            && [
                "size",
                "bold",
                "italic",
                "underline",
                "vertAlign",
                "charSpacing",
            ]
            .iter()
            .all(|&key| node.props().get(Key::wire(key)).is_some())
        {
            let (text, patch) =
                super::run_add_properties(&self.base, node.props(), &mut self.tables)?;
            let path = super::run_path(p, self.ordinal);
            self.ordinal += 1;
            self.bytes = self
                .bytes
                .saturating_add(text.len())
                .saturating_add(size_of::<RunTextInsertion>());
            self.runs
                .push(RunTextInsertion::new(p, Position::new(0), text).with_format(patch));
            path
        } else {
            return Ok(None);
        };
        super::bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        super::bound(
            LimitKind::StagedBytes,
            self.bytes.saturating_add(self.tables.staged_bytes()),
            limits.max_staged_bytes(),
        )?;
        Ok(Some(path))
    }

    pub(crate) fn commit(self, limits: &SemanticLimits) -> Result<(Rtf, Commit)> {
        let options = EditOptions::new().semantic_limits(
            NativeLimits::builder()
                .max_operations(limits.max_operations())?
                .max_replacement_bytes(limits.max_staged_bytes())?
                .build()?,
        );
        let native = self
            .tables
            .commit_body(&self.paragraphs, &self.runs, options)?;
        let commit = super::publish_format(&self.base, native, limits)?;
        Ok((self.base, commit))
    }
}
