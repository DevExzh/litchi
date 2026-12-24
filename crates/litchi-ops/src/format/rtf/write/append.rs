//! Atomic replay of the fully specified paragraph and run additions in a dump.
//! Each run starts at its paragraph’s default character state.

use super::{
    Commit, NewNode, ParagraphLayoutPatch, Path, PathArg, Position, Result, Rtf, RunTables,
    SemanticLimits, coalesce,
};
use crate::transaction::LimitKind;
use crate::{ElementKind, Key};
use litchi_rtf::edit::RunTextInsertion;

pub(crate) struct Appends {
    pub(crate) first: usize,
    base: Rtf,
    tables: RunTables,
    paragraphs: Vec<(Option<litchi_rtf::Alignment>, ParagraphLayoutPatch)>,
    overrides: Vec<(usize, litchi_rtf::edit::ParagraphAppearance)>,
    runs: Vec<RunTextInsertion>,
    ordinal: usize,
    bytes: usize,
    objects: Option<super::objects::Objects>,
}

fn paragraph(parent: &PathArg<'_>, node: &NewNode<'_>) -> bool {
    !parent.raw
        && parent.is_absolute()
        && matches!(parent.path().steps(), [s] if coalesce::body_step(s))
        && node.kind() == Some(ElementKind::Paragraph)
        && matches!(node.placement(), None | Some(super::Placement::End))
        && node.props().get(Key::wire("align")).is_some()
        && node.props().get(Key::wire("text")).is_none()
        && !node.props().iter().any(|(key, _)| {
            matches!(key.as_str().len(), 5 | 7 | 9)
                && super::super::paragraph::canonical(key.as_str()).eq_ignore_ascii_case("style")
        })
}

impl Appends {
    pub(crate) fn start(
        base: &Rtf,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        first: usize,
        replay: bool,
    ) -> Result<Option<Self>> {
        let objects =
            super::objects::target(parent, node).map(|_| super::objects::Objects::new(base));
        if objects.is_none()
            && (!replay || !paragraph(parent, node) || base.0.package.paragraph_count() != 0)
        {
            return Ok(None);
        }
        base.admit_edit()?;
        Ok(Some(Self {
            first,
            objects,
            base: base.clone(),
            tables: RunTables::new(&base.0.package),
            paragraphs: Vec::new(),
            overrides: Vec::new(),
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
        if let Some(objects) = &mut self.objects {
            let Some(p) = super::objects::target(parent, node).filter(|p| objects.ordered(*p))
            else {
                return Ok(None);
            };
            return match objects.push(p, node, limits) {
                Ok(path) => Ok(Some(path)),
                Err(e) if e.code() == crate::Code::UnsupportedProperty => Ok(None),
                Err(e) => Err(e),
            };
        }
        let path = if paragraph(parent, node) {
            let fields = super::paragraph_properties(node.props())?;
            let position = self.paragraphs.len();
            if !fields.appearance.is_empty() {
                let patch = super::appearance::parse(&self.base, &fields, &mut self.tables)?;
                self.bytes = self
                    .bytes
                    .saturating_add(super::appearance::staged_bytes(&patch));
                self.overrides.push((position, patch));
            }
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
        if let Some(objects) = self.objects {
            let commit = objects.commit(&self.base, limits, Some(self.first))?;
            return Ok((self.base, commit));
        }
        let options = super::destination::native_options(limits)?;
        let native = self.tables.commit_body_with_appearance(
            &self.paragraphs,
            &self.runs,
            &self.overrides,
            options,
        )?;
        let commit = super::publish_format(&self.base, native, limits)?;
        Ok((self.base, commit))
    }
}
