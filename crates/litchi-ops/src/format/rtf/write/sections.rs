//! Section definitions start after a given number of body paragraphs.

use super::{
    Commit, NewNode, Path, PathArg, Placement, Result, Rtf, SemanticLimits, bound, marks::section,
    native_edit, publish_format,
};
use crate::{Code, ElementKind, Error, transaction::LimitKind};
use litchi_rtf::edit::SectionValue;

pub(super) fn accepts(parent: &PathArg<'_>, node: &NewNode<'_>) -> bool {
    !parent.raw
        && parent.path().is_absolute()
        && parent.path().steps().is_empty()
        && node.kind() == Some(ElementKind::Section)
}

#[derive(Default)]
pub(super) struct Sections {
    entries: Vec<(usize, Vec<SectionValue>)>,
    bytes: usize,
}

impl Sections {
    pub(super) fn push(
        &mut self,
        file: &Rtf,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Path<'static>> {
        let package = file.package();
        let count = package.paragraph_count();
        let ordinal = package.sections().len() + self.entries.len();
        let pos = match node.placement() {
            None | Some(Placement::End) if ordinal == 0 => 0,
            None | Some(Placement::End) => count,
            Some(Placement::Start) => 0,
            Some(Placement::Position(index)) => index.get(),
            _ => {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "an RTF section index counts preceding paragraphs",
                ));
            },
        };
        if (ordinal == 0) != (pos == 0)
            || pos > count
            || self.entries.last().is_some_and(|e| e.0 >= pos)
        {
            return Err(Error::new(
                Code::OutOfRange,
                "the first RTF section starts at zero and later sections follow body paragraphs",
            ));
        }
        let values = if node.props().is_empty() {
            Vec::new()
        } else {
            section::section_values(node.props(), package, ordinal)?
        };
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        self.bytes += size_of::<(usize, Vec<SectionValue>)>()
            + values.len() * (size_of::<SectionValue>() + 32);
        bound(
            LimitKind::StagedBytes,
            self.bytes,
            limits.max_staged_bytes(),
        )?;
        self.entries.push((pos, values));
        Ok(Path::from_steps([super::Step::new("section").with(
            super::Predicate::Index(super::Position::new(ordinal)),
        )]))
    }

    pub(super) fn commit(
        self,
        file: &Rtf,
        limits: &SemanticLimits,
        first: usize,
    ) -> Result<Commit> {
        let native = native_edit(file, limits)?
            .append_sections(&self.entries)
            .map_err(|e| {
                if let litchi_rtf::edit::Error::Update { index, source } = e {
                    Error::from(*source).with_item(first + index)
                } else {
                    Error::from(e)
                }
            })?;
        publish_format(file, native, limits)
    }
}
