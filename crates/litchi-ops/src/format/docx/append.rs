//! Consecutive direct-body appends share one native splice and patch.

use litchi_core::selector::Path;
use litchi_docx::document::ParagraphAppends;

use super::structure::{new_paragraph, paragraph_path};
use super::write::{Commit, WorkEdit};
use super::{Docx, DocxOwner};
use crate::{NewNode, PathArg, Placement, Result};

pub(crate) struct Run {
    pub(crate) first: usize,
    base: Docx,
    edit: Native,
    budget: usize,
}

enum Native {
    Eager(Box<ParagraphAppends>),
    Source {
        edit: Box<ParagraphAppends<litchi_docx::source_backed::Package>>,
        published: Box<litchi_docx::source_backed::Package>,
    },
}

impl Run {
    pub(crate) fn accepts(parent: &PathArg<'_>, node: &NewNode<'_>, command: bool) -> bool {
        parent.path().is_absolute()
            && matches!(parent.path().steps(), [body] if body.name() == "body" && body.predicates().is_empty())
            && (node.kind_name().eq_ignore_ascii_case("p")
                || node.kind_name().eq_ignore_ascii_case("paragraph"))
            && matches!(node.placement(), None | Some(Placement::End))
            && node.props().iter().all(|(key, value)| {
                key.eq_ignore_ascii_case("text")
                    && value.as_text().is_some_and(|text| {
                        !(litchi_ooxml_common::mce::mentions_namespace(text.as_bytes())
                            || command && text.contains(['\r', '\n', '\u{b}']))
                    })
            })
    }

    pub(crate) fn new(base: &Docx, budget: usize, first: usize) -> Result<Option<Self>> {
        base.owner().finish((|| {
            let Some(work) = direct_body_edit(base, budget)? else {
                return Ok(None);
            };
            let edit = match work {
                WorkEdit::Eager(edit) => Native::Eager(Box::new(edit.append_paragraphs()?)),
                WorkEdit::Source(edit) => {
                    let DocxOwner::Source(package) = base.owner() else {
                        return Ok(None);
                    };
                    Native::Source {
                        edit: Box::new(edit.append_paragraphs()?),
                        published: package.clone(),
                    }
                },
            };
            Ok(Some(Self {
                base: base.clone(),
                edit,
                budget,
                first,
            }))
        })())
    }

    pub(crate) fn push(
        &mut self,
        node: &NewNode<'_>,
        index: usize,
    ) -> Result<Option<Path<'static>>> {
        self.base.owner().finish((|| {
            let paragraph = new_paragraph(node.props())?;
            let result = match &mut self.edit {
                Native::Eager(edit) => edit.push(&paragraph),
                Native::Source { edit, published } => {
                    // The same publication as a separate add audits this fragment
                    // in its inherited scope, with the preceding revision's XML
                    // counters and effective package totals. Keep the reversible
                    // operations in one edit, and retain only the latest owner.
                    let Some((next, position)) = published.try_append_indexed_paragraph(
                        self.base.cached_body(),
                        &paragraph,
                        self.budget,
                    )?
                    else {
                        return Ok(None);
                    };
                    edit.push(&paragraph).inspect(|staged| {
                        debug_assert_eq!(*staged, position);
                        **published = next;
                    })
                },
            };
            match result {
                Ok(position) => {
                    if index == self.first && matches!(self.edit, Native::Eager(_)) {
                        check_changed_policy(&self.base)?;
                    }
                    Ok(Some(paragraph_path(position)))
                },
                Err(litchi_docx::document::Error::Limit {
                    kind:
                        litchi_docx::document::LimitKind::Operations
                        | litchi_docx::document::LimitKind::ReplacementTextBytes,
                    ..
                }) if index > self.first => Ok(None),
                Err(error) => Err(error.into()),
            }
        })())
    }

    pub(crate) fn commit(self) -> Result<(Docx, Commit)> {
        let result = (|| {
            let edit = match self.edit {
                Native::Eager(edit) => WorkEdit::Eager(Box::new(edit.finish()?)),
                Native::Source { edit, .. } => WorkEdit::Source(Box::new(edit.finish()?)),
            };
            edit.commit(&self.base)
        })();
        let commit = self.base.owner().finish(result)?;
        Ok((self.base, commit))
    }
}

pub(super) fn direct_body_edit(base: &Docx, budget: usize) -> Result<Option<WorkEdit>> {
    if base.signature() != crate::format::signature::Signature::Unsigned {
        return Ok(None);
    }
    let editor = base.edit_with_snapshot_budget(budget)?;
    let blocks = super::nav::load_body(base)?;
    let edit = WorkEdit::from(editor)?;
    let source = match &edit {
        WorkEdit::Eager(edit) => edit.source()?,
        WorkEdit::Source(edit) => edit.source()?,
    };
    Ok(blocks.has_direct_paragraph_layout(&source).then_some(edit))
}

pub(super) fn check_changed_policy(base: &Docx) -> Result<()> {
    match base.owner() {
        DocxOwner::Eager(package) => package.check_document_edit_policy()?,
        DocxOwner::Source(package) => package.check_document_edit_policy()?,
    }
    Ok(())
}
