//! Use the native run editor on the exact run inside its original namespace
//! scope. Its enclosing smart tag, insertion or custom XML stays byte-exact.

use super::{
    Assignment, Commit, Docx, DocxEditor, Selection, Target, TargetKind, WorkEdit, WriteSelection,
    apply_story, property_error,
};
use crate::Result;
use litchi_core::Position;
use litchi_docx::document::{ElementPath, ElementStep, raw};
use litchi_ooxml_common::mce::{InScopeNamespaces, Limits};

impl Docx {
    pub(super) fn set_wrapped_runs(
        &self,
        editor: DocxEditor,
        targets: &[Target],
        assignments: &[Assignment<'_>],
        command: bool,
        budget: usize,
        count: usize,
    ) -> Result<Commit> {
        self.change_main(editor, budget, count, |before, _, source, edit| {
            let (projected, bytes);
            let (source, before) = if count > targets.len() {
                projected = both!(edit, |e| e.projected())?;
                bytes = projected.shared_xml()?;
                (&projected, &bytes)
            } else {
                (source, before)
            };
            let mut replacements = Vec::with_capacity(targets.len());
            for target in targets {
                let range = match &target.selection {
                    Selection::Wrapped(paragraph, ordinal) => {
                        let story = match edit {
                            WorkEdit::Eager(e) => {
                                e.story_within(std::slice::from_ref(paragraph))?
                            },
                            WorkEdit::Source(e) => {
                                e.story_within(std::slice::from_ref(paragraph))?
                            },
                        };
                        story.wrapped_run_xml(0, *ordinal)?.ok_or_else(|| {
                            super::element::refusal(
                                "the wrapped run has no proven source range outside fields",
                            )
                        })?
                    },
                    Selection::Body(WriteSelection::Run { paragraph, run }) => source
                        .element_range(&ElementPath::new([
                            ElementStep::Paragraph(*paragraph),
                            ElementStep::Run(*run),
                        ]))?,
                    Selection::Element(path) => source.element_range(path)?,
                    _ => {
                        return Err(super::element::refusal(
                            "the selection must contain only runs",
                        ));
                    },
                };
                let scope = InScopeNamespaces::at_offset(before, range.start, &Limits::default())
                    .map_err(litchi_docx::Error::from)?;
                let run = &before[range.clone()];
                if let Some(bytes) = edit_run(run, &scope, assignments, command)? {
                    replacements.push((range, bytes));
                }
            }
            if replacements.is_empty() {
                Ok(before.clone())
            } else {
                super::super::main_part::splice(before, replacements, budget)
            }
        })
    }
}

pub(super) fn edit_run(
    run: &[u8],
    scope: &InScopeNamespaces,
    assignments: &[Assignment<'_>],
    command: bool,
) -> Result<Option<Vec<u8>>> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(run);
    let tag = match reader
        .read_event()
        .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?
    {
        Event::Start(e) | Event::Empty(e) => e,
        _ => {
            return Err(super::element::refusal(
                "the source range must start at a run",
            ));
        },
    };
    let name = tag.name();
    let prefix = name.prefix().map_or(&[][..], |p| p.into_inner());
    let prefix = std::str::from_utf8(prefix)
        .map_err(|_| super::element::refusal("invalid run namespace prefix"))?;
    let prefix = if prefix.is_empty() {
        String::new()
    } else {
        format!("{prefix}:")
    };
    let mut xml = format!("<{prefix}document><{prefix}body><{prefix}p>").into_bytes();
    xml.extend_from_slice(run);
    xml.extend_from_slice(format!("</{prefix}p></{prefix}body></{prefix}document>").as_bytes());
    let xml = scope
        .make_self_contained(&xml, &Limits::default())
        .map_err(litchi_docx::Error::from)?;
    let mut edit = raw::Tree::from_xml(xml.into_owned(), raw::Limits::default())?;
    let zero = Position::new(0);
    let path = ElementPath::new([ElementStep::Paragraph(zero), ElementStep::Run(zero)]);
    for assignment in assignments {
        if command && assignment.key.as_str() == "text" {
            assignment.entry.prepare(
                crate::registry::Operation::Set,
                &assignment.value,
                |_, val| {
                    edit.replace_run_text_node(zero, zero, super::text_value(val)?)?;
                    Ok(())
                },
            )
        } else {
            apply_story(&mut edit, &path, TargetKind::Run, assignment)
        }
        .map_err(|e| property_error(e, &assignment.key))?;
    }
    let target = edit.element_xml(&path)?;
    Ok((target != run).then(|| target.to_vec()))
}
