//! Stage a tracked set through the same native targets and assignments
//! as an ordinary set. No revision wrapper shifts an unedited target.
use super::super::structure::tracked::{Action, Insertion, Metadata};
use super::{
    Assignment, Code, Commit, Docx, DocxEditor, Error, Kind, Node, Props, Result, Selection,
    Setter, Target, TargetKind, WorkEdit, WriteSelection, element, text_box, wrapped,
};
use litchi_core::Position;
use litchi_docx::document::{ElementPath, ElementStep};
use litchi_ooxml_common::mce::InScopeNamespaces;
use std::ops::Range;

pub(super) fn request<'a>(
    nodes: &[Node<'_>],
    props: &'a Props<'_>,
) -> Result<Option<Insertion<'a>>> {
    let Some(parsed) = Insertion::parse_for(props, Action::Set)? else {
        return Ok(None);
    };
    if let Some(meta) = &parsed.metadata {
        if nodes.iter().any(|n| {
            !matches!(n.kind, Kind::Paragraph | Kind::Run)
                || text_box::inside(n)
                || !n
                    .address
                    .steps()
                    .first()
                    .is_some_and(|s| s.kind == Kind::Body)
        }) {
            return Err(meta.refusal(element::refusal(
                "track changes on main-body paragraphs or runs",
            )));
        }
        if parsed.props.is_empty() {
            return Err(
                Error::new(Code::MissingProperty, "supply text or formatting to track")
                    .with_property_wire(meta.key.as_str()),
            );
        }
        check_type(
            props,
            parsed
                .props
                .iter()
                .any(|(k, _)| k.eq_ignore_ascii_case("text")),
        )?;
    }
    Ok(Some(parsed))
}

pub(super) fn check_type(props: &Props<'_>, text: bool) -> Result<()> {
    if text
        && let Some((key, _)) = props
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case("revision.type"))
    {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "omit revision.type when replacing text so both deletion and insertion can be recorded",
        )
        .with_property_wire(key.as_str()));
    }
    Ok(())
}

pub(super) fn validate(assignments: &[Assignment<'_>], meta: &Metadata) -> Result<()> {
    for (i, assignment) in assignments.iter().enumerate() {
        if assignments[..i]
            .iter()
            .any(|other| other.entry.spec.name == assignment.entry.spec.name)
        {
            return Err(
                Error::new(Code::InvalidValue, "duplicate property on a tracked change")
                    .with_property_wire(assignment.key.as_str()),
            );
        }
        if matches!(
            assignment.setter(),
            Setter::Character(super::super::setters::character::Character::Effect(_))
        ) {
            return Err(meta.refusal(element::refusal("Word text effects cannot be restored from a formatting revision. Set them separately")));
        }
        if matches!(
            assignment.setter(),
            Setter::ParagraphListStyle | Setter::ParagraphListStart
        ) {
            return Err(meta.refusal(element::refusal(
                "a list definition outside the main story cannot be tracked",
            )));
        }
    }
    Ok(())
}

enum Owner {
    Element(ElementPath),
    Wrapped(Range<usize>),
}

fn wrapped_range(work: &WorkEdit, paragraph: &ElementPath, ordinal: Position) -> Result<Owner> {
    let story = both!(work, |e| e.story_within(std::slice::from_ref(paragraph)))?;
    story
        .wrapped_run_xml(0, ordinal)?
        .map(Owner::Wrapped)
        .ok_or_else(|| element::refusal("the wrapped run is inside a field"))
}

impl Docx {
    pub(super) fn set_tracked(
        &self,
        editor: DocxEditor,
        targets: &[Target],
        assignments: &[Assignment<'_>],
        command: bool,
        budget: usize,
        meta: &Metadata,
    ) -> Result<Commit> {
        validate(assignments, meta)?;
        let mut work = WorkEdit::from(editor)?;
        let mut paths = Vec::with_capacity(targets.len());
        let source = both!(&work, |e| e.source())?;
        for target in targets {
            let owner = match &target.selection {
                Selection::Body(WriteSelection::Paragraph(p)) => {
                    let path = ElementPath::new([ElementStep::Paragraph(*p)]);
                    // A previous tracked replacement can leave one visible
                    // insertion beside deleted runs. The direct paragraph
                    // editor deliberately refuses to flatten that boundary.
                    if matches!(assignments, [a] if a.setter().is_text())
                        && let Some(paragraph) = source.paragraph(*p)
                        && memchr::memmem::find(
                            &source.xml_bytes()[source.element_range(&path)?],
                            b"ins",
                        )
                        .is_some()
                    {
                        let runs = paragraph.addressable_runs()?;
                        let mut visible = runs.iter().enumerate().filter(|(_, r)| !r.is_removed());
                        if let (Some((ordinal, run)), None) = (visible.next(), visible.next())
                            && run.text()? == paragraph.text()?
                            && matches!(
                                paragraph.run_location(Position::new(ordinal))?,
                                Some(litchi_docx::paragraph::RunLocation::Wrapped(_))
                            )
                        {
                            paths.push(wrapped_range(&work, &path, Position::new(ordinal))?);
                            continue;
                        }
                    }
                    Owner::Element(path)
                },
                Selection::Body(WriteSelection::Run { paragraph, run }) => {
                    Owner::Element(ElementPath::new([
                        ElementStep::Paragraph(*paragraph),
                        ElementStep::Run(*run),
                    ]))
                },
                Selection::Element(path) => Owner::Element(path.clone()),
                Selection::Wrapped(paragraph, ordinal) => {
                    wrapped_range(&work, paragraph, *ordinal)?
                },
            };
            paths.push(owner);
        }
        let wrapped = paths.iter().any(|p| matches!(p, Owner::Wrapped(_)));
        if wrapped
            || !work.bulk_paragraph_text(targets, assignments)?
                && !work.bulk_paragraph_runs(targets, assignments)?
        {
            for (target, path) in targets.iter().zip(&paths) {
                if matches!(path, Owner::Element(_)) {
                    for assignment in assignments {
                        work.apply_with_policy(target, assignment, command)?;
                    }
                }
            }
        }
        meta.change(
            self,
            work,
            budget,
            targets.len(),
            &mut |writer, source, edit| {
                let projected = both!(edit, |e| e.projected())?;
                let xml = source.xml_bytes();
                let mut edits = Vec::new();
                for (target, path) in targets.iter().zip(&paths) {
                    let changed;
                    let (range, new) = match path {
                        Owner::Element(path) => (
                            source.element_range(path)?,
                            &projected.xml_bytes()[projected.element_range(path)?],
                        ),
                        Owner::Wrapped(range) => {
                            let scope =
                                InScopeNamespaces::at_offset(xml, range.start, &Default::default())
                                    .map_err(litchi_docx::Error::from)?;
                            let Some(bytes) = wrapped::edit_run(
                                &xml[range.clone()],
                                &scope,
                                assignments,
                                command && target.kind == TargetKind::Run,
                            )?
                            else {
                                continue;
                            };
                            changed = bytes;
                            (range.clone(), changed.as_slice())
                        },
                    };
                    let old = &xml[range.clone()];
                    if old != new {
                        let bytes = if target.kind == TargetKind::Paragraph
                            && matches!(path, Owner::Element(_))
                        {
                            writer.paragraph(range.start, old, new)?
                        } else {
                            let mut out = Vec::new();
                            writer.run(range.start, old, new, &mut out)?;
                            out
                        };
                        edits.push((range, bytes));
                    }
                }
                Ok(edits)
            },
        )
    }
}
