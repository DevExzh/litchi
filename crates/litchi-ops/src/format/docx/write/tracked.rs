//! Stage a tracked set through the same native targets and assignments
//! as an ordinary set. No revision wrapper shifts an unedited target.
use super::super::structure::tracked::{Action, Insertion, Metadata};
use super::{
    Assignment, Code, Commit, Docx, DocxEditor, Error, Kind, Node, Props, Result, Selection,
    Setter, Target, TargetKind, WorkEdit, WriteSelection, admit_assignments, apply_story, element,
    property_error, wrapped,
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
                && !matches!(
                    n.kind,
                    Kind::Header
                        | Kind::Footer
                        | Kind::Footnote
                        | Kind::Endnote
                        | Kind::Comment
                        | Kind::TextBox
                )
        }) {
            return Err(meta.refusal(element::refusal(
                "track changes on paragraphs or runs in a Word story",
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
        (assignments, runs): (&[Assignment<'_>], Option<&[Assignment<'_>]>),
        command: bool,
        budget: usize,
        meta: &Metadata,
    ) -> Result<Commit> {
        validate(assignments, meta)?;
        if let Some(runs) = runs {
            validate(runs, meta)?;
        }
        let mut work = WorkEdit::from(editor)?;
        let mut paths = Vec::with_capacity(targets.len());
        let source = both!(&work, |e| e.source())?;
        for target in targets {
            let owner = match &target.selection {
                Selection::Body(WriteSelection::Paragraph(p)) => {
                    let path = ElementPath::new([ElementStep::Paragraph(*p)]);
                    // RunLocation checks the actual Word wrappers, including
                    // insertions, smart tags and custom XML. A single visible
                    // run can be replaced without flattening its owner.
                    if matches!(assignments, [a] if a.setter().is_text())
                        && let Some(paragraph) = source.paragraph(*p)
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
                    let keys = if target.kind == TargetKind::Run {
                        runs.unwrap_or(assignments)
                    } else {
                        assignments
                    };
                    for assignment in keys {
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
                render(
                    writer,
                    source,
                    &projected,
                    &paths,
                    runs.unwrap_or(assignments),
                    command && (runs.is_some() || targets[0].kind == TargetKind::Run),
                )
            },
        )
    }
}

fn render(
    writer: &mut super::super::structure::tracked::change::Writer<'_>,
    source: &litchi_docx::document::Snapshot,
    projected: &litchi_docx::document::Snapshot,
    paths: &[Owner],
    assignments: &[Assignment<'_>],
    command: bool,
) -> Result<Vec<(Range<usize>, Vec<u8>)>> {
    let xml = source.xml_bytes();
    let mut edits = Vec::new();
    let mut paragraph = 0..0;
    for path in paths {
        let changed;
        let (range, new) = match path {
            Owner::Element(path) => (
                source.element_range(path)?,
                &projected.xml_bytes()[projected.element_range(path)?],
            ),
            Owner::Wrapped(range) => {
                let scope = InScopeNamespaces::at_offset(xml, range.start, &Default::default())
                    .map_err(litchi_docx::Error::from)?;
                let Some(bytes) =
                    wrapped::edit_run(&xml[range.clone()], &scope, assignments, command)?
                else {
                    continue;
                };
                changed = bytes;
                (range.clone(), changed.as_slice())
            },
        };
        // The paragraph writer also tracks the changes of direct runs.
        if paragraph.contains(&range.start) {
            if matches!(path, Owner::Wrapped(_)) {
                return Err(element::refusal(
                    "track a wrapped run separately from its paragraph",
                ));
            }
            continue;
        }
        let old = &xml[range.clone()];
        if old != new {
            let bytes = if matches!(path, Owner::Element(p) if matches!(p.steps().last(), Some(ElementStep::Paragraph(_))))
            {
                paragraph = range.clone();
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
}
impl Docx {
    pub(super) fn set_tracked_story(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
        runs: Option<&[Assignment<'_>]>,
        budget: usize,
        meta: &Metadata,
    ) -> Result<Commit> {
        let kind = if runs.is_none() && nodes[0].kind == Kind::Run {
            TargetKind::Run
        } else {
            TargetKind::Paragraph
        };
        let mut assignments = admit_assignments(kind, props)?;
        validate(&assignments, meta)?;
        if let Some(runs) = runs {
            validate(runs, meta)?;
        }
        self.resolve_effects(nodes, &mut assignments, None)?;
        self.resolve_style_names(&mut assignments)?;
        meta.in_story(self, editor, nodes, budget, &mut |tree, context| {
            let mut paths = Vec::new();
            let mut substitutions = Vec::new();
            'targets: for n in nodes {
                let (kind, assignments) = match (n.kind, runs) {
                    (Kind::Run, Some(runs)) => (TargetKind::Run, runs),
                    _ => (kind, &assignments[..]),
                };
                if let [a] = assignments
                    && a.setter().is_text()
                    && let Some(text) = a.value.as_text()
                    && super::super::props::text(n)?.as_deref() == Some(text)
                {
                    continue;
                }
                let p = match n.kind {
                    Kind::Run | Kind::Paragraph => context.position(n)?,
                    _ if context.blocks.len() == 1 => Position::new(0),
                    _ => {
                        return Err(element::refusal(
                            "select a paragraph to track changes in a story with several blocks",
                        ));
                    },
                };
                let mut path = ElementPath::new([ElementStep::Paragraph(p)]);
                let paragraph = tree.source().paragraph(p).ok_or_else(|| {
                    element::refusal("the story paragraph has no editable position")
                })?;
                if kind == TargetKind::Run
                    && let Some(step) = n.address.steps().last()
                {
                    let r = Position::new(step.ordinal as usize);
                    if matches!(
                        paragraph.run_location(r)?,
                        Some(litchi_docx::paragraph::RunLocation::Wrapped(_))
                    ) {
                        let story = tree.story_within(std::slice::from_ref(&path))?;
                        paths.push(Owner::Wrapped(story.wrapped_run_xml(0, r)?.ok_or_else(
                            || element::refusal("the wrapped run is inside a field"),
                        )?));
                        continue;
                    }
                    for step in element::run_location(self, &paragraph, r.get())? {
                        path = path.child(step);
                    }
                }
                for assignment in assignments {
                    if let Err(error) = apply_story(tree, &path, kind, assignment) {
                        if kind == TargetKind::Paragraph
                            && assignment.setter().is_text()
                            && error.code() == Code::UnsupportedCapability
                            && let Some(text) = assignment.value.as_text()
                        {
                            if paragraph.text()?.is_empty() && !text.is_empty() {
                                tree.insert_run_at(
                                    &path,
                                    None,
                                    &litchi_docx::document::NewRun::new(text),
                                )?;
                                continue;
                            }
                            let story = tree.story_within(std::slice::from_ref(&path))?;
                            let [owner] = story.paragraphs() else {
                                return Err(error);
                            };
                            let current = paragraph.text()?;
                            // The story reader counts the note mark as an object.
                            // It stays outside the replacement, as do proofing marks.
                            let content = owner
                                .text()
                                .strip_prefix(litchi_docx::document::substitute::OBJECT)
                                .unwrap_or(owner.text());
                            if content != current
                                || !owner
                                    .is_text(owner.text().len() - content.len()..owner.text().len())
                            {
                                return Err(error);
                            }
                            let replacements =
                                super::super::paragraph::pieces(&story, owner.text(), text, error)?;
                            if assignments.len() == 1 {
                                substitutions.push((story, replacements));
                                continue 'targets;
                            }
                            tree.substitute(&story, &replacements)?;
                        } else {
                            return Err(property_error(error, &assignment.key));
                        }
                    }
                }
                paths.push(Owner::Element(path));
            }
            let records = litchi_docx::revision::Reader::new(context.limits.revisions_value())
                .main_xml(tree.source().xml_bytes())?;
            meta.record(
                &tree.source().shared_xml()?,
                tree.source().word_namespace(),
                context.limits,
                budget,
                &records,
                context.allocate,
                &mut |writer| {
                    let mut edits = render(
                        writer,
                        tree.source(),
                        tree.projected(),
                        &paths,
                        runs.unwrap_or(&assignments),
                        false,
                    )?;
                    for (story, replacements) in &substitutions {
                        edits.extend(writer.replace(story, replacements, &mut |_| {})?);
                    }
                    Ok(edits)
                },
            )
        })
    }
}
