//! Revision offsets are relative to the story containing the change.
use super::*;

pub(super) fn cell(
    source: &litchi_rtf::Package,
    reference: r::CellStoryReference,
    styles: &Styles,
    events: &mut Vec<(usize, Event)>,
    budget: &mut Budget,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let index = reference.index;
    let Some(change) = source.revisions().get(index) else {
        return unsupported(rec, Category::TrackedChanges);
    };
    let revision = Revision {
        kind: match change.revision_type {
            r::RevisionType::Insertion => RevisionKind::Inserted,
            r::RevisionType::Deletion => RevisionKind::Deleted,
            _ => return unsupported(rec, Category::TrackedChanges),
        },
        author: change.author.to_string(),
        date: packed_date(change.date.as_deref(), rec, Category::TrackedChanges)?,
    };
    if revision.kind == RevisionKind::Inserted {
        return push_event(
            events,
            (reference.position, Event::Revision(Some(revision))),
            budget,
        );
    }
    let mut props = RunProps::default();
    let mut start = 0;
    for (end, format) in source
        .deleted_character_formats(index)
        .map(|(at, f)| (at, Some(f)))
        .chain(std::iter::once((change.content.len(), None)))
    {
        if let Some(text) = change.content.get(start..end).filter(|s| !s.is_empty()) {
            props.revision = Some(revision.clone());
            push_event(
                events,
                (
                    reference.position,
                    Event::Inline(Inline::Text {
                        text: text.to_owned(),
                        props: std::mem::take(&mut props),
                    }),
                ),
                budget,
            )?;
        }
        if let Some(f) = format {
            props = styles.run(f, source.raw());
        }
        start = end;
    }
    Ok(())
}
