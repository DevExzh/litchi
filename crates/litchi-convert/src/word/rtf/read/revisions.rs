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

pub(super) enum StoryItem<'a> {
    Event(r::StoryEvent),
    Deleted(&'a litchi_rtf::review::DeletedRun),
}

// Text offsets alone cannot order a field and a deletion at the same
// position. Merge them using the event count at the time the text was read.
pub(super) fn events<'a>(
    source: &'a litchi_rtf::Package,
    owner: DeletionStory,
    events: &'a [r::StoryEvent],
) -> impl Iterator<Item = StoryItem<'a>> {
    let mut deleted = source.story_deletions(owner).iter().peekable();
    let mut at = 0;
    std::iter::from_fn(move || {
        if let Some(run) = deleted.next_if(|run| run.preceding_events <= at) {
            return Some(StoryItem::Deleted(run));
        }
        let event = *events.get(at)?;
        at += 1;
        Some(StoryItem::Event(event))
    })
}

pub(super) fn removed(
    source: &litchi_rtf::Package,
    run: &litchi_rtf::review::DeletedRun,
    styles: &Styles,
    rec: &mut Recorder<'_>,
    budget: &mut Budget,
) -> Result<(usize, Vec<Inline>)> {
    let author = run
        .author
        .and_then(|id| source.raw().revision_authors().get(id as usize))
        .map(|a| a.name.to_string())
        .unwrap_or_default();
    let mut items = Vec::new();
    let props = RunProps {
        revision: Some(Revision {
            kind: RevisionKind::Deleted,
            author,
            date: packed_date(
                run.date.map(|date| date.to_string()).as_deref(),
                rec,
                Category::TrackedChanges,
            )?,
        }),
        ..run
            .formatting()
            .map(|f| styles.run(&f, source.raw()))
            .unwrap_or_default()
    };
    text_items(&mut items, &run.text, &props, budget)?;
    Ok((run.position, items))
}
