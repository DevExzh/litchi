//! Revision offsets are relative to the story containing the change.
use super::*;

type Breaks<'a> = &'a [(usize, usize, usize)];

/// Merge character runs and zero-width breaks in the coordinate system of
/// the deletion. The caller supplies either a body anchor or a cell anchor.
pub(super) fn project(
    source: &litchi_rtf::Package,
    index: usize,
    styles: &Styles,
    defaults: Option<&RunProps>,
    breaks: &mut Breaks<'_>,
    rec: &mut Recorder<'_>,
    emit: &mut dyn FnMut(Event) -> Result<()>,
) -> Result<()> {
    let raw = source.raw();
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
        return emit(Event::Revision(Some(revision)));
    }
    let table_mark = source.deleted_table_mark(index);
    let length = change.content.len() - usize::from(table_mark);
    let mut start = 0;
    let mut props = RunProps::default();
    for (end, next) in source
        .deleted_character_formats(index)
        .map(|(at, f)| (at, Some(f)))
        .chain(std::iter::once((length, None)))
    {
        props.revision = Some(revision.clone());
        loop {
            let boundary = breaks
                .first()
                .copied()
                .filter(|&(_, owner, offset)| owner == index && offset <= end);
            let stop = boundary.map_or(end, |(_, _, offset)| offset);
            if let Some(text) = change.content.get(start..stop).filter(|s| !s.is_empty()) {
                // Cell paragraph marks are kept in the deleted stream only.
                for part in text.split_inclusive(|c| defaults.is_none() && c == '\n') {
                    let mark = defaults.is_none() && part.ends_with('\n');
                    let word = if mark {
                        part.trim_end_matches('\n')
                    } else {
                        part
                    };
                    if !word.is_empty() {
                        emit(Event::Inline(Inline::Text {
                            text: word.to_owned(),
                            props: props.clone(),
                        }))?;
                    }
                    if mark {
                        emit(Event::Mark(revision.clone()))?;
                    }
                }
            }
            start = stop;
            let Some((ordinal, _, _)) = boundary else {
                break;
            };
            *breaks = breaks.get(1..).unwrap_or_default();
            let kind = match raw.body_story_events().get(ordinal) {
                Some(r::BodyStoryEvent::PageBreak(_)) => BreakKind::Page,
                Some(r::BodyStoryEvent::ColumnBreak(_)) => BreakKind::Column,
                _ => {
                    unsupported(rec, Category::TrackedChanges)?;
                    continue;
                },
            };
            emit(Event::Inline(Inline::Break {
                kind,
                props: props.clone(),
            }))?;
        }
        if let Some(f) = next {
            props = styles.run(f, raw);
            if let Some(d) = defaults {
                audit_run(f, raw, Location::Document, None, rec)?;
                props = props.minus(d);
            }
        }
    }
    if table_mark {
        emit(Event::Mark(revision))?;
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
