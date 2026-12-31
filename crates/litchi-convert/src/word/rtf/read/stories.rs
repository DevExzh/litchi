//! Interleave pictures and equations at their original story offsets.
use super::{
    Budget, Category, Event, FileFormat, Inline, Location, Reason, Recorder, Result, RunProps,
    push_event,
};
use super::{ImageData, picture};
use crate::report::ShapeContainer;
pub(super) use litchi_rtf::math::Story;
use litchi_rtf::{Package, picture::Owner};

type Events = Vec<((usize, (usize, usize)), Event)>;

enum Content {
    Equation(String),
    Picture(picture::Image),
}

struct Entry {
    story: Owner,
    // Index in the source list for this kind of item.
    index: usize,
    at: usize,
    before: usize,
    content: Option<Content>,
}

#[derive(Default)]
pub(super) struct Stories {
    cells: Vec<Entry>,
    notes: Vec<Entry>,
    headers: Vec<Entry>,
    boxes: Vec<Entry>,
    comments: Vec<Entry>,
    count: usize,
    first: Option<usize>,
}

fn equation(latex: String) -> Inline {
    Inline::Equation {
        latex,
        props: RunProps::default(),
    }
}

pub(super) fn collect(
    source: &Package,
    target: FileFormat,
    events: &mut Events,
    order: &dyn Fn(usize) -> (usize, usize),
    images: &mut Vec<ImageData>,
    rec: &mut Recorder<'_>,
    budget: &mut Budget,
) -> Result<Stories> {
    let limits = rec.options().equation_limits;
    let mut stories = Stories::default();
    if source.story_pictures_truncated() {
        omitted(
            rec,
            "The RTF picture limit prevented conversion of further pictures.",
        )?;
    }
    let mut pictures = source.story_pictures().iter().enumerate().peekable();
    for i in 0..=source.equation_count() {
        while let Some((index, item)) = pictures.next_if(|(_, p)| p.equations <= i) {
            if item.owner == Owner::TextBox(None) {
                omitted(
                    rec,
                    "A picture was left out because its text box is outside the body or inside another object.",
                )?;
                continue;
            }
            let Some(pic) = &item.picture else {
                omitted(rec, "An unreadable inline picture was left out.")?;
                continue;
            };
            if target == FileFormat::Odt
                && let Owner::Comment(index) = item.owner
            {
                rec.degraded(
                    Category::Images,
                    Location::Note {
                        story: crate::report::Story::Comment,
                        index,
                    },
                    Reason::StoryPicture {
                        message: "Word may discard the picture in this ODT comment when saving.",
                    },
                )?;
            }
            // The binary writer has text-only runs for notes and comments.
            if target == FileFormat::Doc {
                let message = match item.owner {
                    Owner::Text(Story::Note(i)) => source.notes().get(i).map(|note| {
                        if note.is_footnote {
                            "The DOC writer left out a picture in a footnote. It can only write text in notes."
                        } else {
                            "The DOC writer left out a picture in an endnote. It can only write text in notes."
                        }
                    }),
                    Owner::Comment(_) => Some(
                        "The DOC writer left out a picture in a comment. It can only write text in comments.",
                    ),
                    _ => None,
                };
                if let Some(message) = message {
                    omitted(rec, message)?;
                    continue;
                }
            }
            let entries = stories.list(item.owner);
            budget.reserve(entries, 1)?;
            entries.push(Entry {
                story: item.owner,
                index,
                at: item.position,
                before: item.before,
                content: Some(Content::Picture(picture::collect(
                    pic, images, rec, budget,
                )?)),
            });
        }
        if i == source.equation_count() {
            break;
        }
        let body = source.equation_body_anchor(i);
        // The DOC writer inserts MTEF objects only in main paragraphs.
        // Include all other locations in the single omission warning.
        let other = if target == FileFormat::Doc {
            None
        } else {
            source.equation_story_anchor(i)
        };
        if (body.is_some() || other.is_some())
            && let Some(xml) = source.equation_omml(i, limits.max_input_bytes())
            && let Ok(latex) = litchi_equation::omml_to_latex(&xml, &limits)
            && !latex.is_empty()
        {
            if let Some((at, zone)) = body {
                push_event(
                    events,
                    ((at, order(zone)), Event::Inline(equation(latex))),
                    budget,
                )?;
            } else if let Some((story, at, before)) = other {
                let story = Owner::Text(story);
                let entries = stories.list(story);
                budget.reserve(entries, 1)?;
                budget.charge(latex.capacity())?;
                entries.push(Entry {
                    story,
                    at,
                    index: i,
                    before,
                    content: Some(Content::Equation(latex)),
                });
            }
        } else {
            stories.count += 1;
            stories.first.get_or_insert(i);
        }
    }
    Ok(stories)
}

fn omitted(rec: &mut Recorder<'_>, message: &'static str) -> Result<()> {
    rec.dropped(
        Category::Images,
        Location::Document,
        Reason::StoryPicture { message },
    )
}

impl Stories {
    pub(super) fn has_cells(&self) -> bool {
        !self.cells.is_empty()
    }

    // A note can occur inside a cell. Keep each list in its own source order.
    fn list(&mut self, owner: Owner) -> &mut Vec<Entry> {
        match owner {
            Owner::Text(Story::Cell(..)) => &mut self.cells,
            Owner::Text(Story::Note(_)) => &mut self.notes,
            Owner::Text(Story::HeaderFooter(..)) => &mut self.headers,
            Owner::TextBox(_) => &mut self.boxes,
            Owner::Comment(_) => &mut self.comments,
        }
    }

    pub(super) fn story(&mut self, owner: Owner) -> Cursor<'_> {
        let entries = self.list(owner);
        let start = entries.partition_point(|e| e.story < owner);
        Cursor {
            entries: entries[start..].iter_mut().peekable(),
            owner,
        }
    }

    pub(super) fn finish(mut self, source: &Package, rec: &mut Recorder<'_>) -> Result<()> {
        for e in self
            .cells
            .into_iter()
            .chain(self.notes)
            .chain(self.headers)
            .chain(self.boxes)
            .chain(self.comments)
        {
            if matches!(e.content, Some(Content::Picture(_))) {
                omitted(
                    rec,
                    "An inline picture was left out because its story could not be converted.",
                )?;
            } else if e.content.is_some() {
                self.count += 1;
                self.first = Some(self.first.map_or(e.index, |first| first.min(e.index)));
            }
        }
        if let Some(first) = self.first.and_then(|i| source.raw().equation_location(i)) {
            rec.dropped(
                Category::Equations,
                Location::Document,
                Reason::OmittedEquations {
                    count: self.count,
                    first,
                },
            )?;
        }
        Ok(())
    }
}

pub(super) struct Cursor<'a> {
    entries: std::iter::Peekable<std::slice::IterMut<'a, Entry>>,
    owner: Owner,
}

impl Cursor<'_> {
    fn next(&mut self, n: usize) -> Option<(usize, Inline)> {
        let entry = self
            .entries
            .next_if(|e| e.story == self.owner && e.before == n)?;
        let item = match entry.content.take()? {
            Content::Equation(latex) => equation(latex),
            Content::Picture(p) => p.inline(),
        };
        Some((entry.at, item))
    }

    pub(super) fn has_items(&mut self) -> bool {
        self.entries.peek().is_some_and(|e| e.story == self.owner)
    }

    pub(super) fn text_box(
        &mut self,
        text: &str,
        key: (usize, (usize, usize)),
        events: &mut Events,
        rec: &mut Recorder<'_>,
        budget: &mut Budget,
    ) -> Result<()> {
        // The composition text box carries plain text only. Keep its contents
        // together at the shape anchor, including picture-only boxes.
        let Owner::TextBox(Some(index)) = self.owner else {
            return Ok(());
        };
        rec.degraded(
            Category::Images,
            Location::Shape {
                container: ShapeContainer::Document,
                index,
            },
            Reason::StoryPicture {
                message: "A text box was flattened into the body to keep its pictures in order.",
            },
        )?;
        let mut content = Vec::new();
        let mut cursor = 0;
        while let Some((at, picture)) = self.next(0) {
            if let Some(part) = text.get(cursor..at) {
                super::text_items(&mut content, part, &RunProps::default(), budget)?;
                cursor = at;
            }
            budget.push_inline(&mut content, picture)?;
        }
        super::text_items(&mut content, &text[cursor..], &RunProps::default(), budget)?;
        budget.reserve(events, content.len())?;
        for inline in content {
            events.push((key, Event::Inline(inline)));
        }
        Ok(())
    }

    pub(super) fn append(
        &mut self,
        n: usize,
        deletion: Option<&litchi_rtf::review::DeletedRun>,
        events: &mut Vec<(usize, Vec<Inline>)>,
        budget: &mut Budget,
    ) -> Result<()> {
        // A deletion consumes no visible character or field event. Use the
        // source counters to distinguish items at the same text offset.
        while deletion.is_none_or(|run| {
            self.entries.peek().is_some_and(|e| match e.content {
                Some(Content::Picture(_)) => e.index < run.preceding_pictures,
                _ => e.index < run.preceding_equations,
            })
        }) && let Some((at, item)) = self.next(n)
        {
            budget.reserve(events, 1)?;
            budget.charge(size_of::<Inline>())?;
            events.push((at, vec![item]));
        }
        Ok(())
    }

    pub(super) fn cell(
        &mut self,
        n: usize,
        equations: usize,
        events: &mut Vec<(usize, Event)>,
        budget: &mut Budget,
    ) -> Result<()> {
        while self.entries.peek().is_some_and(|e| e.index < equations)
            && let Some((at, item)) = self.next(n)
        {
            budget.reserve(events, 1)?;
            events.push((at, Event::Inline(item)));
        }
        Ok(())
    }
}
