//! Lower native math through the same LaTeX representation as DOCX.
use super::{
    Budget, Category, Event, FileFormat, Inline, Location, Reason, Recorder, Result, RunProps,
    push_event,
};
use litchi_rtf::Package;
pub(super) use litchi_rtf::math::Story;

type Events = Vec<((usize, (usize, usize)), Event)>;

struct Entry {
    story: Story,
    index: usize,
    at: usize,
    before: usize,
    latex: Option<String>,
}

#[derive(Default)]
pub(super) struct Stories {
    cells: Vec<Entry>,
    notes: Vec<Entry>,
    headers: Vec<Entry>,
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
    rec: &Recorder<'_>,
    budget: &mut Budget,
) -> Result<Stories> {
    let limits = &rec.options().equation_limits;
    let mut stories = Stories::default();
    for i in 0..source.equation_count() {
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
            && let Ok(latex) = litchi_equation::omml_to_latex(&xml, limits)
            && !latex.is_empty()
        {
            if let Some((at, zone)) = body {
                push_event(
                    events,
                    ((at, order(zone)), Event::Inline(equation(latex))),
                    budget,
                )?;
            } else if let Some((story, at, before)) = other {
                let entries = stories.list(story);
                budget.reserve(entries, 1)?;
                budget.charge(latex.capacity())?;
                entries.push(Entry {
                    story,
                    at,
                    index: i,
                    before,
                    latex: Some(latex),
                });
            }
        } else {
            stories.count += 1;
            stories.first.get_or_insert(i);
        }
    }
    Ok(stories)
}

impl Stories {
    pub(super) fn has_cells(&self) -> bool {
        !self.cells.is_empty()
    }

    // A note can occur inside a cell. Keep each list in its own source order.
    fn list(&mut self, owner: Story) -> &mut Vec<Entry> {
        match owner {
            Story::Cell(..) => &mut self.cells,
            Story::Note(_) => &mut self.notes,
            Story::HeaderFooter(..) => &mut self.headers,
        }
    }

    pub(super) fn story(&mut self, owner: Story) -> Cursor<'_> {
        let entries = self.list(owner);
        let start = entries.partition_point(|e| e.story < owner);
        Cursor {
            entries: entries[start..].iter_mut().peekable(),
            owner,
        }
    }

    pub(super) fn finish(mut self, source: &Package, rec: &mut Recorder<'_>) -> Result<()> {
        for e in self.cells.into_iter().chain(self.notes).chain(self.headers) {
            if e.latex.is_some() {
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
    owner: Story,
}

impl Cursor<'_> {
    fn next(&mut self, n: usize) -> Option<(usize, Inline)> {
        let entry = self
            .entries
            .next_if(|e| e.story == self.owner && e.before == n)?;
        Some((entry.at, equation(entry.latex.take()?)))
    }

    pub(super) fn append(
        &mut self,
        n: usize,
        before_equation: usize,
        events: &mut Vec<(usize, Vec<Inline>)>,
        budget: &mut Budget,
    ) -> Result<()> {
        // Deleted runs consume no native story event. Their source order
        // still distinguishes equations at the same visible text offset.
        while self
            .entries
            .peek()
            .is_some_and(|e| e.index < before_equation)
            && let Some((at, item)) = self.next(n)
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
        events: &mut Vec<(usize, Event)>,
        budget: &mut Budget,
    ) -> Result<()> {
        while let Some((at, item)) = self.next(n) {
            budget.reserve(events, 1)?;
            events.push((at, Event::Inline(item)));
        }
        Ok(())
    }
}
