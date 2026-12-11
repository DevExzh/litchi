//! Presentation features whose semantics extend beyond the deck or ODF drawing model.

use super::*;
use crate::{Category, Location, Reason, Result, report::Recorder};
use std::collections::HashMap;

pub(super) fn deck(deck: &Deck, rec: &mut Recorder<'_>) -> Result<()> {
    let theme = |t: &Theme| {
        t.name.is_some()
            || t.major_latin.is_some()
            || t.minor_latin.is_some()
            || t.colors != ColorScheme::OFFICE
    };
    if theme(&deck.theme) || deck.masters.iter().any(|m| theme(&m.theme)) {
        rec.degraded(Category::Themes, Location::Document, Reason::Approximated)?;
    }
    if deck.first_slide_number > 1 {
        rec.dropped(
            Category::SlideShows,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    for (i, m) in deck.masters.iter().enumerate() {
        if [&m.title_style, &m.body_style, &m.other_style]
            .iter()
            .any(|s| !s.levels.is_empty())
        {
            rec.degraded(
                Category::MastersLayouts,
                Location::Master { index: i },
                Reason::Approximated,
            )?;
        }
        for (j, l) in m.layouts.iter().enumerate() {
            if l.shapes.iter().any(|s| {
                s.placeholder.is_some()
                    && (s.text.as_ref().is_some_and(|t| !t.is_empty())
                        || !matches!(s.fill, Fill::Inherit | Fill::None)
                        || !matches!(s.line, Line::Inherit | Line::None))
            }) {
                rec.degraded(
                    Category::MastersLayouts,
                    Location::Layout { index: j },
                    Reason::Approximated,
                )?;
            }
        }
    }
    Ok(())
}

pub(super) fn text(body: &TextBody, loc: Location, rec: &mut Recorder<'_>) -> Result<()> {
    if body.props.autofit.is_some() || body.props.vertical || body.props.warp.is_some() {
        rec.degraded(Category::ParagraphFormatting, loc, Reason::Approximated)?;
    }
    for p in &body.paragraphs {
        if p.props.align == Some(Align::Distributed)
            || p.props.level > 8
            || p.props.level > 0 && matches!(p.props.bullet, Bullet::Inherit | Bullet::None)
        {
            rec.degraded(Category::ParagraphFormatting, loc, Reason::Approximated)?;
        }
        for r in &p.runs {
            if r.props.symbol.is_some() || matches!(r.props.color, Some(Color::Scheme(..))) {
                rec.degraded(Category::CharacterFormatting, loc, Reason::Approximated)?;
            }
            if matches!(r.field, Some(FieldKind::DateTimeFormat(_))) {
                rec.degraded(Category::Fields, loc, Reason::Approximated)?;
            }
        }
    }
    Ok(())
}

type Words = HashMap<String, usize>;

pub(in crate::slide) struct SlideText {
    drawing: Words,
    notes: Words,
}

impl SlideText {
    pub(in crate::slide) fn capture(deck: &Deck) -> Vec<Self> {
        deck.slides.iter().map(Self::from_slide).collect()
    }

    fn from_slide(s: &Slide) -> Self {
        fn add_text(words: &mut Words, body: &TextBody) {
            for p in &body.paragraphs {
                let full;
                let text = if let [run] = p.runs.as_slice()
                    && !run.line_break
                {
                    run.text.as_str()
                } else {
                    full = p.text();
                    &full
                };
                for word in text.split_whitespace() {
                    if let Some(count) = words.get_mut(word) {
                        *count += 1;
                    } else {
                        words.insert(word.to_owned(), 1);
                    }
                }
            }
        }
        fn shapes(words: &mut Words, tree: &[Shape]) {
            for s in tree {
                if let Some(b) = &s.text {
                    add_text(words, b);
                }
                match &s.kind {
                    ShapeKind::Group { children, .. } => shapes(words, children),
                    ShapeKind::Table(t) => {
                        for (_, r) in &t.rows {
                            for c in r {
                                add_text(words, &c.text);
                            }
                        }
                    },
                    _ => {},
                }
            }
        }
        let mut drawing = Words::new();
        let mut notes = Words::new();
        shapes(&mut drawing, &s.shapes);
        if let Some(n) = &s.notes {
            add_text(&mut notes, n);
        }
        Self { drawing, notes }
    }

    pub(in crate::slide) fn compare(
        expected: &[Self],
        output: &Deck,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        if expected.len() != output.slides.len() {
            rec.degraded(
                Category::SlideShows,
                Location::Document,
                Reason::NotRepresentable,
            )?;
        }
        for (slide, (a, b)) in expected
            .iter()
            .zip(output.slides.iter().map(Self::from_slide))
            .enumerate()
        {
            for (source, target, cat) in [
                (&a.drawing, &b.drawing, Category::Text),
                (&a.notes, &b.notes, Category::SpeakerNotes),
            ] {
                if source
                    .iter()
                    .any(|(word, n)| target.get(word).unwrap_or(&0) < n)
                {
                    rec.degraded(cat, Location::Slide { slide }, Reason::NotRepresentable)?;
                }
            }
        }
        Ok(())
    }
}
