//! Presentation features whose semantics extend beyond the deck or ODF drawing model.

use super::*;
use crate::{Category, Location, Reason, Result, report::Recorder};
use litchi_odf_common::namespace::*;
use roxmltree::{Document, Node};
use std::collections::{HashMap, HashSet};

/// The names of the styles the document's pages, masters and shapes use,
/// with the styles they inherit from. Styles nothing uses lose nothing.
fn used_styles<'a>(docs: &[&'a Document<'a>]) -> HashSet<&'a str> {
    let in_style = |n: &Node<'_, '_>| {
        n.ancestors().any(|a| {
            a.has_tag_name((STYLENS, "style"))
                || a.has_tag_name((STYLENS, "default-style"))
                || a.has_tag_name((TEXTNS, "list-style"))
        })
    };
    let mut parents = HashMap::new();
    let mut used = HashSet::new();
    for doc in docs {
        for n in doc.descendants().filter(Node::is_element) {
            if n.has_tag_name((STYLENS, "style"))
                && let (Some(name), Some(parent)) = (
                    n.attribute((STYLENS, "name")),
                    n.attribute((STYLENS, "parent-style-name")),
                )
            {
                parents.insert(name, parent);
            }
            if in_style(&n) {
                continue;
            }
            used.extend(
                n.attributes()
                    .filter(|a| a.name().ends_with("style-name"))
                    .map(|a| a.value()),
            );
        }
    }
    let mut pending: Vec<_> = used.iter().copied().collect();
    while let Some(name) = pending.pop() {
        if let Some(&parent) = parents.get(name)
            && used.insert(parent)
        {
            pending.push(parent);
        }
    }
    used
}

/// Whether a style property the converter does not read leaves the drawing
/// unchanged: a value meaning "off", a script variant matching its Western
/// value, or a font matching hint.
fn lossless(n: Node<'_, '_>, name: &str, value: &str) -> bool {
    if matches!(
        value,
        "none"
            | "normal"
            | "false"
            | "0"
            | "0cm"
            | "0in"
            | "0pt"
            | "0%"
            | "100%"
            | "transparent"
            | "hidden"
            | "font-color"
    ) {
        return true;
    }
    if let Some(western) = name
        .strip_suffix("-asian")
        .or_else(|| name.strip_suffix("-complex"))
    {
        let same = |w: &str| n.attributes().any(|a| a.name() == w && a.value() == value);
        if same(western) || western.starts_with("font-family-generic") || western == "font-pitch" {
            return true;
        }
    }
    matches!(
        (name, value),
        (
            "font-family-generic"
                | "font-pitch"
                | "letter-kerning"
                | "use-window-font-color"
                | "auto-grow-height"
                | "min-height",
            _
        ) | ("textarea-horizontal-align", "justify")
            | ("background-visible", "true")
            | ("background-size", "full")
    ) || (name.starts_with("shadow-")
        && n.attributes()
            .all(|a| a.name() != "shadow" || a.value() == "hidden"))
        || (name.starts_with("marker-")
            && !n
                .attributes()
                .any(|a| matches!(a.name(), "marker-start" | "marker-end")))
}

pub(super) fn input(docs: &[&Document<'_>], rec: &mut Recorder<'_>) -> Result<()> {
    let used = used_styles(docs);
    for n in docs
        .iter()
        .flat_map(|d| d.descendants())
        .filter(Node::is_element)
    {
        let ns = n.tag_name().namespace();
        let tag = n.tag_name().name();
        let cat = match (ns, tag) {
            (Some(PRESENTATIONNS), "animations" | "show-shape" | "hide-shape" | "play") => {
                Category::Animations
            },
            (Some(PRESENTATIONNS), "event-listener" | "sound") => Category::Actions,
            (Some(OFFICENS), "forms") => Category::Controls,
            (Some(OFFICENS), "scripts") if n.children().any(|c| c.is_element()) => Category::Macros,
            (Some(OFFICENS), "annotation")
                if n.parent().is_none_or(|p| !p.has_tag_name((DRAWNS, "page"))) =>
            {
                Category::Comments
            },
            (Some(OFFICENS), "annotation-end") => Category::Comments,
            (Some(DRAWNS), "plugin" | "floating-frame" | "applet") => Category::Media,
            (Some(TEXTNS), "ruby" | "meta" | "bookmark" | "bookmark-start" | "bookmark-end") => {
                Category::Text
            },
            (Some(ANIMNS), "iterate") => Category::Animations,
            (
                Some(STYLENS),
                "graphic-properties"
                | "drawing-page-properties"
                | "text-properties"
                | "paragraph-properties"
                | "table-cell-properties",
            ) => {
                let known = match tag {
                    "graphic-properties" => &[
                        "fill",
                        "fill-color",
                        "fill-gradient-name",
                        "fill-image-name",
                        "opacity",
                        "stroke",
                        "stroke-color",
                        "stroke-width",
                        "padding",
                        "padding-left",
                        "padding-right",
                        "padding-top",
                        "padding-bottom",
                        "textarea-vertical-align",
                        "wrap-option",
                        "repeat",
                    ][..],
                    "drawing-page-properties" => &[
                        "fill",
                        "fill-color",
                        "fill-gradient-name",
                        "fill-image-name",
                        "repeat",
                        "opacity",
                        "background-objects-visible",
                        "visibility",
                        "display-page-number",
                        "display-header",
                        "display-footer",
                        "display-date-time",
                        "transition-type",
                        "transition-speed",
                        "transition-style",
                        "duration",
                        "type",
                        "subtype",
                    ][..],
                    "text-properties" => &[
                        "font-weight",
                        "font-style",
                        "font-size",
                        "font-family",
                        "font-name",
                        "color",
                        "text-line-through-style",
                        "text-underline-style",
                        "font-family-asian",
                        "font-family-complex",
                        "text-position",
                    ][..],
                    "paragraph-properties" => &[
                        "text-align",
                        "margin-left",
                        "margin-top",
                        "margin-bottom",
                        "text-indent",
                        "line-height",
                        "writing-mode",
                    ][..],
                    _ => &[
                        "background-color",
                        "border",
                        "border-left",
                        "border-right",
                        "border-top",
                        "border-bottom",
                    ][..],
                };
                let style = n.parent().filter(|p| p.has_tag_name((STYLENS, "style")));
                if style
                    .and_then(|p| p.attribute((STYLENS, "name")))
                    .is_none_or(|name| !used.contains(name))
                    || n.attributes()
                        .all(|a| known.contains(&a.name()) || lossless(n, a.name(), a.value()))
                {
                    continue;
                }
                match tag {
                    "text-properties" => Category::CharacterFormatting,
                    "paragraph-properties" => Category::ParagraphFormatting,
                    "table-cell-properties" => Category::Tables,
                    "drawing-page-properties" => Category::Backgrounds,
                    _ => Category::Shapes,
                }
            },
            _ => continue,
        };
        rec.degraded(cat, Location::Document, Reason::NotYetSupported)?;
    }
    Ok(())
}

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
        fn add_text(words: &mut Words, body: &TextBody) {
            for p in &body.paragraphs {
                for word in p.text().split_whitespace() {
                    *words.entry(word.to_owned()).or_default() += 1;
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
        deck.slides
            .iter()
            .map(|s| {
                let mut drawing = Words::new();
                let mut notes = Words::new();
                shapes(&mut drawing, &s.shapes);
                if let Some(n) = &s.notes {
                    add_text(&mut notes, n);
                }
                Self { drawing, notes }
            })
            .collect()
    }

    pub(in crate::slide) fn compare(
        expected: &[Self],
        output: &Deck,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let actual = Self::capture(output);
        if expected.len() != actual.len() {
            rec.degraded(
                Category::SlideShows,
                Location::Document,
                Reason::NotRepresentable,
            )?;
        }
        for (slide, (a, b)) in expected.iter().zip(&actual).enumerate() {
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
