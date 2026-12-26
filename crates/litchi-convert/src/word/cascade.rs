//! The formatting in effect for a paragraph or run of the model: document
//! defaults, the style chain, then the direct properties.
//!
//! Targets that take every property on the paragraph or run itself (DOC and
//! RTF) write what this module resolves. A numbered paragraph also takes the
//! indents and tabs of its list level: they replace those of the styles below
//! the one that sets the numbering, and yield to that style's own indents and
//! to the paragraph's.

use super::model::{
    Defaults, Document, ListLevel, NumberingRef, ParaProps, RunProps, Style, StyleKind,
    TabAlignment,
};

/// Overlays `over` on `base`: every property `over` sets wins.
macro_rules! overlay {
    ($base:expr, $over:expr; $($field:ident),* $(,)?) => {
        $( if $over.$field.is_some() { $base.$field = $over.$field.clone(); } )*
    };
}

pub(super) fn overlay_run(base: &mut RunProps, over: &RunProps) {
    overlay!(base, over;
        bold, bold_cs, italic, italic_cs, underline, underline_color, strike, double_strike,
        caps, small_caps, hidden, outline, shadow, emboss, imprint, no_proof, vertical,
        position, size, size_cs, color, highlight, shading, border, spacing, kerning, scale,
        right_to_left, complex_script, emphasis, special_vanish, revision);
    overlay!(base.language, over.language; latin, east_asia, bidi);
    overlay!(base.fonts, over.fonts; hint);
    let fonts = &mut base.fonts;
    for (base, over) in [
        (&mut fonts.ascii, &over.fonts.ascii),
        (&mut fonts.high_ansi, &over.fonts.high_ansi),
        (&mut fonts.east_asia, &over.fonts.east_asia),
        (&mut fonts.complex_script, &over.fonts.complex_script),
    ] {
        // Reuses the memory of the name it replaces.
        if over.is_some() {
            base.clone_from(over);
        }
    }
}

pub(super) fn overlay_paragraph(base: &mut ParaProps, over: &ParaProps) {
    overlay!(base, over;
        alignment, indent_left, indent_right, indent_first_line, indent_left_chars,
        indent_right_chars, indent_first_line_chars, space_before, space_after,
        space_before_lines, space_after_lines, space_before_auto, space_after_auto,
        line_spacing, keep_next, keep_lines, page_break_before, widow_control,
        contextual_spacing, suppress_line_numbers, suppress_auto_hyphens, mirror_indents,
        bidi, kinsoku, word_wrap, overflow_punctuation, top_line_punctuation,
        auto_space_east_asian_latin, auto_space_east_asian_numbers, outline_level, shading,
        numbering);
    overlay!(base.borders, over.borders; top, left, bottom, right, between, bar);
    for tab in &over.tabs {
        base.tabs
            .retain(|existing| existing.position != tab.position);
        if tab.alignment != TabAlignment::Clear {
            base.tabs.push(*tab);
        }
    }
}

/// The style `index` and its parents, root first.
#[inline(never)]
pub(super) fn style_chain(styles: &[Style], mut index: Option<usize>) -> Vec<usize> {
    let mut chain = Vec::new();
    while let Some(current) = index.filter(|index| chain.len() < 64 && !chain.contains(index)) {
        let Some(style) = styles.get(current) else {
            break;
        };
        chain.push(current);
        index = style.based_on;
    }
    chain.reverse();
    chain
}

/// `props` with those of `base` that they do not set.
#[inline(never)]
pub(super) fn run_over(base: &RunProps, props: &RunProps) -> RunProps {
    let mut effective = base.clone();
    overlay_run(&mut effective, props);
    effective.style = props.style;
    effective
}

/// `props` with those of `base` that they do not set.
#[inline(never)]
pub(super) fn paragraph_over(base: &ParaProps, props: &ParaProps) -> ParaProps {
    let mut effective = base.clone();
    overlay_paragraph(&mut effective, props);
    effective.style = props.style;
    effective
}

/// Resolves the properties of the paragraphs and runs of one document.
pub(super) struct Cascade<'m> {
    model: &'m Document,
    default_paragraph: Option<usize>,
    // The same base applies to every run in a paragraph, and often to the
    // next paragraph too. Retain just one resolved chain per document.
    last: Option<Base>,
}

/// The formatting of a paragraph style over its chain and the defaults.
struct Base {
    style: usize,
    defaults: Defaults,
    /// The paragraph properties without the list level a style applies, for
    /// a paragraph that leaves that list. `None` if no style is numbered.
    unlisted: Option<ParaProps>,
}

/// Overlays the indents and tabs of a list level.
fn overlay_level(base: &mut ParaProps, level: &ParaProps) {
    let placement = ParaProps {
        indent_left: level.indent_left,
        indent_right: level.indent_right,
        indent_first_line: level.indent_first_line,
        indent_left_chars: level.indent_left_chars,
        indent_right_chars: level.indent_right_chars,
        indent_first_line_chars: level.indent_first_line_chars,
        tabs: level.tabs.clone(),
        ..ParaProps::default()
    };
    overlay_paragraph(base, &placement);
}

impl<'m> Cascade<'m> {
    pub(super) fn new(model: &'m Document) -> Self {
        Self {
            model,
            default_paragraph: model
                .styles
                .iter()
                .position(|style| style.kind == StyleKind::Paragraph && style.is_default),
            last: None,
        }
    }

    /// The list level `numbering` refers to.
    pub(super) fn level(&self, numbering: NumberingRef) -> Option<&'m ListLevel> {
        let lists = &self.model.numbering;
        let instance = lists.instances.get(numbering.instance?)?;
        let definition = lists.definitions.get(instance.definition)?;
        definition.levels.get(usize::from(numbering.level))
    }

    /// The numbering style `index` applies. A numbered style does not name
    /// its level: that is the one linked to the style.
    fn style_numbering(&self, index: usize) -> Option<NumberingRef> {
        let mut numbering = self.model.styles[index].paragraph.numbering?;
        let lists = &self.model.numbering;
        if let Some(definition) = numbering
            .instance
            .and_then(|instance| lists.instances.get(instance))
            .and_then(|instance| lists.definitions.get(instance.definition))
            && let Some(level) = definition
                .levels
                .iter()
                .position(|level| level.style == Some(index))
        {
            numbering.level = u8::try_from(level).unwrap_or(numbering.level);
        }
        Some(numbering)
    }

    fn resolve(&self, style: usize) -> Base {
        let mut defaults = self.model.defaults.clone();
        let mut unlisted: Option<ParaProps> = None;
        for index in style_chain(&self.model.styles, Some(style)) {
            let style = &self.model.styles[index];
            let numbering = self.style_numbering(index);
            if let Some(numbering) = numbering {
                if let Some(unlisted) = &unlisted {
                    defaults.paragraph.clone_from(unlisted);
                }
                unlisted.get_or_insert_with(|| defaults.paragraph.clone());
                if let Some(level) = self.level(numbering) {
                    overlay_level(&mut defaults.paragraph, &level.paragraph);
                }
            }
            overlay_paragraph(&mut defaults.paragraph, &style.paragraph);
            if numbering.is_some() {
                defaults.paragraph.numbering = numbering;
            }
            if let Some(unlisted) = &mut unlisted {
                overlay_paragraph(unlisted, &style.paragraph);
            }
            overlay_run(&mut defaults.run, &style.run);
        }
        Base {
            style,
            defaults,
            unlisted,
        }
    }

    /// The formatting under paragraph style `style` (or the default one).
    fn base(&mut self, style: Option<usize>) -> (&Defaults, Option<&ParaProps>) {
        let Some(index) = style.or(self.default_paragraph) else {
            return (&self.model.defaults, None);
        };
        if self.last.as_ref().is_none_or(|last| last.style != index) {
            self.last = Some(self.resolve(index));
        }
        let base = self.last.as_ref().expect("resolved paragraph style");
        (&base.defaults, base.unlisted.as_ref())
    }

    /// The paragraph properties in effect under direct properties `props`.
    pub(super) fn paragraph(&mut self, props: &ParaProps) -> ParaProps {
        let level = props.numbering.and_then(|numbering| self.level(numbering));
        let (defaults, unlisted) = self.base(props.style);
        let mut effective = unlisted
            .filter(|_| props.numbering.is_some())
            .unwrap_or(&defaults.paragraph)
            .clone();
        if let Some(level) = level {
            overlay_level(&mut effective, &level.paragraph);
        }
        overlay_paragraph(&mut effective, props);
        effective.style = props.style.or(self.default_paragraph);
        effective
    }

    /// The run properties in effect under direct properties `props` in a
    /// paragraph of `paragraph_style`.
    pub(super) fn run(&mut self, paragraph_style: Option<usize>, props: &RunProps) -> RunProps {
        let mut effective = self.base(paragraph_style).0.run.clone();
        for index in style_chain(&self.model.styles, props.style) {
            overlay_run(&mut effective, &self.model.styles[index].run);
        }
        overlay_run(&mut effective, props);
        effective.style = props.style;
        effective
    }

    /// `props` over the character style they name, without the paragraph's
    /// formatting.
    #[cfg(feature = "rtf")]
    pub(super) fn character<'p>(&self, props: &'p RunProps) -> std::borrow::Cow<'p, RunProps> {
        if props.style.is_none() {
            return std::borrow::Cow::Borrowed(props);
        }
        let mut styled = RunProps::default();
        for index in style_chain(&self.model.styles, props.style) {
            overlay_run(&mut styled, &self.model.styles[index].run);
        }
        overlay_run(&mut styled, props);
        styled.style = props.style;
        std::borrow::Cow::Owned(styled)
    }
}
