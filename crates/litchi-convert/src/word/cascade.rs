//! The formatting in effect for a paragraph or run of the model: document
//! defaults, the style chain, then the direct properties.
//!
//! Targets that take every property on the paragraph or run itself (DOC and
//! RTF) write what this module resolves.

use super::model::{Defaults, Document, ParaProps, RunProps, StyleKind, TabAlignment};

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
    overlay!(base.fonts, over.fonts; ascii, high_ansi, east_asia, complex_script, hint);
    overlay!(base.language, over.language; latin, east_asia, bidi);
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

/// Resolves the properties of the paragraphs and runs of one document.
pub(super) struct Cascade<'m> {
    model: &'m Document,
    default_paragraph: Option<usize>,
    // The same base applies to every run in a paragraph, and often to the
    // next paragraph too. Retain just one resolved chain per document.
    last: Option<(usize, Defaults)>,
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

    /// The style chain of `index`, root first.
    fn chain(&self, index: Option<usize>) -> Vec<usize> {
        let mut chain = Vec::new();
        let mut current = index;
        while let Some(style) = current {
            if chain.contains(&style) || chain.len() > 64 {
                break;
            }
            chain.push(style);
            current = self
                .model
                .styles
                .get(style)
                .and_then(|style| style.based_on);
        }
        chain.reverse();
        chain
    }

    /// Defaults and the chain of paragraph style `style` (or the default one).
    fn base(&mut self, style: Option<usize>) -> &Defaults {
        let Some(index) = style.or(self.default_paragraph) else {
            return &self.model.defaults;
        };
        if self.last.as_ref().is_none_or(|(last, _)| *last != index) {
            let mut defaults = self.model.defaults.clone();
            for base in self.chain(Some(index)) {
                let style = &self.model.styles[base];
                overlay_paragraph(&mut defaults.paragraph, &style.paragraph);
                overlay_run(&mut defaults.run, &style.run);
            }
            self.last = Some((index, defaults));
        }
        &self.last.as_ref().expect("resolved paragraph style").1
    }

    /// The paragraph properties in effect under direct properties `props`.
    pub(super) fn paragraph(&mut self, props: &ParaProps) -> ParaProps {
        let mut effective = self.base(props.style).paragraph.clone();
        overlay_paragraph(&mut effective, props);
        effective.style = props.style.or(self.default_paragraph);
        effective
    }

    /// The run properties in effect under direct properties `props` in a
    /// paragraph of `paragraph_style`.
    pub(super) fn run(&mut self, paragraph_style: Option<usize>, props: &RunProps) -> RunProps {
        let mut effective = self.base(paragraph_style).run.clone();
        for index in self.chain(props.style) {
            overlay_run(&mut effective, &self.model.styles[index].run);
        }
        overlay_run(&mut effective, props);
        effective.style = props.style;
        effective
    }
}
