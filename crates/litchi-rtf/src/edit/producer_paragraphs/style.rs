//! Resolve declared properties independently, retaining formatting that
//! differs from the style being replaced.

use super::{Error, Package};
use crate::edit::{self, RunFormatPatch};
mod word;
use crate::style::Property as P;
use crate::types::{Formatting, Paragraph};
use litchi_core::Position;

static FIELDS: &[P] = &[
    P::Alignment,
    P::SpaceBefore,
    P::SpaceAfter,
    P::KeepTogether,
    P::KeepNext,
    P::PageBreakBefore,
    P::WidowControl,
    P::OutlineLevel,
    P::LeftIndent,
    P::RightIndent,
    P::FirstLineIndent,
    P::LineSpacing,
    P::LineMultiple,
    P::Direction,
    P::Shading,
    P::Borders,
    P::Tabs,
    P::AutoBefore,
    P::AutoAfter,
    P::Font,
    P::Size,
    P::Bold,
    P::Italic,
    P::Underline,
    P::Strike,
    P::DoubleStrike,
    P::Caps,
    P::SmallCaps,
    P::Hidden,
    P::Baseline,
    P::Expansion,
    P::Color,
    P::Outline,
    P::Shadow,
    P::Emboss,
    P::Imprint,
    P::Highlight,
    P::UnderlineColor,
    P::RunFill,
    P::RunDirection,
];

#[derive(Default, Clone, Copy)]
pub(in crate::edit) struct Characters {
    pub old: RunFormatPatch,
    pub new: RunFormatPatch,
}

fn inherit<T: PartialEq + Copy>(actual: &mut T, old: T, new: T) {
    if *actual == old {
        *actual = new;
    }
}

fn character(p: P, run: &mut RunFormatPatch, f: &Formatting) {
    match p {
        P::Outline => *run = run.with_outline(f.outline),
        P::Shadow => *run = run.with_shadow(f.shadow),
        P::Emboss => *run = run.with_emboss(f.emboss),
        P::Imprint => *run = run.with_imprint(f.imprint),
        P::Highlight => run.highlight = f.highlight_color.and_then(edit::slot),
        P::UnderlineColor => run.underline_color = f.underline_color.and_then(edit::slot),
        P::RunFill => {
            run.fill = f
                .character_shading
                .and_then(|s| s.background_color)
                .and_then(edit::slot)
        },
        P::RunDirection => {
            if let Some(d) = f.direction {
                *run = run.with_rtl(d == crate::TextDirection::RightToLeft);
            }
        },
        P::NoProof => *run = run.with_no_proof(f.no_proof),
        P::Font => run.font = edit::slot(f.font_ref),
        P::Color => run.color = edit::slot(f.color_ref),
        P::Size => run.size = Some(f.font_size),
        P::Underline => run.underline = Some(f.underline),
        P::Bold => *run = run.with_bold(f.bold),
        P::Italic => *run = run.with_italic(f.italic),
        P::Strike => *run = run.with_strike(f.strike),
        P::DoubleStrike => *run = run.with_double_strike(f.double_strike),
        P::Caps => *run = run.with_all_caps(f.all_caps),
        P::SmallCaps => *run = run.with_small_caps(f.smallcaps),
        P::Hidden => *run = run.with_hidden(f.hidden),
        P::Baseline => {
            *run = run.with_script(edit::Script::from_baseline(edit::effective_baseline(f)))
        },
        P::Expansion => *run = run.with_expansion(f.character_positioning.expansion),
        _ => {},
    }
}

fn position(source: &Package, id: u16) -> Option<Position> {
    source
        .styles()
        .iter()
        .position(|s| s.id == id && s.is_paragraph_style())
        .map(Position::new)
}

#[inline(never)]
fn lookup(source: &Package, at: Option<Position>, key: P) -> Option<&crate::style::Style<'_>> {
    source.style_property_source(at?, key)
}

#[inline(never)]
pub(super) fn apply(
    source: &Package,
    id: u16,
    p: &mut Paragraph,
    existing: Option<crate::text::Paragraph<'_>>,
) -> Result<Characters, Error> {
    let previous = position(source, p.paragraph_style.unwrap_or(0));
    let next =
        position(source, id).ok_or(Error::unsupported_source("unknown RTF paragraph style"))?;
    let mut runs = word::apply(source, previous, next, p, existing)?;
    let default = edit::paragraph_format::default_paragraph(source);
    let plain = Formatting::default();
    let mut old_line = default.spacing;
    let mut new_line = default.spacing;
    for &key in FIELDS {
        let before = lookup(source, previous, key);
        let after = lookup(source, Some(next), key);
        if before.is_none() && after.is_none() {
            continue;
        }
        let a = before
            .and_then(|s| s.paragraph.as_ref())
            .unwrap_or(&default);
        let b = after.and_then(|s| s.paragraph.as_ref()).unwrap_or(&default);
        match key {
            P::Alignment => inherit(&mut p.alignment, a.alignment, b.alignment),
            P::SpaceBefore => inherit(&mut p.spacing.before, a.spacing.before, b.spacing.before),
            P::SpaceAfter => inherit(&mut p.spacing.after, a.spacing.after, b.spacing.after),
            P::KeepTogether => inherit(&mut p.keep_together, a.keep_together, b.keep_together),
            P::KeepNext => inherit(&mut p.keep_next, a.keep_next, b.keep_next),
            P::PageBreakBefore => inherit(
                &mut p.page_break_before,
                a.page_break_before,
                b.page_break_before,
            ),
            P::WidowControl => inherit(&mut p.widow_control, a.widow_control, b.widow_control),
            P::OutlineLevel => {
                if p.outline_level.unwrap_or(9) == a.outline_level.unwrap_or(9) {
                    p.outline_level = b.outline_level;
                }
            },
            // Word often repeats the physical indent as a logical one
            // even if the stylesheet only implies it. Compare effective
            // values and replace both controls together.
            P::LeftIndent => {
                if p.indentation.left == a.indentation.left
                    && p.logical_indentation.start.unwrap_or(p.indentation.left)
                        == a.logical_indentation.start.unwrap_or(a.indentation.left)
                {
                    p.indentation.left = b.indentation.left;
                    p.logical_indentation.start = b.logical_indentation.start;
                }
            },
            P::RightIndent => {
                if p.indentation.right == a.indentation.right
                    && p.logical_indentation.end.unwrap_or(p.indentation.right)
                        == a.logical_indentation.end.unwrap_or(a.indentation.right)
                {
                    p.indentation.right = b.indentation.right;
                    p.logical_indentation.end = b.logical_indentation.end;
                }
            },
            P::FirstLineIndent => inherit(
                &mut p.indentation.first_line,
                a.indentation.first_line,
                b.indentation.first_line,
            ),
            P::LineSpacing => {
                old_line.line = a.spacing.line;
                new_line.line = b.spacing.line;
            },
            P::LineMultiple => {
                old_line.line_multiple = a.spacing.line_multiple;
                new_line.line_multiple = b.spacing.line_multiple;
            },
            P::Direction => inherit(&mut p.direction, a.direction, b.direction),
            P::Shading => {
                inherit(
                    &mut p.shading.background_color,
                    a.shading.background_color,
                    b.shading.background_color,
                );
                inherit(
                    &mut p.shading.foreground_color,
                    a.shading.foreground_color,
                    b.shading.foreground_color,
                );
                if p.shading.amount == a.shading.amount && p.shading.pattern == a.shading.pattern {
                    p.shading.amount = b.shading.amount;
                    p.shading.pattern = b.shading.pattern;
                }
            },
            P::Borders => {
                for ((v, old), new) in super::controls::sides_mut(p)
                    .into_iter()
                    .zip(super::controls::sides(a))
                    .zip(super::controls::sides(b))
                {
                    inherit(v, *old, *new);
                }
            },
            P::Tabs => inherit(&mut p.tab_stops, a.tab_stops, b.tab_stops),
            P::AutoBefore => inherit(
                &mut p.spacing_policy.automatic_before,
                a.spacing_policy.automatic_before,
                b.spacing_policy.automatic_before,
            ),
            P::AutoAfter => inherit(
                &mut p.spacing_policy.automatic_after,
                a.spacing_policy.automatic_after,
                b.spacing_policy.automatic_after,
            ),
            _ => {
                character(key, &mut runs.old, before.map_or(&plain, |s| &s.formatting));
                character(key, &mut runs.new, after.map_or(&plain, |s| &s.formatting));
            },
        }
    }
    runs.new
        .scripts
        .reset_omissions(runs.old.scripts, source, runs.new.font, runs.new.size);
    // Unstyled text can carry the default document languages.
    runs.old.scripts.inherit(
        edit::scripts::Scripts::capture(&edit::run_format::plain(source)),
        u64::MAX,
    );
    // Writer inherits a parent's outline level even after \pard. Spell
    // out body text when applying a complete style such as TOC Heading
    // based on Heading 1, or Writer adds it to the document outline.
    if p.outline_level.is_none()
        && source
            .model()
            .style_declarations
            .get(next.get())
            .is_some_and(|d| d.complete)
        && let Some(parent) = source.styles().get(next.get()).and_then(|s| s.based_on)
        && let Some(base) = lookup(source, position(source, parent), P::OutlineLevel)
        && base
            .paragraph
            .as_ref()
            .and_then(|p| p.outline_level)
            .is_some_and(|level| level < 9)
    {
        p.outline_level = Some(9);
    }
    // A direct height and its units must survive together.
    if (p.spacing.line, p.spacing.line_multiple) == (old_line.line, old_line.line_multiple) {
        p.spacing.line = new_line.line;
        p.spacing.line_multiple = new_line.line_multiple;
    }
    Ok(runs)
}

impl Characters {
    pub(super) fn for_text(self, raw: &Formatting) -> RunFormatPatch {
        self.new.restyle(self.old, raw)
    }
}

impl RunFormatPatch {
    /// Apply an additive character style and its declared formatting.
    /// Word expects the effective controls alongside the style number.
    /// An empty name removes the character style.
    ///
    /// # Errors
    /// Refuses a missing or ambiguous character style.
    pub fn character_style(source: &Package, name: &str) -> Result<Self, Error> {
        if name.is_empty() {
            let mut run = Self::new();
            run.style = edit::slot(0);
            return Ok(run);
        }
        let invalid = || Error::unsupported_source("choose a unique RTF character style by name");
        let mut matches = source
            .styles()
            .iter()
            .enumerate()
            .filter(|(_, s)| s.is_character_style() && s.name.eq_ignore_ascii_case(name));
        let (_, style) = matches.next().ok_or_else(invalid)?;
        if matches.next().is_some() {
            return Err(invalid());
        }
        let mut run = Self::new();
        run.style = Some(edit::slot(style.id).ok_or_else(invalid)?);
        Ok(run)
    }

    pub(in crate::edit) fn style_defaults(self, source: &Package) -> Self {
        let Some(id) = self.style else {
            return self;
        };
        let Some(index) = source
            .styles()
            .iter()
            .position(|s| s.is_character_style() && s.id == id.get() - 1)
        else {
            return self;
        };
        let index = Position::new(index);
        let mut run = Self::new();
        for key in FIELDS
            .iter()
            .copied()
            .skip_while(|&k| k != P::Font)
            .chain([P::NoProof])
        {
            if let Some(style) = source.style_property_source(index, key) {
                character(key, &mut run, &style.formatting);
            }
        }
        for &key in &edit::scripts::FIELDS {
            if let Some(s) = source.style_property_source(index, key) {
                run.scripts
                    .inherit(edit::scripts::Scripts::capture(&s.formatting), key.bit());
            }
        }
        let associated = |key| {
            source
                .style_property_source(index, key)
                .and_then(|s| source.body().style_format(s).script_value(key))
                .map(|n| n != 0)
        };
        self.over(run.with_associated(associated(P::ComplexBold), associated(P::ComplexItalic)))
    }
}
