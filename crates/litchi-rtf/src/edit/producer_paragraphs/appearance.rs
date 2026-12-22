//! Scope paragraph changes to the text and its mark. Adjacent paragraphs
//! still inherit the original controls outside the new group.

use super::{Bump, ControlWord, Error, Lexer, Package, Slot, Token, paragraph_ranges, verify};
use crate::edit::{
    self, BoundedVec, Commit, Edit, ParagraphLayout, ParagraphLayoutPatch, RunFormatPatch,
};
use crate::types::Paragraph;
use crate::write::Writer;
use litchi_core::Position;
use std::ops::Range;

/// Interpretation of the RTF line spacing magnitude.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum LineRule {
    /// Exact height in twips.
    Exact,
    /// Minimum height in twips.
    AtLeast,
    /// Multiples of a line, in 240ths.
    Multiple,
}

/// Paragraph properties applied after resolving a stylesheet entry.
#[derive(Default)]
pub struct ParagraphAppearance {
    /// Local style id. An inner None detaches the style while retaining direct formatting.
    pub style: Option<Option<u16>>,
    /// Explicit alignment override.
    pub alignment: Option<crate::Alignment>,
    /// Explicit spacing, indent and pagination overrides.
    pub layout: ParagraphLayoutPatch,
    /// Complete replacement of direct paragraph shading.
    pub shading: Option<crate::Shading>,
    /// Set or clear the background without changing a pattern.
    pub fill: Option<Option<u16>>,
    /// Border overrides in top, left, bottom, right, between and bar order.
    pub borders: [Option<crate::Border>; 6],
    /// Custom tab stops, in declaration order.
    pub tabs: Option<Box<crate::TabStops>>,
    /// Set or clear paragraph direction.
    pub direction: Option<Option<crate::TextDirection>>,
    /// Line magnitude and whether it is in 240ths of a line. Zero clears it.
    pub line: Option<(i32, bool)>,
    /// Interpretation of the magnitude, preserving it when supplied alone.
    pub rule: Option<LineRule>,
}

// RTF 1.9.1, Style Sheet. Style properties must accompany the handle.
// Declaration provenance distinguishes explicit resets from inherited values.
fn resolve(
    source: &Package,
    id: u16,
    previous: Option<u16>,
) -> Result<(Paragraph, RunFormatPatch), Error> {
    use crate::style::Property as P;
    let (index, style) = source
        .styles()
        .iter()
        .enumerate()
        .find(|(_, s)| s.is_paragraph_style() && s.id == id)
        .ok_or(Error::unsupported_source("unknown RTF paragraph style"))?;
    let mut paragraph = style.paragraph.unwrap_or_default();
    let mut run = RunFormatPatch::new();
    let declaration = |property| source.style_property_source(Position::new(index), property);
    paragraph.widow_control = source.model().document_widow_control;
    macro_rules! inherit {
        ($($property:ident => $($field:ident).+),+ $(,)?) => {
            $(if let Some(p) = declaration(P::$property).and_then(|s| s.paragraph.as_ref()) {
                paragraph.$($field).+ = p.$($field).+;
            })+
        }
    }
    inherit!(
        Alignment => alignment,
        SpaceBefore => spacing.before,
        SpaceAfter => spacing.after,
        KeepTogether => keep_together,
        KeepNext => keep_next,
        PageBreakBefore => page_break_before,
        WidowControl => widow_control,
        OutlineLevel => outline_level,
        LeftIndent => indentation.left,
        RightIndent => indentation.right,
        FirstLineIndent => indentation.first_line,
        LineSpacing => spacing.line,
        LineMultiple => spacing.line_multiple,
        Direction => direction,
        Shading => shading,
        Borders => borders,
        Tabs => tab_stops,
        AutoBefore => spacing_policy.automatic_before,
        AutoAfter => spacing_policy.automatic_after,
    );
    // A previous style may have left explicit run words such as bold and
    // size. Reset just those properties the replacement no longer supplies.
    let previous = previous.and_then(|id| {
        source
            .styles()
            .iter()
            .position(|s| s.is_paragraph_style() && s.id == id)
    });
    let default = crate::types::Formatting::default();
    let character = |property| {
        declaration(property).map(|s| &s.formatting).or_else(|| {
            source
                .style_property_source(Position::new(previous?), property)
                .map(|_| &default)
        })
    };
    macro_rules! apply_character {
        ($($property:ident => $setter:ident($field:ident)),+ $(,)?) => {
            $(if let Some(s) = character(P::$property) {
                run = run.$setter(s.$field);
            })+
        }
    }
    apply_character!(
        Bold => with_bold(bold),
        Italic => with_italic(italic),
        Underline => with_underline(underline),
        Size => with_size(font_size),
        Strike => with_strike(strike),
        DoubleStrike => with_double_strike(double_strike),
        Caps => with_all_caps(all_caps),
        SmallCaps => with_small_caps(smallcaps),
        Hidden => with_hidden(hidden),
    );
    if let Some(s) = character(P::Font) {
        run.font = edit::slot(s.font_ref);
    }
    if let Some(s) = character(P::Color) {
        run.color = edit::slot(s.color_ref);
    }
    if let Some(s) = character(P::Baseline) {
        run = run.with_script(edit::Script::from_baseline(edit::effective_baseline(s)));
    }
    if let Some(s) = character(P::Expansion) {
        run = run.with_expansion(s.character_positioning.expansion);
    }
    Ok((paragraph, run))
}

impl ParagraphAppearance {
    pub(in crate::edit) fn has_appearance(&self) -> bool {
        self.style.is_some()
            || self.shading.is_some()
            || self.fill.is_some()
            || self.line.is_some()
            || self.rule.is_some()
            || self.tabs.is_some()
            || self.direction.is_some()
            || self.borders.iter().any(Option::is_some)
    }

    pub(in crate::edit) fn apply(
        &self,
        source: &Package,
        original: &Paragraph,
    ) -> Result<(Paragraph, RunFormatPatch), Error> {
        let mut p = *original;
        let mut run = RunFormatPatch::new();
        if let Some(style) = self.style
            && style != p.paragraph_style
        {
            if let Some(id) = style {
                (p, run) = resolve(source, id, original.paragraph_style)?;
                p.paragraph_rsid = original.paragraph_rsid;
                p.revision = original.revision;
                p.list_override = original.list_override;
                p.list_level = original.list_level;
                p.legacy_numbering = original.legacy_numbering;
            }
            p.paragraph_style = style;
        }
        let before = ParagraphLayout::from_raw(&p);
        let mut after = before;
        self.layout.apply(&mut after);
        super::check_layout_change(&p, before, after)?;
        if before != after {
            (_, p) = edit::paragraph_format::layout_controls(p, before, after)?;
        }
        if let Some(a) = self.alignment {
            p.alignment = a;
        }
        let same_color = |a: Option<u16>, b: Option<u16>| {
            a == b
                || a.zip(b).is_some_and(|(a, b)| {
                    source
                        .colors()
                        .at(usize::from(a))
                        .is_some_and(|c| Some(c) == source.colors().at(usize::from(b)))
                })
        };
        if let Some(shading) = self.shading {
            if self.fill.is_some() {
                return Err(Error::unsupported_operation(
                    "shading and fill both set the paragraph background",
                ));
            }
            if shading.pattern != p.shading.pattern
                || shading.amount.unwrap_or(0) != p.shading.amount.unwrap_or(0)
                || !same_color(shading.background_color, p.shading.background_color)
                || !same_color(shading.foreground_color, p.shading.foreground_color)
                || shading.is_present() != p.shading.is_present()
            {
                p.shading = shading;
            }
        }
        if let Some(fill) = self.fill
            && !same_color(p.shading.background_color, fill)
        {
            p.shading.background_color = fill;
        }
        if self.line.is_some() || self.rule.is_some() {
            let old = p.spacing;
            let (magnitude, multiple) = self.line.unwrap_or_else(|| {
                (
                    if old.line == 0 {
                        240
                    } else {
                        old.line.saturating_abs()
                    },
                    old.line_multiple,
                )
            });
            if !(0..=31680).contains(&magnitude)
                || self.line.is_some()
                    && self.rule.is_some_and(|rule| {
                        magnitude == 0 || (rule == LineRule::Multiple) != multiple
                    })
            {
                return Err(Error::unsupported_operation(
                    "inconsistent RTF line spacing and rule",
                ));
            }
            let rule = self.rule.unwrap_or(if multiple {
                LineRule::Multiple
            } else if old.line > 0 && !old.line_multiple {
                LineRule::AtLeast
            } else {
                LineRule::Exact
            });
            p.spacing.line = if rule == LineRule::Exact {
                -magnitude
            } else {
                magnitude
            };
            p.spacing.line_multiple = rule == LineRule::Multiple;
        }
        if let Some(tabs) = self.tabs.as_deref() {
            p.tab_stops = *tabs;
        }
        if let Some(direction) = self.direction {
            p.direction = direction;
        }
        let b = &mut p.borders;
        for (current, update) in [
            &mut b.top,
            &mut b.left,
            &mut b.bottom,
            &mut b.right,
            &mut b.between,
            &mut b.bar,
        ]
        .into_iter()
        .zip(self.borders)
        {
            let Some(new) = update else {
                continue;
            };
            if new.style != current.style
                || new.width != current.width
                || new.space != current.space
                || !same_color(Some(current.color_ref), Some(new.color_ref))
            {
                *current = new;
            }
        }
        Ok((p, run))
    }
}

pub(in crate::edit) fn write_controls(
    out: &mut BoundedVec,
    p: &Paragraph,
    run: RunFormatPatch,
    source: &Package,
) -> Result<(), Error> {
    Writer::new(&mut *out)
        .write_paragraph_properties(p)
        .map_err(|e| out.map_io_error(e))?;
    if !p.widow_control && source.model().document_widow_control {
        out.append(br"\nowidctlpar")?;
    }
    out.append(b" ")?;
    out.append(&edit::encoded_run_format_controls(run, source.limits())?)
}

// Keep character groups inside the paragraph intact.
fn scope(
    source: &Package,
    input: &str,
    range: Range<usize>,
) -> Result<(usize, Option<usize>), Error> {
    let arena = Bump::new();
    let segment = input
        .get(range.clone())
        .ok_or(Error::unsupported_source("invalid RTF paragraph span"))?;
    let mut lexer = Lexer::new_with_limits(segment, &arena, source.limits())
        .for_document(source.options().leniency_value());
    let (tokens, spans) = lexer.tokenize_with_spans()?;
    let mark = tokens
        .iter()
        .rposition(|token| matches!(token, Token::Control(ControlWord::Par)));
    let end = mark
        .and_then(|i| spans.get(i))
        .map_or(segment.len(), |span| span.end);
    let mut depth = mark.map_or(0, |i| {
        tokens
            .iter()
            .skip(i + 1)
            .filter(|t| matches!(t, Token::CloseBrace))
            .count()
    });
    // A mark at the root needs a group to contain the new properties.
    // An existing enclosing group already does that. The final paragraph
    // can also end at the document close without an explicit mark.
    let close = (depth == 0 && mark.is_some()).then_some(range.start + end);
    let mut start = 0;
    for (token, span) in tokens.iter().zip(spans) {
        match token {
            Token::OpenBrace if depth > 0 => depth -= 1,
            Token::Control(_)
                if super::sets_state(segment.as_bytes().get(span.clone()).unwrap_or_default()) => {
            },
            Token::Text(s) if s.trim().is_empty() => {},
            _ => break,
        }
        start = span.end;
    }
    if depth != 0 || start > end {
        return Err(Error::unsupported_source("unbalanced RTF paragraph"));
    }
    Ok((range.start + start, close))
}

impl Edit {
    /// Apply one style and its explicit overrides to selected body paragraphs.
    ///
    /// # Errors
    /// Refuses overlapping targets, ambiguous source boundaries, unsupported
    /// character overrides and any change to surrounding content.
    pub fn commit_paragraph_appearance(
        self,
        positions: &[Position],
        patch: &ParagraphAppearance,
    ) -> Result<Commit, Error> {
        if !self.operations.is_empty()
            || !self.marks.is_empty()
            || positions.is_empty()
            || !positions.is_sorted_by(|a, b| a < b)
        {
            return Err(Error::unsupported_operation(
                "expected distinct ordered RTF paragraph targets on a fresh edit",
            ));
        }
        self.ensure_operation_room_for(positions.len())?;
        let source = self.source;
        let mut selected = positions.iter().peekable();
        let mut changes = Vec::new();
        for (i, paragraph) in source.body().paragraphs().enumerate() {
            if selected.next_if(|p| p.get() == i).is_none() {
                continue;
            }
            let original = paragraph.format().raw();
            let (next, run) = patch.apply(&source, original)?;
            if next != *original {
                changes.push((i, next, run));
            }
        }
        if let Some(position) = selected.next() {
            return Err(Error::ParagraphOutOfRange {
                position: position.get(),
                count: source.paragraph_count(),
            });
        }
        if changes.is_empty() {
            return Ok(Commit::new(
                source.clone(),
                source,
                positions.len(),
                Vec::new(),
            ));
        }
        edit::ensure_changed_publication_allowed(&source)?;
        let bytes = source
            .source_bytes()
            .ok_or(Error::unsupported_source("missing RTF source"))?;
        let input = std::str::from_utf8(bytes).map_err(|_| {
            Error::unsupported_source("RTF paragraph formatting requires ASCII or UTF-8 transport")
        })?;
        let ranges = paragraph_ranges(&source, input)?;
        let mut order: Vec<_> = (0..source.paragraph_count()).map(Slot::Source).collect();
        let mut inserts = Vec::new();
        let mut room = source
            .limits()
            .max_input_bytes()
            .saturating_sub(bytes.len());
        for (i, p, run) in &changes {
            let range = ranges
                .get(*i)
                .ok_or(Error::unsupported_source("missing RTF paragraph boundary"))?;
            let (start, close) = scope(&source, input, range.clone())?;
            let mut controls = BoundedVec::new(room);
            if close.is_some() {
                controls.append(b"{")?;
            }
            controls.append(br"\pard")?;
            write_controls(&mut controls, p, *run, &source)?;
            room = room.saturating_sub(controls.bytes.len() + 1);
            inserts.push((start..start, controls.bytes));
            if let Some(end) = close {
                inserts.push((end..end, b"}".to_vec()));
            }
            *order
                .get_mut(*i)
                .ok_or(Error::Internal("missing RTF paragraph"))? = Slot::Styled(*i, p, run);
        }
        let output = edit::splice_body_ranges(bytes, &inserts, source.limits())?;
        let snapshot = Package::from_bytes_with_options(&output, source.options())?;
        verify(&source, &snapshot, &order, None)?;
        Ok(Commit::new(source, snapshot, positions.len(), Vec::new()))
    }
}
