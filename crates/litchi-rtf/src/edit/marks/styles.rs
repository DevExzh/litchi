//! Source-preserving edits to the stylesheet.

use super::{Bump, Commit, Error, Group, Package, Source, Token, verify};
use crate::edit::{self, ParagraphAppearance, RunFormatPatch, RunTables};
use litchi_core::Position;
use std::ops::Range;

impl Package {
    /// Set local character properties on an existing paragraph or character style.
    /// An explicit default overrides any value inherited through `\sbasedon`.
    /// Direct formatting on the document body remains unchanged.
    ///
    /// # Errors
    /// Refuses changes to a symbol font, locked styles, ambiguous source groups,
    /// compressed input and edits that fail readback.
    pub fn set_style_format(
        &self,
        position: Position,
        patch: RunFormatPatch,
    ) -> Result<Commit, Error> {
        self.update_style(position, None, &ParagraphAppearance::default(), patch)
    }

    /// Update local declarations and optionally rename an existing style.
    ///
    /// # Errors
    /// Refuses locked or ambiguous entries and changes that fail readback.
    fn update_style(
        &self,
        position: Position,
        name: Option<&str>,
        appearance: &ParagraphAppearance,
        patch: RunFormatPatch,
    ) -> Result<Commit, Error> {
        use crate::style::{Kind, Property as P};
        let index = position.get();
        let invalid =
            || Error::unsupported_source("expected an unlocked RTF paragraph or character style");
        let style = self
            .styles()
            .get(index)
            .filter(|s| !s.locked)
            .ok_or_else(invalid)?;
        if !matches!(style.style_type, Kind::Paragraph | Kind::Character) {
            return Err(invalid());
        }
        let mut context = style.formatting;
        // A stylesheet can end with an associated slot rather than
        // the primary one. Keep the repertoire that selected the name font.
        if context.script_fonts[0] == edit::slot(context.font_ref) {
            context.character_type = Some(crate::CharacterType::LowAnsi);
        }
        let patch = patch.style_changes(self, position).resolved(&context);
        let mut expected = style.clone();
        patch.apply_to(&mut expected.formatting);
        let mut controls = if let Some(p) = &mut expected.paragraph {
            appearance.style_controls(self, p)?
        } else {
            Vec::new()
        };
        if let Some(name) = name {
            expected.name = name.to_owned().into();
        }
        let mut mask = self
            .model()
            .style_declarations
            .get(index)
            .ok_or_else(invalid)?
            .mask;
        let prior = mask;
        mask |= patch.script_mask();
        for (property, present) in [
            (P::Font, patch.font.is_some()),
            (P::Color, patch.color.is_some()),
            (P::Size, patch.size().is_some()),
            (P::Underline, patch.underline().is_some()),
            (P::Bold, patch.bold().is_some()),
            (P::Italic, patch.italic().is_some()),
            (P::Strike, patch.strike().is_some()),
            (P::DoubleStrike, patch.double_strike().is_some()),
            (P::Caps, patch.all_caps().is_some()),
            (P::SmallCaps, patch.small_caps().is_some()),
            (P::Hidden, patch.hidden().is_some()),
            (P::Baseline, patch.script().is_some()),
            (P::Expansion, patch.expansion().is_some()),
        ] {
            if present {
                mask |= property.bit();
            }
        }
        if expected == *style && prior == mask && controls.is_empty() {
            return Ok(Commit::new(self.clone(), self.clone(), 1, Vec::new()));
        }
        edit::ensure_changed_publication_allowed(self)?;
        let bytes = self.source_bytes().ok_or(Error::unsupported_operation(
            "snapshot has no exact RTF source",
        ))?;
        if crate::compressed::is_compressed_rtf(bytes) {
            return Err(Error::unsupported_source(
                "RTF style edits require uncompressed input",
            ));
        }
        let input = std::str::from_utf8(bytes).map_err(|_| {
            Error::unsupported_source("RTF style edits require ASCII or UTF-8 source bytes")
        })?;
        let font = patch
            .selected_font()
            .or(patch.font)
            .map(|slot| {
                self.model()
                    .font_table()
                    .get(slot.get() - 1)
                    .map(|font| (slot.get() - 1, font))
                    .ok_or(Error::unsupported_source(
                        "the selected style font is missing from the RTF font table",
                    ))
            })
            .transpose()?;
        let arena = Bump::new();
        let source = Source::new(self, input, &arena)?;
        let (entry, offset) = style_entry(&source, style, font)?;
        controls.extend(edit::encoded_run_format_controls(patch, self.limits())?);
        let mut end = offset;
        if let Some(name) = name.filter(|n| *n != style.name) {
            end = input
                .get(offset..entry.range.end)
                .and_then(|tail| tail.find(';'))
                .map(|n| n + offset)
                .filter(|&end| {
                    !source.groups.iter().any(|g| {
                        (offset..end).contains(&g.range.start)
                            && (g.range.end > end
                                || !crate::parser::unicode_text_group(&source.tokens, g.open))
                    })
                })
                .ok_or(Error::unsupported_source(
                    "the RTF style name contains nested data, rename it in Word",
                ))?;
            write_name(&mut controls, name)?;
        }
        let mut edits = Vec::new();
        if let (Some(old), Some(new)) = (&style.paragraph, &expected.paragraph)
            && old != new
        {
            use crate::lexer::ControlWord as C;
            let mut border = false;
            for (token, span) in source.direct_tokens(entry.open + 1..entry.close) {
                if span.start >= offset {
                    break;
                }
                let Token::Control(word) = token else {
                    continue;
                };
                let raw = bytes.get(span.clone()).ok_or_else(invalid)?;
                let name = super::control_name(raw);
                let replace = match word {
                    C::BorderTop
                    | C::BorderLeft
                    | C::BorderRight
                    | C::BorderBottom
                    | C::BorderBox
                    | C::BorderBar
                    | C::BorderBetween => {
                        border = old.borders != new.borders;
                        border
                    },
                    _ if border && (name.starts_with(b"brdr") || name == b"brsp") => true,
                    C::ForegroundPattern(_)
                    | C::BackgroundPattern(_)
                    | C::Shading(_)
                    | C::ParagraphShadingPattern(..) => old.shading != new.shading,
                    C::RightToLeftParagraph | C::LeftToRightParagraph => {
                        new.direction.is_none() && old.direction.is_some()
                    },
                    C::ContextualSpacing(_) => !new.spacing_policy.contextual_spacing,
                    C::ListOverrideIndex(_) | C::ListLevelIndex(_) => {
                        new.list_override.is_none() && old.list_override.is_some()
                    },
                    _ => old.tab_stops != new.tab_stops && super::tabs::is_tab_control(name),
                };
                if replace {
                    edits.push((
                        span.clone(),
                        if raw.ends_with(b" ") {
                            vec![b' ']
                        } else {
                            Vec::new()
                        },
                    ));
                } else {
                    border = false;
                }
            }
            for (prop, clear) in [
                (P::Contextual, !new.spacing_policy.contextual_spacing),
                (P::Tabs, new.tab_stops.is_empty()),
                (P::Borders, !new.borders.has_any_border()),
                (P::Shading, !new.shading.is_present()),
                (P::Direction, new.direction.is_none()),
                (P::ListOverride, new.list_override.is_none()),
                (P::ListLevel, new.list_level.is_none()),
            ] {
                if clear {
                    mask &= !prop.bit();
                }
            }
        }
        edits.push((offset..end, controls));
        let after = edit::splice_body_ranges(bytes, &edits, self.limits())?;
        let candidate = Package::from_bytes_with_options(&after, self.options())?;
        if self.styles().len() != candidate.styles().len()
            || self.styles().iter().enumerate().any(|(i, old)| {
                candidate.styles().get(i) != Some(if i == index { &expected } else { old })
            })
            || candidate
                .model()
                .style_declarations
                .get(index)
                .is_none_or(|d| d.mask & mask != mask)
        {
            return Err(Error::unsupported_source(
                "RTF stylesheet formatting did not survive readback",
            ));
        }
        verify(self, &candidate, &[])?;
        // Retain the exact endpoints for undo without a second copy of the document.
        Ok(Commit::new(self.clone(), candidate, 1, Vec::new()))
    }
}

fn style_entry<'a>(
    source: &'a Source<'_>,
    style: &crate::style::Style<'_>,
    font: Option<(u16, &crate::types::Font<'_>)>,
) -> Result<(&'a Group, usize), Error> {
    use crate::lexer::ControlWord as C;
    use crate::style::Kind;
    let bytes = source.bytes();
    let invalid = || Error::unsupported_source("could not locate a unique RTF style name");
    let sheet = source.root_table(b"stylesheet").ok_or_else(invalid)?;
    let mut entries = source.groups.iter().filter(|g| {
        if g.depth != sheet.depth + 1 || !sheet.range.contains(&g.range.start) {
            return false;
        }
        let first = g.next_word_index(&source.tokens, bytes, &source.spans);
        match source.tokens.get(first) {
            Some(Token::Control(C::ParagraphStyle(Some(id)))) => {
                style.style_type == Kind::Paragraph && *id == i32::from(style.id)
            },
            Some(Token::Control(C::CharacterStyle(Some(id)))) => {
                style.style_type == Kind::Character && *id == i32::from(style.id)
            },
            // In a stylesheet an unstarred entry without a selector defines
            // the default paragraph style. Word commonly omits its `\s0`.
            _ => {
                style.style_type == Kind::Paragraph
                    && style.id == 0
                    && !matches!(
                        source.tokens.get(g.open + 1),
                        Some(Token::Control(C::IgnorableDestination))
                    )
            },
        }
    });
    let entry = entries.next().ok_or_else(invalid)?;
    if entries.next().is_some() {
        return Err(invalid());
    }
    if let Some((id, font)) = font {
        check_style_name_encoding(source, sheet, entry, id, font)?;
    }
    // Insert after the last declaration but before the name. A nested
    // extension group may contain text of its own.
    let direct = source
        .direct_tokens(entry.open + 1..entry.close)
        .find_map(|(token, span)| match token {
            Token::Text(text) if text.trim().is_empty() => None,
            Token::Text(_) | Token::Control(C::Unicode(_)) => Some(span.start),
            _ => None,
        });
    direct
        .into_iter()
        .chain(source.scoped_text(entry).next().map(|g| g.range.start))
        .min()
        .filter(|&offset| offset >= entry.word_span.end)
        .map(|offset| (entry, offset))
        .ok_or_else(invalid)
}

impl<'s> Source<'s> {
    pub(super) fn direct_tokens(
        &self,
        range: Range<usize>,
    ) -> impl Iterator<Item = (&Token<'s>, &Range<usize>)> {
        let mut depth = 0usize;
        range.filter_map(move |i| {
            let token = self.tokens.get(i)?;
            match token {
                Token::OpenBrace => depth += 1,
                Token::CloseBrace => depth = depth.saturating_sub(1),
                _ if depth == 0 => return Some((token, self.spans.get(i)?)),
                _ => {},
            }
            None
        })
    }
}

// The parser retains only supported byte encodings, so \cpg42 is absent
// from Font::code_page. Check the selected entry's own controls.
fn has_symbol_code_page(source: &Source<'_>, id: u16) -> bool {
    use crate::lexer::ControlWord as C;

    let Some(table) = source.root_table(b"fonttbl") else {
        return false;
    };
    for group in &source.groups {
        if group.depth == table.depth + 1 && table.range.contains(&group.range.start) {
            let mut selected = false;
            let mut symbol = false;
            for (token, _) in source.direct_tokens(group.open + 1..group.close) {
                match token {
                    Token::Control(C::IgnorableDestination) => break,
                    Token::Control(C::FontNumber(n)) => selected = *n == i32::from(id),
                    // The last encoding control wins.
                    Token::Control(C::FontCodePage(n)) => symbol = *n == 42,
                    Token::Control(C::FontCharset(_)) => symbol = false,
                    _ => {},
                }
            }
            if selected && symbol {
                return true;
            }
        }
    }
    false
}

// Writer decodes style names in the selected font's code page. The RTF
// parser uses the document encoding, so its usual readback cannot detect
// this change. Compare only the byte text, excluding Unicode fallbacks.
fn check_style_name_encoding(
    source: &Source<'_>,
    sheet: &Group,
    entry: &Group,
    id: u16,
    font: &crate::types::Font<'_>,
) -> Result<(), Error> {
    use crate::codec::parser::{SourceTextEncoding, control_symbol_text};
    use crate::lexer::ControlWord as C;

    let refuse = |reason| {
        Error::Refused(edit::Refusal::new(
            edit::RefusalKind::UnsupportedContent,
            "set style font",
            reason,
        ))
    };
    // LibreOffice drops the entire style for a symbol charset, even
    // when its name contains only ASCII or Unicode controls.
    if font.charset == Some(crate::FontCharset::Symbol) || has_symbol_code_page(source, id) {
        return Err(refuse(
            "a symbol font can cause LibreOffice to drop the RTF style",
        ));
    }
    let incompatible = || refuse("the selected font could change the decoded RTF style name");
    let mut encoding = SourceTextEncoding::default();
    let mut skip = 1usize;
    let root = source.groups.first().ok_or_else(incompatible)?;
    for (token, _) in source.direct_tokens(root.open + 1..sheet.open) {
        if let Token::Control(control) = token {
            encoding = encoding.with_control(control)?;
            if let C::UnicodeSkip(n) = control {
                skip = (*n).max(0) as usize;
            }
        }
    }

    let mut fallback = 0usize;
    for (token, span) in source.direct_tokens(entry.open + 1..entry.close) {
        match token {
            Token::Control(C::UnicodeSkip(n)) => skip = (*n).max(0) as usize,
            Token::Control(C::Unicode(_)) => fallback = fallback.saturating_add(skip),
            Token::Control(c) if control_symbol_text(c).is_some() => {
                fallback = fallback.saturating_sub(1)
            },
            Token::Text(text) => {
                // Escaped bytes are already one scalar per byte. Literal bytes
                // still have their original spelling in the source span.
                let raw;
                let mut text = text.as_ref();
                if !text.is_ascii()
                    && !source
                        .bytes()
                        .get(span.clone())
                        .is_some_and(<[u8]>::is_ascii)
                {
                    raw = text.bytes().map(char::from).collect::<String>();
                    text = &raw;
                }
                let mut chars = text.chars();
                while fallback > 0 && chars.next().is_some() {
                    fallback -= 1;
                }
                let text = chars.as_str();
                let (name, end) = if source
                    .bytes()
                    .get(span.clone())
                    .is_some_and(|b| b.starts_with(br"\'"))
                {
                    (text, false)
                } else {
                    text.split_once(';')
                        .map_or((text, false), |(name, _)| (name, true))
                };
                if !name.is_ascii() {
                    let page = font.charset.and_then(crate::FontCharset::page);
                    if (font.charset.is_some() && page.is_none())
                        || (page.is_some() && font.code_page.is_some() && page != font.code_page)
                        || encoding
                            .decode_source_run(name, None)
                            .map_err(|_| incompatible())?
                            != encoding
                                .decode_source_run(name, Some(font))
                                .map_err(|_| incompatible())?
                    {
                        return Err(incompatible());
                    }
                }
                if end {
                    break;
                }
            },
            _ => fallback = 0,
        }
    }
    Ok(())
}

fn write_name(out: &mut Vec<u8>, name: &str) -> Result<(), Error> {
    if name.is_ascii() {
        out.extend_from_slice(br"\uc1 ");
    }
    crate::write::Writer::new(out)
        .shared()
        .write_style_name(name)
        .map_err(|e| Error::Write(e.to_string()))
}

impl RunTables {
    /// Append a named paragraph or additive character style to the stylesheet.
    ///
    /// # Errors
    /// Refuses duplicate names, exhausted IDs and entries that fail readback.
    pub fn add_style(
        mut self,
        name: &str,
        character: bool,
        appearance: &ParagraphAppearance,
        patch: RunFormatPatch,
    ) -> Result<Commit, Error> {
        use std::io::Write as _;
        let source = self.source.clone();
        edit::ensure_changed_publication_allowed(&source)?;
        if source
            .styles()
            .iter()
            .any(|s| s.name.eq_ignore_ascii_case(name))
        {
            return Err(Error::unsupported_source("choose a unique RTF style name"));
        }
        let id = u16::try_from(self.layout()?.next_style)
            .map_err(|_| Error::unsupported_source("no free RTF style number"))?;
        let mut paragraph = crate::types::Paragraph::default();
        if character {
            let _ = write!(self.styles, r"{{\*\cs{id}\additive");
        } else {
            let _ = write!(self.styles, r"{{\s{id}");
            self.styles
                .extend(appearance.style_controls(&source, &mut paragraph)?);
        }
        let mut format = crate::Formatting::default();
        let patch = patch.resolved(&format);
        patch.apply_to(&mut format);
        self.styles
            .extend(edit::encoded_run_format_controls(patch, source.limits())?);
        write_name(&mut self.styles, name)?;
        self.styles.extend_from_slice(b";}");
        let next = self.extend()?;
        if next.styles().len() != source.styles().len() + 1
            || next.styles().last().is_none_or(|s| {
                s.id != id
                    || s.name != name
                    || s.formatting != format
                    || s.paragraph != (!character).then_some(paragraph)
            })
        {
            return Err(Error::unsupported_source(
                "the new RTF style did not survive readback",
            ));
        }
        Ok(Commit::new(source, next, 1, Vec::new()))
    }
}

impl Package {
    /// Remove a named style and detach its references. Word stores the
    /// displayed formatting in the paragraph or run alongside each reference.
    ///
    /// # Errors
    /// Refuses the default style, locked styles and dependencies in other styles.
    pub fn remove_style(&self, position: Position) -> Result<Commit, Error> {
        use crate::lexer::ControlWord as C;
        let style = self
            .styles()
            .get(position.get())
            .filter(|s| {
                !s.locked && s.id != 0 && (s.is_character_style() || s.is_paragraph_style())
            })
            .ok_or(Error::unsupported_source(
                "choose a non-default, unlocked paragraph or character style",
            ))?;
        if self.styles().iter().any(|s| {
            !std::ptr::eq(s, style)
                && (s.style_type == style.style_type
                    && [s.based_on, s.next_style].contains(&Some(style.id))
                    || s.linked_style == Some(style.id))
        }) {
            return Err(Error::unsupported_source(
                "detach dependent RTF styles in Word before removing this style",
            ));
        }
        edit::ensure_changed_publication_allowed(self)?;
        let bytes = self
            .source_bytes()
            .ok_or(Error::unsupported_source("missing RTF source"))?;
        let transport = edit::run_transport(bytes)?;
        let input = transport
            .as_deref()
            .or_else(|| std::str::from_utf8(bytes).ok())
            .ok_or(Error::unsupported_source("save as uncompressed RTF first"))?;
        let arena = Bump::new();
        let source = Source::new(self, input, &arena)?;
        let (entry, _) = style_entry(&source, style, None)?;
        let mut splices = vec![super::Splice {
            range: entry.range.clone(),
            bytes: String::new(),
        }];
        for (_, (token, span)) in source.active_tokens() {
            let id = match token {
                Token::Control(C::ParagraphStyle(Some(id))) if style.is_paragraph_style() => *id,
                Token::Control(C::CharacterStyle(Some(id))) if style.is_character_style() => *id,
                _ => continue,
            };
            if id == i32::from(style.id) && !entry.range.contains(&span.start) {
                splices.push(super::Splice {
                    range: span.clone(),
                    bytes: if style.is_paragraph_style() {
                        r"\s0 ".into()
                    } else {
                        r"\cs0 ".into()
                    },
                });
            }
        }
        let after = super::assemble(input, bytes, splices)?;
        let candidate = Package::from_bytes_with_options(&after, self.options())?;
        if self.text() != candidate.text() || candidate.styles().len() + 1 != self.styles().len() {
            return Err(Error::unsupported_source(
                "the RTF style could not be detached without changing text",
            ));
        }
        Ok(Commit::new(self.clone(), candidate, 1, Vec::new()))
    }
}

impl edit::Edit {
    /// Set the properties and name of a style on a fresh edit.
    ///
    /// # Errors
    /// Refuses other pending edits or a failed stylesheet update.
    pub fn update_style(
        self,
        position: Position,
        name: Option<&str>,
        appearance: &ParagraphAppearance,
        patch: RunFormatPatch,
    ) -> Result<Commit, Error> {
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::unsupported_operation("edit an RTF style separately"));
        }
        self.source.update_style(position, name, appearance, patch)
    }
}
