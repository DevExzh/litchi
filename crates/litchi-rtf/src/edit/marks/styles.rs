//! Source-preserving edits to the stylesheet.

use super::{Bump, Commit, Error, Group, Package, Source, Token, verify};
use crate::edit;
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
        position: litchi_core::Position,
        patch: edit::RunFormatPatch,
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
        if patch.outline().is_some()
            || patch.highlight.is_some()
            || patch.underline_color.is_some()
            || patch.fill.is_some()
            || patch.rtl().is_some()
            || patch.no_proof().is_some()
            || patch.emboss().is_some()
            || patch.imprint().is_some()
            || patch.shadow().is_some()
        {
            return Err(Error::unsupported_operation(
                "unsupported RTF style formatting",
            ));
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
        if expected == *style && prior == mask {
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
        let offset = style_name_offset(self, input, style, font)?;
        let controls = edit::encoded_run_format_controls(patch, self.limits())?;
        let after = edit::splice_body(bytes, offset..offset, &controls, self.limits())?;
        let candidate = Package::from_bytes_with_options(&after, self.options())?;
        if self.styles().len() != candidate.styles().len()
            || self.styles().iter().enumerate().any(|(i, old)| {
                candidate.styles().get(i) != Some(if i == index { &expected } else { old })
            })
            || candidate
                .model()
                .style_declarations
                .get(index)
                .is_none_or(|d| d.mask != mask)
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

fn style_name_offset(
    package: &Package,
    input: &str,
    style: &crate::style::Style<'_>,
    font: Option<(u16, &crate::types::Font<'_>)>,
) -> Result<usize, Error> {
    use crate::lexer::ControlWord as C;
    use crate::style::Kind;
    let bytes = input.as_bytes();
    let invalid = || Error::unsupported_source("could not locate a unique RTF style name");
    let arena = Bump::new();
    let source = Source::new(package, input, &arena)?;
    let sheet = source
        .groups_named(b"stylesheet")
        .find(|g| g.depth == 1)
        .ok_or_else(invalid)?;
    let mut entries = source.groups.iter().filter(|g| {
        if g.depth != 2 || !sheet.range.contains(&g.range.start) {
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
        check_style_name_encoding(&source, sheet, entry, id, font)?;
    }
    // Insert after the last declaration but before the name. A nested
    // extension group may contain text of its own.
    source
        .direct_tokens(entry.open + 1..entry.close)
        .find_map(|(token, span)| match token {
            Token::Text(text) if text.trim().is_empty() => None,
            Token::Text(_) | Token::Control(C::Unicode(_)) => Some(span.start),
            _ => None,
        })
        .filter(|&offset| offset >= entry.word_span.end)
        .ok_or_else(invalid)
}

impl<'s> Source<'s> {
    fn direct_tokens(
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

    let mut in_table = false;
    for group in &source.groups {
        if group.depth == 1 {
            in_table = group.word == b"fonttbl";
        } else if in_table && group.depth == 2 {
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
                let (name, end) = text
                    .split_once(';')
                    .map_or((text, false), |(name, _)| (name, true));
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
