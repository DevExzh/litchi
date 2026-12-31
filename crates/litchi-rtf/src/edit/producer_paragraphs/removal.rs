//! Preserve unknown commands and their scope when a paragraph disappears.

use super::{Bump, ControlWord, Error, Lexer, Package, Token, opens_destination, sets_state};
use std::ops::Range;

pub(super) fn opaque(tokens: &[Token<'_>], open: usize) -> bool {
    matches!(
        tokens.get(open + 1..open + 3),
        Some([
            Token::Control(ControlWord::IgnorableDestination),
            Token::Control(ControlWord::Unknown(..))
        ])
    )
}

impl super::Segments {
    pub(super) fn needs_retention(&self, range: &Range<usize>) -> bool {
        let start = self.unknown.partition_point(|&at| at < range.start);
        let field = self
            .deleted_fields
            .partition_point(|r| r.start < range.start);
        self.unknown.get(start).is_some_and(|at| range.contains(at))
            || self
                .deleted_fields
                .get(field)
                .is_some_and(|r| r.end <= range.end)
    }

    pub(super) fn retain_state(
        &self,
        package: &Package,
        source: &[u8],
        range: Range<usize>,
    ) -> Result<Vec<u8>, Error> {
        let bytes = super::part(source, range.clone())?;
        let input = super::syntax(bytes);
        let arena = Bump::new();
        let mut lexer = Lexer::new_with_limits(&input, &arena, package.limits())
            .with_leniency(package.options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        let mut kept = Vec::new();
        let mut groups = Vec::new();
        let mut skip = 0usize;
        let mut copy = None;
        for (index, (token, span)) in tokens.iter().zip(&spans).enumerate() {
            if skip > 0 {
                match token {
                    Token::OpenBrace => skip += 1,
                    Token::CloseBrace => skip -= 1,
                    _ => {},
                }
                if skip == 0
                    && let Some(start) = copy.take()
                {
                    kept.extend_from_slice(super::part(bytes, start..span.end)?);
                }
                continue;
            }
            let word = super::part(bytes, span.clone())?;
            match token {
                Token::OpenBrace
                    if opens_destination(bytes.get(span.end..).unwrap_or_default()) =>
                {
                    // A deleted field has no current text, but still owns its
                    // instruction, cached result and attached review data.
                    let deleted = self
                        .deleted_fields
                        .binary_search_by_key(&(range.start + span.start), |field| field.start)
                        .is_ok();
                    copy = (deleted || opaque(&tokens, index)).then_some(span.start);
                    skip = 1;
                },
                Token::OpenBrace => {
                    groups.push(kept.len());
                    kept.push(b'{');
                },
                Token::CloseBrace => {
                    let start = groups.pop().ok_or(Error::PatchConflict)?;
                    if kept.len() == start + 1 {
                        kept.pop();
                    } else {
                        kept.push(b'}');
                    }
                },
                // A control at the root remains in force in the following text.
                Token::Control(ControlWord::Unknown(..)) => kept.extend_from_slice(word),
                Token::Control(_) if groups.is_empty() && sets_state(word) => {
                    kept.extend_from_slice(word)
                },
                _ => {},
            }
        }
        if kept.last().is_some_and(u8::is_ascii_alphanumeric)
            && source
                .get(range.end)
                .is_some_and(|b| b.is_ascii_alphanumeric() || matches!(b, b'-' | b' '))
        {
            kept.push(b' ');
        }
        Ok(kept)
    }
}

// The picture reader records one unknown-syntax marker for the entire
// starred \picprop group even when it also read the shape properties.
// Only those markers may disappear with their enclosing pictures.
pub(super) fn removed_picture_properties(before: &Package, after: &Package) -> usize {
    let properties = |package: &Package| {
        package
            .pictures()
            .iter()
            .filter(|picture| picture.shape_properties.is_some())
            .count()
    };
    if before.pictures().len() > after.pictures().len() {
        properties(before).saturating_sub(properties(after))
    } else {
        0
    }
}
