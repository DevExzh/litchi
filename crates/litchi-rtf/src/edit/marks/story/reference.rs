//! A note's number belongs to the note, even when its first paragraph moves.

use super::{Bump, ControlWord, Error, LOOK, Package, Range, Token, control_name, inline};

fn number(package: &Package, bytes: &[u8]) -> Result<Option<(Range<usize>, bool)>, Error> {
    let view = crate::edit::producer_paragraphs::syntax(bytes);
    let arena = Bump::new();
    let mut lexer = crate::lexer::Lexer::new_with_limits(&view, &arena, package.limits())
        .with_leniency(package.options().leniency_value());
    let (tokens, spans) = lexer.tokenize_with_spans()?;
    let mut leading = true;
    let mut group = None;
    for (i, (token, span)) in tokens.iter().zip(&spans).enumerate() {
        match token {
            Token::OpenBrace => group = Some(i),
            Token::CloseBrace => group = None,
            Token::Control(ControlWord::FootnoteNumber(_)) => {
                if let Some(open) = group
                    && matches!(tokens.get(i + 1), Some(Token::CloseBrace))
                    && spans.get(open + 1..i).is_some_and(|prefix| {
                        prefix.iter().all(|s| {
                            bytes
                                .get(s.clone())
                                .is_some_and(|b| LOOK.contains(&control_name(b)))
                        })
                    })
                    && let (Some(start), Some(end)) = (spans.get(open), spans.get(i + 1))
                {
                    return Ok(Some((start.start..end.end, leading)));
                }
                return Ok(Some((span.clone(), leading)));
            },
            Token::Text(_)
            | Token::Control(
                ControlWord::Par | ControlWord::Line | ControlWord::Tab | ControlWord::Unicode(_),
            ) => leading = false,
            _ => {},
        }
    }
    Ok(None)
}

pub(super) fn retain(package: &Package, before: &[u8], content: &mut Vec<u8>) -> Result<(), Error> {
    let Some((original, true)) = number(package, before)? else {
        return Ok(());
    };
    if before.get(..original.end) == content.get(..original.end) {
        return Ok(());
    }
    match number(package, content)? {
        Some((_, true)) => return Ok(()),
        Some((moved, false)) => {
            let space = !inline::delimiters(content, std::slice::from_ref(&moved)).is_empty();
            content.splice(moved, space.then_some(b' '));
        },
        None => {},
    }
    let mark = before.get(original).ok_or(Error::PatchConflict)?;
    if mark.starts_with(b"{") {
        content.splice(0..0, mark.iter().copied());
    } else {
        content.splice(
            0..0,
            [b'{'].into_iter().chain(mark.iter().copied()).chain([b'}']),
        );
    }
    Ok(())
}
