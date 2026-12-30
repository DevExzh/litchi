//! A note's number belongs to the note, even when its first paragraph moves.

use super::{Bump, ControlWord, Error, LOOK, Package, Range, Source, Token, control_name, inline};

fn number(package: &Package, bytes: &[u8]) -> Result<Option<(Range<usize>, bool)>, Error> {
    let view = crate::edit::producer_paragraphs::syntax(bytes);
    let arena = Bump::new();
    let source = Source::new(package, &view, &arena)?;
    let mut leading = true;
    for (i, token) in source.tokens.iter().enumerate() {
        match token {
            Token::Control(ControlWord::FootnoteNumber(_)) => {
                let group = source
                    .groups
                    .iter()
                    .rev()
                    .find(|g| g.open < i && i < g.close);
                if let Some(group) = group.filter(|g| {
                    (g.open + 1..g.close).all(|j| {
                        j == i
                            || source
                                .spans
                                .get(j)
                                .and_then(|r| bytes.get(r.clone()))
                                .is_some_and(|b| LOOK.contains(&control_name(b)))
                    })
                }) {
                    return Ok(Some((group.range.clone(), leading)));
                }
                let span = source.spans.get(i).ok_or(Error::PatchConflict)?;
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
