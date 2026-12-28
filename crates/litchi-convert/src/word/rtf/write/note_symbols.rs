//! The note text check handles word boundaries. A symbol also needs its font.
use super::{Block, Inline, Note};

// The reader puts tabs and line breaks in separate inlines or paragraphs.
// Only the remaining characters occupy slots in the glyph comparison.
fn text_glyphs(text: &str) -> impl Iterator<Item = char> + '_ {
    text.chars().filter(|c| !matches!(c, '\t' | '\r' | '\n'))
}

pub(super) fn retained(source: &Note, target: &Note) -> bool {
    let mut glyphs = target
        .blocks
        .iter()
        .flat_map(|block| match block {
            Block::Paragraph(p) => p.inlines.as_slice(),
            _ => &[],
        })
        .filter_map(|item| match item {
            Inline::Text { text, props } => Some((text, &props.fonts)),
            _ => None,
        })
        .flat_map(|(text, fonts)| {
            text_glyphs(text).map(move |c| {
                (
                    c,
                    if c.is_ascii() {
                        &fonts.ascii
                    } else {
                        &fonts.high_ansi
                    },
                )
            })
        });
    check(
        &source.blocks,
        &mut |skip, code, font| {
            glyphs.nth(skip).is_some_and(|(c, name)| {
                c == crate::word::symbol_character(code) && name.as_deref() == Some(font)
            })
        },
        &mut 0,
    )
}

fn check(
    blocks: &[Block],
    matches: &mut dyn FnMut(usize, u16, &str) -> bool,
    skip: &mut usize,
) -> bool {
    for block in blocks {
        let p = match block {
            Block::Table(t) => {
                for cell in t.rows.iter().flat_map(|r| &r.cells) {
                    if !check(&cell.blocks, matches, skip) {
                        return false;
                    }
                }
                continue;
            },
            Block::Paragraph(p) => p,
        };
        for item in &p.inlines {
            match item {
                Inline::Text { text, .. } => *skip += text_glyphs(text).count(),
                Inline::SoftHyphen(_) | Inline::NoBreakHyphen(_) => *skip += 1,
                Inline::Symbol {
                    font, character, ..
                } => {
                    if !matches(std::mem::take(skip), *character, font) {
                        return false;
                    }
                },
                _ => {},
            }
        }
    }
    true
}

#[test]
fn equal_characters_in_different_symbol_fonts_are_not_equivalent() {
    use super::Paragraph;
    let note = |item| Note {
        blocks: vec![Block::Paragraph(Paragraph {
            inlines: vec![item],
            ..Default::default()
        })],
    };
    let original = note(Inline::Symbol {
        font: "Symbol".into(),
        character: 0xf061,
        props: Default::default(),
    });
    for (font, expected) in [("Wingdings", false), ("Symbol", true)] {
        let mut props = super::RunProps::default();
        props.fonts.high_ansi = Some(font.into());
        let read = note(Inline::Text {
            text: "\u{f061}".into(),
            props,
        });
        assert_eq!(retained(&original, &read), expected);
    }
}
