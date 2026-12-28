//! Source ranges of the instruction and displayed runs of one hyperlink.

use super::super::{ControlWord, Parser, State, Token, font_size};
use super::SmallVec;
use crate::UnderlineStyle;
use crate::model::provenance::{LinkFormat, LinkPart, LinkSpan};

#[derive(Default)]
pub(super) struct Capture {
    spans: SmallVec<[LinkSpan; 2]>,
    format: LinkFormat,
    stack: SmallVec<[LinkFormat; 2]>,
}

/// The field keyword can itself span several runs. Start tracking offsets
/// at the token that completes it, before the first possible operand.
pub(super) fn keyword(matched: &mut usize, link: &mut Option<Capture>, text: &[u8]) {
    for &b in text {
        if *matched == 0 && b.is_ascii_whitespace() {
            continue;
        }
        if b"HYPERLINK".get(*matched) != Some(&b.to_ascii_uppercase()) {
            *matched = usize::MAX;
            return;
        }
        *matched += 1;
        if *matched == 9 {
            *link = Some(Capture::default());
            break;
        }
    }
}

impl Capture {
    pub(super) fn start(&mut self, format: crate::Formatting) {
        self.format = LinkFormat::inherited(format);
        self.stack.clear();
    }

    // A result can contain several sibling groups and a nested field.
    // Only tokens that produced the retained text are editable.
    pub(super) fn observe(
        &mut self,
        parser: &Parser<'_>,
        token: usize,
        result: bool,
        before: usize,
        after: usize,
    ) {
        if before == after {
            if result {
                match parser.tokens.get(token) {
                    Some(Token::OpenBrace) if parser.pos == token + 1 => {
                        self.stack.push(self.format)
                    },
                    Some(Token::CloseBrace) => {
                        if let Some(f) = self.stack.pop() {
                            self.format = f;
                        }
                    },
                    Some(Token::Control(control)) => self.control(control),
                    _ => {},
                }
            }
            return;
        }
        let Some(bytes) = parser.token_bytes(&(token..parser.pos)) else {
            return;
        };
        if let Some(last) = self.spans.last_mut()
            && last.bytes.end == bytes.start
        {
            match &mut last.part {
                LinkPart::Text(format) if result && *format == self.format => {
                    last.bytes.end = bytes.end;
                    return;
                },
                _ => {},
            }
        }
        let part = if result {
            LinkPart::Text(self.format)
        } else {
            LinkPart::Instruction(before as u16..=(after - 1) as u16)
        };
        self.spans.push(LinkSpan {
            field: 0,
            bytes,
            part,
        });
    }

    pub(super) fn empty(&mut self, at: usize) {
        if at > 0
            && !self
                .spans
                .iter()
                .any(|s| matches!(s.part, LinkPart::Text(_)))
        {
            self.spans.push(LinkSpan {
                field: 0,
                bytes: at..at,
                part: LinkPart::Text(LinkFormat::default()),
            });
        }
    }

    // Word caches an HLINK in a datafield. Other opaque field payloads
    // are not target caches and must keep their bytes.
    pub(super) fn cache(
        &mut self,
        parser: &Parser<'_>,
        token: usize,
        data: Option<&[u8]>,
        code: &[u8],
    ) {
        const HLINK: &[u8] = &[
            0xd0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0, 0xaa, 0, 0x4b, 0xa9,
            0x0b,
        ];
        let Some(data) = data.filter(|d| d.get(1..17) == Some(HLINK)) else {
            return;
        };
        let Some(bytes) = parser.token_bytes(&(token..parser.pos)) else {
            return;
        };
        let Ok(code) = std::str::from_utf8(code) else {
            return;
        };
        let field = crate::Field::parse_instruction(code);
        let Some(link) = field.hyperlink() else {
            return;
        };
        // The URL moniker begins after the flags, class ID and length.
        // Word appends a slash to a bare host. The location follows the moniker.
        let stale = link.external_target().is_some_and(|url| {
            let Some(start) = data.get(45..) else {
                return true;
            };
            let mut rest = start.iter();
            !url.encode_utf16()
                .flat_map(u16::to_le_bytes)
                .all(|c| Some(&c) == rest.next())
                || !(rest.as_slice().starts_with(&[0, 0])
                    || rest.as_slice().starts_with(&[47, 0, 0, 0]))
        }) || link.bookmark().is_some_and(|name| {
            let len = (name.encode_utf16().count() + 1) * 2;
            let tail = data
                .get(data.len().saturating_sub(len)..)
                .unwrap_or_default();
            !name
                .encode_utf16()
                .chain([0])
                .flat_map(u16::to_le_bytes)
                .eq(tail.iter().copied())
        });
        self.spans.push(LinkSpan {
            field: 0,
            bytes,
            part: LinkPart::Cache { stale },
        });
    }

    pub(super) fn finish(self, index: usize, spans: &mut Vec<LinkSpan>) {
        spans.extend(self.spans.into_iter().map(|mut span| {
            span.field = index as u16;
            span
        }));
    }

    fn control(&mut self, word: &ControlWord<'_>) {
        let f = &mut self.format;
        match *word {
            ControlWord::Plain => *f = LinkFormat::default(),
            ControlWord::Bold(b) => f.bold = Some(b),
            ControlWord::Italic(b) => f.italic = Some(b),
            ControlWord::FontSize(n) => f.size = font_size(n).ok(),
            ControlWord::FontNumber(n) => f.font = u16::try_from(n).ok(),
            ControlWord::ColorForeground(n) => f.color = u16::try_from(n).ok(),
            ControlWord::Underline(true) => f.underline = Some(UnderlineStyle::Single),
            ControlWord::Underline(false) | ControlWord::UnderlineNone => {
                f.underline = Some(UnderlineStyle::None)
            },
            _ => {
                let mut state = State::default();
                if Parser::apply_style_property(&mut state, word).is_ok()
                    && state.formatting.underline != UnderlineStyle::None
                {
                    f.underline = Some(state.formatting.underline);
                }
            },
        }
    }
}
