//! Additional section settings stored together in the addressed SEPX.

use super::super::{edit::decoration, parts, spec::SECTION_PROPS};
use super::{PropValue, Result, boolean, int, invalid, text, token};
use crate::node::Value;
use litchi_doc::body_text::SectionValue as V;
use litchi_doc::parts::pap::{Border, BorderStyle};
use litchi_doc::section::{
    FootnotePosition, LineNumberRestart, NoteNumberRestart as Restart, Protection, Section,
    TextFlow,
    borders::{ApplyTo, Borders, Depth, Offset},
};

type Lines = [Option<Border>; 4];

pub(in crate::format::doc) fn read(
    s: &Section,
    lines: Option<&Lines>,
    index: usize,
) -> Option<Value<'static>> {
    let b = &s.page_borders;
    let n = &s.notes;
    let restart = |mode| {
        Value::Token(match mode {
            Restart::Continuous => "continuous",
            Restart::EachSection => "eachSect",
            Restart::EachPage => "eachPage",
        })
    };
    Some(match index {
        24..=27 => return parts::border_value(lines?[index - 24]?),
        28 => Value::Token(if b.offset_from == Offset::Text {
            "text"
        } else {
            "page"
        }),
        29 => Value::Token(if b.depth == Depth::InFront {
            "front"
        } else {
            "back"
        }),
        30 => Value::Token(match b.apply_to {
            ApplyTo::AllPages => "allPages",
            ApplyTo::FirstPage => "firstPage",
            ApplyTo::AllButFirstPage => "notFirstPage",
        }),
        31 => Value::Int(s.paper.first_page_source?.into()),
        32 => Value::Int(s.paper.other_page_source?.into()),
        33 => Value::Token(match s.text_flow {
            TextFlow::HorizontalNonAsian => "lrTb",
            TextFlow::TopToBottomAsian => "tbRl",
            TextFlow::BottomToTop => "btLr",
            _ => return None,
        }),
        34 if s.behavior.protection != Protection::DocumentDefault => {
            Value::Bool(s.behavior.protection == Protection::Protected)
        },
        35 => Value::Text(parts::number_format(n.footnote_number_format).into()),
        36 => restart(n.footnote_restart),
        37 => Value::Token(if n.footnote_position == FootnotePosition::BeneathText {
            "beneath"
        } else {
            "pageBottom"
        }),
        38 => Value::Text(parts::number_format(n.endnote_number_format).into()),
        39 => restart(n.endnote_restart),
        _ => return None,
    })
}

pub(super) struct Layout<'a> {
    source: &'a Section,
    lines: Option<&'a Lines>,
    borders: Borders,
    seen: u64,
}

impl<'a> Layout<'a> {
    pub(super) fn new(source: &'a Section, lines: Option<&'a Lines>) -> Self {
        Self {
            source,
            lines,
            borders: source.page_borders,
            seen: 0,
        }
    }

    pub(super) fn apply(
        &mut self,
        name: &str,
        value: &PropValue<'_>,
        out: &mut Vec<V>,
    ) -> Result<bool> {
        let Some((i, spec)) = SECTION_PROPS
            .iter()
            .enumerate()
            .find(|(_, p)| name.eq_ignore_ascii_case(p.name))
        else {
            return Ok(false);
        };
        if i < 17 || (20..23).contains(&i) {
            return Ok(false);
        }
        let key = spec.name;
        let mask = if i == 23 { 15 << 24 } else { 1 << i };
        if self.seen & mask != 0 {
            return Err(invalid("repeated or overlapping section setting", key));
        }
        self.seen |= mask;
        let get = || token(value, spec.ty, key);
        let number = || {
            u16::try_from(int(value, key)?)
                .map_err(|_| invalid("expected an unsigned 16-bit integer", key))
        };
        let n = &self.source.notes;
        let setting = match i {
            17 => V::LineRestart(match get()? {
                "restartPage" => LineNumberRestart::EachPage,
                "restartSection" => LineNumberRestart::EachSection,
                _ => LineNumberRestart::Continuous,
            }),
            18 => V::LineInterval(number()?),
            19 => V::LineDistance(number()?),
            23..=27 => {
                let line = decoration::border(
                    if i == 23 {
                        if get()? == "box" { "single" } else { "none" }
                    } else {
                        text(value, key)?
                    },
                    key,
                )?;
                let stored = &self.source.page_borders;
                for (side, old) in [stored.top, stored.left, stored.bottom, stored.right]
                    .into_iter()
                    .enumerate()
                {
                    if i != 23 && i != 24 + side {
                        continue;
                    }
                    let actual = self.lines.and_then(|lines| lines[side]);
                    if actual.is_some_and(|b| {
                        Border {
                            shadow: false,
                            frame: false,
                            ..b
                        } == line
                    }) || (line.style == BorderStyle::None && actual.is_none() && old.is_none())
                    {
                        continue;
                    }
                    out.push(V::PageBorder(side as u8, line));
                }
                return Ok(true);
            },
            28 => {
                self.borders.offset_from = if get()? == "page" {
                    Offset::PageEdge
                } else {
                    Offset::Text
                };
                return Ok(true);
            },
            29 => {
                self.borders.depth = if get()? == "front" {
                    Depth::InFront
                } else {
                    Depth::Behind
                };
                return Ok(true);
            },
            30 => {
                self.borders.apply_to = match get()? {
                    "firstPage" => ApplyTo::FirstPage,
                    "notFirstPage" => ApplyTo::AllButFirstPage,
                    _ => ApplyTo::AllPages,
                };
                return Ok(true);
            },
            31 => V::FirstTray(number()?),
            32 => V::OtherTray(number()?),
            33 => V::TextFlow(match get()? {
                "tbRl" => TextFlow::TopToBottomAsian,
                "btLr" => TextFlow::BottomToTop,
                _ => TextFlow::HorizontalNonAsian,
            }),
            34 => V::FormProtection(boolean(value, key)?),
            36 | 39 => {
                let mode = match get()? {
                    "eachSect" => Restart::EachSection,
                    "eachPage" => Restart::EachPage,
                    _ => Restart::Continuous,
                };
                if i == 36 {
                    V::FootnoteRestart(mode)
                } else {
                    V::EndnoteRestart(mode)
                }
            },
            37 => {
                let position = if get()? == "beneath" {
                    FootnotePosition::BeneathText
                } else {
                    FootnotePosition::BottomOfPage
                };
                if position == n.footnote_position {
                    return Ok(true);
                }
                V::FootnotePosition(position)
            },
            _ => return Ok(false),
        };
        out.push(setting);
        Ok(true)
    }

    pub(super) fn finish(self, values: &mut Vec<V>) {
        let b = self.borders;
        if b != self.source.page_borders {
            values.push(V::BorderPlacement(b.apply_to, b.depth, b.offset_from));
        }
    }
}

/// Only the existing final section can be addressed on a freshly created DOC.
/// Compare the parsed fields before allocating any replay properties.
pub(crate) fn replay_section(doc: &super::Doc) -> Option<super::Props<'static>> {
    use crate::Key;
    let reader = doc.parsed();
    let sections = reader.sections();
    let mut props = super::Props::new();
    let [s] = sections else {
        return sections.is_empty().then_some(props);
    };
    let lines = reader.page_border_lines(0);
    let b = &s.page_borders;
    if lines.is_some_and(|edges| {
        edges.iter().flatten().any(|e| {
            !matches!(e.width, 2..=96)
                || matches!(e.style, BorderStyle::Inset | BorderStyle::Outset)
                || e.shadow
                || e.frame
        })
    }) || [b.top, b.left, b.bottom, b.right]
        .iter()
        .flatten()
        .any(|e| matches!(e.style, litchi_doc::section::borders::Style::Art(_)))
    {
        return None;
    }
    for (i, spec) in SECTION_PROPS.iter().enumerate().skip(17) {
        let v = match i {
            17..=19 if s.line_numbering.interval > 0 => super::super::marks::section_value(s, i),
            24..=30 if lines.is_some() || *b != Borders::default() => read(s, lines, i),
            31..=32 if s.paper != Default::default() => read(s, lines, i),
            33 if s.text_flow != TextFlow::default() => Some(read(s, lines, i)?),
            34 if s.behavior.protection != Protection::DocumentDefault => read(s, lines, i),
            35..=39 if s.notes != Default::default() => read(s, lines, i),
            _ => continue,
        };
        if let Some(v) = v {
            let key = Key::wire(spec.name);
            match v {
                Value::Int(n) => props.push(key, n),
                Value::Bool(flag) => props.push(key, flag),
                _ => props.push(key, v.to_string()),
            }
        }
    }
    Some(props)
}
