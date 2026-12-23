//! Additional section settings stored together in the addressed SEPX.

use super::super::{edit::decoration, parts, spec::SECTION_PROPS};
use super::{PropValue, Result, boolean, int, invalid, text, token};
use crate::node::Value;
use litchi_doc::body_text::SectionValue as V;
use litchi_doc::parts::pap::{Border, BorderStyle};
use litchi_doc::parts::{
    document_properties::{EndnotePlacement, FootnotePlacement, NoteNumberingRestart},
    numbering::NumberFormat,
};
use litchi_doc::section::{
    FootnotePosition, LineNumberRestart, NoteNumberRestart as Restart, Protection, Section,
    TextFlow,
    borders::{ApplyTo, Borders, Depth, Offset},
};

type Lines = [Option<Border>; 4];

pub(in crate::format::doc) fn read(
    s: &Section,
    doc: &super::Doc,
    lines: Option<&Lines>,
    index: usize,
) -> Option<Value<'static>> {
    let b = &s.page_borders;
    let n = &s.notes;
    let dop = || doc.parsed().document_properties().ok().flatten();
    // Through Word 2000 these are document-wide fields, even when an
    // imported file also has modern section overrides.
    if (35..=41).contains(&index)
        && let Some(d) = dop().filter(|d| d.version().byte_len() <= 544)
    {
        let b = d.base();
        return Some(match index {
            35 | 38 => {
                let offset = if index == 35 { 408 } else { 410 };
                let code = d.extension_bytes().get(offset..offset + 2)?;
                if code[1] != 0 {
                    return None;
                }
                Value::Token(parts::number_format(NumberFormat::try_from(code[0]).ok()?))
            },
            36 | 39 => Value::Token(
                match if index == 36 {
                    b.footnote_numbering_restart()
                } else {
                    b.endnote_numbering_restart()
                } {
                    NoteNumberingRestart::Continuous => "continuous",
                    NoteNumberingRestart::EachSection => "eachSect",
                    NoteNumberingRestart::EachPage => "eachPage",
                },
            ),
            37 => Value::Token(match b.footnote_placement() {
                FootnotePlacement::BeneathText => "beneath",
                FootnotePlacement::PageBottom => "pageBottom",
                FootnotePlacement::SectionEnd => return None,
            }),
            40 => Value::Int(b.footnote_start().into()),
            _ => Value::Int(b.endnote_start().into()),
        });
    }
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
        35 => Value::Token(parts::number_format(n.footnote_number_format)),
        36 => restart(n.footnote_restart),
        37 => Value::Token(if n.footnote_position == FootnotePosition::BeneathText {
            "beneath"
        } else {
            "pageBottom"
        }),
        38 => Value::Token(parts::number_format(n.endnote_number_format)),
        39 => restart(n.endnote_restart),
        40 if n.footnote_restart == Restart::Continuous => {
            Value::Int(n.footnote_offset_operand.into())
        },
        41 if n.endnote_restart == Restart::Continuous => {
            Value::Int(n.endnote_offset_operand.into())
        },
        42 => Value::Token(match dop()?.base().endnote_placement() {
            EndnotePlacement::DocumentEnd => "docEnd",
            EndnotePlacement::SectionEnd if n.show_endnotes_at_section_end => "sectEnd",
            _ => return None,
        }),
        43 => Value::Bool(s.columns.equal().is_some()),
        44 => {
            let mut spaces = String::new();
            for gap in s
                .columns
                .unequal_columns()?
                .iter()
                .filter_map(|c| c.spacing_after_twips())
            {
                if !spaces.is_empty() {
                    spaces.push(',');
                }
                spaces.push_str(&gap.to_string());
            }
            return (!spaces.is_empty()).then(|| Value::Text(spaces.into()));
        },
        _ => return None,
    })
}

pub(super) fn number_format(name: &str, key: &str) -> Result<NumberFormat> {
    (0..=u8::MAX)
        .filter_map(|code| NumberFormat::try_from(code).ok())
        .find(|&format| parts::number_format(format).eq_ignore_ascii_case(name))
        .ok_or_else(|| invalid("unknown DOC number format", key))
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
                    if line.style == BorderStyle::None && actual.is_none() && old.is_none() {
                        continue;
                    }
                    // Shadow and frame are not in the wire spelling.
                    let mut edge = line;
                    if let Some(b) = actual
                        && line.style != BorderStyle::None
                    {
                        edge.shadow = b.shadow;
                        edge.frame = b.frame;
                    }
                    out.push(V::PageBorder(side as u8, edge));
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
            35 => V::FootnoteFormat(number_format(get()?, key)?),
            38 => V::EndnoteFormat(number_format(get()?, key)?),
            37 => V::FootnotePosition(if get()? == "beneath" {
                FootnotePosition::BeneathText
            } else {
                FootnotePosition::BottomOfPage
            }),
            40 => V::FootnoteStart(number()?),
            41 => V::EndnoteStart(number()?),
            42 => V::EndnotesAtDocumentEnd(get()? == "docEnd"),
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

/// A new DOC has one section. Collect representable properties even when
/// an unrelated border or note setting needs a warning.
pub(crate) fn replay_section(doc: &super::Doc) -> (super::Props<'static>, bool) {
    use crate::Key;
    let reader = doc.parsed();
    let sections = reader.sections();
    let mut props = super::Props::new();
    let [s] = sections else {
        return (props, !sections.is_empty());
    };
    let lines = reader.page_border_lines(0);
    let b = &s.page_borders;
    let mut skipped = s.columns.unequal_columns().is_some()
        || [b.top, b.left, b.bottom, b.right]
            .iter()
            .flatten()
            .any(|e| matches!(e.style, litchi_doc::section::borders::Style::Art(_)));
    for (i, spec) in SECTION_PROPS.iter().enumerate().skip(17) {
        let v = match i {
            17..=19 if s.line_numbering.interval > 0 => super::super::marks::section_value(s, i),
            24..=27 => {
                let Some(edge) = lines.and_then(|l| l[i - 24]) else {
                    continue;
                };
                if matches!(edge.style, BorderStyle::Inset | BorderStyle::Outset) {
                    skipped = true;
                    continue;
                }
                skipped |= edge.shadow || edge.frame;
                read(s, doc, lines, i)
            },
            28..=30 if *b != Borders::default() => read(s, doc, lines, i),
            31..=32 if s.paper != Default::default() => read(s, doc, lines, i),
            33 if s.text_flow != TextFlow::default() => {
                let flow = read(s, doc, lines, i);
                skipped |= flow.is_none();
                flow
            },
            34 if s.behavior.protection != Protection::DocumentDefault => read(s, doc, lines, i),
            35..=42 => {
                let v = read(s, doc, lines, i);
                // A fresh DOC uses continuous numbering from one. Older
                // documents can restart at a custom value which a modern
                // SEPX would ignore.
                match (i, v.as_ref()) {
                    (35, Some(Value::Token("decimal")))
                    | (38, Some(Value::Token("lowerRoman")))
                    | (36 | 39, Some(Value::Token("continuous")))
                    | (37, Some(Value::Token("pageBottom")))
                    | (40 | 41, Some(Value::Int(1)))
                    | (42, Some(Value::Token("sectEnd"))) => continue,
                    (39, Some(Value::Token("eachPage"))) | (35..=39 | 42, None) => {
                        skipped = true;
                        continue;
                    },
                    (40 | 41, Some(_))
                        if read(s, doc, lines, if i == 40 { 36 } else { 39 })
                            != Some(Value::Token("continuous")) =>
                    {
                        skipped = true;
                        continue;
                    },
                    _ => v,
                }
            },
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
    (props, skipped)
}
