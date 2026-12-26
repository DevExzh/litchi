//! Additional section settings stored together in the addressed SEPX.

use super::super::{edit::decoration, parts, spec::SECTION_PROPS};
use super::{
    Code, Error, FileFormat, PropValue, Props, Result, boolean, int, invalid, page_dimension,
    signed_twips, text, token, unsigned_twips,
};
use crate::node::Value;
use litchi_doc::body_text::SectionValue as V;
use litchi_doc::parts::numbering::NumberFormat;
use litchi_doc::parts::pap::{Border, BorderStyle};
use litchi_doc::section::LayoutField as F;
use litchi_doc::section::{
    BreakKind, FootnotePosition, LineNumberRestart, NoteNumberRestart as Restart, Protection,
    Section, TextFlow, VerticalJustification,
    borders::{ApplyTo, Borders, Depth, Offset},
};

static ADD_ALIASES: &[(&str, usize)] = &[
    ("break", 0),
    ("width", 1),
    ("height", 2),
    ("columns.count", 11),
    ("columns.space", 12),
    ("titlepg", 14),
    ("dir", 20),
    ("bidi", 20),
    ("pageNumberFormat", 15),
    ("pageNumberFmt", 15),
    ("pageNumberStart", 16),
    ("pageNumStart", 16),
    ("footnotePr.format", 35),
    ("footnotePr.restart", 36),
    ("footnotePr.position", 37),
    ("endnotePr.format", 38),
    ("endnotePr.restart", 39),
    ("endnotePr.position", 42),
];

pub(crate) fn section_name(name: &str) -> bool {
    super::super::spec::SPEC.elements[super::Kind::Section as usize]
        .aliases
        .iter()
        .any(|alias| name.eq_ignore_ascii_case(alias))
}

pub(super) fn add(
    doc: &super::Doc,
    paragraph: Option<super::Position>,
    node: &super::NewNode<'_>,
    limits: &super::SemanticLimits,
) -> Result<(super::WriteCommit, super::Path<'static>)> {
    if !matches!(node.placement(), None | Some(super::Placement::End)) {
        return Err(super::unsupported(
            "a section break is appended at the end of the body",
        ));
    }
    super::limit(super::LimitKind::Operations, 1, limits.max_operations())?;
    let props = node.props();
    let key = props.iter().next().map_or("", |(key, _)| key.as_str());
    let values = insertion_values(doc, props)?;
    let mut edit = doc.native_edit(limits).map_err(|e| state_error(e, key))?;
    let at = match paragraph {
        Some(view) => edit.split_section(doc.edit_position(view)?, &values),
        None => edit.append_section(&values),
    }
    .map_err(|e| layout_error(e, props, key))?;
    Ok((
        doc.publish(edit, 1, limits)?,
        super::top_path("section", at.get()),
    ))
}

pub(in crate::format::doc) fn move_break(
    node: &super::Node<'_>,
    nav: &super::Nav<'_>,
    placement: &super::Placement<'_>,
    limits: &super::SemanticLimits,
) -> Result<super::WriteCommit> {
    let doc = node.doc;
    use super::super::edit::add_position;
    use super::{LimitKind, Position, limit};
    let section = super::section_index(node)?;
    let count = doc.body_paragraph_count()?;
    let gap = add_position(nav, count, Some(placement))?;
    let blocks = doc.parsed().body_blocks()?;
    let after = matches!(placement, super::Placement::After(_)) || gap == count;
    let range = blocks
        .get_kind(
            litchi_doc::StoryBlockKind::Paragraph,
            Position::new(gap.saturating_sub(usize::from(after))),
        )
        .ok_or_else(|| Error::new(Code::PathNotFound, "the DOC body has no paragraphs"))?
        .cp_range();
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = doc.native_edit(limits)?;
    edit.move_section_break(
        section,
        if gap == 0 {
            0
        } else if after {
            range.end()
        } else {
            range.start()
        },
    )?;
    doc.publish(edit, 1, limits)
}

fn insertion_values(doc: &super::Doc, props: &Props<'_>) -> Result<Vec<V>> {
    let reader = doc.parsed();
    let section = reader
        .sections()
        .last()
        .ok_or_else(|| super::unsupported("the DOC has no final section"))?;
    super::section_values(
        props,
        section.page_borders,
        reader.page_border_lines(reader.sections().len() - 1),
        Some(section),
    )
}

impl super::Doc {
    /// Consecutive insertions inherit from the same unchanged final section.
    pub(crate) fn section_group(
        &self,
        items: &[crate::BatchItem<'_>],
        limits: &super::SemanticLimits,
        skip: Option<crate::batch::DocSkip>,
        report: &mut crate::transaction::DocReport<'_>,
    ) -> Option<(Option<super::WriteCommit>, usize)> {
        self.check_source_for_write().ok()?;
        let mut edit = self.native_edit(limits).ok()?;
        let mut group = edit.section_breaks().ok()?;
        let mut count = 0;
        let nav = super::Nav::new(self);
        for item in items {
            let Some((parent, node)) = item.doc_section_add() else {
                break;
            };
            let Ok(target) = crate::path::resolve::get(&nav, &parent) else {
                break;
            };
            if !matches!(
                target.element_kind(),
                super::Kind::Body | super::Kind::Document
            ) {
                break;
            }
            let mut at = None;
            let Ok((_, warnings)) =
                super::super::edit::skipping(node.props(), skip, true, &mut |props| {
                    let values = insertion_values(self, props)?;
                    let key = props.iter().next().map_or("", |(key, _)| key.as_str());
                    at = Some(
                        group
                            .append(&values)
                            .map_err(|e| layout_error(e.into(), props, key))?,
                    );
                    Ok(true)
                })
            else {
                break;
            };
            report(true, Some(super::top_path("section", at?.get())), warnings);
            count += 1;
        }
        if count == 0 {
            return Some((None, 0));
        }
        group.finish().ok()?;
        let commit = self.publish(edit, count, limits).ok()?;
        self.check_source_for_write().ok()?;
        Some((Some(commit), count))
    }
}

static NOTE_FIELDS: [F; 8] = [
    F::FootnoteFormat,
    F::FootnoteRestart,
    F::FootnotePosition,
    F::EndnoteFormat,
    F::EndnoteRestart,
    F::FootnoteStart,
    F::EndnoteStart,
    F::EndnotePosition,
];

type Lines = [Option<Border>; 4];

pub(in crate::format::doc) fn read(
    s: &Section,
    doc: &super::Doc,
    lines: Option<&Lines>,
    index: usize,
) -> Option<Value<'static>> {
    let b = &s.page_borders;
    let n = &s.notes;
    let reader = doc.parsed();
    if (35..=41).contains(&index) && reader.document_wide_notes() {
        let value = reader.layout_value(NOTE_FIELDS[index - 35])?;
        return Some(match index {
            35 | 38 => Value::Token(parts::number_format(
                NumberFormat::try_from(u8::try_from(value).ok()?).ok()?,
            )),
            36 | 39 => {
                Value::Token(["continuous", "eachSect", "eachPage"].get(usize::from(value))?)
            },
            37 => Value::Token(match value {
                1 => "pageBottom",
                2 => "beneath",
                _ => return None,
            }),
            _ => Value::Int(value.into()),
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
        42 => Value::Token(match reader.layout_value(F::EndnotePosition)? {
            3 => "docEnd",
            0 if n.show_endnotes_at_section_end => "sectEnd",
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
    adding: bool,
    gap: Option<&'a str>,
    source: (ApplyTo, Depth, Offset),
    lines: Option<&'a Lines>,
    borders: Borders,
    first: [Option<&'a PropValue<'a>>; SECTION_PROPS.len()],
    edges: Lines,
    all: Option<Border>,
}

impl<'a> Layout<'a> {
    pub(super) fn new(source: Borders, lines: Option<&'a Lines>, adding: bool) -> Self {
        Self {
            adding,
            gap: None,
            source: (source.apply_to, source.depth, source.offset_from),
            lines,
            borders: source,
            first: [None; SECTION_PROPS.len()],
            edges: [None; 4],
            all: None,
        }
    }

    #[inline(never)]
    pub(super) fn apply(
        &mut self,
        name: &'a str,
        value: &'a PropValue<'a>,
        out: &mut Vec<V>,
    ) -> Result<()> {
        let Some((i, spec)) = SECTION_PROPS
            .iter()
            .enumerate()
            .find(|(_, p)| p.access.set && name.eq_ignore_ascii_case(p.name))
            .or_else(|| {
                if !self.adding {
                    return None;
                }
                ADD_ALIASES
                    .iter()
                    .find(|(alias, _)| name.eq_ignore_ascii_case(alias))
                    .map(|&(_, i)| (i, &SECTION_PROPS[i]))
            })
        else {
            return Err(refused(name, "the DOC section property is not writable"));
        };
        let columns = if self.adding && i == 11 {
            value.as_text().and_then(|s| s.split_once(','))
        } else {
            None
        };
        if self.adding {
            if self.first[i].replace(value).is_some()
                || (i == 12 || columns.is_some()) && self.gap.replace(name).is_some()
            {
                return Err(refused(name, "repeated DOC section property"));
            }
            if i == 20
                && name.eq_ignore_ascii_case("bidi")
                && let Ok(rtl) = boolean(value, name)
            {
                out.push(V::RightToLeft(rtl));
                return Ok(());
            }
        } else if matches!(i, 17..=19 | 23..) && repeated(&mut self.first[i], name, value, spec.ty)?
        {
            return Ok(());
        }
        let key = name;
        if matches!(i, 22 | 33 | 34)
            && (value.is_null()
                || value.as_text().is_some_and(|s| {
                    s.eq_ignore_ascii_case("none") || (i != 34 && s.eq_ignore_ascii_case("off"))
                }))
        {
            if i == 22 {
                out.push(V::VerticalAlignment(VerticalJustification::Top));
                return Ok(());
            }
            return Err(refused(
                key,
                "use an explicit DOC section value instead of clearing this setting",
            ));
        }
        let token = if matches!(spec.ty, crate::value::ValueType::Token(_)) {
            token(value, spec.ty, key).map_err(|error| {
                let input = value.as_text().unwrap_or_default().trim();
                let known = match i {
                    33 => ["lrTbV", "tbRlV", "tbLrV", "tbV", "rlV", "lrV"].as_slice(),
                    15 | 35 | 38 => &crate::format::word::NUMBER_FORMATS[60..63],
                    37 => &["sectEnd"],
                    39 => &["eachPage"],
                    _ => &[],
                };
                if known.iter().any(|v| input.eq_ignore_ascii_case(v)) {
                    refused(key, "this Word setting has no equivalent DOC section value")
                } else {
                    error
                }
            })?
        } else {
            ""
        };
        let number = if matches!(i, 18 | 19 | 31 | 32 | 40 | 41) {
            let n = int(value, key)?;
            if self.adding && i == 18 && n == 0 {
                return Err(invalid("lineNumberCountBy must be positive", name));
            }
            let limit = match i {
                18 => 100,
                19 => 31680,
                40 | 41 => 16383,
                _ => 65535,
            };
            if (0..=limit).contains(&n) {
                n as u16
            } else if limit != 65535 && (0..=i64::from(i32::MAX)).contains(&n) {
                return Err(refused(key, "this number exceeds the DOC section field"));
            } else {
                return Err(invalid(
                    "expected a nonnegative number within the Word range",
                    key,
                ));
            }
        } else {
            0
        };
        let setting = match i {
            0 => V::Break(match token {
                "continuous" => BreakKind::Continuous,
                "nextColumn" => BreakKind::NewColumn,
                "evenPage" => BreakKind::EvenPage,
                "oddPage" => BreakKind::OddPage,
                _ => BreakKind::NewPage,
            }),
            1 => V::PageWidth(page_dimension(value, key)?),
            2 => V::PageHeight(page_dimension(value, key)?),
            3 => V::Landscape(token == "landscape"),
            4 => V::MarginTop(signed_twips(value, key)?),
            5 => V::MarginBottom(signed_twips(value, key)?),
            6 => V::MarginLeft(unsigned_twips(value, key)?),
            7 => V::MarginRight(unsigned_twips(value, key)?),
            8 => V::HeaderDistance(unsigned_twips(value, key)?),
            9 => V::FooterDistance(unsigned_twips(value, key)?),
            10 => V::Gutter(unsigned_twips(value, key)?),
            11 => {
                let count = if let Some((n, gap)) = columns {
                    out.push(V::ColumnSpace(unsigned_twips(&gap.into(), key)?));
                    int(&n.into(), key)?
                } else {
                    int(value, key)?
                };
                match count {
                    1..=44 => V::Columns(count as u16),
                    45 if self.adding => {
                        return Err(refused(key, "a DOC section has at most 44 columns"));
                    },
                    _ => return Err(invalid("a DOC section has 1 through 44 columns", key)),
                }
            },
            12 => V::ColumnSpace(unsigned_twips(value, key)?),
            13 => V::ColumnSeparator(boolean(value, key)?),
            20 => V::RightToLeft(token == "rtl"),
            21 => V::RightToLeftGutter(boolean(value, key)?),
            15 => V::PageNumberFormat(number_format(token, key)?),
            16 => {
                let clear = value.is_null()
                    || value.as_text().is_some_and(|v| {
                        v.eq_ignore_ascii_case("none") || v.eq_ignore_ascii_case("off")
                    });
                V::PageNumberStart(if clear {
                    None
                } else {
                    let number = int(value, key)?;
                    if self.adding
                        && (i64::from(V::MAX_PAGE_START) + 1..=i64::from(i32::MAX))
                            .contains(&number)
                    {
                        return Err(refused(key, "this number exceeds the DOC section field"));
                    }
                    Some(
                        u32::try_from(number)
                            .ok()
                            .filter(|&n| n <= V::MAX_PAGE_START)
                            .ok_or_else(|| {
                                invalid("DOC page start must be between 0 and 32766", key)
                            })?,
                    )
                })
            },
            14 => V::TitlePage(boolean(value, key)?),
            22 => V::VerticalAlignment(match token {
                "center" => VerticalJustification::Center,
                "both" => VerticalJustification::Justified,
                "bottom" => VerticalJustification::Bottom,
                _ => VerticalJustification::Top,
            }),
            17 => V::LineRestart(match token {
                "restartPage" => LineNumberRestart::EachPage,
                "restartSection" => LineNumberRestart::EachSection,
                _ => LineNumberRestart::Continuous,
            }),
            18 => V::LineInterval(number),
            19 => V::LineDistance(number),
            23..=27 => {
                let wire = if i == 23 {
                    if token == "box" {
                        "single;32;auto"
                    } else {
                        "none"
                    }
                } else {
                    text(value, key)?
                };
                let line =
                    decoration::border(wire, spec.name).map_err(|e| e.with_property_wire(key))?;
                if i == 23 {
                    self.all = Some(line);
                } else {
                    let side = i - 24;
                    let old = self.lines.and_then(|l| l[side]);
                    if !(2..=96).contains(&line.width)
                        && !old.is_some_and(|b| {
                            Border {
                                shadow: false,
                                frame: false,
                                ..b
                            } == line
                        })
                    {
                        return Err(invalid(
                            "page border width must be 2 through 96 eighths of a point",
                            key,
                        ));
                    }
                    self.edges[side] = Some(line);
                }
                return Ok(());
            },
            28 => {
                self.borders.offset_from = if token == "page" {
                    Offset::PageEdge
                } else {
                    Offset::Text
                };
                return Ok(());
            },
            29 => {
                self.borders.depth = if token == "front" {
                    Depth::InFront
                } else {
                    Depth::Behind
                };
                return Ok(());
            },
            30 => {
                self.borders.apply_to = match token {
                    "firstPage" => ApplyTo::FirstPage,
                    "notFirstPage" => ApplyTo::AllButFirstPage,
                    _ => ApplyTo::AllPages,
                };
                return Ok(());
            },
            31 => V::FirstTray(number),
            32 => V::OtherTray(number),
            33 => V::TextFlow(match token {
                "tbRl" => TextFlow::TopToBottomAsian,
                "btLr" => TextFlow::BottomToTop,
                _ => TextFlow::HorizontalNonAsian,
            }),
            34 => V::FormProtection(boolean(value, key)?),
            36 | 39 => {
                let mode = match token {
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
            35 => V::FootnoteFormat(number_format(token, key)?),
            38 => V::EndnoteFormat(number_format(token, key)?),
            37 => V::FootnotePosition(if token == "beneath" {
                FootnotePosition::BeneathText
            } else {
                FootnotePosition::BottomOfPage
            }),
            40 => V::FootnoteStart(number),
            41 => V::EndnoteStart(number),
            42 => V::EndnotesAtDocumentEnd(token == "docEnd"),
            _ => return Err(refused(name, "the DOC section property is not writable")),
        };
        out.push(setting);
        Ok(())
    }

    pub(super) fn complete_break(
        &self,
        section: &Section,
        values: &mut Vec<V>,
        props: &Props<'_>,
    ) -> Result<()> {
        if let Some(key) = self.gap
            && section.columns.equal().is_none()
            && !values
                .iter()
                .any(|v| matches!(v, V::Columns(n) if usize::from(*n) != section.columns.count()))
        {
            return Err(refused(key, "unequal columns have individual gaps"));
        }
        if self.first[0].is_none() {
            values.push(V::Break(BreakKind::NewPage));
        }
        super::super::metadata::orient(
            (
                section.page.width_twips,
                section.page.height_twips,
                section.page.orientation == litchi_doc::section::PageOrientation::Landscape,
            ),
            values,
            props,
        )
    }

    #[inline(never)]
    pub(super) fn finish(self, values: &mut Vec<V>, props: &Props<'_>) -> Result<()> {
        if values.iter().any(|v| matches!(v, V::LineInterval(0)))
            && (self.first[17].is_some() || self.first[19].is_some())
        {
            return Err(refused(
                spelling(props, "lineNumberCountBy"),
                "zero disables the requested line numbering",
            ));
        }
        let b = self.borders;
        if self.all.is_some_and(|line| line.style == BorderStyle::None)
            && self.first[24..=30].iter().any(Option::is_some)
        {
            return Err(refused(
                spelling(props, "pgBorders"),
                "clearing page borders conflicts with an explicit border setting",
            ));
        }
        for (side, old) in [b.top, b.left, b.bottom, b.right].into_iter().enumerate() {
            self.finish_edge(values, side, old.is_some());
        }
        if (b.apply_to, b.depth, b.offset_from) != self.source {
            values.push(V::BorderPlacement(b.apply_to, b.depth, b.offset_from));
        }
        Ok(())
    }
    // All four sides have the same precedence and flag preservation rules.
    #[inline(never)]
    fn finish_edge(&self, values: &mut Vec<V>, side: usize, had_border: bool) {
        // As in DOCX, explicit sides take precedence over the box,
        // independently of the order in which they were supplied.
        let Some(mut line) = self.edges[side].or(self.all) else {
            return;
        };
        let actual = self.lines.and_then(|l| l[side]);
        if line.style == BorderStyle::None && actual.is_none() && !had_border {
            return;
        }
        if let Some(edge) = actual
            && line.style != BorderStyle::None
        {
            line.shadow = edge.shadow;
            line.frame = edge.frame;
        }
        values.push(V::PageBorder(side as u8, line));
    }
}

/// Remember the first wire value by property index. A matching repeat
/// contributes no second assignment, even when the key changes case.
pub(in crate::format::doc) fn repeated<'a>(
    first: &mut Option<&'a PropValue<'a>>,
    key: &str,
    value: &'a PropValue<'a>,
    ty: crate::value::ValueType,
) -> Result<bool> {
    match first {
        Some(previous) if *previous != value => {
            let equal = previous.with_coerced(ty, |a| value.with_coerced(ty, |b| Ok(a == b)));
            if matches!(equal, Ok(true)) {
                Ok(true)
            } else {
                Err(refused(
                    key,
                    "the values for this repeated DOC property differ",
                ))
            }
        },
        Some(_) => Ok(true),
        None => {
            *first = Some(value);
            Ok(false)
        },
    }
}

#[cold]
#[inline(never)]
pub(in crate::format::doc) fn refused(key: &str, message: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, message)
        .with_property_wire(key)
        .with_format(FileFormat::Doc)
}

#[cold]
#[inline(never)]
pub(in crate::format::doc) fn spelling<'p>(
    props: &'p Props<'_>,
    canonical: &'static str,
) -> &'p str {
    props
        .iter()
        .find(|(k, _)| {
            super::super::metadata::setting_name(k.as_str()).eq_ignore_ascii_case(canonical)
                || ADD_ALIASES.iter().any(|&(alias, index)| {
                    SECTION_PROPS[index].name == canonical && k.eq_ignore_ascii_case(alias)
                })
        })
        .map_or(canonical, |(k, _)| k.as_str())
}

#[cold]
pub(in crate::format::doc) fn state_error(error: Error, key: &str) -> Error {
    match error.code() {
        Code::DocumentProtected => {
            let refusal = refused(key, "the DOC is protected against this change");
            match error.suggestion() {
                Some(hint) => refusal.with_suggestion(hint.to_owned()),
                None => refusal,
            }
        },
        Code::UnsupportedCapability | Code::UnsupportedProperty => {
            refused(key, "the current DOC cannot store this property")
        },
        _ => error.with_property_wire(key),
    }
}

#[cold]
pub(in crate::format::doc) fn layout_error(
    err: litchi_doc::package::edit::Error,
    props: &Props<'_>,
    key: &str,
) -> Error {
    use litchi_doc::body_text::{Error as Body, Refusal as R};
    if let litchi_doc::package::edit::Error::Body(Body::Refused(reason)) = &err {
        let (field, message) = match reason {
            R::MissingLayoutField(F::CharSpacingControl) => {
                return refused(
                    spelling(props, "charSpacingControl"),
                    "DOC requires a Word 97 DOP and Word does not retain Japanese kana compression",
                );
            },
            R::MissingLayoutField(F::BookFoldPrinting) => {
                return refused(
                    spelling(props, "bookFoldPrinting"),
                    "book folding requires a Word 2002 DOP and cannot be disabled while reverse folding is enabled",
                );
            },
            R::MissingLayoutField(f) => {
                (f, "the DOC document properties do not contain this field")
            },
            R::DocumentWideNote(f) => (f, "this note setting would also change other sections"),
            R::InactiveNoteStart(f) => {
                (f, "a DOC section note start requires continuous numbering")
            },
            R::TrackedText => {
                return refused(
                    key,
                    "resolve the section's tracked changes before editing its layout",
                );
            },
            _ => return state_error(err.into(), key),
        };
        let name = match field {
            F::MirrorMargins => spelling(props, "mirrorMargins"),
            F::FacingPages => spelling(props, "evenAndOddHeaders"),
            F::AutoHyphenation => spelling(props, "autoHyphenation"),
            F::TabStop => spelling(props, "defaultTabStop"),
            _ if let Some(i) = super::super::metadata::PREFERENCES
                .iter()
                .position(|v| v == field) =>
            {
                spelling(props, super::super::spec::DOCUMENT_PROPS[48 + i].name)
            },
            _ => NOTE_FIELDS
                .iter()
                .position(|v| v == field)
                .map_or(key, |i| spelling(props, SECTION_PROPS[i + 35].name)),
        };
        return refused(name, message);
    }
    state_error(err.into(), key)
}

/// A new DOC has one section. Collect representable properties even when
/// an unrelated border or note setting needs a warning.
#[inline(never)]
pub(crate) fn replay_section(doc: &super::Doc, index: usize) -> (Props<'static>, bool) {
    use crate::Key;
    let reader = doc.parsed();
    let sections = reader.sections();
    let mut props = Props::new();
    let Some(s) = sections.get(index) else {
        return (props, !sections.is_empty());
    };
    let lines = reader.page_border_lines(index);
    let multiple = sections.len() > 1;
    let b = &s.page_borders;
    // The flat replay restores only the settings below. Check other
    // layout fields on the already parsed section without building props.
    let mut skipped = !multiple
        && (s.page.vertical_justification != VerticalJustification::Top
            || s.break_kind != BreakKind::NewPage
            || s.page_numbering != Default::default()
            || s.columns.equal() != Some((1, 720, false))
            || s.behavior.right_to_left
            || s.behavior.right_to_left_gutter)
        || s.columns.equal().is_none()
        || [b.top, b.left, b.bottom, b.right]
            .iter()
            .flatten()
            .any(|e| matches!(e.style, litchi_doc::section::borders::Style::Art(_)));
    if s.behavior.different_first_page {
        props.push(Key::wire("titlePage"), true);
    }
    for (i, spec) in SECTION_PROPS.iter().enumerate() {
        let v = match i {
            0 | 11..=13 | 15..=16 | 20..=22 if multiple => super::super::marks::section_value(s, i),
            42 if multiple => {
                skipped |= matches!(read(s, doc, lines, i), Some(Value::Token("docEnd")));
                continue;
            },
            6 | 7 if multiple && !reader.explicit_side_margins(index)[i - 6] => continue,
            1..=10 if s.page != Default::default() || multiple && matches!(i, 6 | 7) => {
                // Gutter is a full unsigned word, even in files whose
                // other page dimensions have been range checked.
                if i == 10 && s.page.margins.gutter_twips > 31_680 {
                    skipped = true;
                    continue;
                }
                super::super::marks::section_value(s, i)
            },
            17..=19 if s.line_numbering.interval > 0 => super::super::marks::section_value(s, i),
            24..=27 => {
                let Some(edge) = lines.and_then(|l| l[i - 24]) else {
                    continue;
                };
                if !(2..=96).contains(&edge.width) {
                    skipped = true;
                    continue;
                }
                skipped |= edge.shadow || edge.frame;
                read(s, doc, lines, i)
            },
            28..=30
                if b.apply_to != ApplyTo::AllPages
                    || b.depth != Depth::InFront
                    || b.offset_from != Offset::Text
                    || [b.top, b.left, b.bottom, b.right]
                        .iter()
                        .any(Option::is_some) =>
            {
                read(s, doc, lines, i)
            },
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
                        if !matches!(
                            read(s, doc, lines, if i == 40 { 36 } else { 39 }),
                            Some(Value::Token("continuous"))
                        ) =>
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
            let prop = super::super::metadata::replay_value(v);
            props.push(Key::wire(spec.name), prop);
        }
    }
    if multiple {
        // The source can carry a printer or layout value outside the
        // writer's range. Omit just that key, while preserving other edges
        // and settings. Each key occurs at most once in the fixed schema.
        let page = &s.page;
        let landscape = page.orientation == litchi_doc::section::PageOrientation::Landscape;
        if index + 1 < sections.len()
            && page.width_twips != page.height_twips
            && (page.width_twips > page.height_twips) != landscape
        {
            props.retain(&mut |key, _| key != "orientation");
        }
        while let Err(error) = super::section_values(&props, Default::default(), None, Some(s)) {
            skipped = true;
            let before = props.len();
            props.retain(&mut |key, _| Some(key) != error.property_wire());
            if props.len() == before {
                return (Props::new(), true);
            }
        }
    }
    (props, skipped)
}
