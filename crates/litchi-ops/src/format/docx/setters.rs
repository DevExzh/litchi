//! Typed DOCX property setters used by the unified write registry.
//!
//! The setters deliberately operate on the leaf's public direct-property
//! models.  The transaction owns the XML splice and preservation rules;
//! this module only performs the scalar-to-model conversion that the
//! registry has already admitted.

pub(crate) mod character;
pub(super) mod table;
pub(crate) mod text_effects;
use character::Character;
use litchi_docx::color::Theme;
use litchi_docx::paragraph::{LineSpacingRule, RunUnderline, RunUnderlineColor};
use litchi_docx::properties::{self as direct, Fonts, Indentation, Language};

use crate::error::{Code, Error, Result};
use crate::value::{Base, Length, LengthContext, Scalar, Scheme, parse_number};

/// Scalar assignments for the guarded table and cell editor.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum LayoutKey {
    Top,
    Left,
    Bottom,
    Right,
    Align,
    Layout,
    VerticalAlign,
    Width,
    CellWidth,
    Look,
    Flag(u8),
    Padding,
    Direction,
    Indent,
    CellSpacing,
    RowBandSize,
    ColumnBandSize,
    Caption,
    Description,
    TextDirection,
}

impl LayoutKey {
    pub(super) fn apply(
        self,
        update: &mut direct::TablePropertyUpdate,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        let bad = || invalid("invalid table layout value");
        let number = || match value {
            Some(Scalar::Int(n)) => Ok(n),
            _ => Err(bad()),
        };
        let token = || match value {
            Some(Scalar::Token(raw)) => Ok(raw),
            _ => Err(bad()),
        };
        let layout = &mut update.layout;
        let string = || text(value)?.ok_or_else(bad);
        match self {
            Self::Padding => {
                let n = Some(direct::Twips(number()?));
                (layout.top, layout.bottom, layout.left, layout.right) = (n, n, n, n);
            },
            Self::Direction => update.bidi_visual = Some(token()? == "rtl"),
            Self::Look => {
                if value.is_none() {
                    update.clear_look = true;
                    return Ok(());
                }
                let raw = string()?.trim();
                let raw = raw
                    .strip_prefix("0x")
                    .or_else(|| raw.strip_prefix("0X"))
                    .unwrap_or(raw);
                if !(1..=4).contains(&raw.len()) || !raw.bytes().all(|b| b.is_ascii_hexdigit()) {
                    return Err(invalid("tblLook requires one to four hexadecimal digits"));
                }
                update.look.value = Some(u16::from_str_radix(raw, 16).map_err(|_| bad())?);
            },
            Self::Flag(index) => {
                let on = bool_value(value)?.ok_or_else(bad)?;
                let look = &mut update.look;
                let slot = match index {
                    0 => &mut look.first_row,
                    1 => &mut look.last_row,
                    2 => &mut look.first_column,
                    3 => &mut look.last_column,
                    4 => &mut look.no_horizontal_band,
                    _ => &mut look.no_vertical_band,
                };
                *slot = Some(on ^ (index >= 4));
            },
            Self::CellWidth => {
                update.clear_cell_width = value.is_none();
                update.cell_width = text(value)?.map(super::nested::cell_width).transpose()?;
            },
            Self::Top => layout.top = Some(direct::Twips(number()?)),
            Self::Bottom => layout.bottom = Some(direct::Twips(number()?)),
            Self::Left => layout.left = Some(direct::Twips(number()?)),
            Self::Right => layout.right = Some(direct::Twips(number()?)),
            Self::Align => {
                layout.justification =
                    Some(direct::TableJustification::from_xml(token()?).ok_or_else(bad)?);
            },
            Self::Layout => {
                layout.layout = Some(direct::TableLayout::from_xml(token()?).ok_or_else(bad)?);
            },
            Self::VerticalAlign => {
                layout.vertical_align =
                    Some(direct::VerticalJc::from_xml(token()?).ok_or_else(bad)?);
            },
            Self::Width => update.width = Some(table_width(string()?).ok_or_else(bad)?),
            Self::Indent => {
                let raw = string()?;
                update.indent = table_twips(raw).map(direct::Twips);
                update.preserve_indent_percent = if update.indent.is_some() {
                    None
                } else if let Some(direct::Width::Percent(n)) = table_width(raw) {
                    Some(n)
                } else {
                    return Err(bad());
                };
            },
            Self::CellSpacing => update.cell_spacing = Some(direct::Twips(number()?)),
            Self::RowBandSize | Self::ColumnBandSize => {
                let count = u32::try_from(number()?).map_err(|_| bad())?;
                if self == Self::RowBandSize {
                    update.row_band_size = Some(count);
                } else {
                    update.column_band_size = Some(count);
                }
            },
            Self::Caption => update.caption = Some(string()?.to_owned()),
            Self::Description => update.description = Some(string()?.to_owned()),
            Self::TextDirection => {
                update.text_direction =
                    Some(direct::TextDirection::from_xml(token()?).ok_or_else(bad)?);
            },
        }
        Ok(())
    }
}

fn conditional_style(input: Option<Scalar<'_>>) -> Result<Option<direct::ConditionalStyle>> {
    text(input)?
        .map(|s| {
            direct::ConditionalStyle::from_bits(s)
                .ok_or_else(|| invalid("cnfStyle requires one to twelve binary digits"))
        })
        .transpose()
}

fn table_twips(text: &str) -> Option<i64> {
    text.strip_suffix("dxa").unwrap_or(text).parse().ok()
}

/// Reject fractional widths that would round to a different percentage.
fn table_width(text: &str) -> Option<direct::Width> {
    if text == "auto" {
        return Some(direct::Width::Auto);
    }
    if let Some(percent) = text.strip_suffix('%') {
        let (whole, fraction) = match percent.split_once('.') {
            Some((_, "")) => return None,
            Some(parts) => parts,
            None => (percent, ""),
        };
        let whole = whole.parse::<u32>().ok()?;
        let hundredths = match fraction.trim_end_matches('0').as_bytes() {
            [] => 0,
            [a] if a.is_ascii_digit() => (a - b'0') * 10,
            [a, b] if a.is_ascii_digit() && b.is_ascii_digit() => (a - b'0') * 10 + (b - b'0'),
            _ => return None,
        };
        if hundredths % 2 != 0 {
            return None;
        }
        let units = whole
            .checked_mul(50)?
            .checked_add(u32::from(hundredths / 2))?;
        return Some(direct::Width::Percent(i64::from(units)));
    }
    let n = table_twips(text)?;
    (n >= 0).then_some(direct::Width::Twips(direct::Twips(n)))
}

/// An assignment can share an XML tag with previously admitted properties.
/// Use the actual setter and serializer for large tags, including both
/// slots written by the Latin font shorthand.
fn replayable_tag(prior: &crate::Props<'_>, key: &str, value: &crate::PropValue<'_>) -> bool {
    let prefix = if key.starts_with("markRPr.") {
        "markRPr."
    } else {
        ""
    };
    let name = &key[prefix.len()..];
    let font = name.starts_with("font");
    let same_tag = |k: &str| {
        if font {
            k == "font" || k.starts_with("font.")
        } else {
            k.starts_with("lang.")
        }
    };
    let fields = prior
        .iter()
        .filter_map(|(k, v)| Some((k.as_str().strip_prefix(prefix)?, v)))
        .filter(|(k, _)| same_tag(k))
        .chain(std::iter::once((name, value)));
    // Four family slots at six bytes per input byte still leave over
    // a megabyte for tag syntax and the bounded theme and hint tokens.
    if fields
        .clone()
        .all(|(_, v)| v.as_text().is_some_and(|s| s.len() <= 128 * 1024))
    {
        return true;
    }
    let mut run = direct::Run::default();
    for (k, v) in fields {
        let k = if k == "font" { "font.latin" } else { k };
        let Ok((_, entry)) = super::spec::RUN_REGISTRY.resolve(k) else {
            return false;
        };
        if entry
            .prepare(crate::registry::Operation::Set, v, |setter, scalar| {
                setter.apply_run(&mut run, scalar)
            })
            .is_err()
        {
            return false;
        }
    }
    run.fits_replay_tokens()
}

/// A dump replays on the default template. Only body attributes go through
/// its block reader. A style definition can carry the same keys in a
/// separate part with its own limits.
pub(crate) fn replayable_property(
    prior: &crate::Props<'_>,
    element: crate::vocab::ElementKind,
    key: &str,
    value: &crate::PropValue<'_>,
) -> bool {
    use crate::vocab::ElementKind::{Hyperlink, Paragraph, Run, Table};
    let attribute = || {
        value
            .as_text()
            .is_some_and(|s| direct::validate_attribute_size(s).is_ok())
    };
    match (element, key.strip_prefix("markRPr.").unwrap_or(key)) {
        (
            Run | Paragraph | Hyperlink,
            "font" | "font.ascii" | "font.hAnsi" | "font.latin" | "font.ea" | "font.cs"
            | "lang.latin" | "lang.ea" | "lang.cs",
        ) => {
            value.as_text().is_some_and(|s| !s.is_empty())
                && attribute()
                && replayable_tag(prior, key, value)
        },
        (
            Run | Paragraph | Hyperlink,
            "font.asciiTheme" | "font.hAnsiTheme" | "font.eaTheme" | "font.csTheme" | "font.hint",
        ) => replayable_tag(prior, key, value),
        (Paragraph, "rStyle") => value.as_text().is_some_and(|s| !s.is_empty()) && attribute(),
        (Run | Paragraph, "kern") => {
            matches!(value, crate::PropValue::Int(0..=character::MAX_KERN))
        },
        (Run, "bdr") => value.as_text().is_some_and(|s| parse_border(s).is_ok()),
        (Paragraph, "tabs") => {
            matches!(value, crate::PropValue::List(items) if tab_stops(Some(Scalar::List(items))).is_ok())
        },
        (Hyperlink, "tooltip") => attribute(),
        // Table alternative text also has an independent physical write limit.
        (Table, "caption" | "description") => {
            value.as_text().is_some_and(|text| {
                direct::TablePropertyUpdate::validate_alternative_text_size(text).is_ok()
            }) && attribute()
        },
        (Table, "style") => value.as_text().is_some_and(|s| {
            !s.is_empty() && s.len() <= litchi_docx::document::NewTable::MAX_STYLE_BYTES
        }),
        (Table, "width") => value.as_text().and_then(table_width).is_some(),
        (Table, "indent") => matches!(value, crate::PropValue::Int(_)),
        (Table, "cellSpacing") => matches!(value, crate::PropValue::Int(0..)),
        _ => true,
    }
}

/// A leaf-supported DOCX property operation.
///
/// `ParagraphText` and `RunText` are write-only registry metadata.  They are
/// applied by the text replacement methods on `document::Edit`; all other
/// variants are applied inside `Edit::format_paragraph` or `Edit::format_run`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Setter {
    /// A writable root theme property, staged by the theme group.
    Theme,
    ParagraphText,
    ParagraphBorder(ParagraphEdge),
    ParagraphShadingFill,
    ParagraphShadingForeground,
    ParagraphShadingPattern,
    ParagraphShadingCode,
    ParagraphShading,
    /// A hyperlink's display text.
    HyperlinkText,
    /// A table cell's text, replacing its content with one paragraph.
    CellText,
    ConditionalStyle,
    CellNoWrap,
    CellHideMark,
    CellFit,
    CellFitRuns,
    CellSpan,
    CellHorizontalMerge,
    CellVerticalMerge,
    CellTlBr,
    CellTrBl,
    /// A grid column's width in twips.
    ColumnWidth,
    /// A new column's cell text.
    ColumnText,
    /// A hyperlink's external target.
    HyperlinkUrl,
    /// A new hyperlink's bookmark target.
    HyperlinkAnchor,
    /// A hyperlink's screen tip, `w:tooltip`.
    HyperlinkTooltip,
    TableLayout(LayoutKey),
    /// A new table's row count.
    TableRows,
    /// A new table's column count.
    TableColumns,
    /// A new table's style identifier.
    TableStyle,
    /// A new table's comma-separated grid widths, in twips.
    TableColumnWidths,
    /// A new table's cell text: rows separated by `;`, cells by `,`.
    TableData,
    /// A new row's cell count.
    RowColumns,
    RowGridBefore,
    RowGridAfter,
    RowWidthBefore,
    RowWidthAfter,
    RowCellSpacing,
    /// Every table border but the diagonals: `border.all`.
    TableBorderAll,
    /// A table's top border.
    TableBorderTop,
    /// A table's bottom border.
    TableBorderBottom,
    /// A table's left (leading) border.
    TableBorderLeft,
    /// A table's right (trailing) border.
    TableBorderRight,
    /// A table's inside horizontal border, between rows.
    TableBorderHorizontal,
    /// A table's inside vertical border, between columns.
    TableBorderVertical,
    /// A row's height, without a rule (`auto`).
    RowHeight,
    /// A row's exact height.
    RowHeightExact,
    /// A row's minimum height.
    RowHeightAtLeast,
    /// Whether a row repeats as the table header.
    RowHeader,
    /// Whether a row stays on one page.
    RowCantSplit,
    /// Whether a row's end mark is hidden.
    RowHidden,
    /// A paragraph's list kind; applied through the
    /// numbering part, not the paragraph's properties.
    ParagraphListStyle,
    /// A paragraph list's restart value.
    ParagraphListStart,
    /// A new equation's mode: `display` or `inline`.
    EquationMode,
    /// An equation's content, from LaTeX.
    EquationLatex,
    /// An equation's content, from OMML.
    EquationOmml,
    /// An equation object's content, from an `Equation Native` stream or
    /// bare MTEF (base64).
    EquationMtef,
    /// A new equation object's ProgID.
    EquationProgId,
    /// A new picture's image source.
    PictureSrc,
    /// A new picture's width.
    PictureWidth,
    /// A new picture's height.
    PictureHeight,
    /// A new picture's alternative text.
    PictureAlt,
    /// A new picture's name.
    PictureName,
    PictureAnchor,
    PictureWrap,
    PictureBehind,
    PictureStack,
    /// The axis flag selects horizontal (true) or vertical (false).
    PictureOffset(bool),
    PictureRelative(bool),
    PictureAlign(bool),
    /// All edges, or one index in left, top, right, bottom order.
    PictureCrop(Option<u8>),
    PictureDecorative,
    /// The click link, the space effects take, and the raster image that
    /// stands for an SVG source.
    PictureLink,
    PictureEffectExtent,
    PictureFallback,
    /// A new comment's author.
    CommentAuthor,
    /// A new comment's author initials.
    CommentInitials,
    /// A new comment's date.
    CommentDate,
    /// A new comment's text.
    CommentText,
    /// A comment's resolved state, `w15:done`.
    CommentDone,
    /// A new comment's reply parent, by comment id.
    CommentParent,
    /// A new comment's range start: after this 1-based run, 0 for the
    /// paragraph start.
    CommentRunStart,
    /// Whether a new comment has range markers.
    CommentRange,
    ParagraphStyle,
    ParagraphAlign,
    ParagraphSpaceBefore,
    ParagraphSpaceAfter,
    ParagraphLineSpacing,
    ParagraphLineRule,
    ParagraphSpaceBeforeLines,
    ParagraphSpaceAfterLines,
    ParagraphSpaceBeforeAuto,
    ParagraphSpaceAfterAuto,
    ParagraphFirstLineIndent,
    ParagraphHangingIndent,
    ParagraphIndent,
    ParagraphRightIndent,
    ParagraphFirstLineChars,
    ParagraphHangingChars,
    ParagraphLeftChars,
    ParagraphRightChars,
    ParagraphTabs,
    ParagraphSuppressLineNumbers,
    ParagraphSuppressAutoHyphens,
    ParagraphKinsoku,
    ParagraphWordWrap,
    ParagraphOverflowPunct,
    ParagraphTopLinePunct,
    ParagraphAutoSpaceDE,
    ParagraphAutoSpaceDN,
    ParagraphAdjustRightInd,
    ParagraphSnapToGrid,
    ParagraphMirrorIndents,
    ParagraphSuppressOverlap,
    ParagraphTextDirection,
    ParagraphTextAlignment,
    ParagraphTextboxTightWrap,
    ParagraphMark(u8),
    ParagraphMarkRtl,
    ParagraphMarkKern,
    ParagraphKeepNext,
    ParagraphKeepLines,
    ParagraphPageBreakBefore,
    ParagraphWidowControl,
    ParagraphDirection,
    ParagraphContextualSpacing,
    ParagraphNumId,
    ParagraphNumLevel,
    ParagraphOutlineLevel,
    Character(Character),
    StyleBorder(Option<ParagraphEdge>),
    StyleBidi,
    StyleShading,
    RunText,
    RunFontLatin,
    RunFontAscii,
    RunFontHAnsi,
    RunFontEastAsia,
    RunFontAsciiTheme,
    RunFontHAnsiTheme,
    RunFontEastAsiaTheme,
    RunFontComplexScriptTheme,
    RunFontHint,
    RunLanguageLatin,
    RunLanguageEastAsia,
    RunLanguageComplexScript,
    RunSize,
    RunBold,
    RunItalic,
    RunFontComplexScript,
    RunSizeComplexScript,
    RunBoldComplexScript,
    RunItalicComplexScript,
    RunColor,
    RunUnderline,
    RunUnderlineColor,
    RunStrike,
    RunHighlight,
    RunCaps,
    RunSmallCaps,
    RunDoubleStrike,
    RunVanish,
    RunOutline,
    RunShadow,
    RunEmboss,
    RunImprint,
    RunNoProof,
    RunDirection,
    RunSuperscript,
    RunSubscript,
    RunPosition,
    RunCharacterSpacing,
    RunStyle,
}

impl Setter {
    /// Whether this setter is handled by a text replacement operation rather
    /// than a direct-property formatting closure.
    pub(crate) const fn is_text(self) -> bool {
        matches!(
            self,
            Self::ParagraphText | Self::RunText | Self::HyperlinkText | Self::CellText
        )
    }

    /// Apply a paragraph property through the leaf's typed formatting model.
    pub(crate) fn apply_paragraph(
        self,
        paragraph: &mut direct::Paragraph,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        match self {
            Self::ParagraphText | Self::RunText | Self::HyperlinkText | Self::CellText => {
                Err(unsupported_text())
            },
            Self::StyleBorder(side) => character::border(paragraph, side, value),
            Self::StyleBidi => set_bool(&mut paragraph.bidi, value),
            Self::StyleShading => character::set_shading(&mut paragraph.shading, value),
            Self::ParagraphStyle => {
                paragraph.style = text(value)?.map(str::to_owned);
                Ok(())
            },
            Self::ParagraphBorder(edge) => {
                let parsed = text(value)?.map(parse_border).transpose()?;
                let borders = paragraph.borders.get_or_insert_default();
                *match edge {
                    ParagraphEdge::Top => &mut borders.top,
                    ParagraphEdge::Left => &mut borders.left,
                    ParagraphEdge::Bottom => &mut borders.bottom,
                    ParagraphEdge::Right => &mut borders.right,
                    ParagraphEdge::Between => &mut borders.between,
                    ParagraphEdge::Bar => &mut borders.bar,
                } = parsed;
                if *borders == direct::ParagraphBorders::default() {
                    paragraph.borders = None;
                }
                Ok(())
            },
            Self::ParagraphShading => {
                paragraph.shading = text(value)?
                    .map(|wire| {
                        let mut fields = wire.split(';');
                        let first = fields.next().unwrap_or_default();
                        let (pattern, fill) = if let Some(fill) = fields.next() {
                            (
                                direct::ShadingPattern::from_xml(first)
                                    .ok_or_else(|| invalid("unknown shading pattern"))?,
                                fill,
                            )
                        } else {
                            (direct::ShadingPattern::Clear, first)
                        };
                        let mut shading = direct::Shading::new(pattern);
                        shading.fill = (!fill.is_empty()).then(|| hex(fill)).transpose()?;
                        shading.color = fields
                            .next()
                            .filter(|value| !value.is_empty())
                            .map(hex)
                            .transpose()?;
                        if fields.next().is_some() {
                            return Err(invalid(
                                "shading takes a pattern, fill and optional foreground",
                            ));
                        }
                        Ok(shading)
                    })
                    .transpose()?;
                Ok(())
            },
            Self::ParagraphShadingPattern | Self::ParagraphShadingCode => {
                let pattern = if self == Self::ParagraphShadingCode {
                    value
                        .map(|v| {
                            let code = int(v)?;
                            super::paragraph::SHADING_PATTERNS
                                .iter()
                                .find(|(n, _)| *n == code)
                                .map(|(_, s)| *s)
                                .ok_or_else(|| {
                                    invalid("the shading code has no WordprocessingML pattern")
                                })
                        })
                        .transpose()?
                } else {
                    text(value)?
                };
                if let Some(token) = pattern {
                    let pattern = direct::ShadingPattern::from_xml(token)
                        .ok_or_else(|| invalid("unknown shading pattern"))?;
                    paragraph
                        .shading
                        .get_or_insert_with(|| direct::Shading::new(pattern))
                        .pattern = pattern;
                } else if let Some(shading) = paragraph.shading.as_mut() {
                    shading.pattern = direct::ShadingPattern::Clear;
                    if *shading == direct::Shading::new(direct::ShadingPattern::Clear) {
                        paragraph.shading = None;
                    }
                }
                Ok(())
            },
            Self::ParagraphShadingFill | Self::ParagraphShadingForeground => {
                let color = value.map(color).transpose()?;
                let clear = direct::Shading::new(direct::ShadingPattern::Clear);
                let shading = paragraph.shading.get_or_insert(clear);
                if self == Self::ParagraphShadingFill {
                    shading.fill = color.map(|c| c.value);
                    shading.theme_fill = color.and_then(|c| c.theme);
                    shading.theme_fill_shade = None;
                    shading.theme_fill_tint = None;
                } else {
                    shading.color = color.map(|c| c.value);
                    shading.theme_color = color.and_then(|c| c.theme);
                    shading.theme_shade = None;
                    shading.theme_tint = None;
                }
                if *shading == clear {
                    paragraph.shading = None;
                }
                Ok(())
            },
            Self::ParagraphAlign => {
                paragraph.justification = token(value)?.map(parse_justification).transpose()?;
                Ok(())
            },
            Self::ParagraphSpaceBefore => {
                let value = value
                    .map(length)
                    .transpose()?
                    .map(twips)
                    .transpose()?
                    .map(|value| value.0);
                if let Some(spacing) = paragraph.spacing.as_mut() {
                    spacing.before = value.map(u64::try_from).transpose().map_err(|_| {
                        invalid("paragraph spacing before is outside Word's integer range")
                    })?;
                    clean_spacing(paragraph);
                } else if let Some(value) = value {
                    paragraph.spacing =
                        Some(litchi_docx::paragraph::ParagraphSpacing {
                            before: Some(u64::try_from(value).map_err(|_| {
                                invalid("paragraph spacing before cannot be negative")
                            })?),
                            ..Default::default()
                        });
                }
                Ok(())
            },
            Self::ParagraphSpaceAfter => {
                let value = value
                    .map(length)
                    .transpose()?
                    .map(twips)
                    .transpose()?
                    .map(|value| value.0);
                if let Some(spacing) = paragraph.spacing.as_mut() {
                    spacing.after = value.map(u64::try_from).transpose().map_err(|_| {
                        invalid("paragraph spacing after is outside Word's integer range")
                    })?;
                    clean_spacing(paragraph);
                } else if let Some(value) = value {
                    paragraph.spacing =
                        Some(litchi_docx::paragraph::ParagraphSpacing {
                            after: Some(u64::try_from(value).map_err(|_| {
                                invalid("paragraph spacing after cannot be negative")
                            })?),
                            ..Default::default()
                        });
                }
                Ok(())
            },
            Self::ParagraphLineSpacing => apply_line_spacing(paragraph, value),
            Self::ParagraphLineRule => {
                let value = token(value)?.map(parse_line_rule).transpose()?;
                if let Some(spacing) = paragraph.spacing.as_mut() {
                    spacing.line_rule = value;
                    clean_spacing(paragraph);
                } else if let Some(value) = value {
                    paragraph.spacing = Some(litchi_docx::paragraph::ParagraphSpacing {
                        line_rule: Some(value),
                        ..Default::default()
                    });
                }
                Ok(())
            },
            Self::ParagraphSpaceBeforeLines => {
                set_spacing_i32(paragraph, value, |spacing, value| {
                    spacing.before_lines = value
                })
            },
            Self::ParagraphSpaceAfterLines => {
                set_spacing_i32(paragraph, value, |spacing, value| {
                    spacing.after_lines = value
                })
            },
            Self::ParagraphSpaceBeforeAuto => {
                set_spacing_bool(paragraph, value, |spacing, value| {
                    spacing.before_auto_spacing = value
                })
            },
            Self::ParagraphSpaceAfterAuto => {
                set_spacing_bool(paragraph, value, |spacing, value| {
                    spacing.after_auto_spacing = value
                })
            },
            Self::ParagraphFirstLineIndent => {
                set_indent_length(paragraph, value, |indentation, value| {
                    indentation.first_line = value
                })
            },
            Self::ParagraphHangingIndent => {
                set_indent_length(paragraph, value, |indentation, value| {
                    indentation.hanging = value
                })
            },
            Self::ParagraphIndent => {
                let value = value.map(length).transpose()?.map(twips).transpose()?;
                let indentation = paragraph.indentation.get_or_insert_default();
                indentation.left = value;
                indentation.start = None;
                if value.is_none() {
                    clean_indentation(paragraph);
                }
                Ok(())
            },
            Self::ParagraphRightIndent => {
                let value = value.map(length).transpose()?.map(twips).transpose()?;
                let indentation = paragraph.indentation.get_or_insert_default();
                indentation.right = value;
                indentation.end = None;
                if value.is_none() {
                    clean_indentation(paragraph);
                }
                Ok(())
            },
            Self::ParagraphFirstLineChars => {
                set_indent_i64(paragraph, value, |indentation, value| {
                    indentation.first_line_chars = value
                })
            },
            Self::ParagraphHangingChars => {
                set_indent_i64(paragraph, value, |indentation, value| {
                    indentation.hanging_chars = value
                })
            },
            Self::ParagraphLeftChars => {
                let value = value.map(int).transpose()?;
                let indentation = paragraph.indentation.get_or_insert_default();
                indentation.left_chars = value;
                indentation.start_chars = None;
                if value.is_none() {
                    clean_indentation(paragraph);
                }
                Ok(())
            },
            Self::ParagraphRightChars => {
                let value = value.map(int).transpose()?;
                let indentation = paragraph.indentation.get_or_insert_default();
                indentation.right_chars = value;
                indentation.end_chars = None;
                if value.is_none() {
                    clean_indentation(paragraph);
                }
                Ok(())
            },
            Self::ParagraphTabs => {
                paragraph.tabs = tab_stops(value)?;
                Ok(())
            },
            Self::ParagraphSuppressLineNumbers => {
                set_bool(&mut paragraph.suppress_line_numbers, value)
            },
            Self::ParagraphSuppressAutoHyphens => {
                set_bool(&mut paragraph.suppress_auto_hyphens, value)
            },
            Self::ParagraphKinsoku => set_bool(&mut paragraph.kinsoku, value),
            Self::ParagraphWordWrap => set_bool(&mut paragraph.word_wrap, value),
            Self::ParagraphOverflowPunct => set_bool(&mut paragraph.overflow_punctuation, value),
            Self::ParagraphTopLinePunct => set_bool(&mut paragraph.top_line_punctuation, value),
            Self::ParagraphAutoSpaceDE => {
                set_bool(&mut paragraph.auto_space_east_asian_latin, value)
            },
            Self::ParagraphAutoSpaceDN => {
                set_bool(&mut paragraph.auto_space_east_asian_numbers, value)
            },
            Self::ParagraphAdjustRightInd => set_bool(&mut paragraph.adjust_right_indent, value),
            Self::ParagraphSnapToGrid => set_bool(&mut paragraph.snap_to_grid, value),
            Self::ParagraphMirrorIndents => set_bool(&mut paragraph.mirror_indents, value),
            Self::ParagraphSuppressOverlap => set_bool(&mut paragraph.suppress_overlap, value),
            Self::ParagraphTextDirection => {
                paragraph.text_direction = token(value)?
                    .map(|v| {
                        direct::TextDirection::from_xml(v)
                            .ok_or_else(|| invalid("invalid textDirection"))
                    })
                    .transpose()?;
                Ok(())
            },
            Self::ParagraphTextAlignment => {
                paragraph.text_alignment = token(value)?
                    .map(|v| {
                        direct::TextAlignment::from_xml(v)
                            .ok_or_else(|| invalid("invalid textAlignment"))
                    })
                    .transpose()?;
                Ok(())
            },
            Self::ParagraphTextboxTightWrap => {
                paragraph.textbox_tight_wrap = token(value)?
                    .map(|v| {
                        direct::TextboxTightWrap::from_xml(v)
                            .ok_or_else(|| invalid("invalid textboxTightWrap"))
                    })
                    .transpose()?;
                Ok(())
            },
            Self::ParagraphMark(_) | Self::ParagraphMarkRtl | Self::ParagraphMarkKern => {
                if value.is_none() && paragraph.mark.is_none() {
                    return Ok(());
                }
                // The native editor can see any revision markers and
                // prunes the container only when it really is empty.
                let mark = paragraph.mark.get_or_insert_default();
                if let Self::ParagraphMark(index) = self {
                    let Some(crate::registry::Access::SetAndAdd(setter)) =
                        super::spec::RUN_REGISTRY.access(usize::from(index))
                    else {
                        return Err(unsupported("unknown paragraph mark property"));
                    };
                    setter.apply_run(mark, value)
                } else if self == Self::ParagraphMarkRtl {
                    set_bool(&mut mark.right_to_left, value)
                } else {
                    mark.kerning = value.map(int).transpose()?.map(direct::HalfPoints);
                    Ok(())
                }
            },
            Self::ParagraphKeepNext => set_bool(&mut paragraph.keep_next, value),
            Self::ParagraphKeepLines => set_bool(&mut paragraph.keep_lines, value),
            Self::ParagraphPageBreakBefore => set_bool(&mut paragraph.page_break_before, value),
            Self::ParagraphWidowControl => set_bool(&mut paragraph.widow_control, value),
            Self::ParagraphDirection => {
                paragraph.bidi = token(value)?.map(parse_direction).transpose()?;
                Ok(())
            },
            Self::ParagraphContextualSpacing => set_bool(&mut paragraph.contextual_spacing, value),
            // Planned by `super::lists`; admission only checks the value.
            Self::ParagraphListStyle | Self::ParagraphListStart => Ok(()),
            Self::ParagraphNumId => {
                let value = text(value)?;
                let value = value
                    .map(|value| {
                        value.trim().parse::<u32>().map_err(|_| {
                            invalid("paragraph numId must be an unsigned 32-bit integer")
                        })
                    })
                    .transpose()?;
                let numbering = paragraph.numbering.get_or_insert_default();
                numbering.id = value;
                if value.is_none() && numbering.level.is_none() {
                    paragraph.numbering = None;
                }
                Ok(())
            },
            Self::ParagraphNumLevel => {
                let value = text(value)?;
                let value = value
                    .map(|value| {
                        value.trim().parse::<u8>().map_err(|_| {
                            invalid("paragraph numLevel must be an unsigned 8-bit integer")
                        })
                    })
                    .transpose()?;
                let numbering = paragraph.numbering.get_or_insert_default();
                numbering.level = value;
                if value.is_none() && numbering.id.is_none() {
                    paragraph.numbering = None;
                }
                Ok(())
            },
            Self::ParagraphOutlineLevel => {
                paragraph.outline_level = value
                    .map(int)
                    .transpose()?
                    .map(|value| {
                        u8::try_from(value)
                            .map_err(|_| invalid("paragraph outlineLvl must be between 0 and 9"))
                    })
                    .transpose()?;
                Ok(())
            },
            _ => Err(unsupported(
                "the setter does not target paragraph properties",
            )),
        }
    }

    pub(super) fn paragraph_run(self) -> bool {
        matches!(
            self,
            Self::Character(_)
                | Self::RunSize
                | Self::RunBold
                | Self::RunItalic
                | Self::RunUnderline
                | Self::RunStrike
                | Self::RunHighlight
                | Self::RunColor
                | Self::RunFontLatin
                | Self::RunFontEastAsia
                | Self::RunFontComplexScript
                | Self::RunFontAsciiTheme
                | Self::RunFontHAnsiTheme
                | Self::RunFontEastAsiaTheme
                | Self::RunFontComplexScriptTheme
                | Self::RunSizeComplexScript
                | Self::RunBoldComplexScript
                | Self::RunItalicComplexScript
                | Self::RunUnderlineColor
                | Self::RunStyle
        )
    }

    pub(super) fn cell_text(self) -> bool {
        matches!(self, Self::ParagraphDirection | Self::ParagraphAlign)
            || matches!(self, Self::Character(Character::Effect(_)))
            || (self.paragraph_run() && !matches!(self, Self::Character(_)))
    }

    pub(super) fn apply_cell(
        self,
        cell: &mut direct::Cell,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        match self {
            Self::ConditionalStyle => {
                cell.conditional_style = conditional_style(value)?;
                Ok(())
            },
            Self::CellNoWrap => set_bool(&mut cell.no_wrap, value),
            Self::CellHideMark => set_bool(&mut cell.hide_mark, value),
            Self::CellFit => set_bool(&mut cell.fit_text, value),
            Self::CellHorizontalMerge | Self::CellVerticalMerge => {
                let slot = if self == Self::CellHorizontalMerge {
                    &mut cell.horizontal_merge
                } else {
                    &mut cell.vertical_merge
                };
                *slot = token(value)?
                    .map(|s| {
                        direct::Merge::from_xml(s).ok_or_else(|| invalid("invalid merge marker"))
                    })
                    .transpose()?;
                Ok(())
            },
            Self::CellSpan => {
                cell.grid_span = value
                    .map(int)
                    .transpose()?
                    .map(u32::try_from)
                    .transpose()
                    .map_err(|_| invalid("invalid cell column span"))?;
                Ok(())
            },
            Self::ParagraphShadingFill => {
                // An explicit shading pattern can override a table style
                // even when the cell has no fill of its own.
                if value.is_none()
                    && cell
                        .shading
                        .is_none_or(|s| s.fill.is_none() && s.theme_fill.is_none())
                {
                    return Ok(());
                }
                let mut p = direct::Paragraph::default();
                p.shading = cell.shading;
                self.apply_paragraph(&mut p, value)?;
                cell.shading = p.shading;
                Ok(())
            },
            _ => {
                let edge = text(value)?.map(parse_border).transpose()?;
                if edge.is_none() && cell.borders.is_none() {
                    return Ok(());
                }
                let b = cell.borders.get_or_insert_default();
                // Logical edges take precedence. Remove a competing legacy
                // spelling even when the requested value already matches.
                let set_side =
                    |logical: &mut Option<direct::Border>, legacy: &mut Option<direct::Border>| {
                        if logical.is_some() {
                            *logical = edge;
                            *legacy = None;
                        } else {
                            *legacy = edge;
                        }
                    };
                match self {
                    Self::TableBorderAll => {
                        b.top = edge;
                        b.bottom = edge;
                        set_side(&mut b.start, &mut b.left);
                        set_side(&mut b.end, &mut b.right);
                    },
                    Self::TableBorderTop => b.top = edge,
                    Self::TableBorderBottom => b.bottom = edge,
                    Self::TableBorderLeft => set_side(&mut b.start, &mut b.left),
                    Self::TableBorderRight => set_side(&mut b.end, &mut b.right),
                    Self::CellTlBr => b.top_left_to_bottom_right = edge,
                    Self::CellTrBl => b.top_right_to_bottom_left = edge,
                    _ => return Err(unsupported("expected a cell formatting property")),
                }
                Ok(())
            },
        }
    }

    /// Apply a run property through the leaf's typed formatting model.
    pub(crate) fn apply_run(self, run: &mut direct::Run, value: Option<Scalar<'_>>) -> Result<()> {
        match self {
            Self::ParagraphText | Self::RunText | Self::HyperlinkText | Self::CellText => {
                Err(unsupported_text())
            },
            Self::Character(key) => key.apply(run, value),
            Self::RunFontLatin => {
                let value = text(value)?.map(str::to_owned);
                let fonts = run.fonts.get_or_insert_default();
                fonts.ascii = value.clone();
                fonts.h_ansi = value;
                clean_fonts(run);
                Ok(())
            },
            Self::RunFontAscii => set_font_text(run, value, |fonts, value| fonts.ascii = value),
            Self::RunFontHAnsi => set_font_text(run, value, |fonts, value| fonts.h_ansi = value),
            Self::RunFontEastAsia => {
                set_font_text(run, value, |fonts, value| fonts.east_asia = value)
            },
            Self::RunFontComplexScript => {
                set_font_text(run, value, |fonts, value| fonts.complex_script = value)
            },
            Self::RunFontAsciiTheme => {
                set_font_theme(run, value, |fonts, value| fonts.ascii_theme = value)
            },
            Self::RunFontHAnsiTheme => {
                set_font_theme(run, value, |fonts, value| fonts.h_ansi_theme = value)
            },
            Self::RunFontEastAsiaTheme => {
                set_font_theme(run, value, |fonts, value| fonts.east_asia_theme = value)
            },
            Self::RunFontComplexScriptTheme => set_font_theme(run, value, |fonts, value| {
                fonts.complex_script_theme = value
            }),
            Self::RunFontHint => set_font_hint(run, value),
            Self::RunLanguageLatin => {
                set_language_text(run, value, |language, value| language.latin = value)
            },
            Self::RunLanguageEastAsia => {
                set_language_text(run, value, |language, value| language.east_asia = value)
            },
            Self::RunLanguageComplexScript => {
                set_language_text(run, value, |language, value| language.bidi = value)
            },
            Self::RunSize => {
                run.size = value
                    .map(length)
                    .transpose()?
                    .map(half_points)
                    .transpose()?;
                Ok(())
            },
            Self::RunBold => set_bool(&mut run.bold, value),
            Self::RunItalic => set_bool(&mut run.italic, value),
            Self::RunSizeComplexScript => {
                run.size_complex_script = value
                    .map(length)
                    .transpose()?
                    .map(half_points)
                    .transpose()?;
                Ok(())
            },
            Self::RunBoldComplexScript => set_bool(&mut run.bold_complex_script, value),
            Self::RunItalicComplexScript => set_bool(&mut run.italic_complex_script, value),
            Self::RunColor => {
                run.color = value.map(color).transpose()?;
                Ok(())
            },
            Self::RunUnderline => {
                run.underline = token(value)?
                    .map(parse_underline)
                    .transpose()?
                    .map(|style| RunUnderline {
                        style,
                        color: None,
                        theme_color: None,
                        theme_tint: None,
                        theme_shade: None,
                    });
                Ok(())
            },
            Self::RunUnderlineColor => set_underline_color(run, value),
            Self::RunStrike => set_bool(&mut run.strike, value),
            Self::RunHighlight => {
                run.highlight = token(value)?.map(parse_highlight).transpose()?;
                Ok(())
            },
            Self::RunCaps => set_bool(&mut run.caps, value),
            Self::RunSmallCaps => set_bool(&mut run.small_caps, value),
            Self::RunDoubleStrike => set_bool(&mut run.double_strike, value),
            Self::RunVanish => set_bool(&mut run.vanish, value),
            Self::RunOutline => set_bool(&mut run.outline, value),
            Self::RunShadow => set_bool(&mut run.shadow, value),
            Self::RunEmboss => set_bool(&mut run.emboss, value),
            Self::RunImprint => set_bool(&mut run.imprint, value),
            Self::RunNoProof => set_bool(&mut run.no_proof, value),
            Self::RunDirection => {
                run.right_to_left = token(value)?.map(parse_direction).transpose()?;
                Ok(())
            },
            Self::RunSuperscript => set_vertical(run, value, direct::VerticalAlign::Superscript),
            Self::RunSubscript => set_vertical(run, value, direct::VerticalAlign::Subscript),
            Self::RunPosition => {
                run.position = value
                    .map(length)
                    .transpose()?
                    .map(half_points)
                    .transpose()?;
                Ok(())
            },
            Self::RunCharacterSpacing => {
                run.character_spacing = value.map(length).transpose()?.map(twips).transpose()?;
                Ok(())
            },
            Self::RunStyle => {
                run.style = text(value)?.map(str::to_owned);
                Ok(())
            },
            _ => Err(unsupported("the setter does not target run properties")),
        }
    }
}

// ECMA-376 §17.3.1.37 and §17.3.1.38. Bare positions are signed twips.
// The optional kind and leader preserve existing stops in dump and replay.
fn tab_stop(text: &str) -> Result<direct::TabStop> {
    use direct::{TabKind, TabLeader, TabStop, Twips};
    let bad = || invalid("expected a tab stop in twips[:kind[:leader]]");
    let mut parts = text.trim().split(':');
    let position = parts.next().ok_or_else(bad)?.parse().map_err(|_| bad())?;
    // Word limits custom stops to 22 inches either side of the origin
    // ([MS-OI29500] 2.1.61).
    if !(-31_680..=31_680).contains(&position) {
        return Err(invalid(
            "tab position must be between -31680 and 31680 twips",
        ));
    }
    let kind = TabKind::from_xml(parts.next().unwrap_or("start")).ok_or_else(bad)?;
    let mut tab = TabStop::new(kind, Twips(position));
    if let Some(leader) = parts.next() {
        tab.leader = Some(TabLeader::from_xml(leader).ok_or_else(bad)?);
    }
    if parts.next().is_some() {
        return Err(bad());
    }
    Ok(tab)
}

fn tab_stops(value: Option<Scalar<'_>>) -> Result<Option<Vec<direct::TabStop>>> {
    let mut stops = match value {
        // CT_Tabs requires at least one child (ECMA-376 §17.3.1.38).
        None | Some(Scalar::List([])) => return Ok(None),
        Some(Scalar::Text(text)) => text.split(',').map(tab_stop).collect::<Result<Vec<_>>>()?,
        Some(Scalar::List(items)) => items
            .iter()
            .map(|s| tab_stop(s))
            .collect::<Result<Vec<_>>>()?,
        _ => return Err(invalid("expected a list of tab stops")),
    };
    stops.sort_unstable_by_key(|stop| stop.position.0);
    if stops
        .windows(2)
        .any(|pair| pair[0].position == pair[1].position)
    {
        return Err(invalid("tab positions must be distinct"));
    }
    Ok(Some(stops))
}

/// A direct paragraph border in `w:pBdr`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ParagraphEdge {
    Top,
    Left,
    Bottom,
    Right,
    Between,
    Bar,
}

/// One side of a table's borders.
#[derive(Clone, Copy)]
enum Side {
    Top,
    Bottom,
    Left,
    Right,
    Horizontal,
    Vertical,
}

impl Setter {
    /// Apply a table property: the style and the borders.
    pub(crate) fn apply_table(
        self,
        table: &mut direct::Table,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        let sides: &[Side] = match self {
            Self::TableStyle => {
                table.style = text(value)?.map(str::to_owned);
                return Ok(());
            },
            Self::TableBorderAll => &[
                Side::Top,
                Side::Bottom,
                Side::Left,
                Side::Right,
                Side::Horizontal,
                Side::Vertical,
            ],
            Self::TableBorderTop => &[Side::Top],
            Self::TableBorderBottom => &[Side::Bottom],
            Self::TableBorderLeft => &[Side::Left],
            Self::TableBorderRight => &[Side::Right],
            Self::TableBorderHorizontal => &[Side::Horizontal],
            Self::TableBorderVertical => &[Side::Vertical],
            _ => return Err(unsupported("the setter does not target table properties")),
        };
        let border = text(value)?.map(parse_border).transpose()?;
        let borders = table.borders.get_or_insert_default();
        for side in sides {
            // A side written with its Strict spelling keeps it.
            let slot = match side {
                Side::Top => &mut borders.top,
                Side::Bottom => &mut borders.bottom,
                Side::Left if borders.left.is_none() && borders.start.is_some() => {
                    &mut borders.start
                },
                Side::Left => &mut borders.left,
                Side::Right if borders.right.is_none() && borders.end.is_some() => &mut borders.end,
                Side::Right => &mut borders.right,
                Side::Horizontal => &mut borders.inside_horizontal,
                Side::Vertical => &mut borders.inside_vertical,
            };
            *slot = border;
        }
        if table.borders == Some(direct::TableBorders::default()) {
            table.borders = None;
        }
        Ok(())
    }

    /// Apply a row property: the height and the header,
    /// keep-together and hidden flags. A flag set to `false` is removed, as
    /// OfficeCLI removes it.
    pub(crate) fn apply_row(self, row: &mut direct::Row, value: Option<Scalar<'_>>) -> Result<()> {
        let flag = |value: Option<Scalar<'_>>| Ok::<_, Error>(bool_value(value)?.filter(|on| *on));
        match self {
            Self::RowHeight | Self::RowHeightExact | Self::RowHeightAtLeast => {
                let rule = match self {
                    Self::RowHeightExact => Some(direct::HeightRule::Exact),
                    Self::RowHeightAtLeast => Some(direct::HeightRule::AtLeast),
                    _ => None,
                };
                row.height = text(value)?
                    .map(|text| {
                        let text = text.trim();
                        let value = if let Some(n) = text.strip_suffix("dxa") {
                            direct::Twips(
                                n.parse::<i64>()
                                    .ok()
                                    .filter(|n| *n >= 0)
                                    .ok_or_else(|| invalid("invalid row height"))?,
                            )
                        } else {
                            let length = Length::parse_in(text, LengthContext::WordSpacing)
                                .map_err(|_| {
                                    invalid("a row height is twips or a length such as 1cm")
                                })?;
                            twips(length)?
                        };
                        let rule = rule.or_else(|| {
                            row.height
                                .filter(|h| text.ends_with("dxa") && h.value == value)
                                .and_then(|h| h.rule)
                        });
                        Ok::<_, Error>(direct::Height::new(value, rule))
                    })
                    .transpose()?;
                Ok(())
            },
            Self::RowWidthBefore | Self::RowWidthAfter => {
                let slot = if self == Self::RowWidthBefore {
                    &mut row.width_before
                } else {
                    &mut row.width_after
                };
                *slot = text(value)?.map(super::nested::cell_width).transpose()?;
                Ok(())
            },
            Self::RowGridBefore | Self::RowGridAfter => {
                let slot = if self == Self::RowGridBefore {
                    &mut row.grid_before
                } else {
                    &mut row.grid_after
                };
                *slot = text(value)?
                    .map(|n| {
                        n.parse()
                            .map_err(|_| invalid("expected a nonnegative grid count"))
                    })
                    .transpose()?;
                Ok(())
            },
            Self::RowCellSpacing => {
                row.cell_spacing = value
                    .map(int)
                    .transpose()?
                    .map(|n| direct::Width::Twips(direct::Twips(n)));
                Ok(())
            },
            Self::ConditionalStyle => {
                row.conditional_style = conditional_style(value)?;
                Ok(())
            },
            Self::RowHeader => {
                row.header = flag(value)?;
                Ok(())
            },
            Self::RowCantSplit => {
                row.cant_split = flag(value)?;
                Ok(())
            },
            Self::RowHidden => {
                row.hidden = flag(value)?;
                Ok(())
            },
            _ => Err(unsupported("the setter does not target row properties")),
        }
    }
}

/// OfficeCLI's border value (`ParseBorderValue`): `STYLE[;SIZE[;COLOR[;SPACE]]]`
/// or the CSS-like `SIZE STYLE COLOR`. A bare size is eighths of a point,
/// `pt`, `cm` and `in` are converted; a missing size is 4 (12 for `thick`,
/// none for `nil`).
pub(super) fn parse_border(value: &str) -> Result<direct::Border> {
    let value = value.trim();
    let (style, size, color, space) = if value.contains(';') {
        let mut parts = value.split(';').map(str::trim);
        let style = parts.next().unwrap_or_default();
        let size = parts.next().filter(|part| !part.is_empty());
        let color = parts.next().filter(|part| !part.is_empty());
        let space = parts.next().filter(|part| !part.is_empty());
        (style, size, color, space)
    } else {
        let (mut style, mut size, mut color) = (None, None, None);
        for token in value.split_whitespace() {
            if size.is_none() && border_size(token).is_ok() {
                size = Some(token);
            } else if color.is_none() && style.is_some() && hex(token).is_ok() {
                color = Some(token);
            } else if style.is_none() {
                style = Some(token);
            } else {
                return Err(invalid("a border is STYLE;SIZE;COLOR or SIZE STYLE COLOR"));
            }
        }
        (style.unwrap_or_default(), size, color, None)
    };
    let style = border_style(style)?;
    let mut border = direct::Border::new(style);
    border.size = match size {
        Some(size) => Some(direct::EighthPoints(border_size(size)?)),
        None if style.as_str() == "nil" => None,
        None if style.as_str() == "thick" => Some(direct::EighthPoints(12)),
        None => Some(direct::EighthPoints(4)),
    };
    border.color = color.map(hex).transpose()?;
    border.space = space
        .map(|space| {
            space
                .parse::<u32>()
                .map(|space| direct::Points(i64::from(space)))
                .map_err(|_| invalid("a border space is a whole number of points"))
        })
        .transpose()?;
    Ok(border)
}

/// A border style, ASCII case-insensitively, with OfficeCLI's aliases.
fn border_style(token: &str) -> Result<direct::BorderStyle> {
    const LINES: [&str; 27] = [
        "single",
        "thick",
        "double",
        "dotted",
        "dashed",
        "dotDash",
        "dotDotDash",
        "triple",
        "thinThickSmallGap",
        "thickThinSmallGap",
        "thinThickThinSmallGap",
        "thinThickMediumGap",
        "thickThinMediumGap",
        "thinThickThinMediumGap",
        "thinThickLargeGap",
        "thickThinLargeGap",
        "thinThickThinLargeGap",
        "wave",
        "doubleWave",
        "dashSmallGap",
        "dashDotStroked",
        "threeDEmboss",
        "threeDEngrave",
        "outset",
        "inset",
        "none",
        "nil",
    ];
    let lower = token.to_ascii_lowercase();
    let canonical = match lower.as_str() {
        "thin" => "single",
        "medium" => "thick",
        "wavy" => "wave",
        "wavydouble" | "wavyheavy" => "doubleWave",
        "3demboss" => "threeDEmboss",
        "3dengrave" => "threeDEngrave",
        _ => LINES
            .iter()
            .find(|line| line.eq_ignore_ascii_case(token))
            .copied()
            .unwrap_or(token),
    };
    direct::BorderStyle::from_xml(canonical).ok_or_else(|| invalid("unknown border style"))
}

/// A border width in eighths of a point.
fn border_size(token: &str) -> Result<i64> {
    if let Ok(eighths) = token.parse::<u32>() {
        return Ok(i64::from(eighths));
    }
    let lower = token.to_ascii_lowercase();
    let (number, per_unit) = if let Some(number) = lower.strip_suffix("pt") {
        (number, 8.0)
    } else if let Some(number) = lower.strip_suffix("cm") {
        (number, 72.0 / 2.54 * 8.0)
    } else if let Some(number) = lower.strip_suffix("in") {
        (number, 72.0 * 8.0)
    } else {
        return Err(invalid(
            "a border size is eighths of a point or a length such as 1pt",
        ));
    };
    let number: f64 = number
        .trim()
        .parse()
        .map_err(|_| invalid("a border size is eighths of a point or a length such as 1pt"))?;
    let eighths = (number * per_unit).round();
    if !(0.0..=f64::from(u32::MAX)).contains(&eighths) {
        return Err(invalid("a border size is out of range"));
    }
    #[expect(
        clippy::cast_possible_truncation,
        reason = "checked to be a whole number in u32 range above"
    )]
    Ok(eighths as i64)
}

/// A border colour: `auto` or six hexadecimal digits, with an optional `#`.
fn hex(token: &str) -> Result<direct::HexColor> {
    if token.eq_ignore_ascii_case("auto") {
        return Ok(direct::HexColor::Auto);
    }
    let digits = token.strip_prefix('#').unwrap_or(token);
    let byte = |index: usize| {
        digits
            .get(index..index + 2)
            .and_then(|pair| u8::from_str_radix(pair, 16).ok())
    };
    match (digits.len(), byte(0), byte(2), byte(4)) {
        (6, Some(red), Some(green), Some(blue)) => Ok(direct::HexColor::Rgb([red, green, blue])),
        _ => Err(invalid("a border colour is six hexadecimal digits or auto")),
    }
}

fn unsupported_text() -> Error {
    unsupported("text is applied by the leaf text replacement operation")
}

fn unsupported(message: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, message)
}

fn invalid(message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
}

pub(super) fn bool_value(value: Option<Scalar<'_>>) -> Result<Option<bool>> {
    match value {
        None => Ok(None),
        Some(Scalar::Bool(value)) => Ok(Some(value)),
        Some(_) => Err(invalid("expected a boolean value")),
    }
}

fn int(value: Scalar<'_>) -> Result<i64> {
    match value {
        Scalar::Int(value) => Ok(value),
        _ => Err(invalid("expected an integer value")),
    }
}

fn length(value: Scalar<'_>) -> Result<Length> {
    match value {
        Scalar::Length(value) => Ok(value),
        _ => Err(invalid("expected a length value")),
    }
}

fn text(value: Option<Scalar<'_>>) -> Result<Option<&str>> {
    match value {
        None => Ok(None),
        Some(Scalar::Text(value)) => Ok(Some(value)),
        Some(_) => Err(invalid("expected a text value")),
    }
}

fn token(value: Option<Scalar<'_>>) -> Result<Option<&'static str>> {
    match value {
        None => Ok(None),
        Some(Scalar::Token(value)) => Ok(Some(value)),
        Some(_) => Err(invalid("expected an enumeration value")),
    }
}

fn rounded_units(value: Length, unit: i64) -> Result<i64> {
    let emu = value.emu();
    let adjusted = if emu >= 0 {
        emu.checked_add(unit / 2)
    } else {
        emu.checked_sub(unit / 2)
    }
    .ok_or_else(|| invalid("the length is outside the DOCX integer range"))?;
    adjusted
        .checked_div(unit)
        .ok_or_else(|| invalid("the length is outside the DOCX integer range"))
}

pub(super) fn twips(value: Length) -> Result<direct::Twips> {
    Ok(direct::Twips(rounded_units(value, 635)?))
}

fn half_points(value: Length) -> Result<direct::HalfPoints> {
    Ok(direct::HalfPoints(rounded_units(value, 6_350)?))
}

fn set_bool(slot: &mut Option<bool>, value: Option<Scalar<'_>>) -> Result<()> {
    *slot = bool_value(value)?;
    Ok(())
}

fn set_spacing_i32(
    paragraph: &mut direct::Paragraph,
    value: Option<Scalar<'_>>,
    set: impl FnOnce(&mut litchi_docx::paragraph::ParagraphSpacing, Option<i32>),
) -> Result<()> {
    let value = value
        .map(int)
        .transpose()?
        .map(|value| {
            i32::try_from(value).map_err(|_| invalid("paragraph spacing lines exceed i32"))
        })
        .transpose()?;
    let spacing = paragraph.spacing.get_or_insert_default();
    set(spacing, value);
    if value.is_none() {
        clean_spacing(paragraph);
    }
    Ok(())
}

fn set_spacing_bool(
    paragraph: &mut direct::Paragraph,
    value: Option<Scalar<'_>>,
    set: impl FnOnce(&mut litchi_docx::paragraph::ParagraphSpacing, Option<bool>),
) -> Result<()> {
    let value = bool_value(value)?;
    let spacing = paragraph.spacing.get_or_insert_default();
    set(spacing, value);
    if value.is_none() {
        clean_spacing(paragraph);
    }
    Ok(())
}

fn set_indent_length(
    paragraph: &mut direct::Paragraph,
    value: Option<Scalar<'_>>,
    set: impl FnOnce(&mut Indentation, Option<direct::Twips>),
) -> Result<()> {
    let value = value.map(length).transpose()?.map(twips).transpose()?;
    let indentation = paragraph.indentation.get_or_insert_default();
    set(indentation, value);
    if value.is_none() {
        clean_indentation(paragraph);
    }
    Ok(())
}

fn set_indent_i64(
    paragraph: &mut direct::Paragraph,
    value: Option<Scalar<'_>>,
    set: impl FnOnce(&mut Indentation, Option<i64>),
) -> Result<()> {
    let value = value.map(int).transpose()?;
    let indentation = paragraph.indentation.get_or_insert_default();
    set(indentation, value);
    if value.is_none() {
        clean_indentation(paragraph);
    }
    Ok(())
}

fn set_font_text(
    run: &mut direct::Run,
    value: Option<Scalar<'_>>,
    set: impl FnOnce(&mut Fonts, Option<String>),
) -> Result<()> {
    let value = text(value)?.map(str::to_owned);
    let fonts = run.fonts.get_or_insert_default();
    set(fonts, value);
    clean_fonts(run);
    Ok(())
}

fn set_font_theme(
    run: &mut direct::Run,
    value: Option<Scalar<'_>>,
    set: impl FnOnce(&mut Fonts, Option<direct::ThemeFont>),
) -> Result<()> {
    let value = token(value)?.map(parse_theme_font).transpose()?;
    let fonts = run.fonts.get_or_insert_default();
    set(fonts, value);
    clean_fonts(run);
    Ok(())
}

fn set_font_hint(run: &mut direct::Run, value: Option<Scalar<'_>>) -> Result<()> {
    let value = token(value)?.map(parse_font_hint).transpose()?;
    let fonts = run.fonts.get_or_insert_default();
    fonts.hint = value;
    clean_fonts(run);
    Ok(())
}

fn set_language_text(
    run: &mut direct::Run,
    value: Option<Scalar<'_>>,
    set: impl FnOnce(&mut Language, Option<String>),
) -> Result<()> {
    let value = text(value)?.map(str::to_owned);
    let language = run.language.get_or_insert_default();
    set(language, value);
    clean_language(run);
    Ok(())
}

fn set_underline_color(run: &mut direct::Run, value: Option<Scalar<'_>>) -> Result<()> {
    let value = value.map(color_with_theme).transpose()?;
    let Some((color, theme)) = value else {
        if let Some(underline) = run.underline.as_mut() {
            underline.color = None;
            underline.theme_color = None;
            underline.theme_tint = None;
            underline.theme_shade = None;
        }
        return Ok(());
    };
    let underline = run.underline.get_or_insert(RunUnderline {
        style: litchi_docx::UnderlineStyle::Single,
        color: None,
        theme_color: None,
        theme_tint: None,
        theme_shade: None,
    });
    underline.color = Some(color);
    underline.theme_color = theme;
    underline.theme_tint = None;
    underline.theme_shade = None;
    Ok(())
}

fn set_vertical(
    run: &mut direct::Run,
    value: Option<Scalar<'_>>,
    placement: direct::VerticalAlign,
) -> Result<()> {
    let value = bool_value(value)?;
    match value {
        Some(true) => run.vertical_align = Some(placement),
        Some(false) | None if run.vertical_align == Some(placement) => run.vertical_align = None,
        Some(false) | None => {},
    }
    Ok(())
}

fn apply_line_spacing(paragraph: &mut direct::Paragraph, value: Option<Scalar<'_>>) -> Result<()> {
    let Some(value) = value else {
        if let Some(spacing) = paragraph.spacing.as_mut() {
            spacing.line = None;
            clean_spacing(paragraph);
        }
        return Ok(());
    };
    let Scalar::Text(value) = value else {
        return Err(invalid(
            "lineSpacing expects a value such as '1.15x' or '12pt'",
        ));
    };
    let value = value.trim();
    let (line, rule) = if let Some(number) = strip_suffix_ci(value, "x") {
        (line_auto(number, false)?, LineSpacingRule::Auto)
    } else if let Some(number) = value.strip_suffix('%') {
        (line_auto(number, true)?, LineSpacingRule::Auto)
    } else if has_suffix_ci(value, "pt") || has_suffix_ci(value, "cm") || has_suffix_ci(value, "in")
    {
        let length = Length::parse_in(value, LengthContext::WordSpacing)
            .map_err(|_| invalid("lineSpacing expects a non-negative Word length"))?;
        let line = i32::try_from(twips(length)?.0)
            .map_err(|_| invalid("lineSpacing is outside the DOCX integer range"))?;
        let rule = paragraph
            .spacing
            .and_then(|spacing| spacing.line_rule)
            .filter(|rule| matches!(rule, LineSpacingRule::AtLeast))
            .unwrap_or(LineSpacingRule::Exact);
        (line, rule)
    } else {
        (line_auto(value, false)?, LineSpacingRule::Auto)
    };
    let spacing = paragraph.spacing.get_or_insert_default();
    spacing.line = Some(line);
    spacing.line_rule = Some(rule);
    Ok(())
}

fn line_auto(value: &str, percent: bool) -> Result<i32> {
    let number = parse_number(value.trim())
        .map_err(|_| invalid("lineSpacing must contain a finite number"))?;
    if number == 0.0 {
        return Err(invalid("lineSpacing must not be zero"));
    }
    let units = if percent {
        number / 100.0 * 240.0
    } else {
        number * 240.0
    };
    let rounded = units.round_ties_even();
    if !rounded.is_finite() || !(i32::MIN as f64..=i32::MAX as f64).contains(&rounded) {
        return Err(invalid("lineSpacing is outside the DOCX integer range"));
    }
    Ok(rounded as i32)
}

fn strip_suffix_ci<'a>(value: &'a str, suffix: &str) -> Option<&'a str> {
    let value = value.trim();
    let start = value.len().checked_sub(suffix.len())?;
    value
        .get(start..)
        .filter(|tail| tail.eq_ignore_ascii_case(suffix))
        .map(|_| &value[..start])
}

fn has_suffix_ci(value: &str, suffix: &str) -> bool {
    strip_suffix_ci(value, suffix).is_some()
}

fn color(value: Scalar<'_>) -> Result<direct::Color> {
    let Scalar::Color(input) = value else {
        return Err(invalid("expected a Word color"));
    };
    let (wire, theme) = match input.base() {
        Base::Auto => (direct::HexColor::Auto, None),
        Base::Rgb(rgb) if rgb.is_opaque() => (
            direct::HexColor::Rgb([rgb.red(), rgb.green(), rgb.blue()]),
            None,
        ),
        Base::Scheme(scheme) => (direct::HexColor::Auto, Some(word_theme(scheme)?)),
        Base::Rgb(_) => return Err(invalid("Word colors do not support alpha")),
        Base::Theme(_) | Base::System(_) => {
            return Err(invalid("the color is outside Word's color domain"));
        },
    };
    if !input.transforms().is_empty() {
        return Err(invalid("Word colors do not support color transforms"));
    }
    Ok(direct::Color {
        value: wire,
        theme,
        theme_tint: None,
        theme_shade: None,
    })
}

fn color_with_theme(value: Scalar<'_>) -> Result<(RunUnderlineColor, Option<Theme>)> {
    let Scalar::Color(value) = value else {
        return Err(invalid("expected a Word color"));
    };
    if !value.transforms().is_empty() {
        return Err(invalid("Word underline colors do not support transforms"));
    }
    Ok(match value.base() {
        Base::Auto => (RunUnderlineColor::Auto, None),
        Base::Rgb(rgb) if rgb.is_opaque() => (
            RunUnderlineColor::Rgb([rgb.red(), rgb.green(), rgb.blue()]),
            None,
        ),
        Base::Scheme(scheme) => (RunUnderlineColor::Auto, Some(word_theme(scheme)?)),
        Base::Rgb(_) => return Err(invalid("Word colors do not support alpha")),
        Base::Theme(_) | Base::System(_) => {
            return Err(invalid("the color is outside Word's color domain"));
        },
    })
}

fn word_theme(value: Scheme) -> Result<Theme> {
    Ok(match value {
        Scheme::Dark1 => Theme::Dark1,
        Scheme::Light1 => Theme::Light1,
        Scheme::Dark2 => Theme::Dark2,
        Scheme::Light2 => Theme::Light2,
        Scheme::Accent1 => Theme::Accent1,
        Scheme::Accent2 => Theme::Accent2,
        Scheme::Accent3 => Theme::Accent3,
        Scheme::Accent4 => Theme::Accent4,
        Scheme::Accent5 => Theme::Accent5,
        Scheme::Accent6 => Theme::Accent6,
        Scheme::Hyperlink => Theme::Hyperlink,
        Scheme::FollowedHyperlink => Theme::FollowedHyperlink,
        Scheme::Background1 => Theme::Background1,
        Scheme::Text1 => Theme::Text1,
        Scheme::Background2 => Theme::Background2,
        Scheme::Text2 => Theme::Text2,
        Scheme::Placeholder => return Err(invalid("phClr is not a Word theme color")),
    })
}

fn parse_justification(value: &'static str) -> Result<direct::Justification> {
    if value == "justify" {
        return Ok(direct::Justification::Both);
    }
    direct::Justification::from_xml(value)
        .ok_or_else(|| invalid("the alignment token is outside Word's domain"))
}

fn parse_line_rule(value: &'static str) -> Result<LineSpacingRule> {
    LineSpacingRule::from_xml(value)
        .ok_or_else(|| invalid("the lineRule token is outside Word's domain"))
}

fn parse_theme_font(value: &'static str) -> Result<direct::ThemeFont> {
    direct::ThemeFont::from_xml(value)
        .ok_or_else(|| invalid("the theme font token is outside Word's domain"))
}

fn parse_font_hint(value: &'static str) -> Result<direct::FontHint> {
    direct::FontHint::from_xml(value)
        .ok_or_else(|| invalid("the font hint token is outside Word's domain"))
}

fn parse_underline(value: &'static str) -> Result<litchi_docx::UnderlineStyle> {
    litchi_docx::UnderlineStyle::from_xml(value)
        .ok_or_else(|| invalid("the underline token is outside Word's domain"))
}

fn parse_highlight(value: &'static str) -> Result<direct::Highlight> {
    direct::Highlight::from_xml(value)
        .ok_or_else(|| invalid("the highlight token is outside Word's domain"))
}

fn parse_direction(value: &'static str) -> Result<bool> {
    match value {
        "rtl" => Ok(true),
        "ltr" => Ok(false),
        _ => Err(invalid("the direction token is outside Word's domain")),
    }
}

fn clean_spacing(paragraph: &mut direct::Paragraph) {
    if paragraph.spacing.is_some_and(|spacing| {
        spacing.before.is_none()
            && spacing.before_lines.is_none()
            && spacing.before_auto_spacing.is_none()
            && spacing.after.is_none()
            && spacing.after_lines.is_none()
            && spacing.after_auto_spacing.is_none()
            && spacing.line.is_none()
            && spacing.line_rule.is_none()
    }) {
        paragraph.spacing = None;
    }
}

fn clean_indentation(paragraph: &mut direct::Paragraph) {
    if paragraph.indentation.is_some_and(|indentation| {
        indentation.start.is_none()
            && indentation.start_chars.is_none()
            && indentation.end.is_none()
            && indentation.end_chars.is_none()
            && indentation.left.is_none()
            && indentation.left_chars.is_none()
            && indentation.right.is_none()
            && indentation.right_chars.is_none()
            && indentation.hanging.is_none()
            && indentation.hanging_chars.is_none()
            && indentation.first_line.is_none()
            && indentation.first_line_chars.is_none()
    }) {
        paragraph.indentation = None;
    }
}

fn clean_fonts(run: &mut direct::Run) {
    if run.fonts.as_ref().is_some_and(|fonts| {
        fonts.hint.is_none()
            && fonts.ascii.is_none()
            && fonts.h_ansi.is_none()
            && fonts.east_asia.is_none()
            && fonts.complex_script.is_none()
            && fonts.ascii_theme.is_none()
            && fonts.h_ansi_theme.is_none()
            && fonts.east_asia_theme.is_none()
            && fonts.complex_script_theme.is_none()
    }) {
        run.fonts = None;
    }
}

fn clean_language(run: &mut direct::Run) {
    if run.language.as_ref().is_some_and(|language| {
        language.latin.is_none() && language.east_asia.is_none() && language.bidi.is_none()
    }) {
        run.language = None;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn line_spacing_matches_word_units_and_domains() {
        let mut paragraph = direct::Paragraph::default();
        Setter::ParagraphLineSpacing
            .apply_paragraph(&mut paragraph, Some(Scalar::Text("1.5X")))
            .unwrap();
        assert_eq!(paragraph.spacing.as_ref().unwrap().line, Some(360));
        assert_eq!(
            paragraph.spacing.as_ref().unwrap().line_rule,
            Some(LineSpacingRule::Auto)
        );

        Setter::ParagraphLineSpacing
            .apply_paragraph(&mut paragraph, Some(Scalar::Text("150%")))
            .unwrap();
        assert_eq!(paragraph.spacing.as_ref().unwrap().line, Some(360));

        Setter::ParagraphLineSpacing
            .apply_paragraph(&mut paragraph, Some(Scalar::Text("12PT")))
            .unwrap();
        assert_eq!(paragraph.spacing.as_ref().unwrap().line, Some(240));
        assert_eq!(
            paragraph.spacing.as_ref().unwrap().line_rule,
            Some(LineSpacingRule::Exact)
        );

        assert!(
            Setter::ParagraphLineSpacing
                .apply_paragraph(&mut paragraph, Some(Scalar::Text("-1PT")))
                .is_err()
        );
        assert!(
            Setter::ParagraphLineSpacing
                .apply_paragraph(&mut paragraph, Some(Scalar::Text("0X")))
                .is_err()
        );
    }

    #[test]
    fn vertical_false_only_clears_the_selected_placement() {
        let mut run = direct::Run::default();
        run.vertical_align = Some(direct::VerticalAlign::Subscript);
        set_vertical(
            &mut run,
            Some(Scalar::Bool(false)),
            direct::VerticalAlign::Superscript,
        )
        .unwrap();
        assert_eq!(run.vertical_align, Some(direct::VerticalAlign::Subscript));
    }
}
