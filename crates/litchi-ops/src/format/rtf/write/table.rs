//! Property coercion for the native RTF table editor.

pub(super) mod structure;

use super::super::{node, spec};
use super::{Commit, Rtf, bound, destination};
use crate::error::{Code, Error, Result};
use crate::props::Props;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::{Color, ColorContext, Length, LengthContext, Scalar};
use litchi_rtf::edit::{TableFormat, TableTarget as Target};
use litchi_rtf::table::{
    TableCellTextFlow as Flow, TableCellVerticalAlignment as Vertical, TableRowAlignment as Align,
};
use litchi_rtf::{Border, BorderStyle as Line};

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid RTF table property value")
}

fn palette(file: &Rtf, color: Color) -> Result<u16> {
    file.0
        .package
        .colors()
        .iter()
        .position(|v| matches!(node::paint(v),Some(crate::node::Value::Color(c)) if c==color))
        .and_then(|i| u16::try_from(i).ok())
        .ok_or_else(|| {
            Error::new(
                Code::UnsupportedCapability,
                "use a color from the RTF color table",
            )
        })
}

pub(in crate::format::rtf) static LINES: &[(&str, Line)] = &[
    ("single", Line::Single),
    ("solid", Line::Single),
    ("thin", Line::Single),
    ("none", Line::None),
    ("nil", Line::None),
    ("thick", Line::Thick),
    ("double", Line::Double),
    ("dashed", Line::Dashed),
    ("dotted", Line::Dotted),
    ("dotDash", Line::DotDash),
    ("dotDotDash", Line::DotDotDash),
    ("triple", Line::Triple),
    ("wave", Line::Wavy),
];

/// OfficeCLI border size is in eighths of a point, spacing in points.
pub(in crate::format::rtf) fn border(
    file: &Rtf,
    text: &str,
    tables: Option<&mut super::RunTables>,
) -> Result<Border> {
    let invalid = || Error::new(Code::InvalidValue, "invalid RTF border value");
    let mut fields = text.split(';').map(str::trim);
    let name = fields.next().ok_or_else(invalid)?;
    let style = LINES.iter().find(|(key, _)| super::name_eq(key, name));
    let paragraph = tables.is_some();
    // Check the numeric and color components even for a Word-only line.
    let mut b = Border::new(style.map_or(Line::Single, |&(_, line)| line));
    let size = fields
        .next()
        .filter(|s| !s.is_empty())
        .map_or(Some(if b.style == Line::Thick { 12 } else { 4 }), |s| {
            if let Some(points) = s.strip_suffix("pt") {
                let n = points.parse::<f64>().ok()? * 8.;
                return (1.0..=30.0).contains(&n).then(|| n.round() as u16);
            }
            s.parse::<u16>().ok()
        })
        .ok_or_else(invalid)?;
    b.width = (i32::from(size) * 5 + 1) / 2;
    if let Some(s) = fields.next().filter(|s| !s.is_empty()) {
        let color = Color::parse(s, ColorContext::Word).map_err(|_| invalid())?;
        b.color_ref = match tables {
            Some(tables) => tables.color_index(super::super::paragraph::paint(color)?)?,
            None => palette(file, color)?,
        };
    }
    if let Some(s) = fields.next() {
        b.space = i32::from(s.parse::<u16>().map_err(|_| invalid())?) * 20;
    }
    if fields.next().is_some() || b.validate_table().is_err() {
        return Err(invalid());
    }
    if style.is_none() {
        if !paragraph || size == 0 {
            return Err(invalid());
        }
        const WORD_LINES: &str = "thinThickSmallGap thickThinSmallGap thinThickThinSmallGap thinThickMediumGap thickThinMediumGap thinThickThinMediumGap thinThickLargeGap thickThinLargeGap thinThickThinLargeGap doubleWave dashSmallGap dashDotStroked threeDEmboss threeDEngrave outset inset medium wavy wavyDouble wavyHeavy 3demboss 3dengrave";
        return Err(
            if WORD_LINES
                .split_ascii_whitespace()
                .any(|line| super::name_eq(line, name))
            {
                Error::new(Code::UnsupportedProperty, "unsupported RTF border style")
            } else {
                invalid()
            },
        );
    }
    Ok(b)
}

fn distance(n: i64) -> Result<u16> {
    u16::try_from(n)
        .ok()
        .filter(|v| *v <= 31680)
        .ok_or_else(invalid)
}

fn width(text: &str) -> Result<u16> {
    let n = Length::parse_in(text.trim(), LengthContext::WordSpacing)
        .ok()
        .and_then(Length::checked_twips)
        .ok_or_else(invalid)?;
    if n <= 0 {
        return Err(invalid());
    }
    distance(n.into())
}

fn assign(
    file: &Rtf,
    patch: &mut TableFormat,
    targets: &[Target],
    index: usize,
    value: Scalar<'_>,
) -> Result<()> {
    use Scalar::{Bool, Int, Text, Token};
    use Target::{Cell, Row, Table};
    let target = *targets.first().ok_or_else(invalid)?;
    match (target, index, value) {
        (Table(_), 2, Token(v)) => {
            patch.alignment = Some(match v {
                "left" => Align::Left,
                "center" => Align::Center,
                "right" => Align::Right,
                _ => return Err(invalid()),
            })
        },
        (Table(_), 3, Int(v)) if (-31680..=31680).contains(&v) => {
            patch.indent = Some(i32::try_from(v).map_err(|_| invalid())?)
        },
        (Table(_), 4, Scalar::Length(v)) | (Cell(..), 1, Scalar::Length(v)) => {
            let n = v.checked_twips().ok_or_else(invalid)?;
            // The reader also reports zero preferred widths and grid widths
            // beyond the range that can be authored as a twip preference.
            if (1..=31680).contains(&n) {
                patch.width = Some(distance(n.into())?);
            } else if !targets.iter().all(|t| match *t {
                Cell(t, r, c) => {
                    file.0
                        .package
                        .tables()
                        .get(t)
                        .and_then(|table| table.rows().get(r))
                        .and_then(|row| node::cell_width(row, c))
                        == Some(n)
                },
                Table(t) => {
                    n == 0
                        && file.0.package.tables().get(t).is_some_and(|table| {
                            table.rows().iter().all(|row| {
                                row.geometry().preferred_width().is_some_and(|w| {
                                    w.unit() == litchi_rtf::TablePreferredWidthUnit::Twips
                                        && w.value() == Some(0)
                                })
                            })
                        })
                },
                Row(..) => false,
            }) {
                return Err(invalid());
            }
        },
        (Table(_), 5, Text(v)) => {
            for column in v.split(',') {
                if patch.columns.len() >= litchi_rtf::table::MAX_TABLE_CELLS_PER_ROW {
                    return Err(invalid());
                }
                patch.columns.push(width(column)?);
            }
        },
        (Table(_), 6, Int(n)) | (Row(..), 4, Int(n)) => patch.spacing = Some(distance(n)?),
        (Table(_), 7, Int(n)) => patch.padding.fill(Some(distance(n)?)),
        (Row(..), 0, Bool(on)) => patch.header = Some(on),
        (Row(..), 1, Bool(on)) => patch.keep = Some(on),
        (Row(..), 2 | 3, Scalar::Length(v)) if patch.height.is_none() => {
            let n = v
                .checked_twips()
                .filter(|n| (0..=31680).contains(n) && (index != 3 || *n > 0))
                .ok_or_else(invalid)?;
            patch.height = Some(if index == 3 { -n } else { n });
        },
        (Cell(..), 2, Token(v)) => {
            patch.vertical = Some(match v {
                "top" => Vertical::Top,
                "center" => Vertical::Center,
                "bottom" => Vertical::Bottom,
                _ => return Err(invalid()),
            })
        },
        (Cell(..), 5, Scalar::Color(c)) => patch.fill = Some(palette(file, c)?),
        (Cell(..), 6, Bool(on)) => patch.nowrap = Some(on),
        (Cell(..), 7 | 8, Bool(on)) if patch.fit.is_none() => patch.fit = Some(on),
        (Cell(..), 9, Bool(on)) => patch.hide_mark = Some(on),
        (Cell(..), 10, Token(v)) => {
            patch.flow = Some(match v {
                "lrTb" => Flow::LeftToRightTopToBottom,
                "tbRl" => Flow::RightToLeftTopToBottom,
                "btLr" => Flow::LeftToRightBottomToTop,
                "lrTbV" => Flow::LeftToRightTopToBottomVertical,
                "tbRlV" => Flow::TopToBottomRightToLeftVertical,
                _ => return Err(invalid()),
            })
        },
        (Cell(..), 11..=14, Int(v)) => {
            *patch.padding.get_mut(index - 11).ok_or_else(invalid)? = Some(distance(v)?)
        },
        (Table(_), 8..=14, Text(s)) | (Cell(..), 15..=21, Text(s)) => {
            let table = matches!(target, Table(_));
            let edge = index - if table { 8 } else { 15 };
            let b = border(file, s, None)?;
            if edge == 0 {
                for slot in patch.borders.iter_mut().take(if table { 6 } else { 4 }) {
                    slot.get_or_insert(b);
                }
            } else {
                *patch.borders.get_mut(edge - 1).ok_or_else(invalid)? = Some(b);
            }
        },
        _ => return Err(invalid()),
    }
    Ok(())
}

pub(super) fn set(
    file: &Rtf,
    selection: &[destination::Target],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    bound(
        LimitKind::Operations,
        selection.len(),
        limits.max_operations(),
    )?;
    bound(
        LimitKind::StagedBytes,
        size_of_val(selection),
        limits.max_staged_bytes(),
    )?;
    let targets = selection
        .iter()
        .map(|target| match *target {
            destination::Target::Grid(t) => Ok(t),
            _ => Err(Error::new(
                Code::UnsupportedType,
                "mixed RTF table and story targets",
            )),
        })
        .collect::<Result<Vec<_>>>()?;
    let target = *targets.first().ok_or_else(invalid)?;
    let specs = match target {
        Target::Table(_) => spec::TABLE_PROPS,
        Target::Row(..) => spec::ROW_PROPS,
        Target::Cell(..) => spec::CELL_PROPS,
    };
    let mut patch = TableFormat::default();
    if props.is_empty() {
        return Err(invalid());
    }
    for (key, value) in props.iter() {
        let (index, spec) = specs
            .iter()
            .enumerate()
            .find(|(_, s)| s.access.set && s.name != "text" && key.eq_ignore_ascii_case(s.name))
            .ok_or_else(|| {
                Error::new(
                    Code::UnsupportedCapability,
                    "unsupported RTF table formatting property",
                )
                .with_property_wire(key.as_str().to_owned())
            })?;
        if matches!(target, Target::Table(_)) && index == 3 && patch.indent.is_some() {
            return Err(super::appearance::unsupported(
                key.as_str(),
                "the RTF table indent was assigned twice",
            ));
        }
        value
            .with_coerced(spec.ty, |v| {
                assign(file, &mut patch, &targets, index, v.ok_or_else(invalid)?)
            })
            .map_err(|e| e.with_property_wire(key.as_str()))?;
    }
    if patch.indent.is_some() {
        let key = props
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case("indent"))
            .ok_or_else(invalid)?
            .0;
        for target in &targets {
            let Target::Table(t) = *target else {
                return Err(invalid());
            };
            let table = file.0.package.tables().get(t).ok_or_else(invalid)?;
            for row in table.rows() {
                let geometry = row.geometry();
                if geometry.has_unresolved_indent() {
                    return Err(super::appearance::unsupported(
                        key.as_str(),
                        "cannot change an unrecognized RTF table indent unit",
                    ));
                }
                if patch.row_left_edge(row).is_some_and(|left| left < -31680) {
                    return Err(super::appearance::unsupported(
                        key.as_str(),
                        "RTF row edge outside table limits",
                    ));
                }
            }
        }
    }
    let edit = file
        .0
        .package
        .edit_with_options(destination::native_options(limits)?);
    destination::finish(
        file,
        edit.commit_table_format(&targets, &patch)
            .map_err(Error::from)?,
        limits,
    )
}

pub(super) fn inner(
    file: &Rtf,
    id: usize,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let path = file.inner().target(id);
    let mut patch = TableFormat::default();
    let mut text = None;
    let mut first = None;
    for (key, value) in props.iter() {
        let name = key.as_str();
        let (index, entry) = spec::CELL_PROPS
            .iter()
            .enumerate()
            .find(|(_, s)| s.access.set && name.eq_ignore_ascii_case(s.name))
            .ok_or_else(|| {
                super::appearance::unsupported(name, "this RTF cell property cannot be edited")
            })?;
        if index == 0 {
            text = Some(
                value
                    .as_text()
                    .ok_or_else(|| invalid().with_property_wire(name))?,
            );
            continue;
        }
        first.get_or_insert(name);
        value
            .with_coerced(entry.ty, |v| {
                assign(
                    file,
                    &mut patch,
                    &[Target::Cell(usize::MAX, 0, 0)],
                    index,
                    v.ok_or_else(invalid)?,
                )
            })
            .map_err(|e| super::scripts::named_refusal(Some(name), e.with_property_wire(name)))?;
    }
    let native = super::native_edit(file, limits)?
        .commit_inner_cell(path, &patch, text)
        .map_err(|e| super::scripts::named_refusal(first, e.into()))?;
    destination::finish(file, native, limits)
}
