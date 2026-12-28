//! Map DOC table properties to direct formatting on existing row marks.

mod add;
pub(super) use add::add;

use litchi_doc::body_text::TableValue as V;
use litchi_doc::parts::tap::{
    BorderStyle, BorderType, TableJustification as Align, TextDirection as Flow,
    VerticalAlignment as Vertical,
};

use super::super::{edit, spec};
use super::{
    Code, Doc, Error, FileFormat, Item, Kind, LimitKind, Node, PropValue, Props, Result,
    SemanticLimits, boolean, int, invalid, limit, text, token, twips, unsupported,
};

fn distance(value: &PropValue<'_>, key: &str) -> Result<i16> {
    let n = if let Some(s) = value.as_text()
        && let Ok(n) = s
            .trim()
            .strip_suffix("dxa")
            .unwrap_or(s.trim())
            .parse::<i64>()
    {
        n
    } else if value.as_text().is_some() || matches!(value, PropValue::Length(_)) {
        twips(value, spec::SPACING, key)?
    } else {
        int(value, key)?
    };
    let (min, max) = match key {
        "width" | "colWidths" | "height.exact" => (1, 31680),
        "indent" => (-31560, 31680),
        "cellSpacing" => (0, 15840),
        _ => (0, 31680),
    };
    i16::try_from(n)
        .ok()
        .filter(|n| (min..=max).contains(n))
        .ok_or_else(|| {
            Error::new(
                Code::InvalidValue,
                format!("DOC {key} must be between {min} and {max} twips"),
            )
            .with_property_wire(key.to_owned())
            .with_format(FileFormat::Doc)
        })
}

static STYLES: &[(&str, BorderType)] = &[
    ("none", BorderType::None),
    ("nil", BorderType::None),
    ("single", BorderType::Single),
    ("solid", BorderType::Single),
    ("double", BorderType::Double),
    ("thick", BorderType::Thick),
    ("dashed", BorderType::Dashed),
    ("dash", BorderType::Dashed),
    ("dotted", BorderType::Dotted),
    ("dot", BorderType::Dotted),
    ("dotDash", BorderType::DotDash),
    ("dotDotDash", BorderType::DotDotDash),
    ("triple", BorderType::Triple),
    ("thinThickSmallGap", BorderType::ThinThickSmall),
    ("thickThinSmallGap", BorderType::ThickThinSmall),
    ("thinThickThinSmallGap", BorderType::ThinThickThinSmall),
    ("thinThickMediumGap", BorderType::ThinThickMedium),
    ("thickThinMediumGap", BorderType::ThickThinMedium),
    ("thinThickThinMediumGap", BorderType::ThinThickThinMedium),
    ("thinThickLargeGap", BorderType::ThinThickLarge),
    ("thickThinLargeGap", BorderType::ThickThinLarge),
    ("thinThickThinLargeGap", BorderType::ThinThickThinLarge),
    ("wave", BorderType::Wave),
    ("doubleWave", BorderType::DoubleWave),
    ("dashSmallGap", BorderType::DashSmall),
    ("dashDotStroked", BorderType::DashDotStroked),
    ("threeDEmboss", BorderType::Emboss),
    ("threeDEngrave", BorderType::Engrave),
    ("outset", BorderType::Outset),
    ("inset", BorderType::Inset),
    ("thin", BorderType::Single),
    ("medium", BorderType::Thick),
    ("wavy", BorderType::Wave),
    ("wavyDouble", BorderType::DoubleWave),
    ("wavyHeavy", BorderType::DoubleWave),
    ("3demboss", BorderType::Emboss),
    ("3dengrave", BorderType::Engrave),
];
pub(crate) fn replay_border(b: BorderStyle) -> Option<String> {
    let name = STYLES.iter().find(|(_, style)| *style == b.border_type)?.0;
    if !(2..=96).contains(&b.width) || b.spacing > 31 {
        return None;
    }
    let color = b
        .color
        .map(|(r, g, b)| format!("{r:02X}{g:02X}{b:02X}"))
        .unwrap_or_default();
    Some(format!("{name};{};{color};{}", b.width, b.spacing))
}

fn border(s: &str, key: &str) -> Result<BorderStyle> {
    let bad = || invalid("use a DOC border such as single;8;#336699", key);
    let [style, width, color, spacing] = edit::decoration::border_fields(s).ok_or_else(bad)?;
    let border_type = STYLES
        .iter()
        .find(|(name, _)| style.eq_ignore_ascii_case(name));
    if border_type.is_none()
        && litchi_core::style::border::BORDER_STYLES
            .binary_search(&style)
            .is_err()
    {
        return Err(bad());
    }
    let width = if width.is_empty() {
        4
    } else {
        edit::decoration::width(width).ok_or_else(bad)?
    };
    let color = if color.is_empty() {
        None
    } else {
        edit::color(&PropValue::from(color))
            .map_err(|e| match e.code() {
                Code::UnsupportedCapability | Code::UnsupportedProperty => {
                    edit::unsupported_property(key, e.message())
                },
                _ => e.with_property_wire(key),
            })?
            .map(|[r, g, b]| (r, g, b))
    };
    let spacing = if spacing.is_empty() {
        0
    } else {
        spacing.parse().map_err(|_| bad())?
    };
    if !(2..=96).contains(&width) || spacing > 31 {
        return Err(bad());
    }
    let &(_, border_type) = border_type.ok_or_else(|| {
        edit::unsupported_property(key, "DOC table borders cannot use page border art")
    })?;
    Ok(BorderStyle {
        border_type,
        width,
        color,
        spacing,
        shadow: false,
        frame: false,
    })
}

fn parse(doc: &Doc, kind: Kind, props: &Props<'_>) -> Result<Vec<V>> {
    let specs = match kind {
        Kind::Table => spec::TABLE_PROPS,
        Kind::Row => spec::ROW_PROPS,
        _ => &spec::CELL_PROPS[..spec::CELL_TEXT],
    };
    let mut values = Vec::new();
    for (name, v) in props.iter() {
        if matches!(v, PropValue::Null) {
            if kind == Kind::Table {
                return Err(edit::unsupported_property(
                    name.as_str(),
                    "DOC table formatting cannot be cleared with null",
                ));
            }
            return Err(
                unsupported("DOC table formatting cannot be cleared with null")
                    .with_property_wire(name.as_str().to_owned()),
            );
        }
        let (index, p) = specs
            .iter()
            .enumerate()
            .find(|(_, p)| p.access.set && p.name.eq_ignore_ascii_case(name.as_str()))
            .ok_or_else(|| {
                if kind == Kind::Table {
                    edit::unsupported_property(name.as_str(), "unsupported DOC table property")
                } else {
                    unsupported("unsupported DOC table property").with_property_wire(name.as_str())
                }
            })?;
        let key = p.name;
        let number = || distance(v, key);
        let flag = || boolean(v, key);
        let literal = || text(v, key);
        let bad = || invalid("invalid DOC table value", key);
        let value = match (kind, index) {
            (Kind::Cell, 1) => V::Fill(edit::color(v)?.ok_or_else(bad)?),
            (Kind::Table, 2) if v.as_text().is_some_and(|s| s.trim().ends_with('%')) => {
                let raw = literal()?.trim().strip_suffix('%').ok_or_else(bad)?;
                let units = crate::format::word::table_percent(raw)
                    .ok_or_else(|| invalid("use a percentage in steps of 0.02%", name.as_str()))?;
                if units > 30_000 {
                    return Err(edit::unsupported_property(
                        name.as_str(),
                        "DOC table widths cannot exceed 600%",
                    ));
                }
                V::PercentWidth(units as i16)
            },
            (Kind::Table, 2) if v.as_text() == Some("auto") => {
                return Err(edit::unsupported_property(
                    name.as_str(),
                    "use a DOC table width in twips or percent",
                ));
            },
            (Kind::Cell | Kind::Table, 2) => V::Width(number()?),
            (Kind::Cell, 5) => V::Vertical(match token(v, p.ty, key)? {
                "top" => Vertical::Top,
                "center" => Vertical::Center,
                _ => Vertical::Bottom,
            }),
            (Kind::Cell, 6..=9) => V::Padding(1 << (index - 6), number()?),
            (Kind::Cell, 10) => V::NoWrap(flag()?),
            (Kind::Cell, 11 | 12) => V::FitText(flag()?),
            (Kind::Cell, 13) => V::Direction(match token(v, p.ty, key)? {
                "lrTb" => Flow::LrTb,
                "tbRl" => Flow::TbRl,
                _ => Flow::BtLr,
            }),
            (Kind::Row, 0) => V::Header(flag()?),
            (Kind::Row, 1 | 2) => {
                let h = number()?;
                if values.iter().any(|v| matches!(v, V::Height(_))) {
                    return Err(bad());
                }
                V::Height(if index == 2 { -h } else { h })
            },
            (Kind::Row, 3) => V::CantSplit(flag()?),
            (Kind::Table, 3) => V::Align(match token(v, p.ty, key)? {
                "left" => Align::Left,
                "center" => Align::Center,
                _ => Align::Right,
            }),
            (Kind::Table, 4) => V::Indent(number()?),
            (Kind::Table, 17) => {
                if values.iter().any(|v| matches!(v, V::AutoFit(_))) {
                    return Err(edit::unsupported_property(
                        name.as_str(),
                        "specify DOC table layout once",
                    ));
                }
                V::AutoFit(token(v, p.ty, name.as_str())? == "autofit")
            },
            (Kind::Table, 5) => {
                let mut widths = Vec::new();
                for s in literal()?.split(',').take(64) {
                    widths.push(distance(&s.trim().into(), key)?);
                }
                V::Columns(widths)
            },
            (Kind::Table, 6) => V::CellSpacing(number()?),
            (Kind::Table, 7) => V::Padding(15, number()?),
            (Kind::Table, 8) => {
                V::Style(super::super::parts::find_style(doc, literal()?).ok_or_else(bad)?)
            },
            (Kind::Cell, 14..=20) | (Kind::Table, 9..=15) => {
                let mask = match index - if kind == Kind::Table { 9 } else { 14 } {
                    0 if kind == Kind::Table => 63,
                    0 => 15,
                    n => 1 << (n - 1),
                };
                V::Border(mask, border(literal()?, name.as_str())?)
            },
            _ => return Err(bad()),
        };
        if kind == Kind::Table
            && index == 2
            && values
                .iter()
                .any(|v| matches!(v, V::Width(_) | V::PercentWidth(_)))
        {
            return Err(edit::unsupported_property(
                name.as_str(),
                "specify DOC table width once",
            ));
        }
        values.push(value);
    }
    Ok(values)
}

pub(in crate::format::doc) fn stage(
    edit: &mut edit::slot::BodyEdit,
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<()> {
    let values = parse(node.doc, node.kind, props)?;
    let result = match node.item() {
        Item::Table(table) => {
            limit(
                LimitKind::ExpandedTargets,
                table.row_count()?,
                limits.max_expanded_targets(),
            )?;
            if let Some(V::Columns(widths)) = values.iter().find(|v| matches!(v, V::Columns(_))) {
                for row in table.iter_rows() {
                    let n = row.cell_count()?;
                    if n != widths.len() {
                        return Err(Error::new(
                            Code::InvalidValue,
                            format!("DOC colWidths requires one width per cell in every row (this row has {n} cells)"),
                        )
                        .with_property_wire("colWidths")
                        .with_format(FileFormat::Doc));
                    }
                }
            }
            edit.set_table_values(table, &values)
        },
        Item::Row(row) => edit.set_row_values(row, None, &values),
        Item::Cell(..) => {
            let missing = || unsupported("DOC cell has no owning row");
            let (table, row, column) = node.cell_owner()?.ok_or_else(missing)?;
            let row = table.iter_rows().nth(row).ok_or_else(missing)?;
            edit.set_row_values(row, Some(column), &values)
        },
        _ => return Err(unsupported("expected a DOC table, row or cell")),
    };
    result.map_err(|error| {
        use litchi_doc::body_text::{Error as BodyError, Refusal};
        use litchi_doc::package::edit::Error::Body;
        let dimension = values.iter().find_map(|v| match v {
            V::Indent(_) => Some("indent"),
            V::Width(_) => Some("width"),
            V::Columns(_) => Some("colWidths"),
            _ => None,
        });
        let refused = |reason: Refusal| {
            if node.kind == Kind::Table {
                let property = match reason {
                    Refusal::ExternalTableStyle => "style",
                    _ => "layout",
                };
                let key = props
                    .iter()
                    .find(|(k, _)| k.eq_ignore_ascii_case(property))
                    .or_else(|| props.iter().next());
                if let Some((key, _)) = key {
                    return edit::unsupported_property(key.as_str(), &reason.to_string());
                }
            }
            Error::new(Code::UnsupportedCapability, reason.to_string()).with_format(FileFormat::Doc)
        };
        match (error, dimension) {
            (
                Body(BodyError::Refused(
                    reason @ (Refusal::VerticallyMergedRow
                    | Refusal::NestedTable
                    | Refusal::ExternalTableStyle),
                )),
                _,
            ) => refused(reason),
            (Body(BodyError::Refused(reason @ Refusal::ExternalTableProperties)), _) => refused(
                reason,
            )
            .with_suggestion("save a copy as Word 97 DOC with LibreOffice and edit the copy"),
            (Body(BodyError::Refused(Refusal::InvalidProperty)), Some(key)) => invalid(
                "DOC table edges must stay between -31680 and 31680 twips, including the indent",
                key,
            ),
            (error, _) => error.into(),
        }
    })
}
