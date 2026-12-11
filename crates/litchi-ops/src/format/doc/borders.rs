//! Default table-row borders. Cell-specific overrides stay on their cells.
use super::edit::{invalid, limit};
use super::node::Item;
use super::{Doc, Nav, Node, WriteCommit};
use crate::error::{Code, Error, Result};
use crate::node::Value;
use crate::props::Props;
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use litchi_doc::formatting::Assignment;
use litchi_doc::parts::tap::{BorderStyle, BorderType};
use litchi_doc::writer::tap::TableBorders;
use std::borrow::Cow;

const KEYS: [&str; 7] = [
    "border.all",
    "border.top",
    "border.left",
    "border.bottom",
    "border.right",
    "border.horizontal",
    "border.vertical",
];

const STYLES: &[(BorderType, &str)] = &[
    (BorderType::None, "nil"),
    (BorderType::Single, "single"),
    (BorderType::Thick, "hairline"),
    (BorderType::Double, "double"),
    (BorderType::Dotted, "dotted"),
    (BorderType::Dashed, "dashed"),
    (BorderType::DotDash, "dotDash"),
    (BorderType::DotDotDash, "dotDotDash"),
    (BorderType::Triple, "triple"),
    (BorderType::ThinThickSmall, "thinThickSmallGap"),
    (BorderType::ThickThinSmall, "thickThinSmallGap"),
    (BorderType::ThinThickThinSmall, "thinThickThinSmallGap"),
    (BorderType::ThinThickMedium, "thinThickMediumGap"),
    (BorderType::ThickThinMedium, "thickThinMediumGap"),
    (BorderType::ThinThickThinMedium, "thinThickThinMediumGap"),
    (BorderType::ThinThickLarge, "thinThickLargeGap"),
    (BorderType::ThickThinLarge, "thickThinLargeGap"),
    (BorderType::ThinThickThinLarge, "thinThickThinLargeGap"),
    (BorderType::Wave, "wave"),
    (BorderType::DoubleWave, "doubleWave"),
    (BorderType::DashSmall, "dashSmallGap"),
    (BorderType::DashDotStroked, "dashDotStroked"),
    (BorderType::Emboss, "threeDEmboss"),
    (BorderType::Engrave, "threeDEngrave"),
    (BorderType::Outset, "outset"),
    (BorderType::Inset, "inset"),
];

pub(super) fn value(borders: TableBorders, index: usize) -> Option<Value<'static>> {
    let sides = [
        borders.top,
        borders.left,
        borders.bottom,
        borders.right,
        borders.horizontal,
        borders.vertical,
    ];
    let border = if index == 0 {
        sides.iter().all(|s| *s == sides[0]).then_some(sides[0])??
    } else {
        sides.get(index - 1).copied().flatten()?
    };
    let (_, style) = STYLES.iter().find(|(ty, _)| *ty == border.border_type)?;
    let color = border.color.map_or_else(
        || "auto".into(),
        |(r, g, b)| format!("{r:02X}{g:02X}{b:02X}"),
    );
    let mut text = format!("{style};{};{color};{}", border.width, border.spacing);
    if border.shadow || border.frame {
        text.push_str(if border.shadow { ";true" } else { ";false" });
        text.push_str(if border.frame { ";true" } else { ";false" });
    }
    Some(Value::Text(Cow::Owned(text)))
}

/// Convert point and pixel widths only when they are representable in
/// eighths of a point. The canonical integer spelling is already in eighths.
fn eighths(s: &str) -> Option<u8> {
    let (number, factor) = if let Some(v) = s.strip_suffix("pt") {
        (v, 8.0)
    } else if let Some(v) = s.strip_suffix("px") {
        (v, 6.0)
    } else {
        return s.parse().ok();
    };
    let width = number.parse::<f64>().ok()? * factor;
    (width.fract() == 0.0 && (0.0..=255.0).contains(&width)).then_some(width as u8)
}

fn parse(text: &str, key: &'static str) -> Result<BorderStyle> {
    let compact;
    let text = if !text.contains(';') && text.split_whitespace().count() > 1 {
        let mut tokens = text.split_whitespace();
        let a = tokens.next().unwrap_or_default();
        let b = tokens.next().unwrap_or_default();
        let (style, width) = if eighths(a).is_some() { (b, a) } else { (a, b) };
        let color = tokens.next().unwrap_or_default();
        if tokens.next().is_some() {
            return Err(invalid(
                "DOC border shorthand is width, style and colour",
                key,
            ));
        }
        compact = format!("{style};{width};{color}");
        &compact
    } else {
        text
    };
    let mut parts = text.split(';').map(str::trim);
    let style = parts.next().unwrap_or_default();
    let thick = style.eq_ignore_ascii_case("thick") || style.eq_ignore_ascii_case("medium");
    let border_type = if style.eq_ignore_ascii_case("none") {
        BorderType::None
    } else if thick || style.eq_ignore_ascii_case("thin") || style.eq_ignore_ascii_case("solid") {
        BorderType::Single
    } else {
        STYLES
            .iter()
            .find(|(_, name)| name.eq_ignore_ascii_case(style))
            .map(|(ty, _)| *ty)
            .ok_or_else(|| invalid("DOC borders require a recognized line style", key))?
    };
    let width = match parts.next().filter(|s| !s.is_empty()) {
        None if border_type == BorderType::None => 0,
        None if thick => 12,
        None => 4,
        Some(s) => eighths(s)
            .filter(|w| (2..=96).contains(w) || *w == 0 && border_type == BorderType::None)
            .ok_or_else(|| {
                invalid(
                    "DOC border width must be 2 through 96 eighths of a point",
                    key,
                )
            })?,
    };
    let color = match parts
        .next()
        .filter(|s| !s.is_empty() && !s.eq_ignore_ascii_case("auto"))
    {
        None => None,
        Some(s) => {
            let hex = s.strip_prefix('#').unwrap_or(s);
            let rgb = u32::from_str_radix(hex, 16)
                .ok()
                .filter(|_| hex.len() == 6 && hex.bytes().all(|b| b.is_ascii_hexdigit()))
                .ok_or_else(|| {
                    invalid(
                        "DOC border colour must be auto or six hexadecimal digits",
                        key,
                    )
                })?;
            let [_, r, g, b] = rgb.to_be_bytes();
            Some((r, g, b))
        },
    };
    let spacing = match parts.next().filter(|s| !s.is_empty()) {
        None => 0,
        Some(s) => s
            .parse::<u8>()
            .ok()
            .filter(|s| *s <= 31)
            .ok_or_else(|| invalid("DOC border spacing must be 0 through 31 points", key))?,
    };
    let flag = |s: Option<&str>| match s {
        None | Some("false") => Ok(false),
        Some("true") => Ok(true),
        _ => Err(invalid(
            "DOC border shadow and frame flags must be true or false",
            key,
        )),
    };
    let shadow = flag(parts.next())?;
    let frame = flag(parts.next())?;
    if parts.next().is_some()
        || (border_type == BorderType::None
            && (width != 0 || color.is_some() || spacing != 0 || shadow || frame))
    {
        return Err(invalid("invalid DOC border fields", key));
    }
    Ok(BorderStyle {
        border_type,
        width,
        color,
        spacing,
        shadow,
        frame,
    })
}

impl Doc {
    pub(super) fn set_table_borders(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<WriteCommit>> {
        if !props
            .iter()
            .any(|(k, _)| KEYS.iter().any(|name| k.eq_ignore_ascii_case(name)))
        {
            return Ok(None);
        }
        let mut selections = std::collections::BTreeSet::new();
        let mut non_tables = false;
        let mut select = |node: &Node<'_>| -> Result<()> {
            if !matches!(node.item(), Item::Table(_)) {
                non_tables = true;
                return Ok(());
            }
            let position = node
                .own_position()
                .ok_or_else(|| Error::new(Code::PathNotFound, "table has no body position"))?;
            if !selections.contains(&position) {
                limit(
                    LimitKind::ExpandedTargets,
                    selections.len().saturating_add(1),
                    limits.max_expanded_targets(),
                )?;
                selections.insert(position);
            }
            Ok(())
        };
        if let Some(path) = target.path() {
            select(&crate::path::resolve::get(&Nav::new(self), path)?)?;
        } else if let Some(query) = target.query() {
            let walk = crate::query::run(Nav::new(self), query)?;
            if !walk.plan().diagnostics().is_empty() {
                return Err(Error::new(
                    Code::InvalidSelector,
                    "unsupported predicate in the DOC table selector",
                ));
            }
            for node in walk {
                select(&node?)?;
            }
        }
        if selections.is_empty() {
            if !non_tables {
                return Err(Error::new(
                    Code::ZeroMatches,
                    "the DOC border selector matched no table",
                ));
            }
            return Ok(None);
        }
        if non_tables {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "DOC table borders require exclusively table targets",
            ));
        }
        let mut all = None;
        let mut choices = [None; 6];
        for (name, v) in props.iter() {
            let Some(index) = KEYS.iter().position(|k| name.eq_ignore_ascii_case(k)) else {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "the DOC table property is not writable",
                )
                .with_format(litchi_core::FileFormat::Doc)
                .with_property_wire(name.as_str().to_owned()));
            };
            let key = KEYS[index];
            let text = v.as_text().ok_or_else(|| {
                invalid(
                    "DOC table borders require a style, width, colour and spacing",
                    key,
                )
            })?;
            let border = parse(text, key)?;
            if index == 0 {
                all = Some(border);
            } else {
                choices[index - 1] = Some(border);
            }
        }
        let operations = selections.len().saturating_mul(props.len());
        limit(LimitKind::Operations, operations, limits.max_operations())?;
        let [top, left, bottom, right, horizontal, vertical] = choices.map(|edge| edge.or(all));
        let borders = TableBorders {
            top,
            left,
            bottom,
            right,
            horizontal,
            vertical,
        };
        let changes = selections
            .into_iter()
            .map(|p| Assignment::TableBorders(p, borders))
            .collect::<Vec<_>>();
        self.publish(self.formatted_edit(limits, &changes)?, operations, limits)
            .map(Some)
    }
}
