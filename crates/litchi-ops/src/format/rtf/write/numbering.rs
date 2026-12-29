//! RTF list IDs identify native entries. Path indices are one-based ordinals.

use super::super::node::Item;
use super::{
    Code, Commit, Error, LimitKind, NewNode, Path, PathArg, Position, Predicate, Props, Result,
    Rtf, RunTables, SemanticLimits, Step, appearance, bound, name_eq, publish_format,
    resolve_exact, scripts,
};
use crate::value::{Scalar, ValueType};
use litchi_rtf::{
    edit::ListEntry,
    list::{List, ListLevel, ListLevelType as Format, ListOverride},
};

static FORMATS: &[Format] = &[
    Format::Decimal,
    Format::UpperRoman,
    Format::LowerRoman,
    Format::UpperLetter,
    Format::LowerLetter,
    Format::Ordinal,
    Format::CardinalText,
    Format::OrdinalText,
    Format::Bullet,
    Format::None,
];

#[derive(Default)]
struct Fields<'a> {
    id: Option<i32>,
    definition: Option<i32>,
    format: Option<Format>,
    text: Option<&'a str>,
    start: Option<i32>,
    indent: Option<i32>,
}

fn parse<'a>(props: &'a Props<'_>, instance: bool, add: bool) -> Result<Fields<'a>> {
    let mut fields = Fields::default();
    let mut seen = 0u16;
    for (key, value) in props.iter() {
        let wire = key.as_str();
        let index = [
            "id",
            "abstractNumId",
            "numFmt",
            "lvlText",
            "start",
            "indent",
            "format",
            "text",
        ]
        .iter()
        .position(|k| name_eq(wire, k))
        .map(|i| if i >= 6 { i - 4 } else { i });
        let Some(i) = index.filter(|i| match i {
            0 => add,
            1 => instance && add,
            4 => true,
            _ => !instance,
        }) else {
            return Err(appearance::unsupported(
                wire,
                "this RTF list property is not writable here",
            ));
        };
        if seen & (1 << i) != 0 {
            return Err(appearance::unsupported(
                wire,
                "assign each RTF list property once",
            ));
        }
        seen |= 1 << i;
        let bad =
            || Error::new(Code::InvalidValue, "invalid RTF list property").with_property_wire(wire);
        match i {
            2 => {
                let name = value.as_text().ok_or_else(bad)?;
                fields.format = Some(
                    *FORMATS
                        .iter()
                        .find(|&&f| name_eq(name, super::super::node::number_format(f)))
                        .ok_or_else(bad)?,
                );
            },
            3 => fields.text = Some(value.as_text().ok_or_else(bad)?),
            _ => {
                let n = value
                    .with_coerced(ValueType::Int, |v| match v {
                        Some(Scalar::Int(n)) => i32::try_from(n).map_err(|_| bad()),
                        _ => Err(bad()),
                    })
                    .map_err(|e| e.with_property_wire(wire))?;
                match i {
                    0 if n != 0 && n != -1 && (!instance || n > 0) => fields.id = Some(n),
                    1 => fields.definition = Some(n),
                    4 if (0..=32767).contains(&n) => fields.start = Some(n),
                    5 if (0..=31680).contains(&n) => fields.indent = Some(n),
                    _ => return Err(bad()),
                }
            },
        }
    }
    Ok(fields)
}

fn update(level: &mut ListLevel<'_>, fields: &Fields<'_>) -> Result<()> {
    if let Some(start) = fields.start {
        level.start_at = start;
    }
    if let Some(n) = fields.indent {
        level.left_indent = Some(n);
    }
    let old = level.level_type;
    if let Some(f) = fields.format {
        level.level_type = f;
    }
    if let Some(text) = fields.text {
        let invalid = || {
            Error::new(
                Code::InvalidValue,
                "use %1 through the current level in an RTF number label, or one bullet character",
            )
            .with_property_wire("lvlText")
        };
        let mut result = String::new();
        let mut chars = text.chars().peekable();
        while let Some(mut ch) = chars.next() {
            if ch == '%'
                && let Some(digit) = chars.next_if(|c| c.is_ascii_digit())
            {
                ch = char::from((digit as u8).checked_sub(b'1').ok_or_else(invalid)?);
            }
            if (ch.is_control() && ch as u32 > u32::from(level.level))
                || ch == ';'
                || ch.len_utf16() != 1
            {
                return Err(invalid());
            }
            result.push(ch);
        }
        if result.chars().count() > 255
            || (result.is_empty() && level.level_type != Format::None)
            || (level.is_bullet()
                && (result.chars().count() != 1 || result.chars().any(char::is_control)))
        {
            return Err(invalid());
        }
        level.number_text = result.into();
    } else if old != level.level_type
        && (level.is_bullet()
            || matches!(old, Format::Bullet | Format::None)
            || level.level_type == Format::None)
    {
        level.number_text = match level.level_type {
            Format::Bullet => "•".into(),
            Format::None => "".into(),
            _ => format!("{}.", char::from(level.level)).into(),
        };
    }
    Ok(())
}

pub(super) fn add(
    file: &Rtf,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let instance = name_eq(node.kind_name(), "num");
    let package = file.package();
    let fields = parse(node.props(), instance, true)?;
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    bound(LimitKind::StagedBytes, 2048, limits.max_staged_bytes())?;
    let id = fields.id.unwrap_or(0);
    let (entry, kind, index) = if instance {
        let base = fields.definition.ok_or_else(|| {
            Error::new(Code::MissingProperty, "supply an existing RTF list ID")
                .with_property_wire("abstractNumId")
        })?;
        let mut number = ListOverride::new(id, base);
        number.start_at_override = fields.start;
        number.level_count_override = Some(u8::from(fields.start.is_some()));
        (
            ListEntry::Instance(number),
            "num",
            package.list_overrides().len(),
        )
    } else {
        let mut list = List::new(id);
        list.simple = false;
        list.hybrid = true;
        for n in 0..9 {
            let mut level = ListLevel::new(n);
            level.level_type = fields.format.unwrap_or(Format::Decimal);
            level.number_text = match level.level_type {
                Format::Bullet => "•".into(),
                Format::None => "".into(),
                _ => format!("{}.", char::from(n)).into(),
            };
            let indent = if n == 0 {
                fields.indent.unwrap_or(720)
            } else {
                720 * (i32::from(n) + 1)
            };
            level.left_indent = Some(indent);
            level.first_line_indent = Some(-360);
            level.tabs.push(indent);
            if n == 0 {
                update(&mut level, &fields)?;
            }
            list.add_level(level);
        }
        (
            ListEntry::Definition(list),
            "abstractNum",
            package.lists().len(),
        )
    };
    let native = RunTables::new(package).add_numbering(entry).map_err(|e| {
        scripts::named_refusal(
            Some(if fields.id.is_some() {
                "id"
            } else {
                "abstractNumId"
            }),
            Error::from(e),
        )
    })?;
    let path = Path::from_steps([
        Step::new("numbering"),
        Step::new(kind).with(Predicate::Index(Position::new(index))),
    ]);
    Ok((publish_format(file, native, limits)?, path))
}

pub(super) fn change(
    file: &Rtf,
    path: &PathArg<'_>,
    props: Option<&Props<'_>>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let node = resolve_exact(file, path)?;
    let package = file.package();
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    let invalid = || {
        Error::new(
            Code::UnsupportedCapability,
            "select an RTF list definition, level or numbered instance",
        )
    };
    let raw = match (node.item, props) {
        (Item::AbstractNum(list), None) => package.remove_list(list.id, false),
        (Item::Num(number), None) => package.remove_list(number.index, true),
        (Item::Num(number), Some(p)) => {
            let fields = parse(p, true, false)?;
            package.restart_list(number.index, fields.start.ok_or_else(invalid)?)
        },
        (item, Some(p)) => {
            let (list, old) = match item {
                Item::Level(l) => (
                    package
                        .lists()
                        .iter()
                        .find(|d| d.levels.iter().any(|v| std::ptr::eq(l, v)))
                        .ok_or_else(invalid)?,
                    l,
                ),
                Item::AbstractNum(d) => (d, d.levels.first().ok_or_else(invalid)?),
                _ => return Err(invalid()),
            };
            let mut level = old.clone();
            update(&mut level, &parse(p, false, false)?)?;
            package.set_list_level(list.id, &level)
        },
        _ => return Err(invalid()),
    };
    let key = props.and_then(|p| p.iter().next()).map(|(k, _)| k.as_str());
    publish_format(
        file,
        raw.map_err(|e| match (key, e) {
            (Some(k), e) => appearance::refusal(e, k),
            (None, litchi_rtf::edit::Error::Refused(r)) => {
                Error::new(Code::UnsupportedCapability, r.reason())
            },
            (_, e) => Error::from(e),
        })?,
        limits,
    )
}
