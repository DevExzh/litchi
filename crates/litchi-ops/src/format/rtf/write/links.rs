//! Main-story links. Keep the field switches separate from the result runs.

use super::super::links::{LINES, PROPS, UNDERLINE};
use super::{
    Code, Commit, Error, Props, Resources, Result, Rtf, RunFormatPatch, RunTables, SemanticLimits,
    marks::Target, objects::refuse, publish_format, run_property, scripts::named_refusal,
    update::unsupported,
};
use crate::value::{Scalar, ValueType};
use litchi_rtf::edit::InlineObject;

#[derive(Default)]
struct Values<'a> {
    text: Option<&'a str>,
    url: Option<&'a str>,
    location: Option<&'a str>,
    tooltip: Option<&'a str>,
    format: RunFormatPatch,
    operand: Option<&'a str>,
    label: Option<&'a str>,
    style: Option<&'a str>,
    multiline: bool,
}

fn parse<'a>(
    file: &Rtf,
    props: &'a Props<'_>,
    tables: &mut RunTables,
    adding: bool,
    current: Resources<'_>,
    indices: &[usize],
) -> Result<Values<'a>> {
    let mut v = Values::default();
    let mut seen = 0u16;
    for (k, _) in props.iter() {
        let key = k.as_str();
        if let Some(i) = PROPS.iter().position(|p| key.eq_ignore_ascii_case(p.name)) {
            if seen & (1 << i) != 0 {
                return Err(refuse(
                    Code::InvalidArgument,
                    key,
                    "duplicate hyperlink property".into(),
                ));
            }
            seen |= 1 << i;
        }
    }
    for (k, value) in props.iter() {
        let key = k.as_str();
        let Some((i, p)) = PROPS
            .iter()
            .enumerate()
            .find(|(_, p)| key.eq_ignore_ascii_case(p.name))
        else {
            return Err(unsupported(key, "unknown RTF link property"));
        };
        if !(if adding { p.access.add } else { p.access.set }) {
            return Err(unsupported(key, "this RTF link property is read-only"));
        }
        let invalid = || {
            refuse(
                Code::InvalidValue,
                key,
                "invalid RTF hyperlink value".into(),
            )
        };
        if i >= 6 {
            v.style.get_or_insert(key);
            let set = if p.name == "underline" {
                value.with_coerced(ValueType::Token(&UNDERLINE), |line| {
                    let Some(Scalar::Token(name)) = line else {
                        return Err(invalid());
                    };
                    let index = UNDERLINE
                        .values()
                        .iter()
                        .position(|n| *n == name)
                        .ok_or_else(invalid)?;
                    Ok(v.format.with_underline(LINES[index]))
                })
            } else {
                run_property(file, v.format, current, p.name, value, tables)
            };
            v.format = set.map_err(|e| named_refusal(Some(key), e.with_property_wire(key)))?;
            // Check each successive key against every non-editable result. An
            // equal key must not mask the spelling of a later conflicting one.
            let package = &file.0.package;
            if indices.iter().any(|&i| {
                package
                    .fields()
                    .get(i)
                    .is_some_and(|f| !f.result_events.is_empty())
                    && package.hyperlink_formats(i).any(|f| v.format.changes(f))
            }) {
                return Err(unsupported(
                    key,
                    "edit the target or change this nested label in Word",
                ));
            }
            continue;
        }
        let s = value.as_text().ok_or_else(invalid)?;
        if !adding && i == 0 {
            // A cached result may include a line or paragraph break.
            // Check equality against each selected field before refusing to write it.
            v.multiline = s.chars().any(|c| c.is_control() && c != '\t');
        } else if s.chars().any(|c| c.is_control() && !(i == 0 && c == '\t')) {
            return Err(unsupported(
                key,
                "this control character cannot be written in a link",
            ));
        }
        if matches!(i, 1 | 2 | 5) && s.trim().is_empty() {
            return Err(invalid());
        }
        if i == 2 && v.url.is_some()
            || i == 1 && v.location.is_some() && seen & 4 != 0
            || matches!(i, 2 | 5) && v.location.is_some()
        {
            return Err(unsupported(
                key,
                "use docLocation with a URL or anchor for a local link",
            ));
        }
        if i == 0 {
            if s.len() > litchi_rtf::field::MAX_RESULT_LEN {
                return Err(unsupported(
                    key,
                    "this text exceeds the RTF field result limit",
                ));
            }
            v.label = Some(key);
            v.text = Some(s);
            continue;
        }
        // An existing operand may be unquoted. The complete encoded
        // instruction is checked again after applying all replacements.
        if s.len() + "HYPERLINK ".len() > litchi_rtf::field::MAX_INSTRUCTION_LEN {
            return Err(unsupported(
                key,
                "this value exceeds the RTF field instruction limit",
            ));
        }
        v.operand = Some(key);
        match i {
            1 => v.url = Some(s),
            2 | 5 => v.location = Some(s),
            3 => v.tooltip = Some(s).filter(|s| !s.is_empty()),
            _ => unreachable!(),
        }
    }
    if adding
        && let Some(key) = v.style
        && v.text.unwrap_or_default().is_empty()
    {
        return Err(unsupported(
            key,
            "set the text of the link together with its formatting",
        ));
    }
    Ok(v)
}

pub(super) fn create(
    file: &Rtf,
    props: &Props<'_>,
    tables: &mut RunTables,
) -> Result<InlineObject> {
    let v = parse(file, props, tables, true, Resources::default(), &[])?;
    if v.url.or(v.location).is_none() {
        return Err(refuse(
            Code::MissingProperty,
            "url",
            "a link needs a URL or anchor".into(),
        ));
    }
    let text = v.text.unwrap_or_default();
    tables
        .hyperlink(v.url, v.location, v.tooltip, text, v.format)
        .map_err(|e| named_refusal(v.operand.or(v.label).or(v.style), e.into()))
}

pub(super) fn set(
    file: &Rtf,
    targets: &[Target],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    super::bound(
        super::LimitKind::Operations,
        targets.len(),
        limits.max_operations(),
    )?;
    let indices: Vec<_> = targets
        .iter()
        .filter_map(|t| {
            if let Target::Hyperlink(i) = t {
                Some(*i)
            } else {
                None
            }
        })
        .collect();
    let package = &file.0.package;
    let current = indices
        .iter()
        .flat_map(|&i| package.hyperlink_formats(i))
        .map(|f| Resources::of(file, f))
        .reduce(Resources::common)
        .unwrap_or_default();
    let mut tables = RunTables::new(package);
    let v = parse(file, props, &mut tables, false, current, &indices)?;
    super::bound(
        super::LimitKind::StagedBytes,
        tables.staged_bytes(),
        limits.max_staged_bytes(),
    )?;
    for &i in &indices {
        let Some(field) = package.fields().get(i) else {
            return Err(Error::new(Code::PathNotFound, "missing RTF hyperlink"));
        };
        let blocked = package.hyperlink_formats(i).next().is_none();
        if (blocked || !field.result_events.is_empty() || v.multiline)
            && v.text
                .is_some_and(|t| Some(t) != package.hyperlink_label(i).as_deref())
            && let Some(key) = v.label
        {
            return Err(unsupported(
                key,
                "this label cannot be replaced as plain text. Edit the target or change the label in Word",
            ));
        }
        if let Some(key) = v.style {
            if blocked {
                return Err(unsupported(
                    key,
                    "this label cannot be formatted as plain text. Edit the target or change the label in Word",
                ));
            }
            if v.text.map_or_else(
                || package.hyperlink_label(i).is_none_or(|s| s.is_empty()),
                str::is_empty,
            ) {
                return Err(unsupported(
                    key,
                    "set the text of the link together with its formatting",
                ));
            }
        }
    }
    let native = tables
        .commit_hyperlinks(&indices, v.url, v.location, v.text, v.format)
        .map_err(|e| named_refusal(v.operand.or(v.label).or(v.style), e.into()))?;
    publish_format(file, native, limits)
}
