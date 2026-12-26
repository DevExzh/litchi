//! Resolve source-bound paragraph properties before applying direct overrides.

use super::super::spec;
use super::{
    Commit, LimitKind, ParagraphProperties, Position, Rtf, RunTables, SemanticLimits, bound,
    publish_format,
};
use crate::{Code, Error, Props, Result};
use litchi_rtf::edit::{LineRule, ParagraphAppearance};

pub(super) fn field(key: &str) -> Option<(usize, &'static crate::node::spec::PropSpec)> {
    let name = super::super::paragraph::canonical(key);
    spec::PARAGRAPH_PROPS
        .iter()
        .enumerate()
        .find(|(_, p)| name.len() == p.name.len() && super::super::paragraph::named(name, p.name))
}

// Scalar style and fill edits can share the same source index. Compound
// appearance edits still use the full, per-key validation in the set path.
pub(super) fn can_coalesce(props: &Props<'_>) -> bool {
    props.iter().all(|(k, _)| {
        let name = k.as_str();
        if !name
            .as_bytes()
            .first()
            .is_some_and(|b| b"bdflnpst".contains(&b.to_ascii_lowercase()))
        {
            return true;
        }
        match field(name) {
            Some((10 | 20, _)) => props.len() == 1,
            Some((11 | 12 | 19..=32, _)) => false,
            _ => true,
        }
    })
}

/// The ordinary layout editor cannot rewrite a body with style or list
/// references. Apply pagination in the paragraph's own formatting scope.
pub(super) fn dependent(p: litchi_rtf::text::Paragraph<'_>) -> bool {
    let format = p.format();
    format.style().is_some() || format.list_override().is_some() || format.list_level().is_some()
}

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid RTF paragraph property")
}

pub(super) fn key<'a>(fields: &ParagraphProperties<'a>) -> &'a str {
    // Prefer the style when it is the reason that a combined edit fails.
    fields
        .appearance
        .iter()
        .find(|(index, _, _)| *index == 10)
        .or_else(|| fields.appearance.first())
        .map_or(fields.pagination.unwrap_or("style"), |&(_, name, _)| name)
}

#[cold]
#[inline(never)]
pub(super) fn unsupported(name: &str, reason: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, reason)
        .with_property_wire(name)
        .with_format(litchi_core::FileFormat::Rtf)
}

pub(super) fn parse(
    file: &Rtf,
    fields: &ParagraphProperties<'_>,
    tables: &mut RunTables,
) -> Result<ParagraphAppearance> {
    let mut patch = ParagraphAppearance {
        alignment: fields.alignment,
        layout: fields.layout.unwrap_or_default(),
        ..Default::default()
    };
    let mut clear_line = None;
    for &(index, wire, value) in &fields.appearance {
        let field = spec::PARAGRAPH_PROPS.get(index).ok_or_else(invalid)?;
        if (19..=30).contains(&index) {
            value
                .with_coerced(field.ty, |v| {
                    super::super::paragraph::assign(file, tables, &mut patch, index, v)
                })
                .map_err(|e| e.with_property_wire(wire))?;
            if patch.shading.is_some() && patch.fill.is_some() {
                return Err(unsupported(
                    wire,
                    "shd and fill both set the paragraph background",
                ));
            }
            if matches!(index, 29 | 30) {
                let mixed_clear = clear_line
                    .replace(value.is_null())
                    .is_some_and(|old| old != value.is_null());
                let mixed_units = matches!((patch.line, patch.rule), (Some((_, multiple)), Some(rule))
                    if multiple != (rule == LineRule::Multiple));
                if mixed_clear || mixed_units {
                    return Err(unsupported(wire, "inconsistent RTF line spacing and rule"));
                }
            }
        }
        if index == 10 {
            patch.style = Some(style(file, value, wire)?);
        }
    }
    Ok(patch)
}

fn style(file: &Rtf, value: &crate::PropValue<'_>, wire: &str) -> Result<Option<u16>> {
    let invalid_id = || invalid().with_property_wire(wire);
    if let crate::PropValue::Int(n) = value {
        return u16::try_from(*n).map(Some).map_err(|_| invalid_id());
    }
    if value.is_null() || value.as_text() == Some("") {
        return Ok(None);
    }
    let name = value.as_text().ok_or_else(invalid_id)?;
    if name
        .trim_start_matches(['+', '-'])
        .bytes()
        .all(|b| b.is_ascii_digit())
    {
        return name.parse().map(Some).map_err(|_| invalid_id());
    }
    let mut styles = file
        .0
        .package
        .styles()
        .iter()
        .filter(|s| s.is_paragraph_style() && super::name_eq(&s.name, name));
    let selected = styles
        .next()
        .filter(|_| styles.next().is_none())
        .ok_or_else(|| unsupported(wire, "expected a unique RTF paragraph style name or id"))?;
    Ok(Some(selected.id))
}

pub(super) fn staged_bytes(patch: &ParagraphAppearance) -> usize {
    size_of_val(patch) + patch.tabs.as_deref().map_or(0, size_of_val)
}

pub(super) fn refusal(error: litchi_rtf::edit::Error, name: &str) -> Error {
    if let litchi_rtf::edit::Error::Refused(r) = &error {
        if r.operation() == "apply paragraph style" {
            return Error::new(
                Code::UnsupportedProperty,
                format!("cannot apply RTF style containing {}", r.reason()),
            )
            .with_property_wire(name)
            .with_format(litchi_core::FileFormat::Rtf);
        }
        return unsupported(name, r.reason());
    }
    error.into()
}

pub(super) fn set(
    file: &Rtf,
    positions: &[Position],
    fields: &ParagraphProperties<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let mut tables = RunTables::new(&file.0.package);
    let patch = parse(file, fields, &mut tables)?;
    if fields.text.is_some() {
        return Err(unsupported(
            key(fields),
            "RTF paragraph styling requires a separate text edit",
        ));
    }
    bound(
        LimitKind::Operations,
        positions.len(),
        limits.max_operations(),
    )?;
    bound(
        LimitKind::StagedBytes,
        positions
            .len()
            .saturating_mul(staged_bytes(&patch))
            .saturating_add(tables.staged_bytes()),
        limits.max_staged_bytes(),
    )?;
    let native = tables
        .commit(super::native_edit(file, limits)?, |edit| {
            edit.commit_paragraph_appearance(positions, &patch)
        })
        .map_err(|e| {
            let mut wire = key(fields);
            if let litchi_rtf::edit::Error::Refused(r) = &e
                && r.kind() == litchi_rtf::edit::RefusalKind::UnsupportedProperty
                && let Some(&(_, name, _)) = fields.appearance.iter().find(|(i, _, _)| {
                    spec::PARAGRAPH_PROPS
                        .get(*i)
                        .is_some_and(|p| p.name == r.operation())
                        || *i == 20 && r.operation() == "shd"
                })
            {
                wire = name;
            }
            refusal(e, wire)
        })?;
    publish_format(file, native, limits)
}
