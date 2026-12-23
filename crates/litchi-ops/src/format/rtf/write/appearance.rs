//! Resolve source-bound paragraph properties before applying direct overrides.

use super::super::spec;
use super::{
    Commit, LimitKind, ParagraphProperties, Position, Rtf, RunTables, SemanticLimits, bound,
    publish_format,
};
use crate::{Code, Error, Props, Result};
use litchi_rtf::edit::ParagraphAppearance;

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
            .is_some_and(|b| b"bdflpst".contains(&b.to_ascii_lowercase()))
        {
            return true;
        }
        match field(name) {
            Some((10 | 20, _)) => props.len() == 1,
            Some((19..=30, _)) => false,
            _ => true,
        }
    })
}

fn invalid() -> Error {
    Error::new(
        Code::InvalidValue,
        "invalid or ambiguous RTF paragraph property",
    )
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
    for &(index, value) in &fields.appearance {
        let field = spec::PARAGRAPH_PROPS.get(index).ok_or_else(invalid)?;
        if matches!(index, 29 | 30)
            && clear_line
                .replace(value.is_null())
                .is_some_and(|prev| prev != value.is_null())
        {
            return Err(invalid());
        }
        if (19..=30).contains(&index) {
            value
                .with_coerced(field.ty, |v| {
                    super::super::paragraph::assign(file, tables, &mut patch, index, v)
                })
                .map_err(|e| e.with_property_wire(field.name))?;
        }
        if index == 10 {
            let name = value.as_text();
            patch.style = Some(if value.is_null() || name == Some("") {
                None
            } else {
                let id = match value {
                    crate::PropValue::Int(n) => u16::try_from(*n).ok(),
                    _ => name.and_then(|s| s.parse::<u16>().ok()),
                };
                if let Some(id) = id {
                    Some(id)
                } else {
                    let mut styles = file.0.package.styles().iter().filter(|s| {
                        s.is_paragraph_style()
                            && name.is_some_and(|n| s.name.eq_ignore_ascii_case(n))
                    });
                    Some(
                        styles
                            .next()
                            .filter(|_| styles.next().is_none())
                            .ok_or_else(|| {
                                Error::new(
                                    Code::UnsupportedCapability,
                                    "expected a unique RTF paragraph style name or id",
                                )
                                .with_property_wire("style")
                            })?
                            .id,
                    )
                }
            });
        }
    }
    Ok(patch)
}

pub(super) fn staged_bytes(patch: &ParagraphAppearance) -> usize {
    size_of_val(patch) + patch.tabs.as_deref().map_or(0, size_of_val)
}

pub(super) fn refusal(error: litchi_rtf::edit::Error) -> Error {
    if let litchi_rtf::edit::Error::Refused(r) = &error {
        if r.operation() == "apply paragraph style" {
            return Error::new(
                Code::UnsupportedCapability,
                format!("cannot apply RTF style containing {}", r.reason()),
            )
            .with_property_wire("style")
            .with_format(litchi_core::FileFormat::Rtf);
        }
        return Error::new(Code::UnsupportedCapability, r.reason())
            .with_format(litchi_core::FileFormat::Rtf);
    }
    error.into()
}

pub(super) fn set(
    file: &Rtf,
    positions: &[Position],
    fields: &ParagraphProperties<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    if fields.text.is_some() {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "RTF paragraph styling requires a separate text edit",
        ));
    }
    let mut tables = RunTables::new(&file.0.package);
    let patch = parse(file, fields, &mut tables)?;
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
        .map_err(refusal)?;
    publish_format(file, native, limits)
}
