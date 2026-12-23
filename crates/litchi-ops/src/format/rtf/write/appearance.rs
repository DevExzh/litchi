//! Resolve source-bound paragraph properties before applying direct overrides.

use super::super::spec;
use super::{
    Commit, LimitKind, ParagraphProperties, Position, Rtf, RunTables, SemanticLimits, bound,
    paragraph_properties, publish_format,
};
use crate::{Code, Error, Props, Result};
use litchi_rtf::edit::ParagraphAppearance;

pub(super) fn requested(props: &Props<'_>) -> bool {
    props.iter().any(|(k, _)| {
        let k = super::super::paragraph::canonical(k.as_str());
        k.eq_ignore_ascii_case("style")
            || spec::PARAGRAPH_PROPS
                .get(19..=30)
                .unwrap_or_default()
                .iter()
                .any(|p| k.eq_ignore_ascii_case(p.name))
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
    props: &Props<'_>,
    fields: &ParagraphProperties<'_>,
    tables: &mut RunTables,
) -> Result<ParagraphAppearance> {
    let mut patch = ParagraphAppearance {
        alignment: fields.alignment,
        layout: fields.layout.unwrap_or_default(),
        ..Default::default()
    };
    if !requested(props) {
        return Ok(patch);
    }
    if let Some(line) = props.get(crate::Key::wire("lineSpacing"))
        && let Some(rule) = props.get(crate::Key::wire("lineRule"))
        && line.is_null() != rule.is_null()
    {
        return Err(invalid());
    }
    let mut seen = 0u64;
    for (key, value) in props.iter() {
        let key = super::super::paragraph::canonical(key.as_str());
        let Some((index, field)) = spec::PARAGRAPH_PROPS
            .iter()
            .enumerate()
            .find(|(_, p)| key.eq_ignore_ascii_case(p.name))
        else {
            return Err(invalid());
        };
        let bit = 1u64 << index;
        if seen & bit != 0 {
            return Err(invalid().with_property_wire(field.name));
        }
        seen |= bit;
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
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let fields = paragraph_properties(props)?;
    if fields.text.is_some() {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "RTF paragraph styling requires a separate text edit",
        ));
    }
    let mut tables = RunTables::new(&file.0.package);
    let patch = parse(file, props, &fields, &mut tables)?;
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
