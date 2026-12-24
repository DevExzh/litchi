//! XLS workbook settings and document properties in replay order.

#[cfg(test)]
mod tests;

type Sheet = (String, Props<'static>);

use super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result};

pub(super) fn workbook(
    out: &mut Out,
    root: &Node<'_>,
    sheet_settings: Vec<Sheet>,
    source: usize,
) -> Result<(usize, usize)> {
    let format = FileFormat::Xls;
    // Select the active tab after creating and hiding sheets, before
    // applying protection. OLE metadata uses a separate transaction.
    let mut settings = Props::new();
    let mut metadata = Props::new();
    // Stage each property as replay would. The reader tolerates values
    // outside the writer's limits, and earlier text can change the code page.
    let mut target = litchi_ole_common::property_set::SummaryProperties::new();
    let (projection, omitted) = root
        .as_xls()
        .ok_or_else(|| Error::new(Code::InternalError, "expected an XLS workbook"))?
        .dump_workbook()?;
    if let Some(what) = omitted {
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                format!("dump skipped {what} at /"),
            )
            .with_format(format),
        );
    }
    for (key, value) in out.props_from(
        root,
        ElementKind::Workbook,
        Command::Set,
        &[],
        Some(projection),
    )? {
        if key.as_str().starts_with("workbook.")
            || key.as_str().starts_with("calc.")
            || key.as_str() == "activeTab"
        {
            if !crate::format::xls::default_setting(key.as_str(), &value) {
                settings.push(key, value);
            }
            continue;
        }
        let assignment = Props::new().with(key.clone(), value);
        if crate::format::ole_metadata::apply(&mut target, &assignment, format).is_ok() {
            metadata.extend(assignment);
        } else {
            out.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump skipped {} at / because the XLS writer cannot store its value",
                        key.as_str()
                    ),
                )
                .with_property_wire(key.as_str())
                .with_format(format),
            );
        }
    }
    let start = out.items.len();
    let keys = plan(out, source, settings, metadata, sheet_settings);
    Ok((out.items.len() - start, keys))
}

fn plan(
    out: &mut Out,
    source: usize,
    mut settings: Props<'static>,
    mut metadata: Props<'static>,
    sheets: Vec<Sheet>,
) -> usize {
    let added = settings
        .iter()
        .any(|(k, _)| k.as_str() != "workbook.date1904")
        || metadata
            .iter()
            .any(|(k, _)| k.as_str().starts_with("extended."));
    if added {
        // The candidate includes split commands for protected sheets.
        // Discard only this suffix on overflow, leaving the earlier column
        // formats, quote prefixes, merges and their layout slots intact.
        let start = out.items.len();
        append(out, settings.clone(), metadata.clone(), sheets.clone());
        let Some(limit) = super::replay_cost::exceeded(&out.items, source, metadata.len()) else {
            return metadata.len();
        };
        out.items.truncate(start);
        settings = settings
            .into_iter()
            .filter(|(k, _)| k.as_str() == "workbook.date1904")
            .collect();
        metadata = metadata
            .into_iter()
            .filter(|(k, _)| !k.as_str().starts_with("extended."))
            .collect();
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                format!("dump skipped additional XLS workbook settings at the {limit}"),
            )
            .with_format(FileFormat::Xls),
        );
    }
    let keys = metadata.len();
    append(out, settings, metadata, sheets);
    keys
}

fn append(
    out: &mut Out,
    settings: Props<'static>,
    metadata: Props<'static>,
    mut sheet_settings: Vec<Sheet>,
) {
    let locking = settings
        .get(crate::Key::wire("workbook.lockStructure"))
        .is_some();
    if locking {
        // Print names must precede a structure lock. Keep an unprotected
        // sheet's settings together. Only protection itself must wait.
        for (path, sheet) in &mut sheet_settings {
            if !sheet.iter().any(|(key, _)| {
                matches!(
                    key.as_str(),
                    "printArea" | "printTitleRows" | "printTitleCols"
                )
            }) {
                continue;
            }
            let mut before = std::mem::take(sheet);
            if before.get(crate::Key::wire("protect")).is_some() {
                for (key, value) in std::mem::take(&mut before) {
                    if key.as_str() == "protect" {
                        sheet.push(key, value);
                    } else {
                        before.push(key, value);
                    }
                }
            }
            out.set(path, before);
        }
    }
    out.set("/", settings);
    out.set("/", metadata);
    // Visibility edits require every worksheet to be unprotected.
    // Apply sheet protection only after all tabs have their final state.
    for (path, settings) in sheet_settings {
        out.set(&path, settings);
    }
}

/// Replacing a value with a run array still costs one operation. At the
/// history limit keep the plain value instead, without splitting the edit.
#[derive(Default)]
pub(super) struct Runs {
    values: Vec<usize>,
    // A sheet often uses one cell XF and a handful of run fonts. Each
    // font fragment depends on that XF through the inherited defaults.
    pub(super) xf: Option<u16>,
    pub(super) props: Props<'static>,
    pub(super) fonts: crate::format::xls::ReplayFonts,
    pub(super) skipped: bool,
}

impl Runs {
    pub(super) fn record(&mut self, slot: usize, value_only: bool) {
        if value_only {
            self.values.push(slot);
        }
    }

    pub(super) fn finish(self, out: &mut Out, source: usize) {
        if self.values.is_empty()
            || super::replay_cost::exceeded(&out.items, source, 0) != Some("replay history limit")
        {
            return;
        }
        for slot in self.values {
            let Some(props) = &mut out.items[slot].props else {
                continue;
            };
            let Some(raw) = props
                .get(crate::Key::wire("runs"))
                .and_then(crate::PropValue::as_text)
            else {
                continue;
            };
            if let Ok(list) = serde_json::from_str::<Vec<Props<'_>>>(raw) {
                let text: String = list
                    .iter()
                    .filter_map(|p| p.get(crate::Key::wire("text"))?.as_text())
                    .collect();
                *props = Props::new().with(crate::Key::wire("value"), text);
            }
        }
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump skipped XLS rich text at the replay limit",
            )
            .with_property_wire("runs"),
        );
    }
}
