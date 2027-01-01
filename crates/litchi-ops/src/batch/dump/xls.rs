//! XLS workbook settings and document properties in replay order.

mod colors;
pub(super) mod filters;
mod groups;
pub(super) mod names;
pub(super) mod tables;
pub(super) mod widths;

#[cfg(test)]
mod tests;

type Sheet = (String, Props<'static>);

use super::sheet::XlsLayout;
use super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result};
use crate::format::xls::Xls;

pub(super) fn workbook(
    out: &mut Out,
    root: &Node<'_>,
    sheet_settings: Vec<Sheet>,
    source: usize,
    mut layout: XlsLayout,
    book: &Xls,
    sheets: usize,
) -> Result<()> {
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
    if let Some((trailing, keys)) = plan(
        out,
        source,
        settings,
        metadata,
        sheet_settings,
        &mut layout,
        Some((book, sheets)),
    ) {
        layout.finish(out, source);
        if !out.xls_runs.present {
            super::xls_pictures::emit(out, book, sheets, source, trailing, keys);
        }
    }
    Ok(())
}

/// Return the trailing settings and metadata counts if layout and pictures
/// still need to be finalized. A complete rich replay needs no trimming.
fn plan(
    out: &mut Out,
    source: usize,
    mut settings: Props<'static>,
    mut metadata: Props<'static>,
    mut sheets: Vec<Sheet>,
    layout: &mut XlsLayout,
    pictures: Option<(&Xls, usize)>,
) -> Option<(usize, usize)> {
    let added = settings
        .iter()
        .any(|(k, _)| k.as_str() != "workbook.date1904")
        || metadata
            .iter()
            .any(|(k, _)| k.as_str().starts_with("extended."));
    let optional = |key: &str| {
        matches!(
            key,
            "defaultRowHeight"
                | "defaultColWidth"
                | "evenHeader"
                | "evenFooter"
                | "firstHeader"
                | "firstFooter"
        )
    };
    let page = sheets
        .iter()
        .any(|(_, props)| props.iter().any(|(key, _)| optional(key.as_str())));
    if added || out.xls_runs.present || page {
        // Include every trailing edit, including print names split from
        // protection. Run formatting yields before any existing settings.
        let start = out.items.len();
        append(out, settings.clone(), metadata.clone(), sheets.clone());
        let mut trailing = out.items.len() - start;
        let limit = |out: &mut Out| {
            super::replay_cost::exceeded(
                &out.items,
                source,
                metadata.len(),
                &mut out.xls_runs.estimate,
            )
        };
        let mut exceeded = if page {
            super::replay_cost::separate_limit(&out.items, source, metadata.len())
        } else {
            limit(out)
        };
        if page && let Some(reason) = exceeded {
            // Preserve the cell and layout budget of a dump without these
            // settings. Rebuild only the trailing commands, once.
            out.items.truncate(start);
            out.xls_runs.estimate = None;
            for (path, props) in &mut sheets {
                let before = props.len();
                if props.get(crate::Key::wire("defaultColWidth")).is_some()
                    && let Some(sheet) = widths::index(path)
                {
                    out.xls_runs.widths.omit(sheet);
                }
                props.retain(&mut |key, _| !optional(key));
                if before != props.len() {
                    let message = format!(
                        "dump skipped XLS defaults or first and even page text on {path} at the {reason}"
                    );
                    out.warnings.push(
                        Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Xls),
                    );
                }
            }
            append(out, settings.clone(), metadata.clone(), sheets.clone());
            trailing = out.items.len() - start;
            exceeded = limit(out);
        }
        if out.xls_runs.present {
            // Pictures reserve more headroom than settings. Try them before
            // discarding any layout or settings that the plain dump keeps.
            let over = exceeded.is_some()
                && super::replay_cost::over_history(&out.items, source, &mut out.xls_runs.estimate);
            if over
                || pictures.is_some_and(|(book, count)| {
                    super::xls_pictures::emit(out, book, count, source, trailing, metadata.len())
                })
            {
                layout.remap(&plain_values(out));
                exceeded = limit(out);
            } else if exceeded.is_none() {
                return None;
            }
        }
        let Some(limit) = exceeded.filter(|_| added) else {
            return Some((trailing, metadata.len()));
        };
        out.items.truncate(out.items.len() - trailing);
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
    let start = out.items.len();
    append(out, settings, metadata, sheets);
    Some((out.items.len() - start, keys))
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

/// Workbook-local state for projecting rich cells.
#[derive(Default)]
pub(super) struct Runs {
    pub(super) colors: colors::Colors,
    pub(super) widths: widths::Widths,
    pub(super) formulas: bool,
    pub(super) present: bool,
    // A sheet often uses one cell XF and a handful of run fonts. Each
    // font fragment depends on that XF through the inherited defaults.
    pub(super) xf: Option<u16>,
    pub(super) props: Props<'static>,
    pub(super) fonts: crate::format::xls::ReplayFonts,
    pub(super) skipped: bool,
    pub(super) estimate: super::replay_cost::Memo,
}

/// Restore the ordinary XLS dump shape without walking the workbook again.
/// A formatted cell needs a value command followed by its XF assignments.
fn plain_values(out: &mut Out) -> Vec<usize> {
    let mut slots = Vec::with_capacity(out.items.len() + 1);
    for mut item in std::mem::take(&mut out.items) {
        slots.push(out.items.len());
        if let Some(props) = &mut item.props
            && let Some(raw) = props
                .get(crate::Key::wire("runs"))
                .and_then(crate::PropValue::as_text)
            && let Ok(list) = serde_json::from_str::<Vec<Props<'_>>>(raw)
        {
            let text: String = list
                .iter()
                .filter_map(|p| p.get(crate::Key::wire("text"))?.as_text())
                .collect();
            let plain = Props::with_capacity(1).with(crate::Key::wire("value"), text);
            if props.len() == 1 {
                *props = plain;
            } else if let Some(path) = item.path.as_deref() {
                out.set(path, plain);
                *props = std::mem::take(props)
                    .into_iter()
                    .filter(|(key, _)| key.as_str() != "runs")
                    .collect();
            }
        }
        out.items.push(item);
    }
    slots.push(out.items.len());
    out.xls_runs.present = false;
    out.xls_runs.estimate = None;
    out.warnings.push(
        Error::new(
            Code::UnsupportedProperty,
            "dump skipped XLS rich text at the replay history limit",
        )
        .with_property_wire("runs"),
    );
    slots
}
