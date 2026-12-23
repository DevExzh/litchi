//! XLS workbook settings and document properties in replay order.

use super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result};

pub(super) fn workbook(
    out: &mut Out,
    root: &Node<'_>,
    mut sheet_settings: Vec<(String, Props<'static>)>,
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
    // Print areas and titles create workbook names. Set those before
    // locking the structure, leaving sheet protection until afterwards.
    if settings
        .iter()
        .any(|(key, _)| key.as_str() == "workbook.lockStructure")
    {
        for (path, sheet) in &mut sheet_settings {
            let mut names = Props::new();
            for (key, value) in std::mem::take(sheet) {
                if matches!(
                    key.as_str(),
                    "printArea" | "printTitleRows" | "printTitleCols"
                ) {
                    names.push(key, value);
                } else {
                    sheet.push(key, value);
                }
            }
            out.set(path, names);
        }
    }
    out.set("/", settings);
    out.set("/", metadata);
    // Visibility edits require every worksheet to be unprotected.
    // Apply sheet protection only after all tabs have their final state.
    for (path, settings) in sheet_settings {
        out.set(&path, settings);
    }
    Ok(())
}
