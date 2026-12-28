//! A page fit spans the sheet properties and the print setup.

use super::{Edit, Result, WorksheetLayout, attrs, invalid, set_child, splice};
use crate::page_setup::{Fit, Paper, parse_worksheet_page_setup_tolerant};
use crate::sheet::properties::parse_sheet_properties;

fn enabled(xml: &[u8]) -> Result<bool> {
    Ok(parse_sheet_properties(xml)?
        .as_ref()
        .and_then(|p| p.page_setup_properties())
        .is_some_and(|p| p.fit_to_page()))
}

fn switch(source: &[u8], on: bool) -> Result<Vec<u8>> {
    set_child(source, "pageSetUpPr", |old, q| {
        let tag = format!("<{q}/>");
        attrs(
            old.unwrap_or(tag.as_bytes()),
            &[("fitToPage", Some(u8::from(on).to_string()))],
        )
        .map(Some)
    })
}

impl Edit {
    /// Set a paper code or fit dimensions. An inner `None` disables fitting.
    /// An axis of zero pages is unconstrained.
    ///
    /// # Errors
    /// Rejects ambiguous setup markup and sheets with a shared part.
    pub fn set_page_setup(
        &mut self,
        sheet: usize,
        paper: Option<Paper>,
        fit: Option<Option<(Fit, Fit)>>,
    ) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        if !crate::part_edit::exclusively_owned(self.staged.opc(), [&uri])? {
            return Err(crate::Error::Unsupported {
                feature: "shared worksheet page setup",
            });
        }
        let xml = self.staged.blob(&uri)?;
        let names: &[&[u8]] = if fit.is_some() {
            &[b"pageSetup", b"pageSetUpPr", b"sheetPr"]
        } else {
            &[b"pageSetup"]
        };
        crate::part_edit::core_edit_names(xml, names)?;
        let setup = match parse_worksheet_page_setup_tolerant(xml) {
            Ok((setup, _)) => setup.unwrap_or_default(),
            // With an unreadable optional setup, the sheet view reports
            // only the implicit one-page fit from pageSetUpPr.
            Err(crate::Error::Invalid(_))
                if paper.is_none() && fit == Some(Some((Fit::ONE, Fit::ONE))) && enabled(xml)? =>
            {
                return Ok(());
            },
            Err(error) => return Err(error),
        };
        let mut values = Vec::new();
        if let Some(p) = paper
            && (setup.paper != Some(p)
                || setup.paper_width.is_some()
                || setup.paper_height.is_some())
        {
            values.push(("paperSize", Some(p.get().to_string())));
            values.extend([("paperWidth", None), ("paperHeight", None)]);
        }
        let mut toggle = None;
        if let Some(counts) = fit {
            let active = enabled(xml)?;
            toggle = (active != counts.is_some()).then_some(!active);
            let stored = (
                setup.fit_to_width.unwrap_or_default(),
                setup.fit_to_height.unwrap_or_default(),
            );
            if counts.is_some_and(|n| n != stored || !active)
                || counts.is_none()
                    && (setup.fit_to_width.is_some() || setup.fit_to_height.is_some())
            {
                values.push(("fitToWidth", counts.map(|v| v.0.get().to_string())));
                values.push(("fitToHeight", counts.map(|v| v.1.get().to_string())));
            }
        }
        if values.is_empty() && toggle.is_none() {
            return Ok(());
        }
        let layout = WorksheetLayout::for_settings(xml)?;
        let mut output = std::borrow::Cow::Borrowed(xml);
        for (name, needed) in [
            ("pageSetup", !values.is_empty()),
            ("sheetPr", toggle.is_some()),
        ] {
            if !needed {
                continue;
            }
            let span = layout
                .child(name)
                .map(|c| c.span.clone())
                .unwrap_or_else(|| {
                    let at = layout.insertion(name);
                    at..at
                });
            let tag = format!("<{}{name}/>", layout.prefix);
            let source = if span.is_empty() {
                tag.as_bytes()
            } else {
                &xml[span.clone()]
            };
            let bytes = match toggle {
                Some(on) if name == "sheetPr" => switch(source, on)?,
                _ => attrs(source, &values)?,
            };
            output = std::borrow::Cow::Owned(splice(&output, span, &bytes));
        }
        if let Some(on) = toggle
            && enabled(&output)? != on
        {
            return Err(invalid("inconsistent page fit"));
        }
        self.staged.replace_blob(&uri, output.into_owned())?;
        Ok(())
    }
}
