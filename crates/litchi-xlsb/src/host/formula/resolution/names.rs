#![allow(
    clippy::map_err_ignore,
    reason = "legacy module confines normalization into the module's stable typed public error to this codec boundary"
)]

//! Workbook-defined and external-name resolution.

use crate::package::error::{Error, Result};

use super::Context;
use super::relationships::{SupportingLink, format_formula_prefix};

impl Context {
    // Excel uses PtgNameX with the workbook-level self link when a
    // formula explicitly qualifies a local name on a different sheet.
    pub(crate) fn workbook_name_xti(&self, index: u16) -> bool {
        self.external_sheets
            .get(usize::from(index))
            .is_some_and(|xti| {
                (xti.first_sheet, xti.last_sheet) == (-2, -2)
                    && self.supporting_links.get(xti.external_link as usize)
                        == Some(&SupportingLink::SelfWorkbook)
            })
    }

    pub(super) fn resolve_defined_name(&self, index: u32) -> Result<String> {
        let index = usize::try_from(index)
            .ok()
            .and_then(|index| index.checked_sub(1))
            .ok_or(Error::InvalidFormula(
                "PtgName index is one-based and cannot be zero",
            ))?;
        let raw = self
            .defined_names
            .get(index)
            .ok_or(Error::UnresolvedDependency(
                "PtgName index exceeds workbook names",
            ))?;
        if let Some(plan) = &self.name_projection {
            let reference = plan
                .reference(index, litchi_sheet::names::NameUse::Formula, true)
                .ok_or(Error::UnresolvedDependency(
                    "name cannot be expressed in the target scope",
                ))?;
            Ok(litchi_sheet::formula::text::print(
                &litchi_sheet::formula::Expr::Name(reference),
            ))
        } else if let Some(binding) = self.name_bindings.indexed(index) {
            Ok(binding.formula_spelling())
        } else {
            Ok(raw.clone())
        }
    }

    pub(super) fn resolve_external_name(&self, xti_index: u16, name_index: u32) -> Result<String> {
        if name_index == 0 {
            return Err(Error::InvalidFormula(
                "PtgNameX name index is one-based and cannot be zero",
            ));
        }
        let xti =
            self.external_sheets
                .get(usize::from(xti_index))
                .ok_or(Error::UnresolvedDependency(
                    "PtgNameX Xti index exceeds entries",
                ))?;
        let link_index = usize::try_from(xti.external_link)
            .map_err(|_| Error::InvalidFormula("external-link index overflow"))?;
        let link = self
            .supporting_links
            .get(link_index)
            .ok_or(Error::UnresolvedDependency(
                "PtgNameX refers to missing supporting link",
            ))?;
        let book_index = match link {
            SupportingLink::ExternalWorkbook(book_index) => book_index,
            SupportingLink::AddIn => {
                return Err(Error::UnsupportedFeature("PtgNameX refers to an add-in"));
            },
            SupportingLink::SelfWorkbook if self.workbook_name_xti(xti_index) => {
                let name = self.resolve_defined_name(name_index)?;
                if self.name_projection.is_none()
                    && let Some(binding) = self.name_bindings.indexed((name_index - 1) as usize)
                    && let litchi_sheet::names::NameScope::Sheet(tab) = binding.scope
                {
                    let title =
                        self.worksheet_names
                            .get(tab)
                            .ok_or(Error::UnresolvedDependency(
                                "local name belongs to a missing sheet",
                            ))?;
                    return Ok(format!("{}!{name}", format_formula_prefix(title)));
                }
                return Ok(name);
            },
            SupportingLink::SelfWorkbook | SupportingLink::SameSheet => {
                return Err(Error::InvalidFormula(
                    "PtgNameX does not refer to an external workbook",
                ));
            },
        };
        let external_book_index = usize::try_from(*book_index)
            .map_err(|_| Error::InvalidFormula("external book index overflow"))?;
        let book = self
            .external_books
            .get(external_book_index)
            .ok_or(Error::UnresolvedDependency("missing external book"))?;
        if !book.metadata.is_workbook() {
            return Err(Error::UnsupportedFeature(
                "PtgNameX refers to a DDE or OLE data source",
            ));
        }
        let index = usize::try_from(name_index - 1)
            .map_err(|_| Error::InvalidFormula("external name index overflow"))?;
        let names = book.metadata.defined_names();
        let name = names.get(index).ok_or(Error::UnresolvedDependency(
            "external name index exceeds names",
        ))?;
        Ok(format!(
            "{}!{}",
            format_formula_prefix(&format!("[{}]", book.metadata.source())),
            name.name()
        ))
    }
}
