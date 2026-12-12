#![allow(
    clippy::map_err_ignore,
    reason = "legacy module confines normalization into the module's stable typed public error to this codec boundary"
)]

//! Semantic remapping of workbook-local formula dependencies.

#![deny(
    clippy::cast_lossless,
    clippy::cast_possible_truncation,
    clippy::cast_possible_wrap,
    clippy::cast_precision_loss,
    clippy::cast_sign_loss,
    clippy::checked_conversions,
    clippy::expect_used,
    clippy::float_cmp,
    clippy::let_underscore_must_use,
    clippy::unnecessary_unwrap,
    reason = "formula transfer rewrites only parser-proven fixed-width dependency indexes"
)]

use super::CellFormula;
use crate::Workbook;
use crate::formula::{Parser, Resolution, TableReference, Token};
use crate::package::error::{Error, Result};
use crate::package::formula::{Context, SupportingLink};
use crate::raw::{Records, kind};

use crate::formula::ParsedFormula;
use litchi_sheet::names::{BuiltinName, NameScope, NameTable};
use std::collections::HashSet;

#[derive(Debug, Clone, PartialEq, Eq)]
enum XtiIdentity {
    SameSheet,
    Internal { first: String, last: String },
    External(String),
}

pub(super) fn remap(
    source: &Workbook,
    target: &Workbook,
    source_sheet: usize,
    target_sheet: usize,
    formula: &CellFormula,
) -> Result<CellFormula> {
    let source_context = source
        .formula_context
        .for_sheet(source.catalog_position_for_worksheet(source_sheet)?);
    let target_context = target
        .formula_context
        .for_sheet(target.catalog_position_for_worksheet(target_sheet)?);
    let mut dependencies = Dependencies {
        source,
        target,
        pending: Vec::new(),
        visited: HashSet::new(),
    };
    let tokens = dependencies.rewrite(
        &source_context,
        &target_context,
        formula.tokens(),
        formula.ancillary(),
    )?;
    dependencies.verify()?;
    CellFormula::new(
        formula.flags(),
        tokens,
        formula.ancillary().to_vec(),
        target.raw_limits_value(),
    )
}

struct Dependencies<'a> {
    source: &'a Workbook,
    target: &'a Workbook,
    pending: Vec<(usize, usize)>,
    visited: HashSet<usize>,
}

impl Dependencies<'_> {
    fn rewrite(
        &mut self,
        source_context: &Context,
        target_context: &Context,
        body: &[u8],
        extra: &[u8],
    ) -> Result<Vec<u8>> {
        let mut tokens = body.to_vec();
        let parsed = Parser::with_extra(body, extra, self.source.raw_limits_value())
            .parse_spanned()
            .map_err(formula_error)?;
        for (token, span) in parsed {
            match token {
                Token::Name(index) => {
                    require_span(&span, 5, "PtgName")?;
                    write_u32(&mut tokens, span.start + 1, self.map_name(index)?)?;
                },
                Token::ExternalName {
                    sheet_index,
                    name_index,
                } => {
                    require_span(&span, 7, "PtgNameX")?;
                    let (target_xti, target_name) =
                        map_external_name(source_context, target_context, sheet_index, name_index)?;
                    write_u16(&mut tokens, span.start + 1, target_xti)?;
                    write_u32(&mut tokens, span.start + 3, target_name)?;
                },
                Token::CellRef3d { sheet_index, .. } => {
                    require_span(&span, 9, "PtgRef3d")?;
                    write_u16(
                        &mut tokens,
                        span.start + 1,
                        map_xti(source_context, target_context, sheet_index)?,
                    )?;
                },
                Token::AreaRef3d { sheet_index, .. } => {
                    require_span(&span, 15, "PtgArea3d")?;
                    write_u16(
                        &mut tokens,
                        span.start + 1,
                        map_xti(source_context, target_context, sheet_index)?,
                    )?;
                },
                Token::ReferenceError {
                    is_area,
                    sheet_index: Some(sheet_index),
                } => {
                    require_span(&span, if is_area { 15 } else { 9 }, "3D reference error")?;
                    write_u16(
                        &mut tokens,
                        span.start + 1,
                        map_xti(source_context, target_context, sheet_index)?,
                    )?;
                },
                Token::TableReference(reference) if !reference.invalid => {
                    require_span(&span, 14, "PtgList")?;
                    let mapped = map_table(source_context, target_context, &reference)?;
                    write_u16(&mut tokens, span.start + 2, mapped.sheet_index)?;
                    if let Some(table_id) = mapped.list_index {
                        write_u32(&mut tokens, span.start + 6, table_id)?;
                    }
                },
                Token::PivotName(index) => {
                    require_span(&span, 6, "PtgSxName")?;
                    let source_name =
                        Resolution::pivot_name(source_context, index).map_err(formula_error)?;
                    let target_name =
                        Resolution::pivot_name(target_context, index).map_err(formula_error)?;
                    if source_name != target_name {
                        return Err(dependency_error("PivotTable name", &source_name));
                    }
                },
                Token::Unknown(_kind) => {
                    return Err(Error::refused(
                        litchi_core::edit::RefusalKind::UnsupportedContent,
                        "edit",
                        "formula transfer cannot prove dependencies for unknown Ptg",
                    ));
                },
                Token::Number(_)
                | Token::String(_)
                | Token::Bool(_)
                | Token::Error(_)
                | Token::Int(_)
                | Token::MissingArg
                | Token::Parenthesis
                | Token::Attribute(_)
                | Token::Array { .. }
                | Token::Memory { .. }
                | Token::CellRef { .. }
                | Token::AreaRef { .. }
                | Token::ReferenceError {
                    sheet_index: None, ..
                }
                | Token::BinaryOp(_)
                | Token::UnaryOp(_)
                | Token::Function { .. }
                | Token::TableReference(_) => {},
            }
        }

        Ok(tokens)
    }

    fn map_name(&mut self, index: u32) -> Result<u32> {
        let ordinal = usize::try_from(index)
            .ok()
            .and_then(|i| i.checked_sub(1))
            .ok_or(Error::InvalidFormula("PtgName index is zero"))?;
        let source = &self.source.formula_context;
        let target = &self.target.formula_context;
        let binding = source
            .name_bindings
            .indexed(ordinal)
            .ok_or(Error::InvalidFormula("source PtgName index is absent"))?;
        let absent = || dependency_error("defined name", &binding.spelling);
        if !source.name_bindings.unique(ordinal) {
            return Err(absent());
        }
        let scope = match binding.scope {
            NameScope::Workbook => NameScope::Workbook,
            NameScope::Sheet(i) => {
                let tab = source.worksheet_names.get(i).ok_or_else(absent)?;
                let mapped = target
                    .worksheet_names
                    .iter()
                    .position(|s| s.eq_ignore_ascii_case(tab))
                    .ok_or_else(absent)?;
                NameScope::Sheet(mapped)
            },
        };
        let mapped = target
            .name_bindings
            .equivalent(binding, scope)
            .ok_or_else(absent)?;
        if self.visited.insert(ordinal) {
            self.pending.push((ordinal, mapped.ordinal));
        }
        u32::try_from(mapped.ordinal + 1)
            .map_err(|_| Error::InvalidFormula("target name index overflow"))
    }

    // Walk the graph iteratively. A cycle reuses its established mapping,
    // and aliases can be compared even when the two directories are reordered.
    fn verify(&mut self) -> Result<()> {
        if self.pending.is_empty() {
            return Ok(());
        }
        let source = bodies(self.source)?;
        let target = bodies(self.target)?;
        let absent = || dependency_error("defined name", "formula");
        while let Some((i, j)) = self.pending.pop() {
            let from = source.get(i).ok_or_else(absent)?;
            let to = target.get(j).ok_or_else(absent)?;
            let source_scope = self.source.formula_context.name_bindings.entries()[i].scope;
            let target_scope = self.target.formula_context.name_bindings.entries()[j].scope;
            if from.rgcb != to.rgcb
                || self.rewrite(
                    &self
                        .source
                        .formula_context
                        .for_sheet(source_scope.formula_sheet()),
                    &self
                        .target
                        .formula_context
                        .for_sheet(target_scope.formula_sheet()),
                    &from.rgce,
                    &from.rgcb,
                )? != to.rgce
            {
                return Err(absent());
            }
        }
        Ok(())
    }
}

fn bodies(workbook: &Workbook) -> Result<Vec<ParsedFormula>> {
    let source = workbook.package.main_document_part()?.blob();
    let limits = workbook.raw_limits_value();
    let mut names = Vec::new();
    for item in Records::new(source, limits) {
        let record = item?;
        if record.kind() == kind::NAME {
            names.push(crate::named_ranges::body(record.payload(), limits)?);
        }
    }
    Ok(names)
}

fn map_xti(source: &Context, target: &Context, index: u16) -> Result<u16> {
    let identity = xti_identity(source, index)?;
    let mut candidates = Vec::new();
    for candidate in 0..target.external_sheets.len() {
        let candidate = u16::try_from(candidate)
            .map_err(|_| Error::InvalidFormula("target XTI index overflow"))?;
        if xti_identity(target, candidate).is_ok_and(|value| xti_identity_eq(&value, &identity)) {
            candidates.push(candidate);
        }
    }
    choose(
        candidates,
        Some(index),
        "sheet/XTI",
        &format!("{identity:?}"),
    )
}

fn xti_identity(context: &Context, index: u16) -> Result<XtiIdentity> {
    let xti = context
        .external_sheets
        .get(usize::from(index))
        .ok_or(Error::InvalidFormula("XTI index is absent"))?;
    let link = usize::try_from(xti.external_link)
        .ok()
        .and_then(|index| context.supporting_links.get(index))
        .ok_or(Error::InvalidFormula("XTI index has no supporting link"))?;
    match link {
        SupportingLink::SameSheet => {
            if xti.first_sheet != -2 || xti.last_sheet != -2 {
                return Err(Error::InvalidFormula("same-sheet XTI does not use -2/-2"));
            }
            Ok(XtiIdentity::SameSheet)
        },
        SupportingLink::SelfWorkbook => {
            let first = usize::try_from(xti.first_sheet)
                .ok()
                .and_then(|sheet| context.worksheet_names.get(sheet))
                .cloned()
                .ok_or(Error::InvalidFormula("XTI first worksheet is invalid"))?;
            let last = usize::try_from(xti.last_sheet)
                .ok()
                .and_then(|sheet| context.worksheet_names.get(sheet))
                .cloned()
                .ok_or(Error::InvalidFormula("XTI last worksheet is invalid"))?;
            Ok(XtiIdentity::Internal { first, last })
        },
        SupportingLink::ExternalWorkbook(_) => Ok(XtiIdentity::External(
            Resolution::sheet_prefix(context, index).map_err(formula_error)?,
        )),
        SupportingLink::AddIn => Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "edit",
            "formula XTI refers to an add",
        )),
    }
}

fn xti_identity_eq(left: &XtiIdentity, right: &XtiIdentity) -> bool {
    match (left, right) {
        (XtiIdentity::SameSheet, XtiIdentity::SameSheet) => true,
        (
            XtiIdentity::Internal {
                first: left_first,
                last: left_last,
            },
            XtiIdentity::Internal {
                first: right_first,
                last: right_last,
            },
        ) => {
            left_first.eq_ignore_ascii_case(right_first)
                && left_last.eq_ignore_ascii_case(right_last)
        },
        (XtiIdentity::External(left), XtiIdentity::External(right)) => {
            left.eq_ignore_ascii_case(right)
        },
        (XtiIdentity::SameSheet, XtiIdentity::Internal { .. } | XtiIdentity::External(_))
        | (XtiIdentity::Internal { .. } | XtiIdentity::External(_), XtiIdentity::SameSheet)
        | (XtiIdentity::Internal { .. }, XtiIdentity::External(_))
        | (XtiIdentity::External(_), XtiIdentity::Internal { .. }) => false,
    }
}

fn external_book(context: &Context, xti: usize) -> Option<&crate::external_link::Link> {
    let sheet = context.external_sheets.get(xti)?;
    let link = context
        .supporting_links
        .get(usize::try_from(sheet.external_link).ok()?)?;
    let SupportingLink::ExternalWorkbook(index) = link else {
        return None;
    };
    let book = context
        .external_books
        .get(usize::try_from(*index).ok()?)?
        .metadata_ref();
    book.is_workbook().then_some(book)
}

fn external_bindings(book: &crate::external_link::Link) -> Result<NameTable> {
    let mut names = NameTable::default();
    for entry in book.defined_names() {
        let scope = NameScope::from_sheet(entry.scope_sheet_index().map(usize::from));
        let builtin = if entry.is_built_in() {
            Some(
                BuiltinName::from_name(entry.name())
                    .ok_or_else(|| dependency_error("external built-in", entry.name()))?,
            )
        } else {
            None
        };
        names.push(scope, builtin, entry.name().to_owned());
    }
    Ok(names)
}

fn map_external_name(
    source: &Context,
    target: &Context,
    xti: u16,
    name: u32,
) -> Result<(u16, u32)> {
    let absent = || dependency_error("external name", "external declaration");
    let ordinal = usize::try_from(name)
        .ok()
        .and_then(|n| n.checked_sub(1))
        .ok_or_else(absent)?;
    let book = external_book(source, usize::from(xti)).ok_or_else(absent)?;
    let names = external_bindings(book)?;
    let binding = names
        .indexed(ordinal)
        .filter(|_| names.unique(ordinal))
        .ok_or_else(absent)?;
    let mut candidates = Vec::new();
    for i in 0..target.external_sheets.len() {
        let Some(candidate) = external_book(target, i) else {
            continue;
        };
        // External name formulas address the link's sheet directory by index.
        if book.source() != candidate.source() || book.sheet_names() != candidate.sheet_names() {
            continue;
        }
        let table = external_bindings(candidate)?;
        let Some(mapped) = table.equivalent(binding, binding.scope) else {
            continue;
        };
        if book.defined_names()[ordinal].formula()
            == candidate.defined_names()[mapped.ordinal].formula()
        {
            candidates.push((
                u16::try_from(i)
                    .map_err(|_| Error::InvalidFormula("target external XTI overflow"))?,
                u32::try_from(mapped.ordinal + 1)
                    .map_err(|_| Error::InvalidFormula("target external name index overflow"))?,
            ));
        }
    }
    choose(
        candidates,
        Some((xti, name)),
        "external name",
        &binding.spelling,
    )
}

fn map_table(
    source: &Context,
    target: &Context,
    reference: &TableReference,
) -> Result<TableReference> {
    let identity = Resolution::table_reference(source, reference).map_err(formula_error)?;
    let mut candidates = Vec::new();
    if reference.external.is_some() {
        for candidate_xti in 0..target.external_sheets.len() {
            let candidate_xti = u16::try_from(candidate_xti)
                .map_err(|_| Error::InvalidFormula("target table XTI overflow"))?;
            let mut candidate = reference.clone();
            candidate.sheet_index = candidate_xti;
            if Resolution::table_reference(target, &candidate)
                .is_ok_and(|value| value.eq_ignore_ascii_case(&identity))
            {
                candidates.push(candidate);
            }
        }
    } else {
        for table in target.tables.iter() {
            for candidate_xti in 0..target.external_sheets.len() {
                let candidate_xti = u16::try_from(candidate_xti)
                    .map_err(|_| Error::InvalidFormula("target table XTI overflow"))?;
                let mut candidate = reference.clone();
                candidate.sheet_index = candidate_xti;
                candidate.list_index = Some(table.table_id());
                if Resolution::table_reference(target, &candidate)
                    .is_ok_and(|value| value.eq_ignore_ascii_case(&identity))
                {
                    candidates.push(candidate);
                }
            }
        }
    }
    choose(
        candidates,
        Some(reference.clone()),
        "structured table",
        &identity,
    )
}

fn choose<T: Clone + PartialEq>(
    candidates: Vec<T>,
    preferred: Option<T>,
    kind: &str,
    identity: &str,
) -> Result<T> {
    if let Some(preferred) = preferred
        && candidates.iter().any(|candidate| candidate == &preferred)
    {
        return Ok(preferred);
    }
    let mut candidates = candidates.into_iter();
    let first = candidates
        .next()
        .ok_or_else(|| dependency_error(kind, identity))?;
    if candidates.next().is_some() {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "edit",
            "formula dependency is ambiguous in the target workbook",
        ));
    }
    Ok(first)
}

fn require_span(span: &std::ops::Range<usize>, expected: usize, _kind: &str) -> Result<()> {
    if span.end.saturating_sub(span.start) != expected {
        return Err(Error::InvalidFormula("dependency span has bytes"));
    }
    Ok(())
}

fn write_u16(bytes: &mut [u8], offset: usize, value: u16) -> Result<()> {
    let end = offset.checked_add(2).ok_or(Error::CapacityOverflow {
        resource: "formula dependency u16 range",
    })?;
    bytes
        .get_mut(offset..end)
        .ok_or(Error::InvalidFormula(
            "formula dependency u16 is out of bounds",
        ))?
        .copy_from_slice(&value.to_le_bytes());
    Ok(())
}

fn write_u32(bytes: &mut [u8], offset: usize, value: u32) -> Result<()> {
    let end = offset.checked_add(4).ok_or(Error::CapacityOverflow {
        resource: "formula dependency u32 range",
    })?;
    bytes
        .get_mut(offset..end)
        .ok_or(Error::InvalidFormula(
            "formula dependency u32 is out of bounds",
        ))?
        .copy_from_slice(&value.to_le_bytes());
    Ok(())
}

fn dependency_error(_kind: &str, _identity: &str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "edit",
        "formula dependency has no equivalent target resource",
    )
}

fn formula_error(_error: crate::formula::Error) -> Error {
    Error::InvalidFormula("the formula is not valid")
}
