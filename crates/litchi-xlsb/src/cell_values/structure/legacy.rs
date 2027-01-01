//! Saved tab edits from before sheet links followed their endpoints.
//!
//! These operations must reconstruct the exact original after image, even
//! when applying the equivalent edit today would request recalculation.

use super::{
    Error, Operation, Records, Result, Selection, State, WORKSHEET_CONTENT_TYPE, Workbook, catalog,
    encode_insert, encode_positions, insert_sheet, kind, name_formula_xti_removed, order_candidate,
    removal_candidate, validate_sheet_order, validate_sheet_removal_positions,
};
use crate::formula::{Parser, Token};
use crate::package::formula::SupportingLink;
use std::sync::Arc;

#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum Sheet {
    Order(Arc<[usize]>),
    Insert(usize, String, State),
    Remove(Arc<[usize]>),
}

pub(super) fn validate(operations: &[Operation]) -> Result<()> {
    if operations.len() == 1
        || operations
            .iter()
            .all(|op| matches!(op, Operation::LegacySheet(Sheet::Insert(..))))
    {
        return Ok(());
    }
    Err(Error::InvalidFormat("incompatible saved sheet operations"))
}

impl Sheet {
    pub(super) fn selection(&self) -> Selection {
        match self {
            Self::Order(_) => Selection::SheetOrder,
            Self::Insert(position, ..) => Selection::SheetInsert(*position),
            Self::Remove(_) => Selection::SheetRemoval,
        }
    }

    pub(super) fn wire_len(&self) -> Option<usize> {
        match self {
            Self::Order(v) | Self::Remove(v) => v.len().checked_mul(8)?.checked_add(9),
            Self::Insert(_, name, _) => name.len().checked_add(18),
        }
    }

    pub(super) fn encode(&self, output: &mut Vec<u8>) -> Result<()> {
        match self {
            Self::Order(v) => encode_positions(output, 8, v),
            Self::Insert(pos, name, state) => encode_insert(output, 9, *pos, name, *state),
            Self::Remove(v) => encode_positions(output, 10, v),
        }
    }

    pub(super) fn apply(&self, book: &mut Workbook) -> Result<bool> {
        let package = match self {
            Self::Order(order) => {
                let inverse = validate_sheet_order(order, book.sheets().len())?;
                if order.iter().copied().eq(0..order.len()) {
                    return Ok(false);
                }
                // Preserve all members, even when an endpoint crosses the
                // other endpoint. A split span was never representable.
                order_candidate(book, order, &inverse, &|first, last| {
                    let mut low = inverse[first];
                    let mut high = low;
                    for &position in &inverse[first..=last] {
                        low = low.min(position);
                        high = high.max(position);
                    }
                    if high - low != last - first {
                        return Err(unsupported("saved sheet order splits a 3-D range"));
                    }
                    Ok((low, high))
                })?
            },
            Self::Insert(pos, name, state) => {
                if catalog::any_internal_range(book, &|first, last| first < *pos && *pos <= last) {
                    return Err(unsupported("saved sheet insertion expands a 3-D range"));
                }
                insert_sheet(book, *pos, name, *state, None)?;
                return Ok(true);
            },
            Self::Remove(positions) => {
                let (_, removed) =
                    validate_sheet_removal_positions(positions, book.sheets().len())?;
                let (candidate, _) = removal_candidate(book, positions, false)?;
                check_dependencies(book, &removed, &candidate)?;
                candidate
            },
        };
        *book = book.reparse_candidate(package)?;
        Ok(true)
    }
}

/// The original remover could shrink a link but could neither prune a
/// scoped name nor leave a live reference pointing at a deleted sheet.
fn check_dependencies(
    book: &Workbook,
    removed: &[bool],
    candidate: &litchi_opc::OpcPackage,
) -> Result<()> {
    let limits = book.raw_limits_value();
    let context = &book.formula_context;
    let check = |tokens: Vec<Token>, scope: Option<usize>| -> Result<()> {
        for token in tokens {
            let Some(index) = super::formula_xti(&token)? else {
                continue;
            };
            let link = context
                .external_sheets
                .get(usize::from(index))
                .and_then(|xti| context.supporting_links.get(xti.external_link as usize));
            if name_formula_xti_removed(context, index, removed, scope)?
                || (scope.is_none() && matches!(link, Some(SupportingLink::SameSheet)))
            {
                return Err(unsupported(
                    "saved sheet removal leaves a formula without its target",
                ));
            }
        }
        Ok(())
    };
    for item in Records::new(book.package.main_document_part()?.blob(), limits) {
        let record = item?;
        if record.kind() == kind::NAME {
            let name = crate::named_ranges::parse(record.payload(), limits)
                .map_err(super::map_named_range_error)?;
            let scope = name.sheet_id.map(|s| s as usize);
            if scope.is_some_and(|s| removed.get(s) == Some(&true)) {
                return Err(unsupported("saved sheet removal would delete a local name"));
            }
            if let Some(formula) = name.formula {
                check(Parser::new(&formula, limits).parse()?, scope)?;
            }
        }
    }
    // Only surviving sheets matter. The original alternate-content
    // whitelist excluded BrtUid, even inside a layout block.
    for part in candidate.iter_parts().filter(|p| {
        p.content_type()
            .eq_ignore_ascii_case(WORKSHEET_CONTENT_TYPE)
    }) {
        let mut alternate = false;
        for record in Records::new(candidate.get_part(part.partname())?.blob(), limits) {
            let record = record?;
            if alternate && record.kind() == kind::REVISION_PTR {
                return Err(unsupported(
                    "saved sheet removal encountered a worksheet identifier",
                ));
            }
            alternate = record.kind() == kind::AC_BEGIN;
        }
    }
    for (i, tab) in book.sheets().enumerate() {
        if !removed[i]
            && let Some(sheet) = tab.worksheet_position()
        {
            let values = book.cell_values(sheet.get())?;
            for formula in values.cells().filter_map(|cell| cell.formula()) {
                check(
                    Parser::with_extra(formula.tokens(), formula.ancillary(), limits).parse()?,
                    Some(i),
                )?;
            }
        }
    }
    Ok(())
}

fn unsupported(message: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "edit",
        message,
    )
}

/// Older patches cleaned up queries linked directly from the worksheet,
/// while retaining connections belonging to deleted tables.
pub(super) fn prune_direct_queries(
    book: &Workbook,
    package: &mut litchi_opc::OpcPackage,
    workbook: &super::PackURI,
    roots: &[super::PackURI],
) -> Result<()> {
    let mut removed = super::HashSet::new();
    for root in roots {
        for edge in book.package.get_part(root)?.rels().iter() {
            if !edge.is_external()
                && matches!(
                    edge.reltype(),
                    super::children::QUERY | super::children::STRICT_QUERY
                )
            {
                let uri = super::canonical_sheet_removal_target(&book.package, edge)?;
                if package.part_metadata(&uri).is_none() {
                    removed.insert(uri);
                }
            }
        }
    }
    super::queries::prune(book, package, workbook, &removed)
}
