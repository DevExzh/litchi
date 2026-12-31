//! Dependencies of the complete workbook tab catalog.

use super::{Result, Workbook};
use crate::raw::{Kind, kind};
use litchi_opc::OpcPackage;

#[derive(Clone, Copy)]
pub(super) enum Change<'a> {
    Insert,
    Reorder,
    Remove(&'a [bool]),
}

/// Excel inserts blank worksheets without creating a VBA document module.
/// Only a tab with a code name can own one. Check each tab being deleted
/// against its own worksheet part, regardless of the current tab order.
pub(super) fn check_sheet_modules(book: &Workbook, removed: &[bool]) -> Result<()> {
    for (tab, &drop_tab) in book.sheets().zip(removed) {
        if !drop_tab {
            continue;
        }
        let unresolved = || {
            super::children::unsupported(
                "the sheet's VBA code name cannot be determined. Remove the sheet in Excel",
            )
        };
        let sheet = tab.worksheet_position().ok_or_else(unresolved)?;
        let uri = book.worksheet_uri(sheet.get())?;
        let data = book.package.get_part(&uri)?.blob();
        let mut found = false;
        for record in crate::raw::Records::new(data, book.raw_limits_value()) {
            let record = record?;
            if record.kind() == kind::BEGIN_SHEET_DATA {
                break;
            }
            if record.kind() != kind::WS_PROP {
                continue;
            }
            // BrtWsProp ends with the code name after flags, colour and
            // two synchronization coordinates. Only an empty XLWideString
            // establishes that there is no host module.
            let Some(name) = record.payload().get(19..) else {
                return Err(unresolved());
            };
            if found || name.len() < 4 {
                return Err(unresolved());
            }
            if name != [0; 4] {
                return Err(super::children::unsupported(
                    "the sheet has a VBA code name. Remove it in Excel to update its document module",
                ));
            }
            found = true;
        }
        if !found {
            return Err(unresolved());
        }
    }
    Ok(())
}

pub(super) fn candidate(workbook: &Workbook, chain: bool) -> Result<OpcPackage> {
    let mut package = workbook.package.clone();
    if chain {
        crate::calculation_chain::invalidate(
            &mut package,
            workbook.semantic_limits().calculation_chain_value(),
        )?;
    }
    Ok(package)
}

/// Only known workbook records may accompany the tab collection. The
/// view, name and external-sheet records have separate ordinal rewrites.
/// Extension framing does not exempt the records inside it from this test.
pub(super) fn supported(k: Kind) -> bool {
    kind::workbook_metadata(k)
        || crate::data_model::is_model_record(k.get())
        || matches!(
            k,
            kind::BEGIN_BOOK
                | kind::END_BOOK
                | kind::FILE_VERSION
                | kind::WORKBOOK_PROP
                | kind::BEGIN_BOOK_VIEWS
                | kind::END_BOOK_VIEWS
                | kind::BOOK_VIEW
                | kind::BEGIN_PIVOT_CACHE_IDS
                | kind::END_PIVOT_CACHE_IDS
                | kind::BEGIN_PIVOT_CACHE_ID
                | kind::END_PIVOT_CACHE_ID
                | kind::BEGIN_EXTERNALS
                | kind::END_EXTERNALS
                | kind::SUP_SELF
                | kind::SUP_SAME
                | kind::SUP_ADDIN
                | kind::SUP_BOOK_SRC
                | kind::EXTERN_SHEET
                | kind::NAME
                | kind::CALC_PROP
                | kind::ABS_PATH15
                | kind::AC_BEGIN
                | kind::AC_END
                | kind::FRT_BEGIN
                | kind::FRT_END
                | kind::WEB_OPT
                | kind::BEGIN_SLICER_CACHE_IDS
                | kind::END_SLICER_CACHE_IDS
                | kind::BEGIN_SLICER_CACHE_ID
                | kind::END_SLICER_CACHE_ID
                | kind::BEGIN_TIMELINE_CACHE_IDS
                | kind::END_TIMELINE_CACHE_IDS
                | kind::BEGIN_TIMELINE_CACHE_ID
                | kind::END_TIMELINE_CACHE_ID
        )
}

/// Recalculate when a reference can cover different cells in the new catalog.
/// A change in sheet position alone does not invalidate the cell caches.
pub(super) fn publish(
    workbook: &mut Workbook,
    package: OpcPackage,
    recalculate: bool,
) -> Result<()> {
    let mut candidate = workbook.reparse_candidate(package)?;
    if recalculate {
        candidate.request_full_calculation()?;
    }
    *workbook = candidate;
    Ok(())
}

pub(super) fn any_internal_range(
    workbook: &Workbook,
    affected: &dyn Fn(usize, usize) -> bool,
) -> bool {
    let context = &workbook.formula_context;
    context.external_sheets.iter().any(|xti| {
        let (Ok(first), Ok(last)) = (
            usize::try_from(xti.first_sheet),
            usize::try_from(xti.last_sheet),
        ) else {
            return false;
        };
        matches!(
            context.supporting_links.get(xti.external_link as usize),
            Some(crate::package::formula::SupportingLink::SelfWorkbook)
        ) && affected(first, last)
    })
}

/// An explicit permutation can identify a rotation of three or more tabs.
/// Adjacent exchanges follow swap semantics unless a move was recorded.
pub(super) fn moved_tab(inverse: &[usize]) -> Option<usize> {
    let mut changed = inverse
        .iter()
        .enumerate()
        .filter(|(old, new)| *old != **new);
    let (first, &a) = changed.next()?;
    let (last, &b) = changed.next_back()?;
    if last - first <= 1 {
        return None;
    }
    if a == last && (first + 1..=last).all(|i| inverse[i] == i - 1) {
        Some(first)
    } else if b == first && (first..last).all(|i| inverse[i] == i + 1) {
        Some(last)
    } else {
        None
    }
}

/// Chart sheets have tab positions but no cells for a 3-D reference.
pub(super) fn unavailable_grids<'a>(
    book: &Workbook,
    removed: &'a [bool],
) -> std::borrow::Cow<'a, [bool]> {
    let mut mask = std::borrow::Cow::Borrowed(removed);
    for (position, _) in book.chart_sheets() {
        mask.to_mut()[*position] = true;
    }
    mask
}

/// Only one tab can move across an endpoint. Find its next grid once,
/// even when many 3-D ranges start or end on the same tab.
pub(super) fn move_neighbor(
    book: &Workbook,
    inverse: &[usize],
    moved: Option<usize>,
) -> Option<usize> {
    let from = moved?;
    if book.chart_sheets().is_empty() {
        return None;
    }
    let grid = |&i: &usize| {
        book.sheets()
            .nth(i)
            .is_some_and(|tab| tab.kind() != super::Kind::Chart)
    };
    if inverse[from] > from {
        (from + 1..inverse.len()).find(grid)
    } else {
        (0..from).rev().find(grid)
    }
}

/// Moving an endpoint past the other leaves its former neighbour at the
/// edge. All other permutations use the two named tabs in their new order.
pub(super) fn endpoints(
    inverse: &[usize],
    moved: Option<usize>,
    neighbor: Option<usize>,
    first: usize,
    last: usize,
) -> (usize, usize) {
    let (mut left, mut right) =
        litchi_ooxml_common::xml::sheet_name::ordered_endpoints(inverse, moved, first, last);
    if let Some(grid) = neighbor
        && inverse[first] > inverse[last]
    {
        if moved == Some(first) {
            left = grid.min(last);
        } else if moved == Some(last) {
            right = grid.max(first);
        }
    }
    (inverse[left], inverse[right])
}

/// The tabs behind each external-sheet entry, by name. Structural tab edits
/// keep the entry numbers and the names. Store the names once even
/// when many entries cover the entire workbook.
pub(super) struct LinkedTabs {
    names: Vec<String>,
    spans: Vec<std::ops::Range<usize>>,
}

pub(super) fn linked_tabs(workbook: &Workbook) -> LinkedTabs {
    let context = &workbook.formula_context;
    let names = workbook
        .sheets()
        .map(|tab| tab.name().to_owned())
        .collect::<Vec<_>>();
    let spans = context
        .external_sheets
        .iter()
        .map(|xti| {
            let internal = matches!(
                context.supporting_links.get(xti.external_link as usize),
                Some(crate::package::formula::SupportingLink::SelfWorkbook)
            );
            match (
                usize::try_from(xti.first_sheet),
                usize::try_from(xti.last_sheet),
            ) {
                (Ok(a), Ok(b)) if internal && a.max(b) < names.len() => a.min(b)..a.max(b) + 1,
                _ => 0..0,
            }
        })
        .collect();
    LinkedTabs { names, spans }
}

/// Entries that name other tabs than before.
pub(super) fn changed_links(before: &LinkedTabs, after: &LinkedTabs) -> Vec<u16> {
    let mut changed = Vec::new();
    for (index, old) in before.spans.iter().enumerate() {
        let new = after.spans.get(index).cloned().unwrap_or_default();
        if before.names[old.clone()] != after.names[new]
            && let Ok(index) = u16::try_from(index)
        {
            changed.push(index);
        }
    }
    changed
}

pub(super) fn title_error(error: litchi_ooxml_common::xml::sheet_name::Error) -> super::Error {
    if matches!(
        error,
        litchi_ooxml_common::xml::sheet_name::Error::Blocked(_)
    ) {
        super::Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "edit_sheet_catalog",
            "the workbook groups its sheet titles separately or uses alternate markup. Change the sheets in Excel",
        )
    } else {
        error.into()
    }
}
