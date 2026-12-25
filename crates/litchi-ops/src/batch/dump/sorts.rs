//! Restore sort metadata before populating the range. Reapplying a sort
//! afterwards could reorder later edits or formulas with no cached value.

use super::{Code, Error, Out, Props, Result};
use crate::{Key, transaction::SemanticLimits};

fn skipped(out: &mut Out) {
    out.warnings.push(
        Error::new(Code::UnsupportedProperty, "dump skipped XLSX sort settings")
            .with_property_wire("sort"),
    );
}

pub(super) fn emit(
    out: &mut Out,
    sheet: usize,
    sort: Result<(litchi_sheet::Rect, String)>,
) -> bool {
    if let Ok((range, value)) = sort
        && (range.columns() > 1 || range.rows() > 1)
    {
        out.set(
            &format!("/sheet[{sheet}]/{}", range.a1()),
            Props::new().with(Key::wire("sort"), value),
        );
        return true;
    }
    skipped(out);
    false
}

pub(super) fn check_limit(out: &mut Out) {
    if out.items.len() >= SemanticLimits::default().max_operations() {
        out.items.retain(|item| {
            item.props
                .as_ref()
                .and_then(|p| p.get(Key::wire("sort")))
                .is_none()
        });
        skipped(out);
    }
}
