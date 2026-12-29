//! Include a previously unselected worksheet in the reversible patch only
//! if one of its cached results has to be cleared.

use super::{
    MAX_MULTI_WORKSHEET_BYTES, MAX_SHEET_OWNERS, MultiSnapshot, Snapshot, load_source_catalog,
};
use crate::raw::worksheet::edit::Action;
use crate::workbook::edit::arrays;
use crate::{Address, Result, SourceBackedWorkbook, WorksheetKind};
use std::collections::BTreeMap;

impl Snapshot {
    pub(crate) fn input_sheet(&self, name: &str) -> Option<usize> {
        self.source
            .graph
            .iter()
            .position(|s| crate::sheet::equivalent(&s.name, name))
    }
}

impl MultiSnapshot {
    pub(in crate::cell_values) fn invalidate(
        self,
        book: &SourceBackedWorkbook,
        plans: &mut BTreeMap<usize, BTreeMap<Address, Action>>,
    ) -> Result<Self> {
        if self.len() == book.len() {
            arrays::source_edits(self.sheets(), plans);
            return Ok(self);
        }
        let package = book.source_backed_package()?;
        let mut sheets = self.sheets.into_vec();
        let selected = sheets.len();
        let capture = load_source_catalog(package)?;
        let strings = capture
            .shared_strings
            .as_ref()
            .map_or(0, |s| s.part.bytes.len());
        let mut remaining = MAX_MULTI_WORKSHEET_BYTES
            - strings
            - sheets.iter().map(|s| s.source_xml().len()).sum::<usize>();
        for (i, part) in capture.parts.iter().enumerate() {
            if sheets.len() == MAX_SHEET_OWNERS || remaining == 0 {
                break;
            }
            if part.kind != WorksheetKind::Worksheet
                || sheets[..selected].iter().any(|s| s.sheet_position() == i)
            {
                continue;
            }
            package.check_execution()?;
            // Preserve an uneditable owner as on the selected-only path.
            let source = package.part(&part.uri)?;
            if source.declared_uncompressed_size()? > remaining as u64 {
                continue;
            }
            let mut xml = Vec::new();
            if source.stream_to(&mut xml).is_ok()
                && arrays::has_formula(&xml)
                && let Ok(snapshot) =
                    Snapshot::from_source_selected(package, i, &capture, remaining)
            {
                remaining -= snapshot.source_xml().len();
                sheets.push(snapshot);
            }
        }
        package.check_execution()?;
        arrays::source_edits(&sheets, plans);
        let mut ordinal = 0;
        sheets.retain(|s| {
            ordinal += 1;
            ordinal <= selected || plans.contains_key(&s.sheet_position())
        });
        Self::from_sheets(sheets)
    }
}
