//! Resolve BIFF8 settings against the staged stream before changing any bytes.

use super::{Edit, Error, Globals, RefusalKind, Result, refused, stream, u16_at};
use crate::view::{self, PANE_RECORD_TYPE, PaneType, SCL_RECORD_TYPE, SELECTION_RECORD_TYPE};
use crate::writer::{
    FrozenPanes, biff,
    view::{Pane, Selection},
};
use stream::{CONTINUE, CONTINUE_FRT12, Raw};

const DATE1904: u16 = 0x0022;
const PLV: u16 = 0x088b;
const FROZEN: u16 = 0x0108;

pub(super) fn unsupported(reason: &'static str) -> Error {
    refused(RefusalKind::UnsupportedContent, reason)
}

pub(super) fn continued(records: &[Raw], index: usize) -> bool {
    records
        .get(index + 1)
        .is_some_and(|r| matches!(r.kind, CONTINUE | 0x0812 | 0x0875 | CONTINUE_FRT12))
}

pub(super) fn unique(records: &[Raw], kind: u16) -> Result<Option<Raw>> {
    let mut found = None;
    for (i, record) in records.iter().enumerate().filter(|(_, r)| r.kind == kind) {
        if found.is_some() || continued(records, i) {
            return Err(unsupported("duplicate or continued BIFF8 setting"));
        }
        found = Some(*record);
    }
    Ok(found)
}

pub(super) fn globals(bytes: &[u8]) -> Result<Globals> {
    let globals = Globals::parse(bytes)?;
    let bof = globals.records[0].payload(bytes);
    if bof.len() != 16 || u16_at(bof, 0) != 0x0600 || u16_at(bof, 2) != 5 {
        return Err(unsupported("settings require BIFF8 workbook globals"));
    }
    Ok(globals)
}

impl Edit {
    /// Set the current worksheet window's zoom percentage and column direction.
    /// Omitted settings retain their values.
    ///
    /// # Errors
    ///
    /// Refuses a zoom outside 10 through 400, a missing or ambiguous window,
    /// or malformed or misplaced scale records.
    pub fn set_sheet_view(
        &mut self,
        sheet: usize,
        zoom: Option<u16>,
        right_to_left: Option<bool>,
    ) -> Result<()> {
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let (_, layout) = self.sheet(sheet)?;
        let window = unique(&layout.records, stream::WINDOW2)?
            .filter(|w| matches!(w.payload(&self.stream).len(), 10 | 18))
            .ok_or_else(|| unsupported("expected a BIFF8 worksheet window"))?;
        let at = window.start + 4;
        if let Some(percent) = zoom {
            if !(10..=400).contains(&percent) {
                return Err(refused(
                    RefusalKind::InvalidValue,
                    "worksheet zoom must be 10 through 400",
                ));
            }
            // [MS-XLS] 2.1.7.20.4 puts Scl after Window2 and optional PLV,
            // ahead of Pane and Selection. Its ratio is the current scale
            // ([MS-XLS] 2.4.247), independent of the inactive view's zoom.
            let scale = SCL_RECORD_TYPE;
            let mut start = window.end;
            if let Some(plv) = unique(&layout.records, PLV)?.filter(|r| r.start == start) {
                start = plv.end;
            }
            let old = unique(&layout.records, scale)?;
            if old.is_some_and(|r| r.start != start || r.payload(&self.stream).len() != 4) {
                return Err(unsupported("invalid worksheet scale record"));
            }
            // Window2 holds the other modes' zooms ([MS-XLS] 2.4.346).
            // Scl overrides the current mode without changing those fields.
            let stored = window.payload(&self.stream);
            let field = if u16_at(stored, 0) & 0x0800 != 0 {
                10
            } else {
                12
            };
            let default = stored.len() == 10 || matches!(u16_at(stored, field), 0 | 100);
            if old.is_some() || percent != 100 || !default {
                let mut ratio = [0, 0, 100, 0];
                ratio[..2].copy_from_slice(&percent.to_le_bytes());
                stream::splice(
                    &mut self.stream,
                    start,
                    old.map_or(start, |r| r.end),
                    &stream::record(scale, &ratio)?,
                )?;
            }
        }
        if let Some(rtl) = right_to_left {
            self.stream[at] = (self.stream[at] & !0x40) | (u8::from(rtl) << 6);
        }
        self.operations = next;
        Ok(())
    }

    /// Freeze rows and columns from the top left, or unfreeze with two zero counts.
    /// Unfreezing an unfrozen window preserves its split. Selections in panes
    /// that still exist retain their original records.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous or malformed worksheet window records.
    pub fn set_frozen_panes(&mut self, sheet: usize, panes: FrozenPanes) -> Result<()> {
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let (_, layout) = self.sheet(sheet)?;
        // Saved custom views follow the live window and own their own
        // pane and selection records ([MS-XLS] 2.1.7.20.5).
        let records = layout
            .records
            .split(|r| r.kind == crate::custom_view::USER_S_VIEW_BEGIN_RECORD_TYPE)
            .next()
            .unwrap_or_default();
        let window = unique(records, stream::WINDOW2)?.ok_or_else(|| {
            unsupported("the worksheet has no window settings. Re-save the workbook in Excel before changing frozen panes")
        })?;
        // [MS-XLS] 2.1.7.20.6 orders Window2, optional PLV, Scl and
        // Pane, then the selections. Only replace the pane and its selections.
        let mut views = view::ViewCollector::new();
        views.feed_record_at(window.kind, window.payload(&self.stream), 0)?;
        // An unfrozen window needs no edits, even when the following
        // selections or split panes use a layout we cannot rewrite.
        if panes.is_empty() && u16_at(window.payload(&self.stream), 0) & FROZEN == 0 {
            self.operations = next;
            return Ok(());
        }
        let mut end = window.end;
        let mut start = end;
        for kind in [PLV, SCL_RECORD_TYPE, PANE_RECORD_TYPE] {
            if let Some(record) = unique(records, kind)? {
                if record.start != end {
                    return Err(unsupported(
                        "the worksheet window records are out of order. Re-save the workbook in Excel before changing frozen panes",
                    ));
                }
                views.feed_record_at(kind, record.payload(&self.stream), 0)?;
                end = record.end;
                if kind != PANE_RECORD_TYPE {
                    start = end;
                }
            }
        }
        let selections = records
            .iter()
            .enumerate()
            .filter(|(_, r)| r.kind == SELECTION_RECORD_TYPE);
        for (index, record) in selections.clone() {
            if record.start != end || continued(records, index) {
                return Err(unsupported(
                    "the worksheet selection is misplaced or continued. Re-save the workbook in Excel before changing frozen panes",
                ));
            }
            views.feed_record_at(record.kind, record.payload(&self.stream), 0)?;
            end = record.end;
        }
        let (views, _) = views.finish_reporting()?;
        let view = &views[0];
        let (rows, cols) = (panes.rows().index(), panes.columns().index());
        let current = view
            .pane()
            .filter(|_| view.has_frozen_panes())
            .map(|p| (p.vertical_split(), p.horizontal_split()));
        if current == (!panes.is_empty()).then_some((rows, u16::from(cols))) {
            self.operations = next;
            return Ok(());
        }
        let mut replacement = Vec::new();
        let active = if panes.is_empty() {
            PaneType::UpperLeft
        } else {
            let pane = Pane::frozen(rows, cols)?;
            biff::write_pane_options(&mut replacement, &pane)?;
            pane.active()
        };
        let mut selected = false;
        for ((_, record), selection) in selections.zip(view.selections()) {
            if view::pane_exists(u16::from(cols), rows, selection.pane()) {
                replacement.extend_from_slice(record.bytes(&self.stream));
                selected |= selection.pane() == active;
            }
        }
        if !selected {
            biff::write_selection_options(&mut replacement, &Selection::cell(active, rows, cols))?;
        }
        stream::splice(&mut self.stream, start, end, &replacement)?;
        let at = window.start + 4;
        let mut flags = u16_at(&self.stream, at) & !FROZEN;
        if !panes.is_empty() {
            flags |= FROZEN;
            // Anchors count from A1 even if the original view was scrolled.
            if rows != 0 || view.first_visible_row() == u16::MAX {
                self.stream[at + 2..at + 4].fill(0);
            }
            if cols != 0 || view.first_visible_column() == u8::MAX {
                self.stream[at + 4..at + 6].fill(0);
            }
        }
        self.stream[at..at + 2].copy_from_slice(&flags.to_le_bytes());
        self.operations = next;
        Ok(())
    }

    /// Select the workbook's 1904 date system. Existing serial numbers are unchanged.
    ///
    /// # Errors
    ///
    /// Refuses malformed, continued or ambiguous Date1904 records and a switch
    /// to 1904 in a workbook that omits the record.
    pub fn set_date_1904(&mut self, enabled: bool) -> Result<()> {
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let globals = globals(&self.stream)?;
        if let Some(record) = unique(&globals.records, DATE1904)? {
            let payload = record.payload(&self.stream);
            if payload.len() != 2 || u16_at(payload, 0) > 1 {
                return Err(unsupported("invalid BIFF8 Date1904 record"));
            }
            if payload[0] != u8::from(enabled) {
                let mut candidate = self.stream.clone();
                candidate[record.start + 4] = u8::from(enabled);
                crate::cell_values::InputChange::DateSystem.invalidate(&mut candidate)?;
                self.stream = candidate;
            }
        } else if enabled {
            return Err(unsupported("the workbook has no Date1904 record"));
        }
        self.operations = next;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn changing_the_live_pane_preserves_the_saved_view() {
        use crate::custom_view::USER_S_VIEW_BEGIN_RECORD_TYPE;
        use crate::writer::{Column, Row};
        let bytes = include_bytes!("../../../../../test-data/ole/xls/WithCustomViews.xls");
        let package = crate::Package::from_bytes(bytes).unwrap();
        let mut edit = package.edit_sheet_features().unwrap();
        edit.ensure_ready().unwrap();
        let saved_view = |edit: &Edit| {
            let (_, sheet) = edit.sheet(0).unwrap();
            let start = unique(&sheet.records, USER_S_VIEW_BEGIN_RECORD_TYPE)
                .unwrap()
                .unwrap()
                .start;
            edit.stream[start..sheet.records[sheet.eof()].end].to_vec()
        };
        let before = saved_view(&edit);
        edit.set_frozen_panes(
            0,
            FrozenPanes::new(Row::new(2).unwrap(), Column::new(0).unwrap()),
        )
        .unwrap();
        assert_eq!(saved_view(&edit), before);
        let book = edit.commit().unwrap().into_package();
        assert_eq!(book.sheet_settings(0).unwrap().frozen_panes, Some((0, 2)));
    }

    #[test]
    fn pane_follows_scale_and_unfreezing_restores_the_original_selection() {
        use crate::writer::{Column, Row};
        let panes = |row, col| FrozenPanes::new(Row::new(row).unwrap(), Column::new(col).unwrap());
        let package = crate::Package::new().unwrap();
        let mut edit = package.edit_sheet_features().unwrap();
        edit.set_sheet_view(0, Some(120), Some(true)).unwrap();
        let before = edit.stream.clone();
        edit.set_frozen_panes(0, panes(2, 1)).unwrap();
        let (_, sheet) = edit.sheet(0).unwrap();
        let scale = unique(&sheet.records, SCL_RECORD_TYPE).unwrap().unwrap();
        let pane = unique(&sheet.records, PANE_RECORD_TYPE).unwrap().unwrap();
        assert_eq!(scale.end, pane.start);
        assert_eq!(pane.payload(&edit.stream), &[1, 0, 2, 0, 2, 0, 1, 0, 0, 0]);
        edit.set_frozen_panes(0, panes(0, 0)).unwrap();
        assert_eq!(edit.stream, before);

        edit.stream
            .splice(scale.end..scale.end, stream::record(CONTINUE, &[]).unwrap());
        let malformed = edit.stream.clone();
        assert!(edit.set_frozen_panes(0, panes(0, 1)).is_err());
        assert_eq!(edit.stream, malformed);
    }

    #[test]
    fn date_changes_only_one_byte_and_refuses_ambiguous_records() {
        let package = crate::Package::new().unwrap();
        let mut edit = package.edit_sheet_features().unwrap();
        edit.ensure_ready().unwrap();
        let mut expected = edit.stream.clone();
        let records = globals(&expected).unwrap().records;
        let date = unique(&records, DATE1904).unwrap().unwrap();
        expected[date.start + 4] = 1;
        edit.set_date_1904(true).unwrap();
        assert_eq!(edit.stream, expected);
        for kind in [CONTINUE, CONTINUE_FRT12, DATE1904] {
            let mut edit = package.edit_sheet_features().unwrap();
            edit.ensure_ready().unwrap();
            edit.stream
                .splice(date.end..date.end, stream::record(kind, &[0, 0]).unwrap());
            let before = edit.stream.clone();
            assert!(matches!(edit.set_date_1904(true), Err(Error::Refused(_))));
            assert_eq!(edit.stream, before);
            assert_eq!(edit.operations, 0);
        }
    }
}
