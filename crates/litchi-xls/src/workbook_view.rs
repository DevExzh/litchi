//! BIFF8 workbook-global window and sheet-tab identity metadata.

use std::collections::HashSet;

use super::{Error, Result};
use crate::leniency::{RecordRepairs, ToleranceReport, WorkbookDefect};

pub(crate) const WINDOW1_RECORD_TYPE: u16 = 0x003d;
pub(crate) const RR_TAB_ID_RECORD_TYPE: u16 = 0x013d;
const BOUND_SHEET8_RECORD_TYPE: u16 = 0x0085;
const MAX_RR_TAB_IDS: usize = 4112;

/// Display and sheet-tab navigation state for one workbook window.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct WorkbookWindow {
    horizontal_position_twips: i16,
    vertical_position_twips: i16,
    width_twips: i16,
    height_twips: i16,
    hidden: bool,
    minimized: bool,
    very_hidden: bool,
    shows_horizontal_scrollbar: bool,
    shows_vertical_scrollbar: bool,
    shows_sheet_tabs: bool,
    groups_dates_in_autofilter: bool,
    active_sheet_index: u16,
    first_visible_sheet_index: u16,
    selected_sheet_count: u16,
    sheet_tab_ratio_per_mille: u16,
}

impl WorkbookWindow {
    #[must_use]
    pub fn horizontal_position_twips(&self) -> i16 {
        self.horizontal_position_twips
    }
    #[must_use]
    pub fn vertical_position_twips(&self) -> i16 {
        self.vertical_position_twips
    }
    #[must_use]
    pub fn width_twips(&self) -> i16 {
        self.width_twips
    }
    #[must_use]
    pub fn height_twips(&self) -> i16 {
        self.height_twips
    }
    #[must_use]
    pub fn hidden(&self) -> bool {
        self.hidden
    }
    #[must_use]
    pub fn minimized(&self) -> bool {
        self.minimized
    }
    #[must_use]
    pub fn very_hidden(&self) -> bool {
        self.very_hidden
    }
    #[must_use]
    pub fn shows_horizontal_scrollbar(&self) -> bool {
        self.shows_horizontal_scrollbar
    }
    #[must_use]
    pub fn shows_vertical_scrollbar(&self) -> bool {
        self.shows_vertical_scrollbar
    }
    #[must_use]
    pub fn shows_sheet_tabs(&self) -> bool {
        self.shows_sheet_tabs
    }
    #[must_use]
    pub fn groups_dates_in_autofilter(&self) -> bool {
        self.groups_dates_in_autofilter
    }
    #[must_use]
    pub fn active_sheet_index(&self) -> u16 {
        self.active_sheet_index
    }
    #[must_use]
    pub fn first_visible_sheet_index(&self) -> u16 {
        self.first_visible_sheet_index
    }
    #[must_use]
    pub fn selected_sheet_count(&self) -> u16 {
        self.selected_sheet_count
    }
    #[must_use]
    pub fn sheet_tab_ratio_per_mille(&self) -> u16 {
        self.sheet_tab_ratio_per_mille
    }

    fn validate_sheet_references(&self, sheet_count: usize) -> Result<()> {
        if usize::from(self.active_sheet_index) >= sheet_count {
            return invalid(
                WINDOW1_RECORD_TYPE,
                "active sheet index is outside BoundSheet8 collection",
            );
        }
        if usize::from(self.first_visible_sheet_index) >= sheet_count {
            return invalid(
                WINDOW1_RECORD_TYPE,
                "first visible sheet index is outside BoundSheet8 collection",
            );
        }
        if usize::from(self.selected_sheet_count) > sheet_count {
            return invalid(
                WINDOW1_RECORD_TYPE,
                "selected sheet count exceeds BoundSheet8 count",
            );
        }
        Ok(())
    }
}

/// Workbook window collection and stable sheet identifiers.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct WorkbookView {
    sheet_ids: Vec<u16>,
    windows: Vec<WorkbookWindow>,
}

impl WorkbookView {
    /// Stable sheet identifiers in `BoundSheet8` order.
    #[must_use]
    pub fn sheet_ids(&self) -> &[u16] {
        &self.sheet_ids
    }
    /// Workbook windows in `Window1` record order.
    #[must_use]
    pub fn windows(&self) -> &[WorkbookWindow] {
        &self.windows
    }
    #[must_use]
    pub fn primary_window(&self) -> Option<&WorkbookWindow> {
        self.windows.first()
    }

    pub(crate) fn validate_sheet_state(
        &mut self,
        visible_tabs: &[bool],
        selected_worksheet_tabs: &[Option<bool>],
        report: &mut ToleranceReport,
    ) -> Result<()> {
        if visible_tabs.len() != selected_worksheet_tabs.len() {
            return invalid(
                WINDOW1_RECORD_TYPE,
                "Window1 cross-record state has inconsistent sheet cardinality",
            );
        }

        for window in &self.windows {
            let active = usize::from(window.active_sheet_index);
            let first_visible = usize::from(window.first_visible_sheet_index);
            if !visible_tabs[active] {
                return invalid(
                    WINDOW1_RECORD_TYPE,
                    format!("active sheet index {active} refers to a hidden BoundSheet8 tab"),
                );
            }
            if !visible_tabs[first_visible] {
                return invalid(
                    WINDOW1_RECORD_TYPE,
                    format!(
                        "first visible sheet index {first_visible} refers to a hidden BoundSheet8 tab"
                    ),
                );
            }
        }

        let Some(window) = self.windows.first_mut() else {
            return Ok(());
        };
        // The selection is view state Excel and LibreOffice re-derive from
        // each sheet's Window2: an active sheet Window2 does not select, or
        // a Window1 selected count that disagrees, is read as stored and
        // recorded; the count is taken from the Window2 records.
        let active = usize::from(window.active_sheet_index);
        if selected_worksheet_tabs[active] == Some(false) {
            report.record(
                WorkbookDefect::SheetSelection,
                0,
                u32::from(window.active_sheet_index),
            );
        }

        let selected_count = selected_worksheet_tabs
            .iter()
            .flatten()
            .filter(|selected| **selected)
            .count();
        let declared_count = usize::from(window.selected_sheet_count);
        if selected_count > declared_count
            || (selected_worksheet_tabs.iter().all(Option::is_some)
                && selected_count != declared_count)
        {
            report.record(
                WorkbookDefect::SheetSelection,
                0,
                u32::from(window.selected_sheet_count),
            );
            window.selected_sheet_count = u16::try_from(selected_count).unwrap_or(u16::MAX);
        }
        Ok(())
    }
}

pub(crate) struct WorkbookViewCollector {
    sheet_ids: Option<RrTabId>,
    windows: Vec<WorkbookWindow>,
    boundsheets_started: bool,
}

/// A parsed `RRTabId` record, kept with its offset so a repair of its
/// identifiers can name it.
struct RrTabId {
    ids: Vec<u16>,
    /// Whether every identifier is unique and none is the 0xFFFF sentinel.
    valid: bool,
    offset: u32,
}

impl WorkbookViewCollector {
    pub(crate) fn new() -> Self {
        Self {
            sheet_ids: None,
            windows: Vec::new(),
            boundsheets_started: false,
        }
    }

    pub(crate) fn feed_record(
        &mut self,
        record_type: u16,
        data: &[u8],
        repairs: &mut RecordRepairs<'_>,
    ) -> Result<()> {
        match record_type {
            RR_TAB_ID_RECORD_TYPE => {
                if self.sheet_ids.is_some() {
                    return invalid(record_type, "duplicate RRTabId record");
                }
                if !self.windows.is_empty() || self.boundsheets_started {
                    return invalid(record_type, "RRTabId record is out of BIFF8 order");
                }
                let (ids, valid) = parse_rr_tab_id(data)?;
                self.sheet_ids = Some(RrTabId {
                    ids,
                    valid,
                    offset: repairs.offset(),
                });
            },
            WINDOW1_RECORD_TYPE => {
                if self.boundsheets_started {
                    return invalid(
                        record_type,
                        "Window1 record must precede BoundSheet8 records",
                    );
                }
                self.windows.push(parse_window1(data, repairs)?);
            },
            BOUND_SHEET8_RECORD_TYPE => self.boundsheets_started = true,
            _ => {},
        }
        Ok(())
    }

    pub(crate) fn finish(
        self,
        sheet_count: usize,
        tolerance: &mut ToleranceReport,
    ) -> Result<WorkbookView> {
        if sheet_count == 0 {
            return invalid(BOUND_SHEET8_RECORD_TYPE, "workbook contains no sheets");
        }
        let sequential = || {
            (1..=sheet_count)
                .map(|index| u16::try_from(index).unwrap_or(u16::MAX))
                .collect::<Vec<_>>()
        };
        let sheet_ids = if sheet_count <= MAX_RR_TAB_IDS {
            match self.sheet_ids {
                Some(stored) if stored.valid && stored.ids.len() == sheet_count => stored.ids,
                // MS-XLS 2.4.241 makes RRTabId a producer obligation; the
                // identifiers only key the revision log. Missing or unusable
                // ones are read as the identifiers a new workbook carries.
                stored => {
                    let (offset, count) =
                        stored.map_or((0, 0), |stored| (stored.offset, stored.ids.len()));
                    tolerance.record(
                        WorkbookDefect::SheetIdentifiers,
                        offset,
                        u32::try_from(count).unwrap_or(u32::MAX),
                    );
                    sequential()
                },
            }
        } else {
            if self.sheet_ids.is_some() {
                return invalid(
                    RR_TAB_ID_RECORD_TYPE,
                    "RRTabId must be absent above 4112 sheets",
                );
            }
            sequential()
        };
        if self.windows.is_empty() {
            return invalid(
                WINDOW1_RECORD_TYPE,
                "Globals Substream requires at least one Window1",
            );
        }
        for window in &self.windows {
            window.validate_sheet_references(sheet_count)?;
        }
        Ok(WorkbookView {
            sheet_ids,
            windows: self.windows,
        })
    }
}

/// The identifiers of an `RRTabId` payload, and whether they are unique and
/// free of the 0xFFFF no-sheet sentinel.
fn parse_rr_tab_id(data: &[u8]) -> Result<(Vec<u16>, bool)> {
    if data.is_empty() || !data.len().is_multiple_of(2) || data.len() > MAX_RR_TAB_IDS * 2 {
        return invalid(
            RR_TAB_ID_RECORD_TYPE,
            "RRTabId payload must contain 1..=4112 identifiers",
        );
    }
    let mut ids = Vec::with_capacity(data.len() / 2);
    let mut unique = HashSet::with_capacity(data.len() / 2);
    let mut valid = true;
    for chunk in data.as_chunks::<2>().0.iter() {
        let id = u16::from_le_bytes([chunk[0], chunk[1]]);
        // RRTabId stores producer-assigned unsigned identifiers. Although the
        // TabId reference structure uses 1..=0xFFFE, BIFF8 producers including
        // Apache POI emit zero-based RRTabId arrays. Preserve zero as an actual
        // unique identifier while excluding 0xFFFF, the no-sheet sentinel used
        // by sheet-reference structures.
        valid &= id != 0xffff && unique.insert(id);
        ids.push(id);
    }
    Ok((ids, valid))
}

fn parse_window1(data: &[u8], repairs: &mut RecordRepairs<'_>) -> Result<WorkbookWindow> {
    if data.len() != 18 {
        return Err(Error::InvalidLength {
            expected: 18,
            found: data.len(),
        });
    }
    let mut extent = |value: i16| {
        if value < 1 {
            repairs.record(WorkbookDefect::WindowSize, u32::from(value.cast_unsigned()));
            1
        } else {
            value
        }
    };
    let width_twips = extent(read_i16(data, 4));
    let height_twips = extent(read_i16(data, 6));
    // MS-XLS 2.4.345: the nine reserved flag bits "MUST be ignored".
    let flags = read_u16(data, 8) & 0x007f;
    let ratio = read_u16(data, 16);
    if ratio > 1000 {
        return invalid(WINDOW1_RECORD_TYPE, "sheet tab ratio must be at most 1000");
    }
    Ok(WorkbookWindow {
        horizontal_position_twips: read_i16(data, 0),
        vertical_position_twips: read_i16(data, 2),
        width_twips,
        height_twips,
        hidden: flags & 0x0001 != 0,
        minimized: flags & 0x0002 != 0,
        // Excel sets fVeryHidden alone in the workbooks of embedded objects.
        // It only qualifies a hidden window.
        very_hidden: flags & 0x0005 == 0x0005,
        shows_horizontal_scrollbar: flags & 0x0008 != 0,
        shows_vertical_scrollbar: flags & 0x0010 != 0,
        shows_sheet_tabs: flags & 0x0020 != 0,
        groups_dates_in_autofilter: flags & 0x0040 == 0,
        active_sheet_index: read_u16(data, 10),
        first_visible_sheet_index: read_u16(data, 12),
        selected_sheet_count: read_u16(data, 14),
        sheet_tab_ratio_per_mille: ratio,
    })
}

fn read_u16(data: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([data[offset], data[offset + 1]])
}

fn read_i16(data: &[u8], offset: usize) -> i16 {
    i16::from_le_bytes([data[offset], data[offset + 1]])
}

fn invalid<T>(record_type: u16, message: impl Into<String>) -> Result<T> {
    Err(Error::InvalidRecord {
        record_type,
        message: message.into(),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::leniency::Defect;

    fn parse_window1(data: &[u8]) -> Result<WorkbookWindow> {
        super::parse_window1(
            data,
            &mut RecordRepairs::new(&mut ToleranceReport::default(), 0),
        )
    }

    impl WorkbookViewCollector {
        fn feed(&mut self, record_type: u16, data: &[u8]) -> Result<()> {
            let mut report = ToleranceReport::default();
            self.feed_record(record_type, data, &mut RecordRepairs::new(&mut report, 40))
        }
    }

    fn repairs(report: &ToleranceReport) -> Vec<(Defect, u32, u32)> {
        report
            .defects()
            .iter()
            .map(|entry| (entry.defect(), entry.ordinal(), entry.observed()))
            .collect()
    }

    #[test]
    fn unusable_sheet_identifiers_read_as_sequential_ids() {
        let identifiers = Defect::Workbook(WorkbookDefect::SheetIdentifiers);
        for (payload, observed) in [
            (Some(&[1u8, 0, 1, 0][..]), 2),
            (Some(&[0xff, 0xff, 2, 0][..]), 2),
            (Some(&[1, 0][..]), 1),
            (None, 0),
        ] {
            let mut collector = WorkbookViewCollector::new();
            if let Some(payload) = payload {
                collector.feed(RR_TAB_ID_RECORD_TYPE, payload).unwrap();
            }
            collector
                .feed(WINDOW1_RECORD_TYPE, &valid_window())
                .unwrap();
            let mut report = ToleranceReport::default();
            let view = collector.finish(2, &mut report).unwrap();
            assert_eq!(view.sheet_ids, [1, 2]);
            let offset = if payload.is_some() { 40 } else { 0 };
            assert_eq!(repairs(&report), [(identifiers, offset, observed)]);
        }
        let mut collector = WorkbookViewCollector::new();
        collector
            .feed(RR_TAB_ID_RECORD_TYPE, &[0, 0, 7, 0])
            .unwrap();
        collector
            .feed(WINDOW1_RECORD_TYPE, &valid_window())
            .unwrap();
        let mut report = ToleranceReport::default();
        assert_eq!(collector.finish(2, &mut report).unwrap().sheet_ids, [0, 7]);
        assert!(report.is_clean());
    }

    #[test]
    fn non_positive_window_extent_reads_as_one_twip() {
        let mut zero_width = valid_window();
        zero_width[4] = 0;
        zero_width[5] = 0;
        let mut report = ToleranceReport::default();
        let window =
            super::parse_window1(&zero_width, &mut RecordRepairs::new(&mut report, 12)).unwrap();
        assert_eq!((window.width_twips, window.height_twips), (1, 1));
        assert_eq!(
            repairs(&report),
            [(Defect::Workbook(WorkbookDefect::WindowSize), 12, 0)]
        );
    }

    fn valid_window() -> [u8; 18] {
        [0, 0, 0, 0, 1, 0, 1, 0, 0x38, 0, 0, 0, 0, 0, 1, 0, 0x58, 2]
    }

    #[test]
    fn rejects_malformed_rr_tab_ids() {
        assert!(parse_rr_tab_id(&[1]).is_err());
        assert_eq!(parse_rr_tab_id(&[0, 0]).unwrap(), (vec![0], true));
        assert!(!parse_rr_tab_id(&[0xff, 0xff]).unwrap().1);
        assert!(!parse_rr_tab_id(&[1, 0, 1, 0]).unwrap().1);
    }

    #[test]
    fn rejects_malformed_window_and_order() {
        let mut reserved = valid_window();
        reserved[9] = 0x80;
        assert!(parse_window1(&reserved).is_ok());
        let mut very_hidden_without_hidden = valid_window();
        very_hidden_without_hidden[8] |= 0x04;
        let window = parse_window1(&very_hidden_without_hidden).unwrap();
        assert!(!window.hidden() && !window.very_hidden());

        let mut collector = WorkbookViewCollector::new();
        collector
            .feed(WINDOW1_RECORD_TYPE, &valid_window())
            .unwrap();
        assert!(collector.feed(RR_TAB_ID_RECORD_TYPE, &[1, 0]).is_err());
    }

    #[test]
    fn validates_boundsheet_visibility_and_window2_selection() {
        let mut first_hidden = valid_window();
        first_hidden[12] = 1;
        let mut report = ToleranceReport::default();
        let mut view = WorkbookView {
            sheet_ids: vec![1, 2],
            windows: vec![parse_window1(&first_hidden).unwrap()],
        };
        assert!(
            view.validate_sheet_state(&[true, false], &[Some(true), Some(false)], &mut report)
                .is_err()
        );

        let mut view = WorkbookView {
            sheet_ids: vec![1, 2],
            windows: vec![parse_window1(&valid_window()).unwrap()],
        };
        // An active sheet its Window2 does not select, and a selected count
        // that disagrees, are read and recorded; the count follows Window2.
        view.validate_sheet_state(&[true, true], &[Some(false), Some(true)], &mut report)
            .unwrap();
        assert_eq!(report.count(WorkbookDefect::SheetSelection), 1);
        view.validate_sheet_state(&[true, true], &[Some(true), Some(true)], &mut report)
            .unwrap();
        assert_eq!(view.primary_window().unwrap().selected_sheet_count(), 2);
        assert_eq!(report.count(WorkbookDefect::SheetSelection), 2);
        view.validate_sheet_state(&[true, true], &[Some(true), None], &mut report)
            .unwrap();
    }

    #[test]
    fn rejects_cardinality_and_boundsheet_mismatch() {
        let mut collector = WorkbookViewCollector::new();
        collector.feed(RR_TAB_ID_RECORD_TYPE, &[1, 0]).unwrap();
        collector
            .feed(WINDOW1_RECORD_TYPE, &valid_window())
            .unwrap();
        let mut report = ToleranceReport::default();
        assert_eq!(collector.finish(2, &mut report).unwrap().sheet_ids, [1, 2]);
        assert_eq!(report.total(), 1);
        assert!(
            WorkbookViewCollector::new()
                .finish(0, &mut ToleranceReport::default())
                .is_err()
        );
    }
}
