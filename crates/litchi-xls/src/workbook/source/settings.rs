//! Root settings from the existing globals pass and one worksheet prefix.

use super::{
    BOF, RecordRef, Result, SourceBackedError, SourceBackedWorkbook, SourceInner, WorksheetScan,
    validate_worksheet_bof,
};
use crate::calculation::{
    CALC_COUNT_RECORD_TYPE as COUNT, CALC_DELTA_RECORD_TYPE as DELTA,
    CALC_ITER_RECORD_TYPE as ITER, CALC_MODE_RECORD_TYPE as MODE,
    CALC_PRECISION_RECORD_TYPE as PRECISION, CALC_REF_MODE_RECORD_TYPE as REFERENCE,
    UNCALCED_RECORD_TYPE as UNCALCED,
};
use crate::environment::HIDE_OBJ_RECORD_TYPE as HIDE_OBJ;
use crate::protection::{PASSWORD_TYPE, PROTECT_TYPE, WINPROTECT_TYPE};
use crate::sheet_features::edit::WorkbookSettings;
use crate::workbook_view::WINDOW1_RECORD_TYPE as WINDOW1;
use crate::{CalculationMode, ObjectDisplayMode, SheetKind, SheetVisibility, WorksheetCalculation};

/// The short global records are discarded at the end of open. Retain only
/// their decoded values. A bad or repeated record hides just its own key.
#[derive(Clone, Copy)]
pub(super) struct Globals {
    values: WorkbookSettings,
    seen: u8,
    template: Option<bool>,
}

impl Default for Globals {
    fn default() -> Self {
        let mut values = WorkbookSettings::default();
        values.lock_windows = Some(false);
        values.lock_structure = Some(false);
        values.show_objects = Some(ObjectDisplayMode::ShowAll);
        values.full_precision = Some(true);
        Self {
            values,
            seen: 0,
            template: Some(false),
        }
    }
}

fn word(bytes: &[u8]) -> Option<u16> {
    bytes.try_into().ok().map(u16::from_le_bytes)
}

fn flag(bytes: &[u8]) -> Option<bool> {
    word(bytes).filter(|&n| n <= 1).map(|n| n != 0)
}

impl Globals {
    pub(super) fn observe(&mut self, record: RecordRef<'_>, next: Option<&RecordRef<'_>>) {
        let kind = record.kind().get();
        let mask = match kind {
            crate::environment::TEMPLATE_RECORD_TYPE => {
                self.template =
                    (record.payload().is_empty() && self.template == Some(false)).then_some(true);
                return;
            },
            WINDOW1 => 1,
            HIDE_OBJ => 2,
            PRECISION => 4,
            PROTECT_TYPE => 8,
            WINPROTECT_TYPE => 16,
            PASSWORD_TYPE => 32,
            _ => return,
        };
        let data = if self.seen & mask != 0
            || next.is_some_and(|r| {
                matches!(r.kind().get(), super::CONTINUE | 0x0812 | 0x0875 | 0x087f)
            }) {
            &[][..]
        } else {
            record.payload()
        };
        self.seen |= mask;
        match kind {
            WINDOW1 => {
                self.values.active_tab =
                    (data.len() == 18).then(|| u16::from_le_bytes([data[10], data[11]]))
            },
            HIDE_OBJ => {
                self.values.show_objects = match word(data) {
                    Some(0) => Some(ObjectDisplayMode::ShowAll),
                    Some(1) => Some(ObjectDisplayMode::ShowPlaceholders),
                    Some(2) => Some(ObjectDisplayMode::HideAll),
                    _ => None,
                }
            },
            PRECISION => self.values.full_precision = flag(data),
            PROTECT_TYPE => self.values.lock_structure = flag(data),
            WINPROTECT_TYPE => self.values.lock_windows = flag(data),
            PASSWORD_TYPE => self.values.password = word(data).is_some_and(|n| n != 0),
            _ => unreachable!(),
        }
    }
}

impl crate::Package {
    /// Whether the workbook globals contain the BIFF Template record.
    ///
    /// # Errors
    ///
    /// Returns a source error for an unavailable or malformed record.
    pub fn is_template(&self) -> crate::package::Result<bool> {
        if let Some(source) = self.source_workbook() {
            let owner = source.effective_inner()?;
            let result = owner.settings.template.ok_or_else(|| {
                SourceBackedError::InvalidData("invalid or repeated BIFF Template record".into())
            });
            return Ok(source.finish_projection(&owner, result, false)?);
        }
        Ok(self.workbook().reader_ref()?.environment().is_template())
    }
}

impl SourceBackedWorkbook {
    pub(crate) fn workbook_settings(&self) -> Result<WorkbookSettings> {
        let owner = self.effective_inner()?;
        let result = first_worksheet(&owner);
        self.finish_projection(&owner, result, false)
    }
}

fn first_worksheet(owner: &SourceInner) -> Result<WorkbookSettings> {
    let mut values = owner.settings.values;
    values.active_tab = values.active_tab.filter(|&tab| {
        owner.sheets.get(usize::from(tab)).is_some_and(|s| {
            s.kind != SheetKind::VbaModule && s.visibility == SheetVisibility::Visible
        })
    });
    let Some(sheet) = owner.sheets.iter().find(|s| s.worksheet_index.is_some()) else {
        return Ok(values);
    };
    let path = [owner.workbook_path[0].as_str()];
    let mut scan = WorksheetScan::new(
        &owner.cfb,
        &path,
        sheet.start,
        sheet.end,
        owner.limits,
        None,
        &mut owner.cfb.chain_hint(),
    )?;
    let bof = scan.next_frame()?;
    if bof.kind != BOF {
        return Err(SourceBackedError::InvalidData(
            "missing worksheet BOF".into(),
        ));
    }
    validate_worksheet_bof(scan.read_payload(&bof)?)?;
    // [MS-XLS] 2.1.7.20.5 places the calculation block immediately
    // after the sheet prologue. Stop before the page layout or cell table.
    let defaults = WorksheetCalculation::default();
    values.mode = Some(defaults.mode());
    let mut seen = 0;
    loop {
        let frame = scan.next_frame()?;
        let mask = match frame.kind {
            UNCALCED | 0x020b | 0x0061 | REFERENCE => {
                scan.skip_payload(&frame)?;
                continue;
            },
            MODE => 1,
            COUNT => 2,
            ITER => 4,
            DELTA => 8,
            _ => break,
        };
        let data = scan.read_payload(&frame)?;
        let data = if seen & mask == 0 { data } else { &[] };
        seen |= mask;
        match frame.kind {
            MODE => {
                values.mode = match word(data) {
                    Some(0) => Some(CalculationMode::Manual),
                    Some(1) => Some(CalculationMode::Automatic),
                    Some(2) => Some(CalculationMode::AutomaticExceptTables),
                    _ => None,
                }
            },
            COUNT => values.count = word(data).filter(|n| (1..=32767).contains(n)),
            ITER => values.iterate = flag(data),
            DELTA => {
                values.delta = data
                    .try_into()
                    .ok()
                    .map(f64::from_le_bytes)
                    .filter(|n| n.is_finite() && !n.is_subnormal() && *n >= 0.0)
            },
            _ => unreachable!(),
        }
    }
    if seen == 0 {
        values.count = Some(defaults.maximum_iterations());
        values.iterate = Some(defaults.iteration_enabled());
        values.delta = Some(defaults.iteration_delta());
    }
    Ok(values)
}
