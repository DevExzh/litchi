//! Fixed-width BIFF8 settings. Plan against every original tab before writing.

use super::settings::{globals, unique, unsupported};
use super::{Edit, Package, RefusalKind, Result, refused, stream, u16_at};
use crate::calculation::{
    CALC_COUNT_RECORD_TYPE as COUNT, CALC_DELTA_RECORD_TYPE as DELTA,
    CALC_ITER_RECORD_TYPE as ITER, CALC_MODE_RECORD_TYPE as MODE,
    CALC_PRECISION_RECORD_TYPE as PRECISION, CALC_REF_MODE_RECORD_TYPE as REFERENCE,
    CALC_SAVE_RECALC_RECORD_TYPE as SAVE, WorksheetCalculationCollector,
};
use crate::leniency::{RecordRepairs, ToleranceReport};
use crate::protection::{PASSWORD_TYPE, PROTECT_TYPE, WINPROTECT_TYPE};
use crate::workbook_view::WINDOW1_RECORD_TYPE as WINDOW1;
use crate::{CalculationMode, WorksheetCalculation};
use stream::{Raw, WINDOW2};

const HIDE_OBJ: u16 = 0x008d;

/// Workbook settings. Absent fields leave a setting alone when writing.
/// A read omits a calculation field when the sheets disagree about it.
#[derive(Clone, Copy, Debug, Default)]
#[non_exhaustive]
pub struct WorkbookSettings {
    /// Workbook calculation mode.
    pub mode: Option<CalculationMode>,
    /// Whether iterative calculation is enabled.
    pub iterate: Option<bool>,
    /// Maximum iteration count, from 1 to 32767.
    pub count: Option<u16>,
    /// Minimum change for iteration to continue.
    pub delta: Option<f64>,
    /// Calculate with full precision instead of displayed precision.
    pub full_precision: Option<bool>,
    /// Zero-based tab in the primary window.
    pub active_tab: Option<u16>,
    /// Object display, 0 for all, 1 for placeholders or 2 for none.
    pub show_objects: Option<u16>,
    /// Protect the workbook structure without a password.
    pub lock_structure: Option<bool>,
    /// Protect the workbook windows without a password.
    pub lock_windows: Option<bool>,
}

impl Package {
    /// Read the shared BIFF8 calculation, window and protection fields.
    ///
    /// # Errors
    /// Returns an error for unreadable, ambiguous or malformed settings.
    pub fn workbook_settings(&self) -> Result<WorkbookSettings> {
        inspect(
            &self.workbook_stream()?,
            &WorkbookSettings::default(),
            &mut Vec::new(),
        )
    }
}

impl Edit {
    /// Apply workbook settings to the globals and all applicable tabs.
    ///
    /// # Errors
    /// Refuses invalid values, protected content, ambiguous or incomplete
    /// settings and a hidden or absent target tab.
    pub fn set_workbook_settings(&mut self, change: &WorkbookSettings) -> Result<()> {
        let next = self.next_operation()?;
        if change.count.is_some_and(|n| !(1..=32767).contains(&n))
            || change
                .delta
                .is_some_and(|d| d < 0.0 || !d.is_finite() || d.is_subnormal())
            || change.show_objects.is_some_and(|n| n > 2)
        {
            return Err(refused(
                RefusalKind::InvalidValue,
                "invalid BIFF8 workbook setting",
            ));
        }
        self.ensure_ready()?;
        let mut writes = Vec::new();
        inspect(&self.stream, change, &mut writes)?;
        for (at, word) in writes {
            self.stream[at..at + 2].copy_from_slice(&word.to_le_bytes());
        }
        self.operations = next;
        Ok(())
    }
}

type Writes = Vec<(usize, u16)>;

fn field(records: &[Raw], kind: u16, len: usize) -> Result<Raw> {
    unique(records, kind)?
        .filter(|r| r.end - r.start == len + 4)
        .ok_or_else(|| unsupported("missing or malformed BIFF8 workbook setting"))
}

// Keep only the settings and their possible continuations. Embedded charts
// and saved custom views have windows of their own.
fn sheet_records(bytes: &[u8], start: usize, records: &mut Vec<Raw>) -> Result<()> {
    records.clear();
    let mut custom = false;
    stream::visit_substream(bytes, start, |r| {
        if r.kind == crate::custom_view::USER_S_VIEW_BEGIN_RECORD_TYPE {
            custom = true;
        }
        if !custom
            && (matches!(
                r.kind,
                MODE | COUNT | REFERENCE | ITER | DELTA | SAVE | WINDOW2 | PROTECT_TYPE
            ) || records.last().is_some_and(|old| old.end == r.start)
                && matches!(
                    r.kind,
                    stream::CONTINUE | 0x0812 | 0x0875 | stream::CONTINUE_FRT12
                ))
        {
            records.push(r);
        }
        if r.kind == crate::custom_view::USER_S_VIEW_END_RECORD_TYPE {
            custom = false;
        }
    })?;
    Ok(())
}

fn calculation(bytes: &[u8], records: &[Raw]) -> Result<WorksheetCalculation> {
    let mut collector = WorksheetCalculationCollector::new();
    let mut report = ToleranceReport::default();
    for r in records {
        collector.feed_record(
            r.kind,
            r.payload(bytes),
            &mut RecordRepairs::new(&mut report, r.start as u64),
        )?;
    }
    let calc = collector.finish()?;
    if calc.iteration_delta().is_subnormal() {
        return Err(unsupported("invalid BIFF8 iteration delta"));
    }
    Ok(calc)
}

fn plan_calculation(
    records: &[Raw],
    old: WorksheetCalculation,
    change: &WorkbookSettings,
    writes: &mut Writes,
) -> Result<()> {
    for (kind, value) in [
        (
            MODE,
            change
                .mode
                .filter(|&v| v != old.mode())
                .map(CalculationMode::record_value),
        ),
        (
            COUNT,
            change.count.filter(|&v| v != old.maximum_iterations()),
        ),
        (
            ITER,
            change
                .iterate
                .filter(|&v| v != old.iteration_enabled())
                .map(u16::from),
        ),
    ] {
        if let Some(value) = value {
            writes.push((field(records, kind, 2)?.start + 4, value));
        }
    }
    if let Some(delta) = change.delta.filter(|&v| v != old.iteration_delta()) {
        let at = field(records, DELTA, 8)?.start + 4;
        for (i, pair) in delta.abs().to_le_bytes().chunks_exact(2).enumerate() {
            writes.push((at + i * 2, u16_at(pair, 0)));
        }
    }
    Ok(())
}

fn inspect(
    bytes: &[u8],
    change: &WorkbookSettings,
    writes: &mut Writes,
) -> Result<WorkbookSettings> {
    let g = globals(bytes)?;
    let global = |kind, requested: Option<u16>, max, writes: &mut Writes| {
        let r = field(&g.records, kind, 2)?;
        let old = u16_at(r.payload(bytes), 0);
        if old > max {
            return Err(unsupported("invalid BIFF8 workbook setting"));
        }
        if let Some(v) = requested.filter(|&v| v != old) {
            writes.push((r.start + 4, v));
        }
        Ok(old)
    };
    let structure = global(
        PROTECT_TYPE,
        change.lock_structure.map(u16::from),
        1,
        writes,
    )? != 0;
    let windows = global(
        WINPROTECT_TYPE,
        change.lock_windows.map(u16::from),
        1,
        writes,
    )? != 0;
    let lock_changes = writes.len();
    let mut current = WorkbookSettings {
        lock_structure: Some(structure),
        lock_windows: Some(windows),
        full_precision: Some(
            global(PRECISION, change.full_precision.map(u16::from), 1, writes)? != 0,
        ),
        show_objects: Some(global(HIDE_OBJ, change.show_objects, 2, writes)?),
        ..Default::default()
    };

    let window = field(&g.records, WINDOW1, 18)?;
    let active = u16_at(window.payload(bytes), 10);
    let visible = |i: u16| {
        g.bounds
            .get(usize::from(i))
            .is_some_and(|b| b.kind != 6 && b.record.payload(bytes)[4] & 3 == 0)
    };
    if !visible(active) {
        return Err(unsupported("invalid active BIFF8 tab"));
    }
    current.active_tab = Some(active);
    let select = change.active_tab.filter(|&v| v != active);
    if let Some(tab) = select {
        if !visible(tab) {
            return Err(refused(
                RefusalKind::InvalidValue,
                "activeTab must name a visible tab",
            ));
        }
        writes.push((window.start + 14, tab));
        writes.push((window.start + 18, 1));
    }

    let mut tabs: Vec<_> = g.bounds.iter().enumerate().collect();
    tabs.sort_unstable_by_key(|(_, b)| b.position);
    let mut selected = 0usize;
    let mut first = true;
    let mut protected = false;
    let mut records = Vec::new();
    for (i, &(index, bound)) in tabs.iter().enumerate() {
        let end = tabs.get(i + 1).map_or(bytes.len(), |(_, b)| b.position);
        if bound.position < g.end() || bound.position >= end || end > bytes.len() {
            return Err(unsupported("invalid BIFF8 sheet offsets"));
        }
        if bound.kind == 6 {
            continue;
        }
        sheet_records(&bytes[..end], bound.position, &mut records)?;
        let kind = match bound.kind {
            0 => 0x0010,
            1 => 0x0040,
            2 => 0x0020,
            _ => return Err(unsupported("unknown BIFF8 sheet kind")),
        };
        if bytes[bound.position + 4..end].get(..4) != Some(&[0, 6, kind, 0]) {
            return Err(unsupported("invalid BIFF8 sheet header"));
        }
        if let Some(tab) = select {
            let r = field(&records, WINDOW2, if bound.kind == 2 { 10 } else { 18 })?;
            let mask = if bound.kind == 2 { 0x200 } else { 0x600 };
            let flags = u16_at(r.payload(bytes), 0);
            if flags & 0x200 != 0 {
                selected += 1;
            } else if index == usize::from(active) {
                return Err(unsupported("the active BIFF8 sheet is not selected"));
            }
            let value = if index == usize::from(tab) {
                flags | mask
            } else {
                flags & !mask
            };
            if flags != value {
                writes.push((r.start + 4, value));
            }
        }
        if bound.kind == 2 {
            continue;
        }
        if let Some(r) = unique(&records, PROTECT_TYPE)? {
            protected |= r.payload(bytes) != [0, 0];
        }
        let calc = calculation(bytes, &records)?;
        plan_calculation(&records, calc, change, writes)?;
        fn common<T: PartialEq>(first: bool, old: Option<T>, new: T) -> Option<T> {
            (first || old.as_ref() == Some(&new)).then_some(new)
        }
        current.mode = common(first, current.mode, calc.mode());
        current.count = common(first, current.count, calc.maximum_iterations());
        current.iterate = common(first, current.iterate, calc.iteration_enabled());
        current.delta = common(first, current.delta, calc.iteration_delta());
        first = false;
    }
    if select.is_some() && selected != usize::from(u16_at(window.payload(bytes), 14)) {
        return Err(unsupported("inconsistent BIFF8 window selection count"));
    }
    if first
        && (change.mode.is_some()
            || change.count.is_some()
            || change.iterate.is_some()
            || change.delta.is_some())
    {
        return Err(unsupported(
            "the workbook has no worksheet calculation settings",
        ));
    }
    // Passwordless locks may be changed, but unlocking and changing
    // protected settings together must still respect the original locks.
    let protected_change = (structure || windows) && writes.len() > lock_changes;
    if !writes.is_empty()
        && (protected
            || protected_change
            || field(&g.records, PASSWORD_TYPE, 2)?.payload(bytes) != [0, 0])
    {
        return Err(refused(
            RefusalKind::Protected,
            "the workbook or a sheet is protected",
        ));
    }
    Ok(current)
}

/// An inserted worksheet starts from the writer's blank template. Carry the
/// workbook's repeated values into it, leaving unrelated template fields alone.
pub(crate) fn inherit_calculation(source: &[u8], template: &mut [u8]) {
    let mut records = Vec::new();
    if sheet_records(source, 0, &mut records).is_err() {
        return;
    }
    let Ok(calc) = calculation(source, &records) else {
        return;
    };
    let settings = WorkbookSettings {
        mode: Some(calc.mode()),
        iterate: Some(calc.iteration_enabled()),
        count: Some(calc.maximum_iterations()),
        delta: Some(calc.iteration_delta()),
        ..Default::default()
    };
    let mut writes = Vec::new();
    if sheet_records(template, 0, &mut records).is_ok()
        && plan_calculation(
            &records,
            WorksheetCalculation::default(),
            &settings,
            &mut writes,
        )
        .is_ok()
    {
        for (at, word) in writes {
            template[at..at + 2].copy_from_slice(&word.to_le_bytes());
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn compare_every_sheet_and_keep_other_bytes() {
        let mut builder = crate::Builder::new();
        builder.add_worksheet("A").unwrap();
        builder.add_worksheet("B").unwrap();
        let mut edit = builder.build().unwrap().edit_sheet_features().unwrap();
        edit.ensure_ready().unwrap();
        let g = globals(&edit.stream).unwrap();
        let mut records = Vec::new();
        sheet_records(&edit.stream, g.bounds[1].position, &mut records).unwrap();
        let mode = field(&records, MODE, 2).unwrap().start + 4;
        edit.stream[mode] = 0;
        let change = WorkbookSettings {
            mode: Some(CalculationMode::Automatic),
            active_tab: Some(1),
            ..Default::default()
        };
        let mut expected = edit.stream.clone();
        expected[mode] = 1;
        expected[field(&g.records, WINDOW1, 18).unwrap().start + 14] = 1;
        for (index, bound) in g.bounds.iter().enumerate() {
            sheet_records(&edit.stream, bound.position, &mut records).unwrap();
            let at = field(&records, WINDOW2, 18).unwrap().start + 5;
            expected[at] = (expected[at] & !6) | if index == 0 { 0 } else { 6 };
        }
        let password = field(&g.records, PASSWORD_TYPE, 2).unwrap().start + 4;
        edit.stream[password] = 1;
        let before = edit.stream.clone();
        assert!(edit.set_workbook_settings(&change).is_err());
        assert_eq!(edit.stream, before);
        edit.stream[password] = 0;
        edit.set_workbook_settings(&change).unwrap();
        assert_eq!(edit.stream, expected);
    }
}
