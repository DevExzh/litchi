//! BIFF8 workbook settings. Plan against every original tab before writing.

mod plan;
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
use crate::{CalculationMode, ObjectDisplayMode, WorksheetCalculation};
use plan::Plan;
use stream::{Raw, WINDOW2};

use crate::calculation::UNCALCED_RECORD_TYPE as UNCALCED;
use crate::environment::{BACKUP_RECORD_TYPE as BACKUP, HIDE_OBJ_RECORD_TYPE as HIDE_OBJ};
const DATE1904: u16 = 0x0022;
const INTL: u16 = 0x0061;

static DISPLAY: [ObjectDisplayMode; 3] = [
    ObjectDisplayMode::ShowAll,
    ObjectDisplayMode::ShowPlaceholders,
    ObjectDisplayMode::HideAll,
];

/// Workbook settings. Absent fields leave a setting alone when writing.
/// [`Package::workbook_settings`] reads the first worksheet. For values
/// shared by all worksheets, use [`Package::common_workbook_settings`].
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
    /// Visibility of drawing and embedded objects.
    pub show_objects: Option<ObjectDisplayMode>,
    /// Protect the workbook structure without a password.
    pub lock_structure: Option<bool>,
    /// Protect the workbook windows without a password.
    pub lock_windows: Option<bool>,
    pub(crate) password: bool,
    inconsistent: bool,
}

impl WorkbookSettings {
    /// Whether a workbook password verifier is present and nonzero.
    #[must_use]
    pub fn has_password(&self) -> bool {
        self.password
    }

    /// Whether [`Package::common_workbook_settings`] found different worksheet
    /// calculation values. The first-worksheet projection does not compare tabs.
    #[must_use]
    pub fn inconsistent_calculation(&self) -> bool {
        self.inconsistent
    }
}

impl Package {
    /// Read the workbook globals and the first worksheet's calculation settings.
    ///
    /// The source-backed reader visits only that worksheet's calculation
    /// prefix. When worksheets disagree, a read reports the first value.
    /// Setting that same value aligns the other worksheets.
    ///
    /// # Errors
    /// Returns an error if the source changes or the selected sheet cannot be read.
    pub fn workbook_settings(&self) -> Result<WorkbookSettings> {
        if let Some(owner) = self.source_workbook() {
            return Ok(owner
                .workbook_settings()
                .map_err(crate::package::Error::from)?);
        }
        let reader = self.reader_ref()?;
        let mut settings = reader
            .xls_worksheet(0)
            .map(|sheet| WorkbookSettings::from_calc(*sheet.calculation()))
            .unwrap_or_default();
        let protection = reader.protection();
        settings.lock_windows = Some(protection.windows_protected());
        settings.lock_structure = Some(protection.structure_protected());
        settings.password = protection.password().is_set();
        settings.full_precision = Some(reader.calculation().full_precision());
        settings.show_objects = Some(reader.environment().object_display_mode());
        if let [window] = reader.workbook_view().windows() {
            let tab = window.active_sheet_index();
            if reader
                .sheets()
                .get(usize::from(tab))
                .is_some_and(|s| s.is_visible() && s.kind() != crate::SheetKind::VbaModule)
            {
                settings.active_tab = Some(tab);
            }
        }
        Ok(settings)
    }

    /// Compare calculation settings across all worksheets for replay.
    ///
    /// This reads the complete BIFF8 workbook stream and omits fields that
    /// disagree. See [`WorkbookSettings::inconsistent_calculation`].
    ///
    /// # Errors
    /// Returns an error for unreadable, ambiguous or malformed settings.
    pub fn common_workbook_settings(&self) -> Result<WorkbookSettings> {
        inspect(
            &self.workbook_stream()?,
            &WorkbookSettings::default(),
            &mut Plan::default(),
        )
    }
}

impl Edit {
    /// Apply workbook settings to the globals and all applicable tabs.
    /// Calculation values are compared with each original worksheet, even
    /// if they equal the value returned by [`Package::workbook_settings`].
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
        {
            return Err(refused(
                RefusalKind::InvalidValue,
                "invalid BIFF8 workbook setting",
            ));
        }
        self.ensure_ready()?;
        let mut plan = Plan::default();
        inspect(&self.stream, change, &mut plan)?;
        plan.apply(&mut self.stream)?;
        self.operations = next;
        Ok(())
    }
}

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
            && (r.start == start
                || matches!(
                    r.kind,
                    stream::INDEX
                        | UNCALCED
                        | INTL
                        | MODE
                        | COUNT
                        | REFERENCE
                        | ITER
                        | DELTA
                        | SAVE
                        | WINDOW2
                        | PROTECT_TYPE
                )
                || records.last().is_some_and(|old| old.end == r.start)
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

impl WorkbookSettings {
    fn from_calc(calc: WorksheetCalculation) -> Self {
        Self {
            mode: Some(calc.mode()),
            iterate: Some(calc.iteration_enabled()),
            count: Some(calc.maximum_iterations()),
            delta: Some(calc.iteration_delta()),
            ..Default::default()
        }
    }

    fn changes_calculation(&self) -> bool {
        self.mode.is_some()
            || self.count.is_some()
            || self.iterate.is_some()
            || self.delta.is_some()
    }

    fn merge_sheet(&mut self, first: bool, sheet: Self) {
        fn merge<T: PartialEq>(first: bool, old: &mut Option<T>, value: Option<T>) -> bool {
            if first {
                *old = value;
            } else if *old != value {
                *old = None;
                return true;
            }
            false
        }
        self.inconsistent |= merge(first, &mut self.mode, sheet.mode);
        self.inconsistent |= merge(first, &mut self.iterate, sheet.iterate);
        self.inconsistent |= merge(first, &mut self.count, sheet.count);
        self.inconsistent |= merge(first, &mut self.delta, sheet.delta);
    }
}

// Recover independently readable fields of an incomplete calculation block.
// Editing still requires the checked block from the native collector.
fn partial_calculation(bytes: &[u8], records: &[Raw]) -> WorkbookSettings {
    let word = |kind| {
        field(records, kind, 2)
            .ok()
            .map(|r| u16_at(r.payload(bytes), 0))
    };
    WorkbookSettings {
        mode: match word(MODE) {
            Some(0) => Some(CalculationMode::Manual),
            Some(1) => Some(CalculationMode::Automatic),
            Some(2) => Some(CalculationMode::AutomaticExceptTables),
            _ if matches!(unique(records, MODE), Ok(None)) => Some(CalculationMode::Automatic),
            _ => None,
        },
        count: word(COUNT).filter(|n| (1..=32767).contains(n)),
        iterate: word(ITER).filter(|&n| n <= 1).map(|n| n != 0),
        delta: field(records, DELTA, 8)
            .ok()
            .and_then(|r| r.payload(bytes).try_into().ok())
            .map(f64::from_le_bytes)
            .filter(|v| v.is_finite() && *v >= 0.0 && !v.is_subnormal()),
        ..Default::default()
    }
}

fn plan_calculation(
    records: &[Raw],
    old: WorksheetCalculation,
    change: &WorkbookSettings,
    plan: &mut Plan,
) -> Result<()> {
    // Some BIFF8 producers omit the whole worksheet calculation
    // block. The reader supplies defaults. A non-default assignment
    // must materialize the complete grammar, including the unchanged fields.
    if change.changes_calculation() && !records.iter().any(|r| r.kind == COUNT) {
        let mode = change.mode.unwrap_or(old.mode());
        let count = change.count.unwrap_or(old.maximum_iterations());
        let iterate = change.iterate.unwrap_or(old.iteration_enabled());
        let delta = change.delta.unwrap_or(old.iteration_delta());
        if mode != old.mode()
            || count != old.maximum_iterations()
            || iterate != old.iteration_enabled()
            || delta != old.iteration_delta()
        {
            let at = records
                .iter()
                .take_while(|r| matches!(r.kind, stream::BOF | UNCALCED | stream::INDEX | INTL))
                .last()
                .ok_or_else(|| unsupported("missing sheet header before CalcMode"))?
                .end;
            for (kind, value) in [
                (MODE, mode.record_value()),
                (COUNT, count),
                (REFERENCE, 1),
                (ITER, u16::from(iterate)),
            ] {
                plan.insert(at, kind, &value.to_le_bytes())?;
            }
            plan.insert(at, DELTA, &delta.abs().to_le_bytes())?;
            plan.insert(at, SAVE, &1u16.to_le_bytes())?;
        }
        return Ok(());
    }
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
            if kind == MODE && unique(records, MODE)?.is_none() {
                let before = field(records, COUNT, 2).map_err(|_| {
                    unsupported(
                        "cannot insert CalcMode without CalcCount. Re-save the workbook in Excel",
                    )
                })?;
                plan.insert(before.start, MODE, &value.to_le_bytes())?;
            } else {
                plan.words.push((field(records, kind, 2)?.start + 4, value));
            }
        }
    }
    if let Some(delta) = change.delta.filter(|&v| v != old.iteration_delta()) {
        let at = field(records, DELTA, 8)?.start + 4;
        for (i, pair) in delta.abs().to_le_bytes().chunks_exact(2).enumerate() {
            plan.words.push((at + i * 2, u16_at(pair, 0)));
        }
    }
    Ok(())
}

fn inspect(bytes: &[u8], change: &WorkbookSettings, plan: &mut Plan) -> Result<WorkbookSettings> {
    let g = globals(bytes)?;
    // An absent protection flag means off. A malformed field is not
    // a default and must not conceal the other fields.
    let word =
        |kind, max, default, requested: Option<u16>, plan: &mut Plan| -> Result<Option<u16>> {
            let record = unique(&g.records, kind);
            let old = match record {
                Ok(Some(r)) if r.payload(bytes).len() == 2 => {
                    Some(u16_at(r.payload(bytes), 0)).filter(|&n| n <= max)
                },
                Ok(None) => default,
                _ => None,
            };
            if let Some(value) = requested {
                let original = old.ok_or_else(|| {
                    unsupported("invalid BIFF8 workbook setting. Re-save the workbook in Excel")
                })?;
                if original != value {
                    if let Ok(Some(r)) = record {
                        plan.words.push((r.start + 4, value));
                    } else if matches!(kind, HIDE_OBJ | PRECISION) {
                        // HideObj follows Backup, CalcPrecision follows Date1904.
                        let at = g
                            .records
                            .iter()
                            .rev()
                            .find(|r| {
                                matches!(r.kind, WINDOW1 | BACKUP)
                                    || (kind == PRECISION && matches!(r.kind, HIDE_OBJ | DATE1904))
                            })
                            .ok_or_else(|| unsupported("missing window before workbook settings"))?
                            .end;
                        plan.insert(at, kind, &value.to_le_bytes())?;
                    }
                }
            }
            Ok(old)
        };
    let structure = word(
        PROTECT_TYPE,
        1,
        Some(0),
        change.lock_structure.map(u16::from),
        plan,
    )?
    .map(|v| v != 0);
    let windows = word(
        WINPROTECT_TYPE,
        1,
        Some(0),
        change.lock_windows.map(u16::from),
        plan,
    )?
    .map(|v| v != 0);
    let password = word(PASSWORD_TYPE, u16::MAX, Some(0), None, plan)?;
    if change.lock_structure.is_some_and(|v| Some(v) != structure)
        || change.lock_windows.is_some_and(|v| Some(v) != windows)
    {
        plan.protection(
            &g,
            change.lock_structure.or(structure).unwrap_or(false),
            change.lock_windows.or(windows).unwrap_or(false),
        )?;
    }
    let lock_changes = plan.len();
    let display = change.show_objects.map(|mode| match mode {
        ObjectDisplayMode::ShowAll => 0,
        ObjectDisplayMode::ShowPlaceholders => 1,
        ObjectDisplayMode::HideAll => 2,
    });
    let mut current = WorkbookSettings {
        lock_structure: structure,
        lock_windows: windows,
        password: password.is_some_and(|v| v != 0),
        show_objects: word(HIDE_OBJ, 2, Some(0), display, plan)?.map(|v| DISPLAY[usize::from(v)]),
        full_precision: word(
            PRECISION,
            1,
            Some(1),
            change.full_precision.map(u16::from),
            plan,
        )?
        .map(|v| v != 0),
        ..Default::default()
    };

    let window = field(&g.records, WINDOW1, 18).ok();
    let visible = |i: u16| {
        g.bounds
            .get(usize::from(i))
            .is_some_and(|b| b.kind != 6 && b.record.payload(bytes)[4] & 3 == 0)
    };
    current.active_tab = window
        .map(|w| u16_at(w.payload(bytes), 10))
        .filter(|&tab| visible(tab));
    let select = change.active_tab.filter(|&v| Some(v) != current.active_tab);
    if let Some(tab) = select {
        let window = window
            .filter(|_| current.active_tab.is_some())
            .ok_or_else(|| {
                unsupported("invalid Window1 selection. Re-save the workbook in Excel")
            })?;
        if !visible(tab) {
            return Err(refused(
                RefusalKind::InvalidValue,
                "activeTab must name a visible tab",
            ));
        }
        plan.words.push((window.start + 14, tab));
        plan.words.push((window.start + 18, 1));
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
            } else if Some(index) == current.active_tab.map(usize::from) {
                return Err(unsupported("the active BIFF8 sheet is not selected"));
            }
            let value = if index == usize::from(tab) {
                flags | mask
            } else {
                flags & !mask
            };
            if flags != value {
                plan.words.push((r.start + 4, value));
            }
        }
        if bound.kind == 2 {
            continue;
        }
        protected |= match unique(&records, PROTECT_TYPE) {
            Ok(Some(r)) => r.payload(bytes) != [0, 0],
            Err(_) => true,
            Ok(None) => false,
        };
        let sheet = match calculation(bytes, &records) {
            Ok(calc) => {
                plan_calculation(&records, calc, change, plan)?;
                WorkbookSettings::from_calc(calc)
            },
            Err(e) if change.changes_calculation() => return Err(e),
            Err(_) => partial_calculation(bytes, &records),
        };
        current.merge_sheet(first, sheet);
        first = false;
    }
    if select.is_some()
        && let Some(window) = window
        && selected != usize::from(u16_at(window.payload(bytes), 14))
    {
        return Err(unsupported("inconsistent BIFF8 window selection count"));
    }
    if first && change.changes_calculation() {
        return Err(unsupported(
            "the workbook has no worksheet calculation settings",
        ));
    }
    // Passwordless locks may be changed, but unlocking and changing
    // protected settings together must still respect the original locks.
    let locked = structure == Some(true) || windows == Some(true);
    if plan.len() != 0
        && (protected
            || (locked && plan.len() > lock_changes)
            || password != Some(0)
            || structure.is_none()
            || windows.is_none())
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
    let settings = WorkbookSettings::from_calc(calc);
    let mut plan = Plan::default();
    if sheet_records(template, 0, &mut records).is_ok()
        && plan_calculation(
            &records,
            WorksheetCalculation::default(),
            &settings,
            &mut plan,
        )
        .is_ok()
    {
        Plan::write_words(template, plan.words);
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

    #[test]
    fn replacing_multiple_selection_preserves_the_group_on_equal_tab() {
        let mut builder = crate::Builder::new();
        builder.add_worksheet("First").unwrap();
        builder.add_worksheet("Second").unwrap();
        let mut edit = builder.build().unwrap().edit_sheet_features().unwrap();
        edit.ensure_ready().unwrap();
        let g = globals(&edit.stream).unwrap();
        let count = field(&g.records, WINDOW1, 18).unwrap().start + 18;
        let flags: Vec<_> = g
            .bounds
            .iter()
            .map(|bound| {
                let mut records = Vec::new();
                sheet_records(&edit.stream, bound.position, &mut records).unwrap();
                field(&records, WINDOW2, 18).unwrap().start + 5
            })
            .collect();
        edit.stream[flags[1]] |= 2;
        let mut change = WorkbookSettings {
            active_tab: Some(1),
            ..Default::default()
        };
        assert!(edit.set_workbook_settings(&change).is_err());
        edit.stream[count] = 2;
        let grouped = edit.stream.clone();
        change.active_tab = Some(0);
        edit.set_workbook_settings(&change).unwrap();
        assert_eq!(edit.stream, grouped);
        change.active_tab = Some(1);
        edit.set_workbook_settings(&change).unwrap();
        assert_eq!(edit.stream[count], 1);
        assert_eq!(edit.stream[flags[0]] & 6, 0);
        assert_eq!(edit.stream[flags[1]] & 6, 6);
    }

    #[test]
    fn unreadable_fields_do_not_hide_their_neighbors() {
        let mut edit = Package::new().unwrap().edit_sheet_features().unwrap();
        edit.ensure_ready().unwrap();
        let g = globals(&edit.stream).unwrap();
        let pos = field(&g.records, HIDE_OBJ, 2).unwrap().start + 4;
        edit.stream[pos] = 7;
        let mut records = Vec::new();
        sheet_records(&edit.stream, g.bounds[0].position, &mut records).unwrap();
        edit.stream[field(&records, ITER, 2).unwrap().start + 4] = 4;
        let values = inspect(
            &edit.stream,
            &WorkbookSettings::default(),
            &mut Plan::default(),
        )
        .unwrap();
        assert_eq!(values.show_objects, None);
        assert_eq!(values.iterate, None);
        assert_eq!(values.full_precision, Some(true));
        assert_eq!(values.count, Some(100));
        assert_eq!(values.active_tab, Some(0));
    }

    #[test]
    fn missing_calculation_block_gets_all_required_records() {
        let source = include_bytes!("../../../../../test-data/govdocs1/xls/719570.xls");
        let book = Package::from_bytes(source).unwrap();
        let mut edit = book.edit_sheet_features().unwrap();
        let settings = WorkbookSettings {
            count: Some(12),
            mode: Some(CalculationMode::Manual),
            full_precision: Some(false),
            show_objects: Some(ObjectDisplayMode::HideAll),
            lock_windows: Some(true),
            ..Default::default()
        };
        edit.set_workbook_settings(&settings).unwrap();
        let book = edit.commit().unwrap().into_package();
        let result = book.workbook_settings().unwrap();
        assert_eq!(result.mode, settings.mode);
        assert_eq!(result.count, settings.count);
        assert_eq!(result.iterate, Some(false));
        assert_eq!(result.delta, Some(0.001));
        assert_eq!(result.lock_windows, settings.lock_windows);
        assert_eq!(result.show_objects, settings.show_objects);
        assert_eq!(result.full_precision, settings.full_precision);
    }
}
