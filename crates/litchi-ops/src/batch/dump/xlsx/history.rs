//! Estimate replay in command order. Each edit keeps its two workbook
//! endpoints and the patch images of the parts that changed.
use super::super::budget::{Budget, Cost, Xml};
use super::{Key, Props, SemanticLimits};
use crate::batch::execute::ROW_LOOKAHEAD;
use litchi_xlsx::workbook::{Change, Patch};

/// A tab's insertion point for layout, before rows and cell values.
#[derive(Default, Clone, Copy)]
struct Sheet {
    slot: usize,
    before: usize,
    edits: usize,
    part: usize,
    xml: Xml,
    widths: usize,
    full: bool,
}

pub(in crate::batch::dump) struct Plan {
    budget: Budget,
    book: usize,
    edits: usize,
    widths: usize,
    sheets: Vec<Sheet>,
}

pub(super) fn part_limit() -> Xml {
    let limits = litchi_xlsx::raw::web::worksheet_limits();
    Xml::new(
        limits.max_bytes(),
        limits.max_attributes(),
        limits.max_events(),
    )
}

// Large plain strings need no per-character expansion. Check the XML
// delimiters and the SpreadsheetML escape introducer in bulk. Leave
// control characters and non-ASCII input to the writer's encoder.
#[inline(never)]
pub(super) fn text_size(text: &str) -> usize {
    let b = text.as_bytes();
    if b.len() >= 128
        && b.is_ascii()
        && memchr::memchr3(b'&', b'<', b'>', b).is_none()
        && memchr::memchr3(b'"', b'\'', b'_', b).is_none()
        && b.iter().copied().min() >= Some(b' ')
    {
        b.len()
    } else {
        Patch::inline_string_xml_len(text)
    }
}

pub(in crate::batch::dump) fn payload(props: &Props<'_>) -> usize {
    props
        .iter()
        .filter_map(|(_, v)| v.as_text())
        .map(text_size)
        .sum()
}

/// Rows expanded by a row or row-band command, zero for other targets.
pub(super) fn rows(path: &str) -> usize {
    let step = path.rsplit('/').next().unwrap_or_default();
    if step.starts_with("row[") {
        return 1;
    }
    let Some((a, z)) = step.split_once(':') else {
        return 0;
    };
    match (a.parse::<u32>(), z.parse::<u32>()) {
        (Ok(a), Ok(z)) if z >= a && a > 0 => (z - a + 1) as usize,
        _ => 0,
    }
}

/// The native edit that the next command can join.
enum Run {
    Other,
    Cells,
    /// Rows of one group, the cells since its last row, and whether the
    /// group has any cells: those share one edit behind that of the rows.
    Rows(usize, bool),
}

impl Run {
    /// Advance by one command. Returns whether it starts another edit.
    fn starts(&mut self, row: bool, cell: bool) -> bool {
        let (next, starts) = match (&*self, row, cell) {
            (&Self::Rows(gap, cells), true, _) if gap < ROW_LOOKAHEAD => {
                (Self::Rows(0, cells), false)
            },
            (_, true, _) => (Self::Rows(0, false), true),
            (&Self::Rows(gap, cells), _, true) => (Self::Rows(gap + 1, true), !cells),
            (old, _, true) => (Self::Cells, !matches!(old, Self::Cells)),
            _ => (Self::Other, true),
        };
        *self = next;
        starts
    }
}

impl Plan {
    pub(super) fn new(out: &mut super::Out, count: usize, grid: &[Xml]) -> Self {
        let mut b = Self {
            budget: Budget::new(part_limit()),
            book: 8192,
            edits: 0,
            widths: 0,
            sheets: vec![Sheet::default(); count + 1],
        };
        b.budget.reserve(Cost {
            commands: out.items.len(),
            ..Cost::default()
        });
        for (i, s) in b.sheets.iter_mut().enumerate() {
            s.xml = grid.get(i).copied().unwrap_or(Xml::new(224, 2, 8));
        }
        // A default-name assignment can be reclaimed at the operation
        // limit. The first sheet then exists as soon as replay starts.
        if let Some(sheet) = b.sheets.get_mut(1) {
            sheet.slot = 1;
            sheet.before = b.book;
        }
        let mut tab = 1;
        let mut run = Run::Other;
        let mut staged = 0;
        let limits = SemanticLimits::default();
        let mut slot = 0;
        out.items.retain(|item| {
            let Some(p) = item.props.as_ref() else {
                slot += 1;
                return true;
            };
            let path = item.path.as_deref().unwrap_or_default();
            let sheet = item.kind.as_deref() == Some("sheet");
            if sheet {
                tab += 1;
            }
            let expanded = rows(path);
            let row = expanded != 0;
            let cell = p.len() == 1 && matches!(p.as_slice()[0].0.as_str(), "value" | "formula");
            let block = item.kind.as_deref() == Some("cells");
            let n = if block {
                p.iter()
                    .filter(|(key, _)| {
                        key.as_str().ends_with(".value") || key.as_str().ends_with(".formula")
                    })
                    .count()
            } else {
                expanded.max(1)
            };
            let size = if sheet {
                1024 + Patch::sheet_entry_overhead() + payload(p)
            } else if row {
                (40 + 24 * p.len()) * n
            } else if cell || block {
                96 * n + payload(p)
            } else {
                1024 + payload(p)
            };
            // Consecutive scalar assignments and row assignments are staged
            // as runs. A change record is retained for every expanded target.
            let s = &mut b.sheets[tab];
            staged += size;
            let start = run.starts(row, cell) || staged > limits.max_staged_bytes() / 2;
            if start {
                staged = size;
            }
            // Expanded row bands also occur in the following cell edit.
            // A grown worksheet can retain twice its text in a patch.
            let copies = if row { 8 } else { 4 };
            let cost = Cost {
                history: size + if start { 2 * b.book } else { 0 },
                patch: (copies - 1) * size
                    + n * size_of::<Change>()
                    + if start { 2 * s.part + 2048 } else { 0 },
                ..Cost::default()
            };
            // The slots of the original commands were reserved above.
            // A new block must also fit the remaining shared history.
            if block && (s.full || !b.budget.admits(Xml::default(), cost)) {
                if !s.full {
                    out.warnings.push(crate::Error::new(
                        crate::Code::UnsupportedProperty,
                        format!(
                            "dump skipped XLSX cell blocks at the history limit on /sheet[{tab}]"
                        ),
                    ));
                    s.full = true;
                }
                b.budget.slots += 1;
                return false;
            }
            slot += 1;
            b.edits += usize::from(start);
            b.budget.reserve(cost);
            if grid.is_empty() && !sheet {
                s.xml = s.xml + Xml::new(size, (2 + 2 * p.len()) * n, 10 * n);
            }
            b.book += size;
            if sheet || (path == "/sheet[1]" && p.get(Key::wire("name")).is_some()) {
                s.slot = slot;
                s.before = b.book;
                s.edits = b.edits;
            } else {
                s.part += size;
            }
            true
        });
        b
    }

    /// When interleaved sheet creation and values run out of history, put
    /// the tabs first. Scalar values across all these tabs then share one
    /// native run. If even the catalog cannot fit, retain whole tabs only.
    #[cold]
    pub(super) fn group_tabs(&self, out: &mut super::Out) -> bool {
        if self.budget.room != 0 || self.sheets.len() < 3 {
            return false;
        }
        if !out.items.iter().all(|i| {
            i.props.as_ref().is_none_or(
                |p| matches!(p.as_slice(),[(k,_)] if matches!(k.as_str(),"name"|"value")),
            )
        }) {
            return false;
        }
        let mut remaining = Budget::new(part_limit());
        let mut book = 8192;
        let mut first = 0;
        for (i, item) in out.items.iter().enumerate() {
            let Some(props) = &item.props else { continue };
            let size = payload(props);
            let mut cost = Cost::default();
            if item.kind.as_deref() == Some("sheet") {
                first = i;
                let tab = 1024 + Patch::sheet_entry_overhead() + size;
                book += tab;
                cost.history = 2 * book + 2 * tab + 2048;
            } else {
                cost.patch = 4 * (size + 96) + size_of::<Change>();
            }
            // Reserve the endpoints of the final scalar run as well.
            if !remaining.admits(
                Xml::default(),
                Cost {
                    history: cost.history + 2 * book,
                    ..cost
                },
            ) {
                if first > 0 {
                    out.items.truncate(first);
                    out.warnings.push(crate::Error::new(
                        crate::Code::UnsupportedProperty,
                        "dump skipped XLSX sheets at the history limit",
                    ));
                }
                break;
            }
            remaining.reserve(cost);
        }
        true
    }

    /// Tab-local columns can be written before the grid grows. Charge their
    /// markup in both endpoints of all remaining edits, and again in
    /// subsequent worksheet patches. Other optional items follow the grid.
    #[inline(never)]
    pub(super) fn admit(
        &mut self,
        index: usize,
        props: Option<&Props<'_>>,
        columns: usize,
    ) -> Option<usize> {
        let s = self.sheets.get_mut(index)?;
        let record = if index == 0 {
            size_of::<litchi_xlsx::raw::DefinedName>()
        } else {
            0
        };
        let (slot, growth, cost) = if columns != 0 {
            let growth = 112;
            let cost = 2 * (s.before + self.widths + s.widths)
                + 2048
                + columns * size_of::<Change>()
                + 4 * growth * (self.edits - s.edits + 1);
            (s.slot, growth, cost)
        } else {
            let props = props?;
            // A note adds a drawing shape, and its text is held more often.
            let growth = if props.get(Key::wire("author")).is_some() {
                1024 + 2 * payload(props)
            } else {
                128 + payload(props)
            };
            let copies = if index == 0 { 4 * (self.edits + 1) } else { 4 };
            (
                0,
                growth,
                2 * self.book + 4 * s.part + 4096 + copies * growth,
            )
        };
        let fields = props.map_or(3, Props::len);
        let merges = props
            .and_then(|p| p.get(Key::wire("merge")))
            .and_then(crate::PropValue::as_text)
            .map_or(0, |s| s.split(',').count());
        let xml = Xml::new(
            growth + 32 * (fields + merges),
            4 * fields + merges,
            8 * fields + 2 * merges,
        );
        if !self.budget.take(
            &mut s.xml,
            Cost {
                commands: 1,
                history: cost + 2 * record * (self.edits + 1),
                targets: columns.max(merges),
                staged: growth,
                xml,
                ..Cost::default()
            },
        ) {
            return None;
        }
        self.book += growth + record;
        s.part += growth;
        if slot != 0 {
            self.widths += growth;
            s.widths += growth;
        }
        Some(slot)
    }

    pub(in crate::batch::dump) fn slots(&self) -> usize {
        self.budget.slots
    }

    // A run keeps two document endpoints plus the old and new images of
    // the affected parts. Linked extensions use one more shared edit.
    pub(in crate::batch::dump) fn group(
        &mut self,
        index: usize,
        mut cost: Cost,
        edits: usize,
    ) -> bool {
        let Some(s) = self.sheets.get_mut(index) else {
            return false;
        };
        let growth = cost.xml.bytes + cost.patch;
        cost.history = 2 * edits * (self.book + growth);
        cost.patch = 2 * edits * (s.part + growth + 2048);
        if !self.budget.take(&mut s.xml, cost) {
            return false;
        }
        self.book += growth;
        s.part += cost.xml.bytes;
        self.edits += edits;
        true
    }
}

#[cfg(test)]
#[test]
fn blocks_on_other_tabs_share_the_same_history() {
    use super::super::{BatchItem, ElementKind, FileFormat, Out};
    let mut out = Out::new(FileFormat::Xlsx);
    for i in 1..=3 {
        if i > 1 {
            out.add(
                "/",
                ElementKind::Sheet,
                Props::new().with(Key::wire("name"), format!("Tab{i}")),
            );
        }
        for first in [1, 201] {
            let mut block = BatchItem::new("import");
            block.path = Some(format!("/sheet[{i}]").into());
            block.kind = Some("cells".into());
            let mut fields = Props::new();
            for row in first..first + 200 {
                fields.push(Key::wire(format!("A{row}.value")), "x".repeat(30_000));
            }
            block.props = Some(fields);
            out.items.push(block);
        }
    }
    super::Sheets::default().finish(&mut out, 3, Default::default(), Default::default());
    let blocks = out
        .items
        .iter()
        .filter(|i| i.kind.as_deref() == Some("cells"))
        .count();
    assert!((2..6).contains(&blocks), "{blocks}");
    assert_eq!(
        out.warnings
            .iter()
            .filter(|w| w.message().contains("history limit"))
            .count(),
        1
    );
}

#[cfg(test)]
mod tests {
    use super::super::{BatchItem, Out};
    use super::*;
    use crate::{BatchMode, create};
    use litchi_core::FileFormat;

    fn item(
        path: String,
        key: &'static str,
        value: impl Into<crate::PropValue<'static>>,
    ) -> BatchItem<'static> {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::new().with(Key::wire(key), value));
        item
    }

    /// Below the real charge a dump would fail its replay, and far above
    /// it the dump would drop layout that fits.
    #[test]
    fn the_estimate_covers_the_replay_and_stays_near_it() {
        let limit = SemanticLimits::default().max_snapshot_bytes();
        let blank = create(FileFormat::Xlsx).unwrap();
        // Rows, every how many rows a height, text length, cells per row.
        for (rows, step, text, columns) in [
            (1200, 1, 0, 1),
            (1200, 5, 12, 2),
            (14, 2, 900, 20),
            (40, 3, 40, 12),
            (90, 40, 2000, 1),
            (90, 1000, 2000, 1),
            (20, 7, 30_000, 1),
            (900, 1000, 30, 1),
        ] {
            let mut items = vec![item("/sheet[1]".into(), "name", "Data")];
            for r in 1..=rows {
                if r % step == 0 {
                    let height = 17 + (r / step % 2) as i64;
                    items.push(item(format!("/sheet[1]/row[{r}]"), "height", height));
                }
                for c in 0..columns {
                    let path = format!("/sheet[1]/{}{r}", char::from(b'A' + c));
                    items.push(if text == 0 {
                        item(path, "value", r as i64)
                    } else {
                        item(path, "value", "<b&_x0001_".repeat(text / 10 + 1))
                    });
                }
            }
            let mut out = Out::new(FileFormat::Xlsx);
            out.items = items;
            let mut budget = Plan::new(&mut out, 1, &[]);
            let mut items = out.items;
            for (key, value) in [
                ("orientation", "landscape"),
                ("freeze", "B2"),
                ("merge", "Y1:Z1,Y2:Z2"),
                ("margin.left", "0.5"),
                ("printArea", "A1:C9"),
            ] {
                let next = item("/sheet[1]".into(), key, value);
                assert!(budget.admit(1, next.props.as_ref(), 0).is_some());
                items.push(next);
            }
            let estimate = limit - budget.budget.room;
            let replay = blank.batch(&items, BatchMode::Atomic).unwrap();
            let actual = replay.diagnostics().snapshot_bytes();
            assert!(
                actual <= estimate,
                "{rows}/{step}/{text}: {actual} > {estimate}"
            );
            assert!(
                2 * estimate < 5 * actual,
                "{rows}/{step}/{text}: {actual} << {estimate}"
            );
        }
    }

    #[test]
    fn notes_are_priced_with_their_drawings() {
        let limit = SemanticLimits::default().max_snapshot_bytes();
        let blank = create(FileFormat::Xlsx).unwrap();
        for text in [8, 3000] {
            let items = vec![item("/sheet[1]".into(), "name", "Data")];
            let mut out = Out::new(FileFormat::Xlsx);
            out.items = items;
            let mut budget = Plan::new(&mut out, 1, &[]);
            let mut items = out.items;
            for row in 1..=40 {
                let mut note = BatchItem::new("add");
                note.parent = Some("/sheet[1]".into());
                note.kind = Some("comment".into());
                let props = Props::new()
                    .with(Key::wire("ref"), format!("B{row}"))
                    .with(Key::wire("author"), "Ann")
                    .with(Key::wire("text"), "n".repeat(text));
                assert!(budget.admit(1, Some(&props), 0).is_some());
                note.props = Some(props);
                items.push(note);
            }
            let replay = blank.batch(&items, BatchMode::Atomic).unwrap();
            let actual = replay.diagnostics().snapshot_bytes();
            let estimate = limit - budget.budget.room;
            assert!(actual <= estimate, "{text}: {actual} > {estimate}");
            assert!(estimate < 3 * actual, "{text}: {actual} << {estimate}");
        }
    }
}

#[test]
#[cfg(test)]
fn short_tabs_do_not_break_the_scalar_run_at_the_history_limit() {
    use super::super::{ElementKind, FileFormat, Out};
    for count in [350, 500] {
        let mut out = Out::new(FileFormat::Xlsx);
        for tab in 1..=count {
            let props = Props::new().with(Key::wire("name"), format!("Sheet{tab}"));
            if tab == 1 {
                out.set("/sheet[1]", props);
            } else {
                out.add("/", ElementKind::Sheet, props);
            }
            out.set(
                &format!("/sheet[{tab}]/A1"),
                Props::new().with(Key::wire("value"), 1),
            );
        }
        super::Sheets::default().finish(&mut out, count, Default::default(), Default::default());
        let kept = out.items.len() / 2;
        assert!(kept >= 350);
        assert_eq!(out.warnings.is_empty(), count == 350);
        assert_eq!(out.items[kept - 1].kind.as_deref(), Some("sheet"));
        assert_eq!(out.items[kept].path.as_deref(), Some("/sheet[1]/A1"));
    }
}

#[cfg(test)]
#[test]
fn plain_string_sizing_agrees_with_the_native_encoder() {
    for suffix in ["", "&", "<", ">", "'", "\"", "_x000D_", "\r", "\u{7}", "ä"] {
        let mut text = "x".repeat(256);
        text.push_str(suffix);
        assert_eq!(text_size(&text), Patch::inline_string_xml_len(&text));
    }
}
