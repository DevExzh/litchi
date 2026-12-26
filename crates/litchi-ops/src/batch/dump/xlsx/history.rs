//! Estimate replay in command order. Each edit keeps its two workbook
//! endpoints and the patch images of the parts that changed.
use super::super::budget::{Budget, Cost, Xml};
use super::{Key, Props};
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

pub(in crate::batch::dump) fn payload(props: &Props<'_>) -> usize {
    props
        .iter()
        .filter_map(|(_, v)| v.as_text())
        .map(Patch::inline_string_xml_len)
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
        let mut run = 0;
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
            let kind = if row {
                1
            } else if cell {
                2
            } else {
                0
            };
            let s = &mut b.sheets[tab];
            let start = run != kind || kind == 0;
            let cost = Cost {
                history: size + if start { 2 * b.book } else { 0 },
                patch: size + n * size_of::<Change>() + if start { 2 * s.part + 2048 } else { 0 },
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
            run = kind;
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
            let growth = 128 + payload(props);
            let copies = if index == 0 { 4 * (self.edits + 1) } else { 4 };
            (0, growth, 2 * (self.book + s.part) + 4096 + copies * growth)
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
