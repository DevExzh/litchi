//! Keep XLSB formatting from splitting a batch of consecutive scalar writes.

use super::{BatchItem, Code, Error, Out, Props};
use crate::format::workbook::Label;
use crate::transaction::SemanticLimits;
use std::cmp::Reverse;
use std::collections::{BTreeSet, HashMap};

// Leave room for value commands even for a checkerboard of isolated locks.
const MAX_RANGES: usize = 64;
type Address = (u32, u32);

/// The colors and typefaces of a new workbook's theme, in the order of
/// [`crate::format::workbook::settings::THEME_PROPS`]. An empty typeface is
/// not reported.
pub(super) static THEME: [&str; 16] = [
    "#4472C4",
    "#ED7D31",
    "#A5A5A5",
    "#FFC000",
    "#5B9BD5",
    "#70AD47",
    "#0563C1",
    "#954F72",
    "#000000",
    "#44546A",
    "#FFFFFF",
    "#E7E6E6",
    "Calibri Light",
    "",
    "Calibri",
    "",
];

#[derive(Default)]
pub(super) struct Formulas {
    pub(super) has_names: bool,
    warned: Option<usize>,
}

/// A fresh XLSB cell edit has no names, sheet links or structured tables.
/// Test only candidate formulas so a literal such as "Done!" still round trips.
pub(super) fn replayable(out: &mut Out, sheet: usize, formula: &str) -> bool {
    if (!out.xlsb_formulas.has_names && !formula.contains(['!', '[']))
        || litchi_xlsb::package::formula::text::Compiler::compile(formula).is_ok()
    {
        return true;
    }
    if out.xlsb_formulas.warned != Some(sheet) {
        out.xlsb_formulas.warned = Some(sheet);
        out.warnings.push(Error::new(Code::UnsupportedProperty, format!(
            "dump skipped XLSB formulas on /sheet[{sheet}] that cannot be replayed independently, keeping available cached values"
        )).with_property_wire("formula"));
    }
    false
}

/// Where one cell of a mixed format goes if the format loses its range slot.
enum Slot {
    /// The item that writes the cell's value.
    Item(usize),
    /// The cell has no value, so its format becomes an item of its own.
    Cell(Address),
}

struct Range {
    sheet: usize,
    first: Address,
    last: Address,
    props: Props<'static>,
    // The cells of a mixed format. Empty for a format that can be omitted.
    inline: Vec<Slot>,
}

impl Range {
    fn position(&self) -> (usize, u32, u32) {
        (self.sheet, self.first.1, self.first.0)
    }

    fn priority(&self) -> (Reverse<u32>, (usize, u32, u32)) {
        let cells = (self.last.0 - self.first.0 + 1) * (self.last.1 - self.first.1 + 1);
        (Reverse(cells), self.position())
    }
}

#[derive(Default)]
pub(super) struct Styles {
    pub(super) omitted_default_lock: bool,
    pub(super) omitted_number_format: bool,
    omitted_styles: BTreeSet<usize>,
    active: HashMap<u32, Range>,
    row: Option<Range>,
    ranges: Vec<Range>,
    // Cells without a value whose mixed format lost its range slot.
    cells: Vec<Range>,
}

impl Styles {
    /// Moves `props` of a cell into a range when they would split the values.
    /// `has_value` says that the cell's value becomes the next item.
    pub(super) fn defer(
        &mut self,
        sheet: usize,
        at: Address,
        has_value: bool,
        props: &mut Props<'static>,
        items: &mut [BatchItem<'static>],
    ) {
        let extra = |key: &str| {
            matches!(
                key,
                "protection.locked"
                    | "fillPattern"
                    | "fillBg"
                    | "superscript"
                    | "subscript"
                    | "border.diagonal"
                    | "border.diagonal.color"
                    | "border.diagonalDown"
                    | "border.diagonalUp"
            )
        };
        if !props.iter().any(|(key, _)| extra(key.as_str())) {
            return;
        }
        let slot = if has_value {
            Slot::Item(items.len())
        } else {
            Slot::Cell(at)
        };
        if let Some(row) = &mut self.row
            && row.last.1 == at.1
            && row.last.0 + 1 == at.0
            && row.props == *props
        {
            row.last = at;
            if !row.inline.is_empty() {
                row.inline.push(slot);
            }
            *props = Props::new();
            return;
        }
        self.finish_row(items);
        // A patterned foreground belongs to the pattern, not a solid fill.
        let patterned = props.get(crate::Key::wire("fillPattern")).is_some();
        let mixed = props
            .iter()
            .any(|(key, _)| !(extra(key.as_str()) || patterned && key.as_str() == "fill"));
        self.row = Some(Range {
            sheet,
            first: at,
            last: at,
            props: std::mem::take(props),
            inline: if mixed { vec![slot] } else { Vec::new() },
        });
    }

    fn finish_row(&mut self, items: &mut [BatchItem<'static>]) {
        let Some(row) = self.row.take() else { return };
        let width = (row.last.0 - row.first.0 + 1) as usize;
        let max_rows = SemanticLimits::default().max_expanded_targets() / width;
        // Only the last rectangle starting at this column can still grow.
        if let Some(range) = self.active.get_mut(&row.first.0)
            && range.last.0 == row.last.0
            && range.last.1 + 1 == row.first.1
            && (row.last.1 - range.first.1 + 1) as usize <= max_rows
            && range.props == row.props
        {
            range.last = row.last;
            range.inline.extend(row.inline);
        } else if let Some(finished) = self.active.insert(row.first.0, row) {
            self.retain_largest(finished, items);
        }
    }

    fn retain_largest(&mut self, range: Range, items: &mut [BatchItem<'static>]) {
        let at = self
            .ranges
            .partition_point(|other| other.priority() < range.priority());
        self.ranges.insert(at, range);
        if self.ranges.len() > MAX_RANGES
            && let Some(dropped) = self.ranges.pop()
        {
            if dropped.inline.is_empty() {
                self.omitted_styles.insert(dropped.sheet);
            }
            for slot in dropped.inline {
                let mut props = dropped.props.clone();
                match slot {
                    Slot::Item(index) => {
                        props.extend(items[index].props.take().into_iter().flatten());
                        items[index].props = Some(props);
                    },
                    Slot::Cell(at) => self.cells.push(Range {
                        sheet: dropped.sheet,
                        first: at,
                        last: at,
                        props,
                        inline: Vec::new(),
                    }),
                }
            }
        }
    }

    pub(super) fn end_sheet(
        &mut self,
        sheet: usize,
        items: &mut [BatchItem<'static>],
        warnings: &mut Vec<Error>,
    ) {
        self.finish_row(items);
        for range in std::mem::take(&mut self.active).into_values() {
            self.retain_largest(range, items);
        }
        if std::mem::take(&mut self.omitted_number_format) {
            warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!("dump skipped invalid XLSB number formats on /sheet[{sheet}]"),
                )
                .with_property_wire("numberformat"),
            );
        }
        if std::mem::take(&mut self.omitted_default_lock) {
            let message = format!(
                "dump skipped the default cell lock on /sheet[{sheet}]. These cells replay unlocked"
            );
            warnings.push(
                Error::new(Code::UnsupportedProperty, message)
                    .with_property_wire("protection.locked"),
            );
        }
    }

    pub(super) fn emit(mut self, out: &mut Out) {
        for sheet in self.omitted_styles {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!("dump skipped fragmented XLSB cell formatting on /sheet[{sheet}]"),
            ));
        }
        let available = SemanticLimits::default()
            .max_operations()
            .saturating_sub(out.items.len());
        self.ranges.append(&mut self.cells);
        if self.ranges.len() > available {
            self.ranges.truncate(available);
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                "dump skipped XLSB cell formatting at the batch item limit",
            ));
        }
        self.ranges.sort_unstable_by_key(Range::position);
        for range in self.ranges {
            let address = Label::range(range.first, range.last);
            out.set(
                &format!("/sheet[{}]/{}", range.sheet, address.as_str()),
                range.props,
            );
        }
    }
}
