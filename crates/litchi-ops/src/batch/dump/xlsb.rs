//! Keep XLSB formatting from splitting a batch of consecutive scalar writes.

use super::{Code, Error, Out, Props};
use crate::format::workbook::Label;
use crate::transaction::SemanticLimits;

// Each independent range edit retains another workbook snapshot. Keep a
// bounded number even for a checkerboard of isolated locked cells.
const MAX_RANGES: usize = 64;
type Address = (u32, u32);

struct Range {
    sheet: usize,
    first: Address,
    last: Address,
    props: Props<'static>,
}

#[derive(Default)]
pub(super) struct Styles {
    pub(super) omitted_default_lock: bool,
    omitted_styles: bool,
    row: Option<Range>,
    ranges: Vec<Range>,
}

impl Styles {
    pub(super) fn defer(&mut self, sheet: usize, at: Address, props: &mut Props<'static>) {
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
        if let Some(row) = &mut self.row
            && row.last.1 == at.1
            && row.last.0 + 1 == at.0
            && row.props == *props
        {
            row.last = at;
            *props = Props::new();
            return;
        }
        self.finish_row();
        if self.ranges.len() == MAX_RANGES {
            // Keep the existing command for an already formatted cell.
            // A patterned foreground belongs to the pattern, not a solid fill.
            let patterned = props.get(crate::Key::wire("fillPattern")).is_some();
            if props
                .iter()
                .all(|(key, _)| extra(key.as_str()) || (patterned && key.as_str() == "fill"))
            {
                *props = Props::new();
                self.omitted_styles = true;
            }
            return;
        }
        self.row = Some(Range {
            sheet,
            first: at,
            last: at,
            props: std::mem::take(props),
        });
    }

    fn finish_row(&mut self) {
        let Some(row) = self.row.take() else { return };
        let width = (row.last.0 - row.first.0 + 1) as usize;
        let max_rows = SemanticLimits::default().max_expanded_targets() / width;
        if let Some(range) = self.ranges.iter_mut().rev().find(|range| {
            range.sheet == row.sheet
                && range.first.0 == row.first.0
                && range.last.0 == row.last.0
                && range.last.1 + 1 == row.first.1
                && (row.last.1 - range.first.1 + 1) as usize <= max_rows
                && range.props == row.props
        }) {
            range.last = row.last;
            return;
        }
        self.ranges.push(row);
    }

    pub(super) fn end_sheet(&mut self, sheet: usize, warnings: &mut Vec<Error>) {
        self.finish_row();
        if std::mem::take(&mut self.omitted_default_lock) {
            let message = format!(
                "dump skipped the default cell lock on /sheet[{sheet}]. These cells replay unlocked"
            );
            warnings.push(
                Error::new(Code::UnsupportedProperty, message)
                    .with_property_wire("protection.locked"),
            );
        }
        if std::mem::take(&mut self.omitted_styles) {
            warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!("dump skipped fragmented XLSB cell formatting on /sheet[{sheet}]"),
            ));
        }
    }

    pub(super) fn emit(self, out: &mut Out) {
        let limit = SemanticLimits::default().max_operations();
        for range in self.ranges {
            if out.items.len() == limit {
                out.warnings.push(Error::new(
                    Code::UnsupportedProperty,
                    "dump skipped XLSB cell formatting at the batch item limit",
                ));
                break;
            }
            let address = Label::range(range.first, range.last);
            out.set(
                &format!("/sheet[{}]/{}", range.sheet, address.as_str()),
                range.props,
            );
        }
    }
}
