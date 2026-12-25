//! Tables of the RTF target.

use super::super::decoration::{MAX_BORDER_WIDTH, Pattern, border_control, pattern};
use super::{Writer, background, io_error};
use crate::error::Result;
use crate::report::{Category, Location, Reason};
use crate::word::model::*;
use crate::word::table_format::{self, Edges};
use std::collections::BTreeSet;
use std::io::Write;

impl Writer<'_, '_, '_> {
    /// Writes a border after the control that selects its side.
    pub(super) fn border(&mut self, category: Category, border: Border) -> Result<()> {
        put!(self, "\\{}", border_control(border.style));
        if border.style == BorderStyle::None {
            return Ok(());
        }
        let width = i32::from(border.width) * 20 / 8;
        if width > MAX_BORDER_WIDTH {
            self.lost.note(category, "border width");
        }
        put!(self, "\\brdrw{}", width.min(MAX_BORDER_WIDTH));
        if border.space > 0 {
            put!(self, "\\brsp{}", u16::from(border.space) * 20);
        }
        if border.shadow {
            self.raw("\\brdrsh")?;
        }
        if let Some(color) = border.color {
            put!(self, "\\brdrcf{}", self.res.color_id(color));
        }
        Ok(())
    }

    fn row_properties(&mut self, table: &TableProps, row: &RowProps) -> Result<()> {
        self.raw("\\trowd")?;
        if let Some(i) = table.style {
            put!(self, "\\ts{}", i + 1);
        }
        if let Some(left) = table.indent {
            put!(self, "\\trleft{left}");
        }
        if let Some(v) = table.alignment {
            self.raw(match v {
                TableAlignment::Left => "\\trql",
                TableAlignment::Right => "\\trqr",
                TableAlignment::Center => "\\trqc",
            })?;
        }
        if let Some(v) = table.width {
            let (unit, w) = match v {
                Width::Auto => (1, 0),
                Width::Twips(v) => (3, v),
                Width::Percent(v) => (2, v),
            };
            put!(self, "\\trftsWidth{unit}\\trwWidth{w}");
        }
        if !table.fixed_layout {
            self.raw("\\trautofit1")?;
        }
        if table.bidi_visual {
            self.raw("\\taprtl")?;
        }
        for (side, border) in [
            ("t", table.borders.top),
            ("l", table.borders.left),
            ("b", table.borders.bottom),
            ("r", table.borders.right),
            ("h", table.borders.inside_horizontal),
            ("v", table.borders.inside_vertical),
        ] {
            if let Some(border) = border {
                put!(self, "\\trbrdr{side}");
                self.border(Category::Tables, border)?;
            }
        }
        for (side, margin) in [
            ("l", table.cell_margins.left),
            ("t", table.cell_margins.top),
            ("b", table.cell_margins.bottom),
            ("r", table.cell_margins.right),
        ] {
            if let Some(margin) = margin {
                put!(self, "\\trpadd{side}{}\\trpaddf{side}3", margin.max(0));
            }
        }
        if let Some(spacing) = table.cell_spacing.filter(|spacing| *spacing > 0) {
            for side in ["l", "t", "b", "r"] {
                put!(self, "\\trspd{side}{spacing}\\trspdf{side}3");
            }
        }
        if row.header {
            self.raw("\\trhdr")?;
        }
        if row.cant_split {
            self.raw("\\trkeep")?;
        }
        if let Some(h) = row.height {
            let h = match h {
                RowHeight::AtLeast(v) => i32::from(v),
                RowHeight::Exact(v) => -i32::from(v),
            };
            put!(self, "\\trrh{h}");
        }
        Ok(())
    }

    /// The properties of a cell that do not depend on its grid column.
    fn cell_properties(&mut self, own: &CellMargins, cell: &CellProps) -> Result<()> {
        if cell.fit_text {
            self.raw("\\clFitText")?;
        }
        if cell.no_wrap {
            self.raw("\\clNoWrap")?;
        }
        if let Some(flow) = cell.text_direction {
            if flow == CellTextDirection::TopToBottomLeftToRightRotated {
                self.lost.note(Category::Tables, "cell text direction");
            }
            self.raw(match flow {
                CellTextDirection::LeftToRightTopToBottom => "\\cltxlrtb",
                CellTextDirection::TopToBottomRightToLeft => "\\cltxtbrl",
                CellTextDirection::BottomToTopLeftToRight => "\\cltxbtlr",
                CellTextDirection::LeftToRightTopToBottomRotated => "\\cltxlrtbv",
                CellTextDirection::TopToBottomRightToLeftRotated => "\\cltxtbrlv",
                CellTextDirection::TopToBottomLeftToRightRotated => "\\cltxbtlr",
            })?;
        }
        // Word exchanges the left and top controls of a cell's own margins,
        // so readers take `clpadl` as the top margin.
        for (side, margin) in [
            ("t", own.left),
            ("l", own.top),
            ("b", own.bottom),
            ("r", own.right),
        ] {
            if let Some(margin) = margin {
                put!(self, "\\clpad{side}{}\\clpadf{side}3", margin.max(0));
            }
        }
        if let Some(v) = cell.vertical_align {
            self.raw(match v {
                CellVerticalAlign::Top => "\\clvertalt",
                CellVerticalAlign::Center => "\\clvertalc",
                CellVerticalAlign::Bottom => "\\clvertalb",
            })?;
        }
        for (side, border) in [
            ("t", cell.borders.top),
            ("l", cell.borders.left),
            ("b", cell.borders.bottom),
            ("r", cell.borders.right),
        ] {
            if let Some(border) = border {
                put!(self, "\\clbrdr{side}");
                self.border(Category::Tables, border)?;
            }
        }
        let Some(shading) = cell.shading else {
            return Ok(());
        };
        match pattern(shading.pattern) {
            Pattern::Clear => {
                if let Some(color) = background(shading) {
                    put!(self, "\\clcbpat{}", self.res.color_id(color));
                }
            },
            lines => {
                if let Some(color) = shading.color {
                    put!(self, "\\clcfpat{}", self.res.color_id(color));
                }
                if let Some(color) = shading.fill {
                    put!(self, "\\clcbpat{}", self.res.color_id(color));
                }
                match lines {
                    Pattern::Amount(amount) => put!(self, "\\clshdng{amount}"),
                    // The cell control shortens this one name.
                    Pattern::Lines("dkhoriz") => self.raw("\\clbgdkhor")?,
                    Pattern::Lines(name) => put!(self, "\\clbg{name}"),
                    Pattern::Clear => {},
                }
            },
        }
        Ok(())
    }

    pub(super) fn table(&mut self, t: &Table) -> Result<()> {
        let table = table_format::effective(self.doc, &t.props);
        let mut vertical = BTreeSet::new();
        for (index, row) in t.rows.iter().enumerate() {
            let mut next_vertical = BTreeSet::new();
            self.row_properties(&table, &row.props)?;
            let mut right = table.indent.unwrap_or(0);
            let mut col = 0usize;
            for (position, c) in row.cells.iter().enumerate() {
                let mut props = table_format::cell(&table, &c.props);
                props.borders = table_format::cell_borders(
                    &table,
                    &c.props,
                    Edges {
                        top: index == 0,
                        left: position == 0,
                        bottom: index + 1 == t.rows.len(),
                        right: position + 1 == row.cells.len(),
                    },
                );
                let span = usize::from(props.grid_span.max(1));
                for i in 0..span {
                    if span > 1 {
                        self.raw(if i == 0 { "\\clmgf" } else { "\\clmrg" })?;
                    }
                    let left = right;
                    let width = t
                        .grid
                        .get(col)
                        .copied()
                        .filter(|v| *v > 0)
                        .unwrap_or(props.width.unwrap_or(1440) / span as i32);
                    right = right.saturating_add(width.max(1));
                    if let Some(m) = props.vertical_merge {
                        let span = (left, right);
                        if m == VerticalMerge::Restart || vertical.contains(&span) {
                            self.raw(if m == VerticalMerge::Restart {
                                "\\clvmgf"
                            } else {
                                "\\clvmrg"
                            })?;
                            next_vertical.insert(span);
                        } else {
                            self.rec.degraded(
                                Category::Merges,
                                Location::Document,
                                Reason::NotRepresentable,
                            )?;
                        }
                    }
                    self.cell_properties(&c.props.margins, &props)?;
                    col += 1;
                    put!(self, "\\cellx{right}");
                }
            }
            self.raw(" ")?;
            for c in &row.cells {
                self.blocks(&c.blocks, true)?;
                self.raw("\\cell ")?;
                for _ in 1..c.props.grid_span {
                    self.raw("\\pard\\intbl\\cell ")?;
                }
            }
            self.raw("\\row ")?;
            vertical = next_vertical;
        }
        // Leave the last cell before a section break or an ordinary paragraph.
        self.raw("\\pard ")
    }
}
