//! Tables of the RTF target.

use super::super::decoration::{MAX_BORDER_WIDTH, Pattern, border_control, pattern};
use super::formatting::MAX_TWIPS;
use super::{Writer, background};
use crate::error::Result;
use crate::report::{Category, Location, Reason};
use crate::word::model::*;
use crate::word::table_format::{self, Edges};
use std::collections::BTreeSet;

impl Writer<'_, '_, '_> {
    /// Writes a border after the control that selects its side.
    pub(super) fn border(&mut self, category: Category, width_name: &'static str, border: Border) {
        self.put("\\");
        self.put(border_control(border.style));
        if border.style == BorderStyle::None {
            return;
        }
        let width = i32::from(border.width) * 20 / 8;
        if width > MAX_BORDER_WIDTH {
            self.lost.note(category, width_name);
        }
        self.number("\\brdrw", width.min(MAX_BORDER_WIDTH));
        if border.space > 0 {
            self.number("\\brsp", u16::from(border.space) * 20);
        }
        if border.shadow {
            self.put("\\brdrsh");
        }
        if let Some(color) = border.color {
            self.number("\\brdrcf", self.res.color_id(color));
        }
    }

    /// Writes the distances at the left, top, bottom and right, each followed
    /// by the control `unit` of the same side for twips.
    #[inline(never)]
    fn edges(
        &mut self,
        controls: [&str; 4],
        unit: &str,
        distances: &CellMargins,
        name: &'static str,
    ) {
        let values = [
            distances.left,
            distances.top,
            distances.bottom,
            distances.right,
        ];
        for (control, value) in controls.into_iter().zip(values) {
            if let Some(value) = value.map(|value| value.max(0))
                && self
                    .lost
                    .holds(Category::Tables, name, value, 0..=MAX_TWIPS)
            {
                self.number(control, value);
                self.put(unit);
                self.put(&control[control.len() - 1..]);
                self.put("3");
            }
        }
    }

    /// Writes each border there is after the control of its side.
    #[inline(never)]
    pub(super) fn borders(
        &mut self,
        category: Category,
        width_name: &'static str,
        sides: &[(&str, Option<Border>)],
    ) {
        for &(side, border) in sides {
            if let Some(border) = border {
                self.put(side);
                self.border(category, width_name, border);
            }
        }
    }

    fn row_properties(&mut self, table: &TableProps, row: &RowProps) {
        self.put("\\trowd");
        // Word takes the direction of a table from its rows.
        if table.bidi_visual {
            self.put("\\rtlrow");
        }
        if let Some(i) = table.style {
            self.number("\\ts", i + 1);
        }
        self.put_numbers(
            Category::Tables,
            -MAX_TWIPS..=MAX_TWIPS,
            &[("\\trleft", table.indent, "table indent")],
        );
        if let Some(v) = table.alignment {
            self.put(match v {
                TableAlignment::Left => "\\trql",
                TableAlignment::Right => "\\trqr",
                TableAlignment::Center => "\\trqc",
            });
        }
        if let Some(v) = table.width {
            let (unit, w) = match v {
                Width::Auto => (1, 0),
                Width::Twips(v) => (3, v),
                Width::Percent(v) => (2, v),
            };
            self.number("\\trftsWidth", unit);
            self.number("\\trwWidth", w);
        }
        if !table.fixed_layout {
            self.put("\\trautofit1");
        }
        if table.bidi_visual {
            self.put("\\taprtl");
        }
        self.borders(
            Category::Tables,
            "table border width",
            &[
                ("\\trbrdrt", table.borders.top),
                ("\\trbrdrl", table.borders.left),
                ("\\trbrdrb", table.borders.bottom),
                ("\\trbrdrr", table.borders.right),
                ("\\trbrdrh", table.borders.inside_horizontal),
                ("\\trbrdrv", table.borders.inside_vertical),
            ],
        );
        self.edges(
            ["\\trpaddl", "\\trpaddt", "\\trpaddb", "\\trpaddr"],
            "\\trpaddf",
            &table.cell_margins,
            "cell margins",
        );
        let spacing = table.cell_spacing.filter(|spacing| *spacing > 0);
        self.edges(
            ["\\trspdl", "\\trspdt", "\\trspdb", "\\trspdr"],
            "\\trspdf",
            &CellMargins {
                top: spacing,
                left: spacing,
                bottom: spacing,
                right: spacing,
            },
            "table cell spacing",
        );
        if row.header {
            self.put("\\trhdr");
        }
        if row.cant_split {
            self.put("\\trkeep");
        }
        if let Some(h) = row.height {
            let h = match h {
                RowHeight::AtLeast(v) => i32::from(v),
                RowHeight::Exact(v) => -i32::from(v),
            };
            self.put_numbers(
                Category::Tables,
                -MAX_TWIPS..=MAX_TWIPS,
                &[("\\trrh", Some(h), "row height")],
            );
        }
    }

    /// The properties of a cell that do not depend on its grid column.
    fn cell_properties(&mut self, own: &CellMargins, cell: &CellProps) {
        if cell.fit_text {
            self.put("\\clFitText");
        }
        if cell.no_wrap {
            self.put("\\clNoWrap");
        }
        if let Some(flow) = cell.text_direction {
            if flow == CellTextDirection::TopToBottomLeftToRightRotated {
                self.lost.note(Category::Tables, "cell text direction");
            }
            self.put(match flow {
                CellTextDirection::LeftToRightTopToBottom => "\\cltxlrtb",
                CellTextDirection::TopToBottomRightToLeft => "\\cltxtbrl",
                CellTextDirection::BottomToTopLeftToRight => "\\cltxbtlr",
                CellTextDirection::LeftToRightTopToBottomRotated => "\\cltxlrtbv",
                CellTextDirection::TopToBottomRightToLeftRotated => "\\cltxtbrlv",
                CellTextDirection::TopToBottomLeftToRightRotated => "\\cltxbtlr",
            });
        }
        // Word exchanges the left and top controls of a cell's own margins,
        // so readers take `clpadl` as the top margin.
        self.edges(
            ["\\clpadt", "\\clpadl", "\\clpadb", "\\clpadr"],
            "\\clpadf",
            own,
            "cell margins",
        );
        if let Some(v) = cell.vertical_align {
            self.put(match v {
                CellVerticalAlign::Top => "\\clvertalt",
                CellVerticalAlign::Center => "\\clvertalc",
                CellVerticalAlign::Bottom => "\\clvertalb",
            });
        }
        self.borders(
            Category::Tables,
            "table border width",
            &[
                ("\\clbrdrt", cell.borders.top),
                ("\\clbrdrl", cell.borders.left),
                ("\\clbrdrb", cell.borders.bottom),
                ("\\clbrdrr", cell.borders.right),
            ],
        );
        let Some(shading) = cell.shading else {
            return;
        };
        // A cell without a background needs no control.
        if pattern(shading.pattern) == Pattern::Clear && background(shading).is_none() {
            return;
        }
        let controls = ["\\clcbpat", "\\clcfpat", "\\clshdng", "\\clbg"];
        self.shading(Category::Tables, "cell shading", controls, shading)
    }

    pub(super) fn table(&mut self, t: &Table) -> Result<()> {
        let table = table_format::effective(self.doc, &t.props);
        let mut vertical = BTreeSet::new();
        for (index, row) in t.rows.iter().enumerate() {
            let mut next_vertical = BTreeSet::new();
            self.row_properties(&table, &row.props);
            self.flush()?;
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
                        self.put(if i == 0 { "\\clmgf" } else { "\\clmrg" });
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
                            self.put(if m == VerticalMerge::Restart {
                                "\\clvmgf"
                            } else {
                                "\\clvmrg"
                            });
                            next_vertical.insert(span);
                        } else {
                            self.rec.degraded(
                                Category::Merges,
                                Location::Document,
                                Reason::NotRepresentable,
                            )?;
                        }
                    }
                    self.cell_properties(&c.props.margins, &props);
                    col += 1;
                    self.number("\\cellx", right);
                    self.flush()?;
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
