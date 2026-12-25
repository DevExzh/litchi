//! Tables of the RTF target.

use super::{Writer, background, io_error};
use crate::error::Result;
use crate::report::{Category, Location, Reason};
use crate::word::model::*;
use std::collections::BTreeSet;
use std::io::Write;

impl Writer<'_, '_, '_> {
    pub(super) fn table(&mut self, t: &Table) -> Result<()> {
        let mut vertical = BTreeSet::new();
        for row in &t.rows {
            let mut next_vertical = BTreeSet::new();
            self.raw("\\trowd")?;
            if let Some(i) = t.props.style {
                put!(self, "\\ts{}", i + 1);
            }
            if let Some(left) = t.props.indent {
                put!(self, "\\trleft{left}");
            }
            if let Some(v) = t.props.alignment {
                self.raw(match v {
                    TableAlignment::Left => "\\trql",
                    TableAlignment::Right => "\\trqr",
                    TableAlignment::Center => "\\trqc",
                })?;
            }
            if let Some(v) = t.props.width {
                let (unit, w) = match v {
                    Width::Auto => (1, 0),
                    Width::Twips(v) => (3, v),
                    Width::Percent(v) => (2, v),
                };
                put!(self, "\\trftsWidth{unit}\\trwWidth{w}");
            }
            if t.props.bidi_visual {
                self.raw("\\taprtl")?;
            }
            if !t.props.borders.is_empty()
                || !t.props.cell_margins.is_empty()
                || t.props.shading.is_some()
                || t.props.cell_spacing.is_some()
            {
                self.loss(Category::Tables)?;
            }
            if row.props.header {
                self.raw("\\trhdr")?;
            }
            if row.props.cant_split {
                self.raw("\\trkeep")?;
            }
            if let Some(h) = row.props.height {
                let h = match h {
                    RowHeight::AtLeast(v) => i32::from(v),
                    RowHeight::Exact(v) => -i32::from(v),
                };
                put!(self, "\\trrh{h}");
            }
            let mut right = t.props.indent.unwrap_or(0);
            let mut col = 0usize;
            for c in &row.cells {
                if c.props.fit_text {
                    self.raw("\\clFitText")?;
                }
                if c.props.no_wrap {
                    self.raw("\\clNoWrap")?;
                }
                if !c.props.margins.is_empty()
                    || c.props.text_direction.is_some()
                    || c.props
                        .shading
                        .is_some_and(|s| s.pattern != ShadingPattern(0) || s.color.is_some())
                {
                    self.loss(Category::Tables)?;
                }
                let span = usize::from(c.props.grid_span.max(1));
                for i in 0..span {
                    if span > 1 {
                        self.raw(if i == 0 { "\\clmgf" } else { "\\clmrg" })?;
                    }
                    if let Some(v) = c.props.vertical_align {
                        self.raw(match v {
                            CellVerticalAlign::Top => "\\clvertalt",
                            CellVerticalAlign::Center => "\\clvertalc",
                            CellVerticalAlign::Bottom => "\\clvertalb",
                        })?;
                    }
                    for (key, b) in [
                        ("t", c.props.borders.top),
                        ("l", c.props.borders.left),
                        ("b", c.props.borders.bottom),
                        ("r", c.props.borders.right),
                    ] {
                        if let Some(b) = b {
                            let style = match b.style {
                                BorderStyle::Single => "brdrs",
                                BorderStyle::Double => "brdrdb",
                                BorderStyle::Dashed => "brdrdash",
                                BorderStyle::Dotted => "brdrdot",
                                BorderStyle::None => "brdrnil",
                                _ => {
                                    self.loss(Category::Tables)?;
                                    "brdrs"
                                },
                            };
                            let width = i32::from(b.width) * 20 / 8;
                            if width > 75 {
                                self.loss(Category::Tables)?;
                            }
                            put!(self, "\\clbrdr{key}\\{style}\\brdrw{}", width.min(75));
                            if let Some(color) = b.color {
                                put!(self, "\\brdrcf{}", self.res.color_id(color));
                            }
                        }
                    }
                    if let Some(color) = c.props.shading.and_then(background) {
                        put!(self, "\\clcbpat{}", self.res.color_id(color));
                    }
                    let width = t
                        .grid
                        .get(col)
                        .copied()
                        .filter(|v| *v > 0)
                        .unwrap_or(c.props.width.unwrap_or(1440) / span as i32);
                    let left = if col == 0 { 0 } else { right };
                    right = right.saturating_add(width.max(1));
                    if let Some(m) = c.props.vertical_merge {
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
