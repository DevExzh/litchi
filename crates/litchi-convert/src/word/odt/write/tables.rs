//! ODF table grids and rectangular merges.

use super::sections::Transition;
use super::*;
use crate::shared::odf::units::twips_to_cm;

fn span(cell: &Cell) -> usize {
    usize::from(cell.props.grid_span.max(1))
}

/// Count continuation cells by their grid position and width, in one reverse
/// pass. An interrupted or differently sized continuation starts a normal cell.
fn vertical_spans(table: &Table) -> HashMap<(usize, usize), usize> {
    let mut next = HashMap::new();
    let mut spans = HashMap::new();
    for (r, row) in table.rows.iter().enumerate().rev() {
        let mut above = HashMap::new();
        let mut column = 0;
        for cell in &row.cells {
            let width = span(cell);
            let key = (column, width);
            match cell.props.vertical_merge {
                Some(VerticalMerge::Continue) => {
                    above.insert(key, next.get(&key).copied().unwrap_or(0) + 1);
                },
                Some(VerticalMerge::Restart) => {
                    if let Some(count) = next.get(&key) {
                        spans.insert((r, column), count + 1);
                    }
                },
                None => {},
            }
            column += width;
        }
        next = above;
    }
    spans
}

fn covered(out: &mut String, count: usize) {
    match count {
        0 => {},
        1 => out.push_str("<table:covered-table-cell/>"),
        n => {
            let _ = write!(
                out,
                "<table:covered-table-cell table:number-columns-repeated=\"{n}\"/>"
            );
        },
    }
}

fn empty_columns(out: &mut String, count: usize) {
    if count > 0 {
        let _ = write!(
            out,
            "<table:table-column table:number-columns-repeated=\"{count}\"/>"
        );
    }
}

impl Writer<'_, '_, '_> {
    pub(super) fn table_properties(
        &mut self,
        p: &TableProps,
        mut a: String,
        loc: Location,
    ) -> Result<String> {
        match p.width {
            Some(Width::Twips(v)) if v > 0 => attr(&mut a, "style:width", &twips_to_cm(v.into())),
            Some(Width::Percent(v)) if v > 0 => attr(
                &mut a,
                "style:rel-width",
                &format!("{}%", f64::from(v) / 50.0),
            ),
            _ => {},
        }
        attr(
            &mut a,
            "table:align",
            match p.alignment {
                Some(TableAlignment::Center) => "center",
                Some(TableAlignment::Right) => "right",
                _ if p.indent.unwrap_or(0) != 0 => "left",
                _ if matches!(p.width, None | Some(Width::Auto)) && !p.fixed_layout => "margins",
                _ => "left",
            },
        );
        if let Some(v) = p.indent {
            attr(&mut a, "fo:margin-left", &twips_to_cm(v.into()));
        }
        if p.bidi_visual {
            attr(&mut a, "style:writing-mode", "rl-tb");
        }
        if let Some(s) = p.shading {
            self.shading(&mut a, s, loc, Category::Tables)?;
        }
        attr(
            &mut a,
            "table:border-model",
            if p.cell_spacing.unwrap_or(0) > 0 {
                "separating"
            } else {
                "collapsing"
            },
        );
        if p.cell_spacing.unwrap_or(0) > 0 {
            self.loss(Category::Tables, loc)?;
        }
        Ok(element("style:table-properties", &a, ""))
    }

    pub(super) fn table(
        &mut self,
        t: &Table,
        story: Story,
        transition: &Transition<'_>,
        out: &mut String,
    ) -> Result<()> {
        let index = self.table_id;
        self.table_id += 1;
        let loc = Location::Table { index };
        let (a, p) = transition.attrs();
        let props = self.table_properties(&t.props, p, loc)?;
        let style = self.optional_style("table", t.props.style, a, props);
        styled(out, "table:table", "table:style-name", &style);
        attr(out, "table:name", &format!("Table{}", index + 1));
        out.push('>');
        let columns = t
            .rows
            .iter()
            .map(|r| r.cells.iter().map(span).sum::<usize>())
            .max()
            .unwrap_or(0)
            .max(t.grid.len());
        // Missing grid definitions can often be recovered from the preferred
        // widths of ordinary cells. Keep missing runs sparse even for large spans.
        let mut widths: std::collections::BTreeMap<usize, i32> = t
            .grid
            .iter()
            .copied()
            .enumerate()
            .filter(|(_, w)| *w > 0)
            .collect();
        for row in &t.rows {
            let mut col = 0;
            for c in &row.cells {
                if span(c) == 1
                    && let Some(w) = c.props.width.filter(|w| *w > 0)
                {
                    widths.entry(col).or_insert(w);
                }
                col += span(c);
            }
        }
        let mut last = 0;
        for (&column, &width) in &widths {
            empty_columns(out, column - last);
            let props = element(
                "style:table-column-properties",
                &format!(" style:column-width=\"{}\"", twips_to_cm(width.into())),
                "",
            );
            let name = self.optional_style("table-column", None, String::new(), props);
            styled(out, "table:table-column", "table:style-name", &name);
            out.push_str("/>");
            last = column + 1;
        }
        empty_columns(out, columns - last);
        let spans = vertical_spans(t);
        let header_rows = t.rows.iter().take_while(|r| r.props.header).count();
        let mut merged = HashMap::new();
        for (r, row) in t.rows.iter().enumerate() {
            if r == 0 && header_rows > 0 {
                out.push_str("<table:table-header-rows>");
            }
            let mut a = String::new();
            if let Some(height) = row.props.height {
                let (key, v) = match height {
                    RowHeight::Exact(v) => ("style:row-height", v),
                    RowHeight::AtLeast(v) => ("style:min-row-height", v),
                };
                attr(&mut a, key, &twips_to_cm(v.into()));
            }
            if row.props.cant_split {
                attr(&mut a, "fo:keep-together", "always");
            }
            if row.props.header && r >= header_rows {
                self.loss(Category::Tables, loc)?;
            }
            let style = self.optional_style(
                "table-row",
                None,
                String::new(),
                properties("style:table-row-properties", &a, ""),
            );
            styled(out, "table:table-row", "table:style-name", &style);
            out.push('>');
            let mut col = 0;
            for cell in &row.cells {
                let width = span(cell);
                let cell_loc = Location::TableCell {
                    table: index,
                    row: r,
                    column: col,
                };
                if let Some(preferred) = cell.props.width.filter(|w| *w > 0) {
                    let actual: i64 = widths
                        .range(col..col + width)
                        .map(|(_, w)| i64::from(*w))
                        .sum();
                    if i64::from(preferred) != actual {
                        self.loss(Category::Tables, cell_loc)?;
                    }
                }
                if cell.props.vertical_merge == Some(VerticalMerge::Continue)
                    && merged.get(&(col, width)).is_some_and(|&last| r <= last)
                {
                    covered(out, width);
                    if cell
                        .blocks
                        .iter()
                        .any(|b| !matches!(b,Block::Paragraph(p) if p.inlines.is_empty()))
                    {
                        self.rec
                            .dropped(Category::Tables, cell_loc, Reason::NotRepresentable)?;
                    }
                } else {
                    if cell.props.vertical_merge == Some(VerticalMerge::Continue) {
                        self.loss(Category::Tables, cell_loc)?;
                    }
                    let height = spans.get(&(r, col)).copied().unwrap_or(1);
                    if height > 1 {
                        merged.insert((col, width), r + height - 1);
                    }
                    let edges = [
                        r == 0,
                        col == 0,
                        r + height == t.rows.len(),
                        col + width == columns,
                    ];
                    let props = self.cell_properties(&t.props, &cell.props, edges, cell_loc)?;
                    let style = self.optional_style("table-cell", None, String::new(), props);
                    styled(out, "table:table-cell", "table:style-name", &style);
                    if width > 1 {
                        attr(out, "table:number-columns-spanned", &width.to_string());
                    }
                    if height > 1 {
                        attr(out, "table:number-rows-spanned", &height.to_string());
                    }
                    out.push('>');
                    self.blocks(&cell.blocks, story, out)?;
                    out.push_str("</table:table-cell>");
                    covered(out, width - 1);
                }
                col += width;
            }
            if columns > col {
                let _ = write!(
                    out,
                    "<table:table-cell table:number-columns-repeated=\"{}\"/>",
                    columns - col
                );
            }
            out.push_str("</table:table-row>");
            if r + 1 == header_rows {
                out.push_str("</table:table-header-rows>");
            }
        }
        out.push_str("</table:table>");
        Ok(())
    }

    fn cell_properties(
        &mut self,
        t: &TableProps,
        p: &CellProps,
        edges: [bool; 4],
        loc: Location,
    ) -> Result<String> {
        let mut a = String::new();
        let cat = Category::Tables;
        let inherited = t
            .style
            .and_then(|i| self.doc.styles.get(i))
            .and_then(|s| s.table.as_ref());
        let inherited_borders = inherited.map_or_else(TableBorders::default, |s| s.borders);
        let h = t
            .borders
            .inside_horizontal
            .or(inherited_borders.inside_horizontal);
        let v = t
            .borders
            .inside_vertical
            .or(inherited_borders.inside_vertical);
        let defaults = inherited.map_or_else(CellMargins::default, |s| s.cell_margins);
        let sides = [
            (
                "-top",
                p.borders.top,
                if edges[0] {
                    t.borders.top.or(inherited_borders.top)
                } else {
                    h
                },
                p.margins.top.or(t.cell_margins.top).or(defaults.top),
            ),
            (
                "-left",
                p.borders.left,
                if edges[1] {
                    t.borders.left.or(inherited_borders.left)
                } else {
                    v
                },
                p.margins.left.or(t.cell_margins.left).or(defaults.left),
            ),
            (
                "-bottom",
                p.borders.bottom,
                if edges[2] {
                    t.borders.bottom.or(inherited_borders.bottom)
                } else {
                    h
                },
                p.margins
                    .bottom
                    .or(t.cell_margins.bottom)
                    .or(defaults.bottom),
            ),
            (
                "-right",
                p.borders.right,
                if edges[3] {
                    t.borders.right.or(inherited_borders.right)
                } else {
                    v
                },
                p.margins.right.or(t.cell_margins.right).or(defaults.right),
            ),
        ];
        for (side, b, fallback, margin) in sides {
            if let Some(mut b) = b.or(fallback) {
                if margin.is_some() && b.space > 0 {
                    b.space = 0;
                    self.loss(cat, loc)?;
                }
                self.border(&mut a, side, b, loc, cat)?;
            }
            if let Some(v) = margin {
                attr(&mut a, &format!("fo:padding{side}"), &twips_to_cm(v.into()));
            }
        }
        if let Some(s) = p.shading {
            self.shading(&mut a, s, loc, cat)?;
        }
        if let Some(v) = p.vertical_align {
            attr(
                &mut a,
                "style:vertical-align",
                match v {
                    CellVerticalAlign::Top => "top",
                    CellVerticalAlign::Center => "middle",
                    CellVerticalAlign::Bottom => "bottom",
                },
            );
        }
        if p.no_wrap {
            attr(&mut a, "fo:wrap-option", "no-wrap");
        }
        if p.fit_text {
            attr(&mut a, "style:shrink-to-fit", "true");
        }
        if let Some(v) = p.text_direction {
            attr(
                &mut a,
                "style:writing-mode",
                match v {
                    CellTextDirection::LeftToRightTopToBottom => "lr-tb",
                    CellTextDirection::TopToBottomRightToLeft => "tb-rl",
                    _ => {
                        self.loss(cat, loc)?;
                        "tb-lr"
                    },
                },
            );
        }
        if p.borders.inside_horizontal.is_some() || p.borders.inside_vertical.is_some() {
            self.loss(cat, loc)?;
        }
        Ok(properties("style:table-cell-properties", &a, ""))
    }
}
