//! Table and page formatting that needs no other part of the document.

use super::*;

/// A table style.
pub(super) fn table(p: Element<'_>, t: &mut TableProps) {
    t.width = p
        .attribute((STYLENS, "width"))
        .and_then(twips)
        .map(Width::Twips)
        .or_else(|| {
            let percent: f64 = p
                .attribute((STYLENS, "rel-width"))?
                .strip_suffix('%')?
                .parse()
                .ok()?;
            // Word counts fiftieths of a percent.
            (0.0..=600.0)
                .contains(&percent)
                .then_some(Width::Percent((percent * 50.0).round() as i32))
        });
    t.alignment = match p.attribute((TABLENS, "align")) {
        Some("left") => Some(TableAlignment::Left),
        Some("right") => Some(TableAlignment::Right),
        Some("center") => Some(TableAlignment::Center),
        _ => None,
    };
    t.indent = p
        .attribute((FONS, "margin-left"))
        .and_then(twips)
        .filter(|v| *v != 0);
    t.bidi_visual = p.attribute((STYLENS, "writing-mode")) == Some("rl-tb");
    t.shading = p
        .attribute((FONS, "background-color"))
        .and_then(styles::shade);
}

/// A table cell style.
pub(super) fn cell(p: Element<'_>, c: &mut CellProps) {
    c.shading = p
        .attribute((FONS, "background-color"))
        .and_then(styles::shade);
    c.vertical_align = match p.attribute((STYLENS, "vertical-align")) {
        Some("middle") => Some(CellVerticalAlign::Center),
        Some("top") => Some(CellVerticalAlign::Top),
        Some("bottom") => Some(CellVerticalAlign::Bottom),
        _ => None,
    };
    for (side, edge, margin) in [
        ("top", &mut c.borders.top, &mut c.margins.top),
        ("bottom", &mut c.borders.bottom, &mut c.margins.bottom),
        ("left", &mut c.borders.left, &mut c.margins.left),
        ("right", &mut c.borders.right, &mut c.margins.right),
    ] {
        *edge = p
            .attribute((FONS, format!("border-{side}").as_str()))
            .or_else(|| p.attribute((FONS, "border")))
            .and_then(styles::border);
        *margin = p
            .attribute((FONS, format!("padding-{side}").as_str()))
            .or_else(|| p.attribute((FONS, "padding")))
            .and_then(twips);
    }
    c.no_wrap = p.attribute((FONS, "wrap-option")) == Some("no-wrap");
    c.fit_text = p.attribute((STYLENS, "shrink-to-fit")) == Some("true");
    if p.attribute((STYLENS, "writing-mode")) == Some("tb-rl") {
        c.text_direction = Some(CellTextDirection::TopToBottomRightToLeft);
    }
}

/// The line grid of a page.
pub(super) fn grid(p: Element<'_>, section: &mut SectionProps) {
    let height = p
        .attribute((STYLENS, "layout-grid-base-height"))
        .and_then(twips)
        .and_then(|v| u32::try_from(v).ok());
    if p.attribute((STYLENS, "layout-grid-mode")) == Some("line") && height.is_some() {
        section.document_grid = DocumentGrid::Lines;
        section.line_pitch = height;
    }
}

/// The line numbers of a text, which ODF sets for all pages at once.
pub(super) fn line_numbering(n: Element<'_>) -> Option<LineNumbering> {
    n.consume();
    if n.attribute((TEXTNS, "number-lines")) == Some("false") {
        return None;
    }
    let count_by = n
        .attribute((TEXTNS, "increment"))
        .map_or(Some(1), |v| v.parse().ok())?;
    let distance = n
        .attribute((TEXTNS, "offset"))
        .and_then(twips)
        .and_then(|v| u16::try_from(v).ok());
    Some(LineNumbering {
        count_by,
        start: 1,
        distance: distance.unwrap_or(0),
        restart: if n.attribute((TEXTNS, "restart-on-page")) == Some("true") {
            LineNumberRestart::EachPage
        } else {
            LineNumberRestart::Continuous
        },
    })
}

/// The number that a page style change gives to its first page.
pub(super) fn first_page_number(style: Element<'_>) -> Option<u32> {
    child(style, STYLENS, "paragraph-properties")?
        .attribute((STYLENS, "page-number"))?
        .parse()
        .ok()
}

/// An unmeasured column shares the space left by the measured columns.
/// Resolve it only once the section's master page has supplied its margins.
pub(super) fn table_widths(blocks: &mut [Block], section: &mut Section) {
    let page = &section.props;
    let area = page
        .page_width
        .saturating_sub(page.margin_left)
        .saturating_sub(page.margin_right)
        .saturating_sub(page.gutter);
    for set in [&mut section.headers, &mut section.footers] {
        for story in [&mut set.default, &mut set.first, &mut set.even]
            .into_iter()
            .flatten()
        {
            fit_tables(story, i64::from(area));
        }
    }
    let columns = u32::from(page.columns.count.max(1));
    let column = area.saturating_sub(page.columns.space.saturating_mul(columns - 1)) / columns;
    fit_tables(blocks, i64::from(column));
}

fn fit_tables(blocks: &mut [Block], area: i64) {
    for block in blocks {
        let Block::Table(table) = block else { continue };
        let width = match table.props.width {
            Some(Width::Twips(w)) => i64::from(w),
            Some(Width::Percent(percent)) => area * i64::from(percent) / 5000,
            _ => area,
        };
        // Word applies a positive leading indent in addition to the grid.
        let indent = i64::from(table.props.indent.unwrap_or(0).max(0));
        let available = (area - indent).max(0);
        let changed = distribute(table, width.min(available));
        if changed && width > available && table.props.width.is_some() {
            table.props.width = Some(Width::Twips(available.min(i64::from(i32::MAX)) as i32));
        }
        for row in &mut table.rows {
            let mut start = 0usize;
            for cell in &mut row.cells {
                let span = usize::from(cell.props.grid_span);
                let end = start.saturating_add(span);
                if changed {
                    cell.props.width = table
                        .grid
                        .get(start..end)
                        .and_then(|v| v.iter().copied().try_fold(0, i32::checked_add));
                }
                start = end;
                if cell
                    .blocks
                    .iter()
                    .any(|block| matches!(block, Block::Table(_)))
                {
                    let margins = cell.props.margins;
                    let available =
                        cell.props.width.map(i64::from).unwrap_or_else(|| {
                            width * span as i64 / table.grid.len().max(1) as i64
                        });
                    let inner = available
                        - i64::from(margins.left.unwrap_or(0))
                        - i64::from(margins.right.unwrap_or(0));
                    fit_tables(&mut cell.blocks, inner.clamp(0, i64::from(i32::MAX)));
                }
            }
        }
    }
}

fn distribute(table: &mut Table, width: i64) -> bool {
    let missing = table.grid.iter().filter(|&&w| w == 0).count();
    if missing == 0 || missing == table.grid.len() || table.grid.iter().any(|&w| w < 0) {
        return false;
    }
    let used: i64 = table.grid.iter().map(|&w| i64::from(w)).sum();
    // If the measurements leave less than one em for each remaining
    // column, share the available space equally, as Writer does.
    const EM: i64 = 240;
    let columns = table.grid.len() as i64;
    let width = width.clamp(columns, i64::from(i32::MAX));
    let fit_all = width - used < EM * missing as i64;
    let (mut left, mut count) = if fit_all {
        (width, columns)
    } else {
        (width - used, missing as i64)
    };
    for slot in &mut table.grid {
        if fit_all || *slot == 0 {
            *slot = (left / count) as i32;
            left -= i64::from(*slot);
            count -= 1;
        }
    }
    table.props.fixed_layout = true;
    true
}
