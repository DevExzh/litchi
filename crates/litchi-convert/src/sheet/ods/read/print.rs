//! Workbook-scoped Excel names carry each sheet's print area and repeating titles.

use super::*;
use litchi_sheet::formula::{BinaryOp, CellRef, Reference, SheetScope};

#[derive(Default)]
pub(super) struct Titles {
    rows: Option<(u32, u32)>,
    columns: Option<(u32, u32)>,
}

impl Titles {
    pub(super) fn include(
        &mut self,
        node: Node<'_, '_>,
        table: Node<'_, '_>,
        range: std::ops::Range<u32>,
        rows: bool,
        rec: &mut Recorder<'_>,
        loc: Location,
    ) -> Result<()> {
        let tag = if rows {
            "table-header-rows"
        } else {
            "table-header-columns"
        };
        let (first, end) = (range.start, range.end);
        if first >= end || node.parent() == Some(table) {
            return Ok(());
        }
        let Some(header) = node
            .ancestors()
            .take_while(|n| *n != table)
            .find(|n| n.has_tag_name((TABLENS, tag)))
        else {
            return Ok(());
        };
        header.consumed();
        let entry = if rows {
            &mut self.rows
        } else {
            &mut self.columns
        };
        match entry {
            Some((_, last)) if *last + 1 == first => *last = end - 1,
            Some(_) => rec.degraded(Category::PrintSettings, loc, Reason::NotRepresentable)?,
            None => *entry = Some((first, end - 1)),
        }
        Ok(())
    }
}

pub(super) fn settings(
    table: Node<'_, '_>,
    index: usize,
    sheet: &str,
    titles: Titles,
    target: FileFormat,
    book: &mut Workbook,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let loc = Location::Sheet { sheet: index };
    if matches!(table.copied((TABLENS, "print")), Some("false" | "0")) {
        rec.dropped(Category::PrintSettings, loc, Reason::NotRepresentable)?;
    }
    if target == FileFormat::Xlsb
        && (titles.columns.is_some()
            || titles.rows.is_some()
            || table.attribute((TABLENS, "print-ranges")).is_some())
    {
        // The binary writer serializes these as ordinary names, so Excel's
        // reserved print name identity would be lost.
        rec.degraded(Category::PrintSettings, loc, Reason::NotYetSupported)?;
    }
    let mut add = |builtin: BuiltinName, expr: Expr| {
        book.names.push(DefinedName {
            name: builtin.name().to_owned(),
            builtin: Some(builtin),
            scope: NameScope::Sheet(index),
            function: false,
            hidden: false,
            comment: None,
            formula: Some(expr),
        })
    };
    if let Some(ranges) = table.copied((TABLENS, "print-ranges")) {
        let mut quoted = false;
        let mut expr = None;
        for (i, area) in ranges
            .split(|c: char| {
                if c == '\'' {
                    quoted = !quoted;
                }
                c.is_whitespace() && !quoted
            })
            .filter(|s| !s.is_empty())
            .enumerate()
        {
            // A long discontiguous area would create a deeply nested union formula.
            if i >= 64 {
                rec.degraded(Category::PrintSettings, loc, Reason::NotRepresentable)?;
                break;
            }
            let Ok(mut refer) = formula::address(area) else {
                rec.degraded(
                    Category::PrintSettings,
                    loc,
                    Reason::ReferenceNotTranslatable,
                )?;
                continue;
            };
            if !matches!(&refer.scope, SheetScope::Local)
                && refer.scope != SheetScope::Sheet(sheet.to_owned())
            {
                rec.degraded(
                    Category::PrintSettings,
                    loc,
                    Reason::ReferenceNotTranslatable,
                )?;
                continue;
            }
            let absolute = |v: &mut CellRef| {
                v.row_absolute = true;
                v.column_absolute = true;
            };
            match &mut refer.target {
                Target::Area(a, b) | Target::Columns(a, b) | Target::Rows(a, b) => {
                    absolute(a);
                    absolute(b);
                },
                Target::Cell(a) => absolute(a),
                Target::Error => {
                    rec.degraded(
                        Category::PrintSettings,
                        loc,
                        Reason::ReferenceNotTranslatable,
                    )?;
                    continue;
                },
            }
            refer.scope = SheetScope::Sheet(sheet.to_owned());
            expr = Some(union(expr, Expr::Reference(refer)));
        }
        if let Some(expr) = expr {
            add(BuiltinName::PrintArea, expr);
        }
    }
    let mut expr = None;
    for (bounds, row) in [(titles.rows, true), (titles.columns, false)] {
        if let Some((first, last)) = bounds {
            let coord = |i| {
                if row {
                    CellRef::new(i, 0, true, true)
                } else {
                    CellRef::new(0, i, true, true)
                }
            };
            let target = if row {
                Target::Rows(coord(first), coord(last))
            } else {
                Target::Columns(coord(first), coord(last))
            };
            expr = Some(union(
                expr,
                Expr::Reference(Reference {
                    scope: SheetScope::Sheet(sheet.to_owned()),
                    target,
                }),
            ));
        }
    }
    if let Some(expr) = expr {
        add(BuiltinName::PrintTitles, expr);
    }
    Ok(())
}

fn union(prev: Option<Expr>, next: Expr) -> Expr {
    match prev {
        Some(a) => Expr::Binary(BinaryOp::Union, Box::new(a), Box::new(next)),
        None => next,
    }
}

/// Resolve the page selected by the table style. A page with no header or
/// footer has no reserved header area. Leave running content and unrecognized
/// layouts to the loss tracker instead of guessing a print origin.
pub(super) fn layout(table: Node<'_, '_>, styles: &Styles<'_>) -> Option<PageSetup> {
    let selected = styles.get("table", table.attribute((TABLENS, "style-name"))?)?;
    let master = styles.get(
        "master-page",
        selected.attribute((STYLENS, "master-page-name"))?,
    )?;
    if master.children().any(|c| c.is_element()) {
        return None;
    }
    let layout = styles.get(
        "page-layout",
        master.attribute((STYLENS, "page-layout-name"))?,
    )?;
    let props = layout
        .children()
        .find(|n| n.has_tag_name((STYLENS, "page-layout-properties")))?;
    let length = |key| {
        parse_length(props.attribute((FONS, key))?)?
            .emu()
            .map(|x| x.value)
    };
    let paper_size = match (length("page-width")?, length("page-height")?) {
        (7_772_400, 10_058_400) => 1, // Letter
        (7_560_000, 10_692_000) => 9, // A4
        _ => return None,
    };
    let margin = length("margin")?;
    if !(0..=1_828_800).contains(&margin) {
        return None;
    }
    selected.accept((STYLENS, "master-page-name"));
    master.accept((STYLENS, "page-layout-name"));
    props.consumed();
    for key in ["page-width", "page-height", "margin"] {
        props.accept((FONS, key));
    }
    let m = margin as f64 / 914_400.0;
    Some(PageSetup {
        paper_size: Some(paper_size),
        margins: Some([m, m, m, m, 0.0, 0.0]),
        ..PageSetup::default()
    })
}
