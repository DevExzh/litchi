//! Conditional table style layers, in increasing precedence.
use super::{Catalog, Defaults, Resolved, Resolver, Source, Type};
use crate::part_scan::wrap;
use crate::properties::{self, Table};

/// Position within the innermost table. Both indices count from zero.
#[derive(Debug, Clone, Copy)]
pub struct Cell<'a> {
    /// The table's direct properties.
    pub table: &'a Table,
    /// Physical row index and row count.
    pub row: (usize, usize),
    /// Whether row one is marked as a header and the number of consecutive
    /// rows marked as headers starting at row two.
    pub headers: (bool, usize),
    /// Cell index and cell count within the row, independent of grid spans.
    pub column: (usize, usize),
}

pub(crate) static ORDER: [&str; 13] = [
    "wholeTable",
    "band1Horz",
    "band2Horz",
    "band1Vert",
    "band2Vert",
    "firstCol",
    "lastCol",
    "firstRow",
    "lastRow",
    "nwCell",
    "neCell",
    "swCell",
    "seCell",
];

#[derive(Default)]
pub(super) struct Regions {
    conditions: [Option<Box<Defaults>>; ORDER.len()],
    row: Option<u32>,
    col: Option<u32>,
}

impl Regions {
    fn read(c: &Catalog, i: usize) -> Self {
        let e = &c.entries[i];
        let mut regions = Self::default();
        if let Ok(Some((xml, bindings))) = c.wrapped(e, b"tblPr", "tbl")
            && let Ok(t) = properties::parse_table(&xml, &bindings)
        {
            regions.row = t.row_band_size;
            regions.col = t.column_band_size;
        }
        for index in c.tree.children(e.element) {
            let el = &c.tree.elements[index];
            if !el.is(b"tblStylePr") {
                continue;
            }
            let Some(at) = ORDER.iter().position(|s| Some(*s) == el.attribute(b"type")) else {
                continue;
            };
            // Word ignores the wholeTable block, including its text.
            if at == 0 || regions.conditions[at].is_some() {
                continue;
            }
            let props = &c.xml[el.tag_end..el.close];
            let bindings = c.tree.bindings(index);
            regions.conditions[at] = Some(Box::new(Defaults {
                paragraph: properties::parse_paragraph(&wrap(&el.prefix, "p", props), &bindings)
                    .unwrap_or_default(),
                run: properties::parse_style_run(&wrap(&el.prefix, "r", props), &bindings)
                    .unwrap_or_default(),
            }));
        }
        regions
    }
}

pub(crate) fn axis(
    (n, count): (usize, usize),
    (header, following): (bool, usize),
    flags: u16,
    mask: u16,
    off: u16,
    size: Option<u32>,
) -> (bool, bool, bool, bool) {
    // The first-row flag starts a header group even if only the rows
    // following it repeat. Without it, only leading headers count. They
    // share band two and the first body row always starts band one.
    let use_first = flags & mask != 0;
    let leading = if use_first || header {
        following.saturating_add(1)
    } else {
        0
    };
    let first = use_first && n < leading;
    let last = !first && flags & (mask << 1) != 0 && count.checked_sub(1) == Some(n);
    let band = n
        .checked_sub(leading)
        .map_or(1, |body| body / (size.unwrap_or(1).max(1) as usize));
    // Word needs a band size in the table or its style. The look
    // alone only permits bands, even with explicit row region flags.
    let enabled = size.is_some_and(|n| n > 0) && flags & off == 0 && !first && !last;
    (
        first,
        last,
        enabled && band.is_multiple_of(2),
        enabled && !band.is_multiple_of(2),
    )
}

/// Word rebuilds the look from separate switches when any are supplied.
/// In that form omitted switches are on, even if the old mask disagrees.
pub(crate) fn flags(look: Option<&properties::TableLook>) -> u16 {
    let Some(look) = look else { return 0x4a0 };
    let switches = [
        look.first_row,
        look.last_row,
        look.first_column,
        look.last_column,
        look.no_horizontal_band,
        look.no_vertical_band,
    ];
    if switches.iter().all(Option::is_none) {
        return look.value.unwrap_or(0x4a0);
    }
    switches
        .into_iter()
        .enumerate()
        .fold(0, |bits, (index, on)| {
            bits | (u16::from(on.unwrap_or(true)) << (5 + index))
        })
}

impl Resolver {
    pub(super) fn table<'a>(&'a self, out: &mut Resolved<'a>, cell: Cell<'_>) -> Option<()> {
        let Some(c) = self.catalog.as_ref() else {
            return Some(());
        };
        let t = cell.table;
        let chain = self.chain(t.style.as_deref(), Type::Table)?;
        let regions = |i: usize| {
            self.styles[i]
                .table
                .get_or_init(|| Box::new(Regions::read(c, i)))
        };
        let flags = flags(t.look.as_ref());
        let row = t
            .row_band_size
            .or_else(|| chain.iter().rev().find_map(|&i| regions(i).row));
        let col = t
            .column_band_size
            .or_else(|| chain.iter().rev().find_map(|&i| regions(i).col));
        let (top, bottom, h1, h2) = axis(cell.row, cell.headers, flags, 0x20, 0x200, row);
        let (left, right, v1, v2) = axis(cell.column, (false, 0), flags, 0x80, 0x400, col);
        let active = [
            true,
            h1,
            h2,
            v1,
            v2,
            left,
            right,
            top,
            bottom,
            top && left,
            top && right,
            bottom && left,
            bottom && right,
        ];
        let mask = active
            .into_iter()
            .enumerate()
            .fold(0, |bits, (i, on)| bits | (u16::from(on) << i));
        self.apply_table(out, chain, mask)
    }

    /// Resolve a run from a composition cell whose active regions have
    /// already been determined while resolving its borders and fill.
    pub(crate) fn table_text(
        &self,
        style: Option<&str>,
        mask: u16,
        paragraph: Option<&str>,
        character: Option<&str>,
    ) -> Option<Resolved<'_>> {
        let mut out = self.base();
        self.apply_table(&mut out, self.chain(style, Type::Table)?, mask)?;
        self.text_layers(&mut out, paragraph, character, None)?;
        Some(out)
    }

    fn apply_table<'a>(&'a self, out: &mut Resolved<'a>, chain: &[usize], mask: u16) -> Option<()> {
        let c = self.catalog.as_ref()?;
        let base = out.toggles(&self.defaults.run);
        let prior_size = out.size;
        self.apply(out, chain, None);
        // Word drops the default table style's run size on import. A
        // derived table style or a conditional region can still set it.
        if let Some(i) = self.default[Type::Table as usize - 1]
            && out
                .size
                .is_some_and(|(_, src)| src == Source::Style(c.entries[i].id()))
        {
            out.size = prior_size;
        }
        for at in 0..ORDER.len() {
            if mask & (1 << at) == 0 {
                continue;
            }
            for &i in chain {
                let regions = self.styles[i]
                    .table
                    .get_or_init(|| Box::new(Regions::read(c, i)));
                if let Some(layer) = &regions.conditions[at] {
                    let src = Source::Style(c.entries[i].id());
                    out.paragraph(&layer.paragraph, src);
                    out.run(&layer.run, src, &self.theme, base);
                }
            }
        }
        Some(())
    }
}
