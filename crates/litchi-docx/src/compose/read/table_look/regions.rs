//! Word recomputes the cnfStyle stamps from the physical cells, the look
//! and the band sizes. In particular a stale stamp cannot enable a band.

use super::super::dom::Node;
use crate::compose::Row;

pub(super) static ORDER: [&str; 13] = [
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

fn look(properties: Option<Node<'_>>) -> u16 {
    let Some(node) = properties.and_then(|n| n.child("tblLook")) else {
        return 0x4a0;
    };
    // With separate switches Word rebuilds the mask on import. Omitted
    // switches in that form are on, even when the legacy value disagrees.
    let mut flags = 0x7e0;
    let mut named = false;
    for (i, name) in [
        "firstRow",
        "lastRow",
        "firstColumn",
        "lastColumn",
        "noHBand",
        "noVBand",
    ]
    .iter()
    .enumerate()
    {
        if let Some(value) = node.attr(name) {
            named = true;
            if matches!(value, "0" | "false" | "off") {
                flags &= !(0x20 << i);
            }
        }
    }
    if named {
        flags
    } else {
        node.attr("val")
            .and_then(|v| u16::from_str_radix(v, 16).ok())
            .unwrap_or(0x4a0)
    }
}

#[derive(Default, Clone, Copy)]
pub(super) struct Bands {
    row: Option<usize>,
    col: Option<usize>,
}

impl Bands {
    pub(super) fn overlay(&mut self, over: Self) {
        self.row = over.row.or(self.row);
        self.col = over.col.or(self.col);
    }

    pub(super) fn read(&mut self, node: Option<Node<'_>>) {
        let size = |name| node?.child_val(name)?.parse().ok();
        self.row = size("tblStyleRowBandSize").or(self.row);
        self.col = size("tblStyleColBandSize").or(self.col);
    }
}

pub(super) struct Look {
    flags: u16,
    bands: Bands,
    headers: usize,
}

impl Look {
    pub(super) fn new(node: Option<Node<'_>>, rows: &[Row], mut bands: Bands) -> Self {
        bands.read(node);
        let flags = look(node);
        // A first-row look makes row one a header even when only the
        // following rows are marked as repeating.
        let headers = if flags & 0x20 != 0 || rows.first().is_some_and(|r| r.props.header) {
            1 + rows.iter().skip(1).take_while(|r| r.props.header).count()
        } else {
            0
        };
        Self {
            flags,
            bands,
            headers,
        }
    }

    pub(super) fn row(&self, index: usize, count: usize) -> Axis {
        self.axis(index, count, self.headers, self.bands.row, 0x20)
    }

    pub(super) fn column(&self, index: usize, count: usize) -> Axis {
        self.axis(
            index,
            count,
            usize::from(self.flags & 0x80 != 0),
            self.bands.col,
            0x80,
        )
    }

    fn axis(
        &self,
        index: usize,
        count: usize,
        headers: usize,
        size: Option<usize>,
        first: u16,
    ) -> Axis {
        let (start, band, off) = if first == 0x20 {
            (7, 1, 0x200)
        } else {
            (5, 3, 0x400)
        };
        let at = |i: usize| {
            if i < headers && self.flags & first != 0 {
                return start;
            }
            if i + 1 == count && self.flags & (first << 1) != 0 {
                return start + 1;
            }
            if self.flags & off != 0 || size.unwrap_or(0) == 0 {
                return 0;
            }
            // Leading header rows share band two when firstRow is off.
            band + i
                .checked_sub(headers)
                .map_or(1, |n| n / size.unwrap_or(1) % 2)
        };
        let region = at(index);
        Axis {
            region,
            first: index == 0,
            last: index + 1 == count,
            start: index == 0 || at(index - 1) != region,
            end: index + 1 == count || at(index + 1) != region,
        }
    }
}

#[derive(Clone, Copy)]
pub(super) struct Axis {
    region: usize,
    first: bool,
    last: bool,
    start: bool,
    end: bool,
}

impl Axis {
    /// Outer lines follow the perimeter of a region. The other edges
    /// take the region's inside lines.
    pub(super) fn edges(self, col: Self, region: usize) -> Option<[bool; 4]> {
        let corner = self.region >= 7
            && col.region >= 5
            && region == 9 + 2 * (self.region - 7) + (col.region - 5);
        let row_part = region != 0 && (region == self.region || corner);
        let col_part = region != 0 && (region == col.region || corner);
        if region != 0 && !row_part && !col_part {
            return None;
        }
        Some([
            self.first || row_part && self.start,
            col.first || col_part && col.start,
            self.last || row_part && self.end,
            col.last || col_part && col.end,
        ])
    }
}
