//! Word 6.0/95 bin tables and formatted disk pages, and the Word 97 pages
//! they lower to.
//!
//! A Word 6 `PlcfBteChpx`/`PlcfBtePapx` holds two-byte page numbers, and a
//! Word 6 PAPX page holds 7-byte `BX` entries (a word offset and a 6-byte
//! `PHE`) whose PAPX starts with a word count rather than a byte count. A
//! bin table shorter than the FIB's `cpnBte` count is completed with
//! consecutive pages, as LibreOffice's `WW8PLCF::GeneratePLCF` does.

use super::Defect;
use super::lower::{Budget, Report};

const PAGE: usize = 512;
/// Word 6 `BX`: a one-byte word offset and a 6-byte `PHE`.
const WORD6_BX: usize = 7;
/// [MS-DOC] 2.9.23 `BxPap`: a one-byte word offset and a 12-byte `PHE`.
const WORD97_BX: usize = 13;

/// One run of a Word 6 formatted disk page.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Run {
    /// The run's first `WordDocument` offset.
    pub(super) start: u32,
    /// The offset just past the run.
    pub(super) end: u32,
    /// The run's paragraph style (PAPX pages only).
    pub(super) istd: u16,
    /// The Word 6 `grpprl`.
    pub(super) grpprl: Vec<u8>,
    /// The `WordDocument` offset of the property group, for diagnostics.
    pub(super) location: u32,
}

/// Which kind of property a bin table holds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Kind {
    Character,
    Paragraph,
}

/// The page numbers a Word 6 bin table lists, completed from the FIB counts.
pub(super) fn pages(
    table: Option<&[u8]>,
    first_page: u16,
    page_count: u16,
    word_document: &[u8],
    report: &mut Report,
    location: u32,
) -> Vec<u32> {
    let mut pages = Vec::new();
    if let Some(table) = table
        && table.len() >= 4
    {
        let entries = (table.len() - 4) / 6;
        let pn_start = (entries + 1) * 4;
        // Each page covers its own range of the text, so Word never lists a
        // page twice; a repeated page number is skipped.
        // Page numbers are 16-bit, so a fixed 65,536-bit set marks them.
        let mut listed = vec![0u64; 1 << 10];
        for index in 0..entries {
            let at = pn_start + index * 2;
            let number = u16::from_le_bytes([table[at], table[at + 1]]);
            let (word, bit) = (usize::from(number >> 6), 1u64 << (number & 63));
            let page = u32::from(number);
            if listed[word] & bit == 0 {
                listed[word] |= bit;
                pages.push(page);
            } else {
                report.record(
                    Defect::FormattedDiskPage,
                    offset_u32(
                        usize::try_from(page)
                            .unwrap_or(usize::MAX)
                            .saturating_mul(PAGE),
                    ),
                );
            }
        }
    }
    let wanted = usize::from(page_count);
    if pages.len() < wanted && first_page != 0 {
        report.record(Defect::IncompleteBinTable, location);
        pages.clear();
        let last = u32::from(first_page) + u32::from(page_count);
        let available = u32::try_from(word_document.len() / PAGE).unwrap_or(u32::MAX);
        pages.extend(u32::from(first_page)..last.min(available));
    }
    pages
}

/// The budget charge of one read run beyond its property bytes: the run
/// itself, its flattened copy for text decoding (character runs) or for the
/// style and row-end lookups (paragraph runs), each twice over for the
/// growth of the collections that hold them.
pub(super) const RUN_OVERHEAD: usize = 2
    * (size_of::<Run>()
        + size_of::<(u32, u32, super::sprm::CharacterHints)>()
        + size_of::<(u32, u32, u16)>()
        + size_of::<(u32, bool)>());

/// Read the runs of every listed page, in page order. Each run is charged
/// to `budget` before it is kept; reading stops at the first refused charge.
pub(super) fn runs(
    pages: &[u32],
    kind: Kind,
    word_document: &[u8],
    report: &mut Report,
    budget: &mut Budget,
) -> Vec<Vec<Run>> {
    let mut all = Vec::new();
    for &pn in pages {
        let page = page_runs_at(pn, kind, word_document, report, budget);
        let exhausted = page.is_none();
        all.push(page.unwrap_or_default());
        if exhausted {
            break;
        }
    }
    all
}

/// The runs of page `pn`, or `None` when the budget refused one of them.
fn page_runs_at(
    pn: u32,
    kind: Kind,
    word_document: &[u8],
    report: &mut Report,
    budget: &mut Budget,
) -> Option<Vec<Run>> {
    let start = usize::try_from(pn)
        .unwrap_or(usize::MAX)
        .saturating_mul(PAGE);
    let Some(page) = start
        .checked_add(PAGE)
        .and_then(|end| word_document.get(start..end))
    else {
        report.record(Defect::FormattedDiskPage, offset_u32(start));
        return Some(Vec::new());
    };
    page_runs(page, start, kind, report, budget)
}

fn page_runs(
    page: &[u8],
    page_offset: usize,
    kind: Kind,
    report: &mut Report,
    budget: &mut Budget,
) -> Option<Vec<Run>> {
    let count = usize::from(page[PAGE - 1]);
    let entry_size = match kind {
        Kind::Character => 1,
        Kind::Paragraph => WORD6_BX,
    };
    let entries_start = (count + 1) * 4;
    if entries_start + count * entry_size > PAGE - 1 {
        report.record(Defect::FormattedDiskPage, offset_u32(page_offset));
        return Some(Vec::new());
    }
    let fc = |index: usize| {
        u32::from_le_bytes([
            page[index * 4],
            page[index * 4 + 1],
            page[index * 4 + 2],
            page[index * 4 + 3],
        ])
    };
    let mut runs = Vec::with_capacity(count);
    for index in 0..count {
        let (start, end) = (fc(index), fc(index + 1));
        if end < start {
            report.record(Defect::FormattedDiskPage, offset_u32(page_offset));
            return Some(Vec::new());
        }
        let word_offset = usize::from(page[entries_start + index * entry_size]) * 2;
        let location = offset_u32(page_offset + word_offset);
        let (istd, grpprl): (u16, &[u8]) = if word_offset == 0 {
            (0, &[])
        } else {
            match kind {
                Kind::Character => {
                    let len = usize::from(page[word_offset]);
                    let body = word_offset + 1;
                    match page.get(body..body + len).filter(|_| body + len < PAGE) {
                        Some(grpprl) => (0, grpprl),
                        None => {
                            report.record(Defect::FormattedDiskPage, location);
                            (0, &[])
                        },
                    }
                },
                Kind::Paragraph => {
                    let len = usize::from(page[word_offset]) * 2;
                    let body = word_offset + 1;
                    match page
                        .get(body..body + len)
                        .filter(|_| len >= 2 && body + len < PAGE)
                    {
                        Some(papx) => (u16::from_le_bytes([papx[0], papx[1]]), &papx[2..]),
                        None => {
                            report.record(Defect::FormattedDiskPage, location);
                            (0, &[])
                        },
                    }
                },
            }
        };
        if !budget.charge(grpprl.len() + RUN_OVERHEAD) {
            return None;
        }
        runs.push(Run {
            start,
            end,
            istd,
            grpprl: grpprl.to_vec(),
            location,
        });
    }
    Some(runs)
}

fn offset_u32(offset: usize) -> u32 {
    u32::try_from(offset).unwrap_or(u32::MAX)
}

/// One run lowered to Word 97 properties and file positions.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Lowered {
    pub(super) start: u32,
    pub(super) end: u32,
    pub(super) istd: u16,
    pub(super) grpprl: Vec<u8>,
}

/// Word 97 formatted disk pages and the bin table that lists them.
#[derive(Debug, Default)]
pub(super) struct Pages {
    /// The 512-byte pages, in order.
    pub(super) pages: Vec<[u8; PAGE]>,
    /// The first and last file position of each page.
    pub(super) ranges: Vec<(u32, u32)>,
}

impl Pages {
    /// The [MS-DOC] 2.8.5 `PlcfBteChpx` / 2.8.6 `PlcfBtePapx` for these
    /// pages placed from page number `first_pn`.
    pub(super) fn bin_table(&self, first_pn: u32) -> Vec<u8> {
        let mut table = Vec::with_capacity(self.ranges.len() * 8 + 4);
        for (start, _) in &self.ranges {
            table.extend_from_slice(&start.to_le_bytes());
        }
        if let Some((_, end)) = self.ranges.last() {
            table.extend_from_slice(&end.to_le_bytes());
        }
        for index in 0..self.ranges.len() {
            let pn = first_pn + u32::try_from(index).unwrap_or(u32::MAX);
            table.extend_from_slice(&pn.to_le_bytes());
        }
        table
    }
}

/// Pack lowered runs into Word 97 pages, each charged to `budget`.
/// `groups` keeps the Word 6 pagination: a group never shares a page with
/// the next one, so every page covers a contiguous file-position range
/// exactly as its source page did.
pub(super) fn pack(groups: &[Vec<Lowered>], kind: Kind, budget: &mut Budget) -> Pages {
    let mut pages = Pages::default();
    for group in groups {
        let mut start = 0;
        while start < group.len() {
            let mut count = 0;
            while start + count < group.len() && fits(&group[start..=start + count], kind) {
                count += 1;
            }
            // `fits` admits any single run: the lowering moves an oversized
            // paragraph group into the Data stream before packing.
            let count = count.max(1);
            let slice = &group[start..start + count];
            // A page and its bin-table entry are charged before the page is
            // built; on a refused charge the pages so far are returned and
            // the lowering reports the limit.
            if !budget.charge(PAGE + 8) {
                return pages;
            }
            pages.pages.push(build(slice, kind));
            pages.ranges.push((slice[0].start, slice[count - 1].end));
            start += count;
        }
    }
    pages
}

/// The bytes one run's property entry takes, rounded to a word.
fn property_size(run: &Lowered, kind: Kind) -> usize {
    match kind {
        Kind::Character if run.grpprl.is_empty() => 0,
        Kind::Character => (1 + run.grpprl.len()).next_multiple_of(2),
        Kind::Paragraph => {
            let body = 2 + run.grpprl.len();
            if body % 2 == 1 { 1 + body } else { 2 + body }.next_multiple_of(2)
        },
    }
}

/// Whether one paragraph run fits a page by itself.
pub(super) fn fits_alone(run: &Lowered) -> bool {
    fits(std::slice::from_ref(run), Kind::Paragraph)
}

fn fits(runs: &[Lowered], kind: Kind) -> bool {
    let entry = match kind {
        Kind::Character => 1,
        Kind::Paragraph => WORD97_BX,
    };
    let header = (runs.len() + 1) * 4 + runs.len() * entry;
    let properties: usize = runs.iter().map(|run| property_size(run, kind)).sum();
    // One count byte and at most one alignment byte remain outside.
    runs.len() <= 255 && header + properties <= PAGE - 2
}

fn build(runs: &[Lowered], kind: Kind) -> [u8; PAGE] {
    let mut page = [0u8; PAGE];
    let count = runs.len();
    for (index, run) in runs.iter().enumerate() {
        page[index * 4..index * 4 + 4].copy_from_slice(&run.start.to_le_bytes());
    }
    page[count * 4..count * 4 + 4].copy_from_slice(&runs[count - 1].end.to_le_bytes());
    page[PAGE - 1] = u8::try_from(count).unwrap_or(u8::MAX);
    let entries = (count + 1) * 4;
    let mut top = PAGE - 1;
    for (index, run) in runs.iter().enumerate() {
        let size = property_size(run, kind);
        if size == 0 {
            continue;
        }
        top = (top - size) & !1;
        match kind {
            Kind::Character => {
                page[entries + index] = u8::try_from(top / 2).unwrap_or(0);
                page[top] = u8::try_from(run.grpprl.len()).unwrap_or(u8::MAX);
                page[top + 1..top + 1 + run.grpprl.len()].copy_from_slice(&run.grpprl);
            },
            Kind::Paragraph => {
                page[entries + index * WORD97_BX] = u8::try_from(top / 2).unwrap_or(0);
                let body = 2 + run.grpprl.len();
                let mut at = top;
                if body % 2 == 1 {
                    page[at] = u8::try_from(body.div_ceil(2)).unwrap_or(u8::MAX);
                    at += 1;
                } else {
                    page[at] = 0;
                    page[at + 1] = u8::try_from(body / 2).unwrap_or(u8::MAX);
                    at += 2;
                }
                page[at..at + 2].copy_from_slice(&run.istd.to_le_bytes());
                page[at + 2..at + body].copy_from_slice(&run.grpprl);
            },
        }
    }
    page
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::package::{Error, SourceLimits};

    /// A Word 6 CHPX page of `count` runs, each with an 8-byte property
    /// group, placed as page 1 of a two-page stream.
    fn stream(count: usize) -> Vec<u8> {
        let mut stream = vec![0u8; 2 * PAGE];
        let page = &mut stream[PAGE..];
        for index in 0..=count {
            let fc = u32::try_from(0x300 + index).unwrap();
            page[index * 4..index * 4 + 4].copy_from_slice(&fc.to_le_bytes());
        }
        page[PAGE - 1] = u8::try_from(count).unwrap();
        // Every run names the same property group near the page end.
        let group = PAGE - 12;
        page[group] = 8;
        page[group + 1..group + 9].copy_from_slice(&[85, 1, 86, 1, 87, 1, 88, 1]);
        for index in 0..count {
            page[(count + 1) * 4 + index] = u8::try_from(group / 2).unwrap();
        }
        stream
    }

    fn budget(bytes: usize) -> Budget {
        Budget::new(
            SourceLimits::builder()
                .max_aggregate_bytes(bytes)
                .unwrap()
                .build()
                .unwrap(),
        )
    }

    #[test]
    fn runs_are_charged_before_they_are_copied() {
        let stream = stream(50);
        let mut report = Report::default();
        // 50 runs cost 50 * (8 + RUN_OVERHEAD) bytes; 1,000 bytes stop the
        // reading after a few of them, before the rest are copied.
        let mut small = budget(1_000);
        let partial = runs(&[1], Kind::Character, &stream, &mut report, &mut small);
        assert!(partial[0].len() < 50);
        assert!(matches!(small.check(), Err(Error::Limit { .. })));

        let mut ample = budget(1 << 20);
        let all = runs(&[1], Kind::Character, &stream, &mut report, &mut ample);
        assert_eq!(all[0].len(), 50);
        assert!(ample.check().is_ok());
    }

    #[test]
    fn pages_are_charged_before_they_are_built() {
        let group: Vec<Lowered> = (0..10u32)
            .map(|index| Lowered {
                start: index,
                end: index + 1,
                istd: 0,
                grpprl: vec![0x35, 0x08, 0x01],
            })
            .collect();
        let groups = vec![group.clone(), group];
        let mut small = budget(600);
        let pages = pack(&groups, Kind::Character, &mut small);
        assert_eq!(pages.pages.len(), 1);
        assert!(matches!(small.check(), Err(Error::Limit { .. })));
    }

    #[test]
    fn a_page_listed_twice_is_read_once() {
        // One bin-table entry pair naming page 1 three times.
        let mut table = Vec::new();
        for fc in [0x300u32, 0x310, 0x320, 0x330] {
            table.extend_from_slice(&fc.to_le_bytes());
        }
        for _ in 0..3 {
            table.extend_from_slice(&1u16.to_le_bytes());
        }
        let mut report = Report::default();
        let pages = pages(Some(&table), 0, 0, &stream(1), &mut report, 0);
        assert_eq!(pages, [1]);
    }
}
