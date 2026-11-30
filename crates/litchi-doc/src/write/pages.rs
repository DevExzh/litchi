//! Formatted disk pages: the runs of character or paragraph properties.
//!
//! Each 128-byte page starts with the file offset of its first character
//! (`fcFirst`) and ends with its run count (`cfod`, byte 127). Runs (`FOD`)
//! follow the offset, six bytes each: the file offset just past the run
//! (`fcLim`) and the offset of its property group from byte 4 (`bfprop`),
//! or 0xFFFF for the default properties. The property groups fill the page
//! from its end.

use super::Defect;
use super::header::PAGE;
use super::lower::{Budget, Report};

/// One run of text, as file offsets, with its decoded properties.
#[derive(Debug, Clone)]
pub(super) struct Run<P> {
    pub(super) start: u32,
    pub(super) end: u32,
    pub(super) properties: P,
}

const FOD: usize = 6;
/// The offset of the run count, after the room the runs and groups share.
const COUNT: usize = PAGE - 1;

/// Read the runs of the formatting pages `pages`, covering the text from
/// byte 128 to `text_end` in order. `decode` reads one stored property
/// group and charges what it allocates. Text no run covers reads with
/// `P::default()`; a run that overlaps the one before it is cut to start
/// after it, and every page is read once.
pub(super) fn runs<P: Default + Clone>(
    source: &[u8],
    pages: std::ops::Range<u16>,
    text_end: u32,
    report: &mut Report,
    budget: &mut Budget,
    mut decode: impl FnMut(&[u8], &mut Budget, u32) -> P,
) -> Vec<Run<P>> {
    let mut runs: Vec<Run<P>> = Vec::new();
    let mut cursor = PAGE as u32;
    for page_number in pages {
        if cursor >= text_end {
            break;
        }
        let at = usize::from(page_number) * PAGE;
        let location = u32::try_from(at).unwrap_or(u32::MAX);
        let Some(page) = source.get(at..at + PAGE) else {
            report.record(Defect::FormattedDiskPage, location);
            continue;
        };
        let count = usize::from(page[COUNT]);
        if 4 + count * FOD > COUNT {
            report.record(Defect::FormattedDiskPage, location);
            continue;
        }
        if !budget.reserve_items(&mut runs, count + 1) {
            break;
        }
        let first = u32::from_le_bytes([page[0], page[1], page[2], page[3]]);
        if first > cursor {
            push(&mut runs, cursor, first.min(text_end), P::default());
            cursor = first.min(text_end);
        }
        let mut start = cursor;
        for index in 0..count {
            let entry = &page[4 + index * FOD..4 + (index + 1) * FOD];
            let limit = u32::from_le_bytes([entry[0], entry[1], entry[2], entry[3]]);
            let offset = u16::from_le_bytes([entry[4], entry[5]]);
            if limit <= start {
                if limit < start {
                    report.record(Defect::RunOrder, location);
                }
                continue;
            }
            let properties = if offset == 0xFFFF {
                P::default()
            } else {
                match group(page, usize::from(offset)) {
                    Some(bytes) => decode(bytes, budget, location),
                    None => {
                        report.record(Defect::FormattedDiskPage, location);
                        P::default()
                    },
                }
            };
            let end = limit.min(text_end);
            push(&mut runs, start, end, properties);
            start = end;
            if start >= text_end {
                break;
            }
        }
        if first < cursor && count > 0 {
            report.record(Defect::RunOrder, location);
        }
        cursor = start;
    }
    if cursor < text_end && budget.reserve_items(&mut runs, 1) {
        push(&mut runs, cursor, text_end, P::default());
    }
    runs
}

fn push<P>(runs: &mut Vec<Run<P>>, start: u32, end: u32, properties: P) {
    if end > start {
        runs.push(Run {
            start,
            end,
            properties,
        });
    }
}

/// The stored property group at `offset` from byte 4 of `page`: its count
/// byte and that many bytes, all before the run count.
fn group(page: &[u8], offset: usize) -> Option<&[u8]> {
    let at = 4 + offset;
    let len = usize::from(*page.get(at).filter(|_| at < COUNT)?);
    let end = at + 1 + len;
    (end <= COUNT).then(|| &page[at + 1..end])
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::package::SourceLimits;

    fn page(first: u32, runs: &[(u32, u16)], groups: &[(usize, &[u8])]) -> Vec<u8> {
        let mut page = vec![0u8; PAGE];
        page[0..4].copy_from_slice(&first.to_le_bytes());
        for (index, (limit, offset)) in runs.iter().enumerate() {
            let at = 4 + index * FOD;
            page[at..at + 4].copy_from_slice(&limit.to_le_bytes());
            page[at + 4..at + 6].copy_from_slice(&offset.to_le_bytes());
        }
        for (offset, bytes) in groups {
            page[4 + offset] = u8::try_from(bytes.len()).unwrap();
            page[5 + offset..5 + offset + bytes.len()].copy_from_slice(bytes);
        }
        page[COUNT] = u8::try_from(runs.len()).unwrap();
        page
    }

    fn read(source: &[u8], pages: std::ops::Range<u16>, end: u32) -> (Vec<Run<u8>>, Report) {
        let mut report = Report::default();
        let mut budget = Budget::new(SourceLimits::default());
        let runs = runs(
            source,
            pages,
            end,
            &mut report,
            &mut budget,
            |bytes, _, _| bytes[0],
        );
        (runs, report)
    }

    #[test]
    fn reads_runs_and_their_groups_in_order() {
        let mut source = vec![0u8; 2 * PAGE];
        source.extend(page(128, &[(130, 100), (140, 0xFFFF)], &[(100, &[7])]));
        let (runs, report) = read(&source, 2..3, 140);
        let spans: Vec<_> = runs
            .iter()
            .map(|r| (r.start, r.end, r.properties))
            .collect();
        assert_eq!(spans, [(128, 130, 7), (130, 140, 0)]);
        assert!(report.tolerance.is_clean());
    }

    #[test]
    fn overlapping_pages_and_bad_groups_are_read_once_and_recorded() {
        let mut source = vec![0u8; 2 * PAGE];
        source.extend(page(128, &[(140, 0xFFFF)], &[]));
        // The second page restarts inside the first and names a group past
        // the run count.
        source.extend(page(130, &[(135, 0xFFFF), (150, 200)], &[]));
        let (runs, report) = read(&source, 2..4, 150);
        let spans: Vec<_> = runs.iter().map(|r| (r.start, r.end)).collect();
        assert_eq!(spans, [(128, 140), (140, 150)]);
        let defects: Vec<_> = report.defects().collect();
        assert!(defects.contains(&Defect::RunOrder));
        assert!(defects.contains(&Defect::FormattedDiskPage));
    }

    #[test]
    fn a_page_whose_run_count_overruns_it_is_skipped() {
        let mut source = vec![0u8; 2 * PAGE];
        let mut bad = page(128, &[], &[]);
        bad[COUNT] = 30;
        source.extend(bad);
        let (runs, report) = read(&source, 2..3, 140);
        assert_eq!(runs.len(), 1, "the text reads as one default run");
        assert_eq!(report.defects().next(), Some(Defect::FormattedDiskPage));
    }
}
