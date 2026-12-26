use super::*;
use crate::chart::wire::{AREA_FORMAT, LEGEND, PLOT_AREA};
use std::path::Path;

mod axis;
mod line;

const FAMILIES: &str = "microsoft-office/excel/excel-chart-families.xls";
const FRT: u16 = 0x089e;
type Records = Vec<(u16, Vec<u8>)>;

// Keep the wire assertions independent of the property reader. Compare the
// entire chart including record order, sizes and all unaffected records.
struct Sample {
    package: Package,
    location: Location,
    stream: Vec<u8>,
}

impl Sample {
    fn open(file: &str, sheet: usize) -> Self {
        let path = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(file);
        let package = Package::from_bytes(&std::fs::read(path).unwrap()).unwrap();
        let location = package.sheet_charts(sheet - 1).unwrap().remove(0).location;
        let stream = package.workbook_stream().unwrap().to_vec();
        Self {
            package,
            location,
            stream,
        }
    }

    fn chart(&self) -> super::super::StoredChart {
        selected_chart(&self.stream, &self.location, Limits::default()).unwrap()
    }

    fn ranges(&self) -> Vec<Range> {
        let chart = self.chart();
        let mut records = ranges_with(&self.stream[chart.start..chart.end], 10000).unwrap();
        for r in &mut records {
            r.start += chart.start;
            r.body_start += chart.start;
            r.end += chart.start;
        }
        records
    }

    fn records(&self) -> Records {
        self.ranges()
            .iter()
            .map(|r| (r.kind, self.stream[r.body_start..r.end].to_vec()))
            .collect()
    }

    fn token(&self, parent: u8) -> Range {
        self.ranges()
            .into_iter()
            .find(|r| r.kind == FRT && self.stream[r.body_start + 18] == parent)
            .unwrap()
    }

    // The test edits the Workbook stream directly so it can also exercise
    // noncanonical producer bytes without re-encoding the CFB container.
    fn replace(&mut self, range: std::ops::Range<usize>, bytes: &[u8]) {
        for (slot, offset) in super::super::bindings(&self.stream).unwrap().0 {
            if offset >= range.end {
                let next = (offset - range.len() + bytes.len()) as u32;
                self.stream[slot..slot + 4].copy_from_slice(&next.to_le_bytes());
            }
        }
        self.stream.splice(range, bytes.iter().copied());
    }

    fn set(&mut self, change: PlotChange) {
        let patch = plot_replacement(&self.package, &self.stream, &self.location, change).unwrap();
        if let Some((range, bytes)) = patch {
            self.replace(range, &bytes);
        }
    }
}

fn index(records: &Records, kind: u16) -> usize {
    records.iter().position(|r| r.0 == kind).unwrap()
}

fn assert_records(actual: &Sample, expected: &Records) {
    let records = actual.records();
    assert_eq!(records.len(), expected.len());
    for (i, (got, want)) in records.iter().zip(expected).enumerate() {
        assert_eq!(got, want, "chart record at index {i}");
    }
}

#[test]
fn excel_legend_coordinates_flags_checksum_and_overlay() {
    // Excel uses a vertical dock on excel-pivot-controls.xls and horizontal
    // docks on the first two charts here. The checksum includes Pos.x and y.
    for (sheet, side, legend, pos, checksum) in [
        (
            1,
            3,
            [
                184, 11, 0, 0, 213, 2, 0, 0, 246, 9, 0, 0, 81, 2, 0, 0, 3, 1, 31, 0,
            ],
            [
                5, 0, 2, 0, 184, 11, 0, 0, 213, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            ],
            [147, 9, 0, 0, 6, 0],
        ),
        (
            2,
            2,
            [
                230, 2, 0, 0, 0, 0, 0, 0, 212, 9, 0, 0, 31, 1, 0, 0, 2, 1, 15, 0,
            ],
            [
                5, 0, 1, 0, 230, 2, 0, 0, 0, 0, 0, 0, 222, 0, 0, 0, 15, 0, 0, 0,
            ],
            [55, 2, 0, 0, 4, 0],
        ),
    ] {
        let mut sample = Sample::open(FAMILIES, sheet);
        let at = sample.token(15).body_start;
        sample.stream[at + 17] = 0x4b;
        sample.stream[at + 21] = 0xa3;
        sample.stream[at + 25] = 0xf9;
        assert_eq!(sample.chart().details.legend_overlay, Some(false));
        let mut expected = sample.records();
        let i = index(&expected, LEGEND);
        expected[i].1 = legend.to_vec();
        expected[i + 2] = (0x104f, pos.to_vec());
        let layout = expected[i..].iter_mut().find(|v| v.0 == 0x89d).unwrap();
        layout.1[12..18].copy_from_slice(&checksum);
        let overlay = expected[i..].iter_mut().find(|v| v.0 == FRT).unwrap();
        overlay.1[16..26].copy_from_slice(&[0, 0x4b, 15, 0, 2, 0xa3, 47, 0, 1, 0xf9]);
        sample.set(PlotChange::Legend(side));
        sample.set(PlotChange::LegendOverlay(true));
        assert_records(&sample, &expected);
    }
}

#[test]
fn unused_legend_bytes_neither_change_the_checksum_nor_get_lost() {
    let mut sample = Sample::open(FAMILIES, 1);
    let ranges = sample.ranges();
    let i = ranges.iter().position(|r| r.kind == LEGEND).unwrap();
    let (legend, pos) = (ranges[i].body_start, ranges[i + 2].body_start);
    // The extended layout owns the side; this byte and the upper half of
    // each Pos coordinate have no meaning.
    sample.stream[legend + 16] = 0x4b;
    for (at, bytes) in [(6, [0x4b, 0xa3]), (14, [0xf9, 0x14]), (18, [0x5d, 1])] {
        sample.stream[pos + at..pos + at + 2].copy_from_slice(&bytes);
    }
    // Excel sign-extends a negative offset. Correct the checksum for y1 = -6.
    sample.stream[pos + 8..pos + 12].copy_from_slice(&[0xfa, 255, 255, 255]);
    let layout = ranges[i..].iter().find(|r| r.kind == 0x89d).unwrap();
    let checksum = layout.body_start + 12;
    sample.stream[checksum..checksum + 4].copy_from_slice(&[0xce, 0xfd, 255, 255]);
    let before = sample.stream.clone();
    sample.set(PlotChange::Legend(0));
    assert!(before == sample.stream);

    let mut expected = sample.records();
    expected[i].1 = vec![
        184, 11, 0, 0, 213, 2, 0, 0, 246, 9, 0, 0, 81, 2, 0, 0, 3, 1, 31, 0,
    ];
    expected[i + 2].1 = vec![
        5, 0, 2, 0, 184, 11, 0x4b, 0xa3, 213, 2, 0, 0, 0, 0, 0xf9, 0x14, 0, 0, 0x5d, 1,
    ];
    let layout = expected[i..].iter_mut().find(|v| v.0 == 0x89d).unwrap();
    layout.1[12..18].copy_from_slice(&[147, 9, 0, 0, 6, 0]);
    sample.set(PlotChange::Legend(3));
    assert_records(&sample, &expected);
}

#[test]
fn excel_classic_and_extended_frame_bytes() {
    let mut classic = Sample::open("ole/xls/SimpleChart.xls", 1);
    let mut expected = classic.records();
    let plot = index(&expected, PLOT_AREA);
    expected[plot + 4] = (
        AREA_FORMAT,
        vec![255, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 10, 0, 79, 0],
    );
    classic.set(PlotChange::PlotFill(FrameFill::Solid(Color::new(
        255, 0, 0,
    ))));
    assert_records(&classic, &expected);

    let mut sample = Sample::open(FAMILIES, 1);
    let at = sample
        .ranges()
        .into_iter()
        .find(|r| r.kind == 0x8a4)
        .unwrap()
        .body_start;
    sample.stream[at + 14..at + 16].copy_from_slice(&[0x24, 0x57]);
    assert_eq!(
        sample.chart().details.chart_fill,
        Some(FrameFill::Background)
    );
    let mut expected = sample.records();
    let area = index(&expected, AREA_FORMAT);
    expected[area].1 = vec![0, 102, 204, 0, 0, 0, 0, 0, 1, 0, 0, 0, 30, 0, 77, 0];
    let shape = index(&expected, 0x8a4);
    let body = &mut expected[shape].1;
    body[16..24].copy_from_slice(&[0x7b, 0xa8, 0xc7, 0xba, 0x7b, 1, 0, 0]);
    let original = br#"<a:schemeClr val="bg1"/>"#;
    let offset = body
        .windows(original.len())
        .position(|w| w == original)
        .unwrap();
    body.splice(
        offset..offset + original.len(),
        br#"<a:srgbClr val="2255CC"/>"#.iter().copied(),
    );
    // Same PlotArea and Frame order as WithChart.xls.
    let before = index(&expected, CHART_FORMAT);
    expected.splice(
        before..before,
        [
            (0x1035, vec![]),
            (0x1032, vec![0, 0, 2, 0]),
            (0x1033, vec![]),
            (0x1007, vec![0, 0, 0, 0, 5, 0, 255, 255, 8, 0, 77, 0]),
            (
                0x100a,
                vec![255, 255, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 13, 0, 77, 0],
            ),
            (0x1034, vec![]),
        ],
    );
    sample.set(PlotChange::ChartFill(FrameFill::Solid(Color::new(
        34, 85, 204,
    ))));
    sample.set(PlotChange::PlotFill(FrameFill::Solid(Color::new(
        255, 255, 0,
    ))));
    assert_records(&sample, &expected);
}

#[test]
fn excel_group_and_point_fields() {
    use PlotChange::*;
    for (sheet, kind, changes, body) in [
        (
            3,
            PIE,
            vec![FirstSliceAngle(65), Explosion(25)],
            vec![65, 0, 0, 0, 0, 0],
        ),
        (
            14,
            PIE,
            vec![FirstSliceAngle(85), HoleSize(66)],
            vec![85, 0, 66, 0, 0, 0],
        ),
        (7, SCATTER, vec![BubbleScale(150)], vec![150, 0, 1, 0, 1, 0]),
        (
            10,
            0x103a,
            vec![GapDepth(210)],
            vec![20, 0, 15, 0, 30, 0, 210, 0, 100, 0, 210, 0, 22, 0],
        ),
    ] {
        let mut sample = Sample::open(FAMILIES, sheet);
        let mut expected = sample.records();
        let i = index(&expected, kind);
        expected[i].1 = body;
        if sheet == 3 {
            for (_, value) in expected.iter_mut().filter(|r| r.0 == PIE_FORMAT) {
                *value = vec![25, 0];
            }
        }
        for change in changes {
            sample.set(change);
        }
        assert_records(&sample, &expected);
    }
}

mod blanks;

#[test]
fn a_new_legend_is_placed_and_sized_automatically() {
    for (side, x, y, flags) in [
        (0, 1000_u32, 3700_u32, 15),
        (1, 3200, 0, 31),
        (2, 1000, 0, 15),
        (3, 3200, 1400, 31),
        (4, 0, 1400, 31),
    ] {
        let mut sample = Sample::open(FAMILIES, 1);
        sample.set(PlotChange::Legend(5));
        sample.set(PlotChange::Legend(side));
        let records = sample.records();
        let legend = &records[index(&records, LEGEND)].1;
        assert_eq!(legend[..4], x.to_le_bytes());
        assert_eq!(legend[4..8], y.to_le_bytes());
        assert_eq!(legend[16..], [side, 1, flags, 0]);
    }
}
