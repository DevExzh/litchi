use super::{FAMILIES, Records, Sample, assert_records, index, plot_replacement};
use crate::chart::{AxisChange, AxisCrossing, PlotChange};

const TICK: u16 = 0x101e;
const TEXT: u16 = 0x08a5;

fn axis(sample: &mut Sample, i: usize, change: AxisChange) {
    sample.set(PlotChange::Axis(i, change));
}

/// The position of the nth axis, and a record of a kind after it.
fn after(records: &Records, axis: usize, kind: u16) -> usize {
    let at = (0..records.len())
        .filter(|&i| records[i].0 == 0x101d)
        .nth(axis)
        .unwrap();
    at + index(&records[at..].to_vec(), kind)
}

#[test]
fn excel_hides_an_axis_without_a_line_and_flag() {
    // The hidden secondary axis of the combo chart is Excel's own example.
    let mut sample = Sample::open(FAMILIES, 18);
    let shown: Vec<_> = sample
        .chart()
        .details
        .axes
        .iter()
        .map(|a| a.visible)
        .collect();
    assert_eq!(shown, [true, true, false, true]);
    // Excel still shows an axis that only lacks the flag.
    let at = after(&sample.records(), 0, 0x1007);
    assert_eq!(sample.records()[at].1[4], 0);
    axis(&mut sample, 0, AxisChange::Visible(false));
    let hidden = after(&sample.records(), 2, 0x1007);
    let records = sample.records();
    assert_eq!(records[at].1, records[hidden].1);
    let shape = after(&records, 0, 0x08a4);
    let text = String::from_utf8_lossy(&records[shape].1).into_owned();
    assert!(text.contains("<a:ln><a:noFill/></a:ln>"));
    let checksum = litchi_core::mso_crc32::compute(&[77, 255, 0, 0, 0, 0, 0, 0]);
    assert_eq!(records[shape].1[16..20], checksum.to_le_bytes());

    let mut expected = sample.records();
    expected[hidden].1[8] = 12;
    // Its labels need a font, which hidden axes do not have.
    let font = expected[after(&expected, 0, 0x1026)].clone();
    expected.insert(after(&expected, 2, TICK) + 1, font);
    axis(&mut sample, 2, AxisChange::Visible(true));
    assert_records(&sample, &expected);
    let shown = sample.chart().details.axes;
    assert!(!shown[0].visible && shown[2].visible);
}

#[test]
fn an_axis_without_a_line_record_can_be_hidden() {
    let mut sample = Sample::open("poi/test-data/spreadsheet/50939.xls", 2);
    let before = sample.stream.clone();
    axis(&mut sample, 0, AxisChange::Visible(true));
    assert_eq!(sample.stream, before);
    let mut expected = sample.records();
    let at = after(&expected, 0, TICK) + 1;
    expected.insert(at, (0x1021, vec![0, 0]));
    expected.insert(
        at + 1,
        (0x1007, vec![0, 0, 0, 0, 5, 0, 255, 255, 8, 0, 77, 0]),
    );
    axis(&mut sample, 0, AxisChange::Visible(false));
    assert!(!sample.chart().details.axes[0].visible);
    assert_records(&sample, &expected);
}

#[test]
fn ticks_and_labels_change_single_bytes() {
    let mut sample = Sample::open(FAMILIES, 1);
    let mut expected = sample.records();
    let tick = after(&expected, 1, TICK);
    expected[tick].1[..3].copy_from_slice(&[3, 1, 2]);
    axis(&mut sample, 1, AxisChange::MajorTick(3));
    axis(&mut sample, 1, AxisChange::MinorTick(1));
    axis(&mut sample, 1, AxisChange::Labels(2));
    assert_records(&sample, &expected);
    assert_eq!(sample.chart().details.axes[1].ticks, Some([3, 1, 2]));
}

#[test]
fn a_category_axis_is_crossed_by_number_or_at_its_end() {
    let mut sample = Sample::open(FAMILIES, 1);
    let original = sample.stream.clone();
    let expected = sample.records();
    let range = after(&expected, 0, 0x1020);
    let extra = after(&expected, 0, 0x1062);
    for (to, start, flags, automatic) in [
        (AxisCrossing::Maximum, 1, 3, 0xef),
        (AxisCrossing::At(4.0), 4, 1, 0xaf),
        (AxisCrossing::Automatic, 1, 1, 0xef),
    ] {
        axis(&mut sample, 0, AxisChange::Crossing(to));
        let mut expected = expected.clone();
        expected[range].1 = vec![start, 0, 1, 0, 1, 0, flags, 0];
        expected[extra].1[16] = automatic;
        assert_records(&sample, &expected);
        assert_eq!(sample.chart().details.axes[0].crossing, Some(to));
    }
    axis(&mut sample, 0, AxisChange::Between(false));
    assert_eq!(sample.chart().details.axes[0].between, Some(false));
    axis(&mut sample, 0, AxisChange::Between(true));
    assert_eq!(sample.stream, original);
}

#[test]
fn a_value_axis_is_crossed_at_a_value() {
    // The horizontal axis of a scatter chart holds values.
    let mut sample = Sample::open(FAMILIES, 6);
    let original = sample.stream.clone();
    let mut expected = sample.records();
    let range = after(&expected, 0, 0x101f);
    axis(&mut sample, 0, AxisChange::Crossing(AxisCrossing::At(2.5)));
    expected[range].1[32..41].copy_from_slice(&[0, 0, 0, 0, 0, 0, 4, 0x40, 0x0f]);
    assert_records(&sample, &expected);
    axis(
        &mut sample,
        0,
        AxisChange::Crossing(AxisCrossing::Automatic),
    );
    assert_eq!(sample.stream, original);
}

#[test]
fn a_logarithmic_scale_stores_exponents() {
    let mut sample = Sample::open(FAMILIES, 1);
    let original = sample.stream.clone();
    let mut expected = sample.records();
    let range = after(&expected, 1, 0x101f);
    axis(
        &mut sample,
        1,
        AxisChange::Crossing(AxisCrossing::At(1000.0)),
    );
    axis(&mut sample, 1, AxisChange::Logarithmic(true));
    expected[range].1[32..41].copy_from_slice(&[0, 0, 0, 0, 0, 0, 8, 0x40, 0x2f]);
    assert_records(&sample, &expected);
    let settings = &sample.chart().details.axes[1];
    assert_eq!(settings.log_base, Some(10.0));
    assert_eq!(settings.crossing, Some(AxisCrossing::At(1000.0)));
    axis(&mut sample, 1, AxisChange::Logarithmic(false));
    axis(
        &mut sample,
        1,
        AxisChange::Crossing(AxisCrossing::Automatic),
    );
    assert_eq!(sample.stream, original);
}

#[test]
fn an_angle_keeps_the_text_stream_valid() {
    // Excel stored both checksums for the same font in this workbook: the
    // first for labels at 0 degrees, the second for labels turned by 45.
    let mut sample = Sample::open(FAMILIES, 1);
    let mut expected = sample.records();
    let tick = after(&expected, 0, TICK);
    let text = after(&expected, 0, TEXT);
    assert_eq!(expected[text].1[12..16], [0xcc, 0x05, 0x40, 0x68]);
    assert_eq!(sample.chart().details.axes[0].rotation, None);
    axis(&mut sample, 0, AxisChange::Rotation(-45));
    expected[tick].1[28] = 45;
    expected[text].1[12..16].copy_from_slice(&[0x70, 0xd0, 0x7e, 0x85]);
    let old = b"rot=\"-60000000\"";
    let data = &mut expected[text].1;
    let at = data.windows(old.len()).position(|w| w == old).unwrap();
    data.splice(at..at + old.len(), *b"rot=\"-2700000\"");
    let size = (data.len() - 20) as u32;
    data[16..20].copy_from_slice(&size.to_le_bytes());
    assert_records(&sample, &expected);
    assert_eq!(sample.chart().details.axes[0].rotation, Some(-45.0));

    axis(&mut sample, 0, AxisChange::Rotation(90));
    let records = sample.records();
    assert_eq!(records[tick].1[24], 12);
    assert_eq!(records[tick].1[28..], [180, 0]);
    assert_eq!(sample.chart().details.axes[0].rotation, Some(90.0));
    // An angle of 0 matches Excel's checksum for the unturned labels again.
    axis(&mut sample, 0, AxisChange::Rotation(0));
    assert_eq!(sample.records()[text].1[12..16], [0xcc, 0x05, 0x40, 0x68]);
}

#[test]
fn a_label_interval_replaces_the_automatic_one() {
    let mut sample = Sample::open(FAMILIES, 1);
    let mut expected = sample.records();
    assert_eq!(sample.chart().details.axes[0].label_interval, None);
    axis(&mut sample, 0, AxisChange::LabelInterval(3));
    axis(&mut sample, 0, AxisChange::LabelOffset(250));
    let settings = &sample.chart().details.axes[0];
    assert_eq!(settings.label_interval, Some(3));
    assert_eq!(settings.label_offset, Some(250));
    let range = after(&expected, 0, 0x1020);
    expected[range].1[2] = 3;
    let labels = after(&expected, 0, 0x0856);
    expected[labels].1[4..6].copy_from_slice(&[250, 0]);
    // Excel ignores the stored interval while the chain has its token.
    let chain = range
        + expected[range..]
            .iter()
            .position(|r| r.0 == 0x089e && r.1[22] == 0x51)
            .unwrap();
    expected[chain].1.drain(20..28);
    expected[chain].1[12] = 12;
    assert_records(&sample, &expected);
    axis(&mut sample, 0, AxisChange::LabelInterval(1));
    axis(&mut sample, 0, AxisChange::LabelOffset(100));
    expected[range].1[2] = 1;
    expected[labels].1[4] = 100;
    assert_records(&sample, &expected);
}

/// The chain that Excel saves for a logarithmic axis: the maximum, the minimum
/// and the base, when they are needed.
fn chain(values: &[(u8, f64)]) -> (u16, Vec<u8>) {
    let mut data = vec![0x9e, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
    data.extend([4 + 16 * values.len() as u8, 0, 0, 0, 0, 0, 1, 0]);
    for &(tag, value) in values {
        data.extend([3, 0, tag, 0, 0, 0, 0, 0]);
        data.extend(value.to_le_bytes());
    }
    data.extend([0; 4]);
    (0x089e, data)
}

fn refused(sample: &Sample, change: AxisChange) -> String {
    let change = PlotChange::Axis(1, change);
    plot_replacement(&sample.package, &sample.stream, &sample.location, change)
        .unwrap_err()
        .to_string()
}

#[test]
fn a_logarithmic_axis_keeps_bounds_between_powers_of_ten() {
    let mut sample = Sample::open(FAMILIES, 1);
    let mut expected = sample.records();
    let range = after(&expected, 1, 0x101f);
    let end = after(&expected, 1, 0x0853);
    axis(&mut sample, 1, AxisChange::Bounds([Some(2.0), Some(500.0)]));
    axis(&mut sample, 1, AxisChange::Logarithmic(true));
    // Excel ignores the chain unless the exponents are rounded up.
    expected[range].1[..8].copy_from_slice(&1_f64.to_le_bytes());
    expected[range].1[8..16].copy_from_slice(&3_f64.to_le_bytes());
    expected[range].1[40] = 0x3c;
    expected.insert(end, chain(&[(0x55, 500.0), (0x56, 2.0)]));
    assert_records(&sample, &expected);
    let settings = &sample.chart().details.axes[1];
    assert_eq!(settings.bounds, [Some(2.0), Some(500.0)]);
    assert_eq!(settings.log_base, Some(10.0));
    let before = sample.stream.clone();
    axis(&mut sample, 1, AxisChange::Bounds([Some(2.0), None]));
    assert_eq!(sample.stream, before);

    axis(&mut sample, 1, AxisChange::Bounds([None, Some(0.1 * 1e4)]));
    expected[end] = chain(&[(0x55, 1000.0), (0x56, 2.0)]);
    assert_records(&sample, &expected);
    axis(&mut sample, 1, AxisChange::Bounds([Some(0.01), None]));
    expected.remove(end);
    expected[range].1[..8].copy_from_slice(&(-2_f64).to_le_bytes());
    assert_records(&sample, &expected);
    assert_eq!(
        sample.chart().details.axes[1].bounds,
        [Some(0.01), Some(1000.0)]
    );
    // Excel ignores a chain without the token of an explicit bound, and does
    // not open files with a negative zero.
    for (bounds, exponents) in [([0.5, 10.0], [0_f64, 1.0]), ([1.0, 500.0], [0.0, 3.0])] {
        let [min, max] = bounds;
        axis(&mut sample, 1, AxisChange::Bounds(bounds.map(Some)));
        let records = sample.records();
        assert_eq!(records[end], chain(&[(0x55, max), (0x56, min)]));
        assert_eq!(records[range].1[..8], exponents[0].to_le_bytes());
        assert_eq!(records[range].1[8..16], exponents[1].to_le_bytes());
        let settings = &sample.chart().details.axes[1];
        assert_eq!(settings.bounds, bounds.map(Some));
    }
    axis(&mut sample, 1, AxisChange::Bounds([Some(5.0), Some(7.0)]));
    axis(&mut sample, 1, AxisChange::Logarithmic(false));
    expected[range].1[..8].copy_from_slice(&5_f64.to_le_bytes());
    expected[range].1[8..16].copy_from_slice(&7_f64.to_le_bytes());
    expected[range].1[40] = 0x1c;
    assert_records(&sample, &expected);
}

#[test]
fn other_bases_and_their_bounds_come_from_excels_chain() {
    // Excel stores base 2 from 4 to 64 as the exponents 1 and 2 with this chain.
    let mut sample = Sample::open(FAMILIES, 1);
    let mut expected = sample.records();
    let range = after(&expected, 1, 0x101f);
    let end = after(&expected, 1, 0x0853);
    let at = sample.ranges()[range].body_start;
    sample.stream[at..at + 8].copy_from_slice(&1_f64.to_le_bytes());
    sample.stream[at + 8..at + 16].copy_from_slice(&2_f64.to_le_bytes());
    sample.stream[at + 40] = 0x3c;
    let at = sample.ranges()[end].start;
    let mut bytes = Vec::from([0x9e, 8, 72, 0]);
    bytes.extend(chain(&[(0x55, 64.0), (0x56, 4.0), (0, 2.0)]).1);
    sample.replace(at..at, &bytes);
    let settings = &sample.chart().details.axes[1];
    assert_eq!(settings.bounds, [Some(4.0), Some(64.0)]);
    assert_eq!(settings.log_base, Some(2.0));
    // Excel shows the exponents when one of them does not fit the chain.
    let at = sample.ranges()[range].body_start;
    for (exponent, bounds, base) in [(0_f64, [1.0, 100.0], 10.0), (1.0, [4.0, 64.0], 2.0)] {
        sample.stream[at..at + 8].copy_from_slice(&exponent.to_le_bytes());
        let settings = &sample.chart().details.axes[1];
        assert_eq!(settings.bounds, bounds.map(Some));
        assert_eq!(settings.log_base, Some(base));
    }

    axis(&mut sample, 1, AxisChange::Bounds([None, Some(100.0)]));
    expected[range].1[..8].copy_from_slice(&1_f64.to_le_bytes());
    expected[range].1[8..16].copy_from_slice(&2_f64.to_le_bytes());
    expected[range].1[40] = 0x3c;
    expected.insert(end, chain(&[(0x55, 100.0), (0x56, 4.0), (0, 2.0)]));
    assert_records(&sample, &expected);
    axis(&mut sample, 1, AxisChange::Logarithmic(true));
    expected[end] = chain(&[(0x55, 100.0), (0x56, 4.0)]);
    assert_records(&sample, &expected);
    axis(&mut sample, 1, AxisChange::Logarithmic(false));
    let settings = &sample.chart().details.axes[1];
    assert_eq!(settings.bounds, [Some(4.0), Some(100.0)]);
    assert_eq!(settings.log_base, None);
}

#[test]
fn logarithmic_axes_refuse_what_excel_cannot_show() {
    let mut sample = Sample::open(FAMILIES, 1);
    let three = AxisChange::Crossing(AxisCrossing::At(3.0));
    axis(&mut sample, 1, three);
    assert!(refused(&sample, AxisChange::Logarithmic(true)).contains("power of ten"));
    axis(&mut sample, 1, AxisChange::Crossing(AxisCrossing::At(0.1)));
    axis(&mut sample, 1, AxisChange::Logarithmic(true));
    assert_eq!(
        sample.chart().details.axes[1].crossing,
        Some(AxisCrossing::At(0.1))
    );
    assert!(refused(&sample, three).contains("power of ten"));
    let bounds = AxisChange::Bounds([Some(0.0), None]);
    assert!(refused(&sample, bounds).contains("greater than 0"));
    let bounds = AxisChange::Bounds([Some(50.0), Some(50.0)]);
    assert!(refused(&sample, bounds).contains("minimum below the maximum"));

    // A chart without extended records has no place for the chain.
    let mut classic = Sample::open("ole/xls/SimpleChart.xls", 1);
    axis(
        &mut classic,
        1,
        AxisChange::Bounds([Some(10.0), Some(500.0)]),
    );
    assert!(refused(&classic, AxisChange::Logarithmic(true)).contains("powers of ten"));
    axis(&mut classic, 1, AxisChange::Bounds([None, Some(100.0)]));
    axis(&mut classic, 1, AxisChange::Logarithmic(true));
    assert_eq!(
        classic.chart().details.axes[1].bounds,
        [Some(10.0), Some(100.0)]
    );
}

#[test]
fn an_angle_replaces_a_text_stream_that_only_holds_a_checksum() {
    let mut sample = Sample::open("ole/xls/WithChart.xls", 2);
    let mut expected = sample.records();
    let tick = after(&expected, 0, TICK);
    let text = after(&expected, 0, TEXT);
    assert_eq!(expected[text].1.len(), 20);
    // Excel shows automatic angles while the checksum of the stream matches.
    assert_eq!(sample.chart().details.axes[0].rotation, None);
    for degrees in [0, -45] {
        axis(&mut sample, 0, AxisChange::Rotation(degrees));
        let settings = &sample.chart().details.axes[0];
        assert_eq!(settings.rotation, Some(f64::from(degrees)));
    }
    expected[tick].1[24] &= !0x3c;
    expected[tick].1[28] = 45;
    expected[text].1[12..16].fill(0);
    assert_records(&sample, &expected);
}

#[test]
fn an_axis_is_never_crossed_at_a_negative_zero() {
    let mut sample = Sample::open(FAMILIES, 6);
    axis(&mut sample, 0, AxisChange::Crossing(AxisCrossing::At(-0.0)));
    let range = after(&sample.records(), 0, 0x101f);
    assert_eq!(sample.records()[range].1[32..40], [0; 8]);
}

#[test]
fn a_label_interval_ends_the_automatic_choice() {
    let mut sample = Sample::open(FAMILIES, 1);
    let labels = after(&sample.records(), 0, 0x0856);
    let at = sample.ranges()[labels].body_start;
    sample.stream[at + 8] |= 1;
    for n in [1, 3] {
        axis(&mut sample, 0, AxisChange::LabelInterval(n));
        assert_eq!(sample.records()[labels].1[8] & 1, 0);
        let settings = &sample.chart().details.axes[0];
        assert_eq!(settings.label_interval, Some(n));
    }
}

/// The numbers of the ValueRange record of the axis at `i`.
fn numbers(sample: &Sample, i: usize) -> [f64; 5] {
    let records = sample.records();
    let data = &records[after(&records, i, 0x101f)].1;
    std::array::from_fn(|i| f64::from_le_bytes(data[i * 8..][..8].try_into().unwrap()))
}

#[test]
fn a_new_scale_leaves_no_number_of_the_old_one() {
    let on = AxisChange::Logarithmic(true);
    for at in [0.0, -0.0, -5.0] {
        let mut sample = Sample::open(FAMILIES, 6);
        axis(&mut sample, 0, AxisChange::Crossing(AxisCrossing::At(at)));
        axis(&mut sample, 0, on);
        let settings = &sample.chart().details.axes[0];
        assert_eq!(settings.crossing, Some(AxisCrossing::At(0.0)));
        // Excel stores the same number.
        assert_eq!(numbers(&sample, 0), [0.0, 0.0, 0.0, 0.0, -2_147_483_648.0]);
        axis(&mut sample, 0, AxisChange::Logarithmic(false));
        assert_eq!(numbers(&sample, 0).map(f64::to_bits), [0; 5]);
    }
    // Automatic values and a crossing at the maximum are not converted.
    let mut sample = Sample::open(FAMILIES, 6);
    let at = sample.ranges()[after(&sample.records(), 0, 0x101f)].body_start;
    for (i, n) in [f64::NAN, 1000.0, f64::INFINITY, -0.0, -3.0]
        .into_iter()
        .enumerate()
    {
        sample.stream[at + i * 8..][..8].copy_from_slice(&n.to_le_bytes());
    }
    sample.stream[at + 40] = 0x8f;
    let mut linear = sample.stream.clone();
    axis(&mut sample, 0, on);
    assert_eq!(numbers(&sample, 0).map(f64::to_bits), [0; 5]);
    std::mem::swap(&mut sample.stream, &mut linear);
    axis(
        &mut sample,
        0,
        AxisChange::Crossing(AxisCrossing::Automatic),
    );
    axis(&mut sample, 0, AxisChange::Bounds([Some(-0.0), None]));
    assert!(numbers(&sample, 0).iter().all(|n| n.is_finite()));
    assert_eq!(numbers(&sample, 0)[0].to_bits(), 0);

    // Exponents outside the range of a number have no linear value.
    axis(&mut sample, 0, AxisChange::Bounds([Some(1.0), None]));
    axis(&mut sample, 0, on);
    for (i, n) in [(1, 1000.0_f64), (4, 1000.0)] {
        sample.stream[at + i * 8..][..8].copy_from_slice(&n.to_le_bytes());
    }
    sample.stream[at + 40] = 0x2d;
    let settings = &sample.chart().details.axes[0];
    assert_eq!((settings.bounds, settings.crossing), ([None; 2], None));
    axis(&mut sample, 0, AxisChange::Logarithmic(false));
    assert_eq!(numbers(&sample, 0).map(f64::to_bits), [0; 5]);
    assert_eq!(
        sample.chart().details.axes[0].crossing,
        Some(AxisCrossing::Automatic)
    );
}

#[test]
fn every_power_of_ten_is_a_logarithmic_crossing() {
    let mut sample = Sample::open(FAMILIES, 6);
    axis(&mut sample, 0, AxisChange::Logarithmic(true));
    for n in [-307, -23, -5, 0, 22, 23, 100, 300, 308] {
        let value = format!("1e{n}").parse().unwrap();
        let to = AxisCrossing::At(value);
        axis(&mut sample, 0, AxisChange::Crossing(to));
        assert_eq!(numbers(&sample, 0)[4], f64::from(n));
        assert_eq!(sample.chart().details.axes[0].crossing, Some(to));
    }
    axis(&mut sample, 0, AxisChange::Crossing(AxisCrossing::At(0.0)));
    assert_eq!(numbers(&sample, 0)[4], -2_147_483_648.0);
    for n in [-1.0, f64::INFINITY, f64::NAN, 5e-324] {
        let change = PlotChange::Axis(0, AxisChange::Crossing(AxisCrossing::At(n)));
        plot_replacement(&sample.package, &sample.stream, &sample.location, change).unwrap_err();
    }
}
