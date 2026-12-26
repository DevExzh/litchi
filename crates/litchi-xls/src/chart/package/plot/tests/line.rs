use super::{FAMILIES, Sample, assert_records, index};
use crate::Color;
use crate::chart::{LineChange, LineDash, LineStyle, LineTarget, PlotChange};

const SHAPE: u16 = 0x08a4;

fn red(width: Option<u32>, dash: LineDash) -> LineChange {
    LineChange::Style(LineStyle {
        color: Color::new(255, 0, 0),
        width,
        dash,
    })
}

fn stream(data: &[u8]) -> &str {
    std::str::from_utf8(&data[24..]).unwrap()
}

#[test]
fn an_axis_line_keeps_excels_checksum_and_effects() {
    let mut sample = Sample::open(FAMILIES, 1);
    let mut expected = sample.records();
    let axis = index(&expected, 0x101d);
    let line = axis + index(&expected[axis..].to_vec(), 0x1007);
    let shape = axis + index(&expected[axis..].to_vec(), SHAPE);
    let target = LineTarget::Axis(0);
    sample.set(PlotChange::Line(
        target,
        red(Some(19_050), LineDash::LongDash),
    ));
    expected[line].1 = vec![255, 0, 0, 0, 1, 0, 0, 0, 4, 0, 10, 0];
    let actual = sample.records();
    let data = &mut expected[shape].1;
    let text = stream(data).to_owned();
    let (head, tail) = text.split_once("<a:ln ").unwrap();
    let (_, tail) = tail.split_once("</a:ln>").unwrap();
    let text = format!(
        "{head}<a:ln w=\"19050\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:prstDash val=\"lgDash\"/></a:ln>{tail}"
    );
    data.truncate(16);
    // [MS-XLS] 2.5.240: index, pattern, weight, automatic, color.
    data.extend(litchi_core::mso_crc32::compute(&[10, 1, 1, 0, 255, 0, 0, 0]).to_le_bytes());
    data.extend((text.len() as u32).to_le_bytes());
    data.extend(text.bytes());
    assert_records(&sample, &expected);
    // Removing the line gives the checksum Excel stores for its own
    // invisible value axis line.
    sample.set(PlotChange::Line(target, LineChange::None));
    let removed = sample.records();
    assert_eq!(removed[line].1, [0, 0, 0, 0, 5, 0, 255, 255, 12, 0, 77, 0]);
    assert_eq!(removed[shape].1[16..20], [0xaa, 0x89, 0x38, 0xe6]);
    assert_eq!(actual.len(), removed.len());
}

#[test]
fn gridlines_come_and_go_with_their_records() {
    let mut sample = Sample::open(FAMILIES, 1);
    let mut expected = sample.records();
    let target = LineTarget::MajorGridlines(1);
    let original = sample.stream.clone();
    sample.set(PlotChange::Line(target, LineChange::Automatic));
    assert_eq!(sample.stream, original);
    sample.set(PlotChange::Line(target, LineChange::None));
    let at = expected
        .iter()
        .position(|r| r.0 == 0x1021 && r.1 == [1, 0])
        .unwrap();
    expected.drain(at..at + 2);
    let shape = expected
        .iter()
        .position(|r| r.0 == SHAPE && r.1[12] == 1)
        .unwrap();
    expected.remove(shape);
    assert_records(&sample, &expected);
    sample.set(PlotChange::Line(target, red(None, LineDash::Solid)));
    expected.insert(at, (0x1021, vec![1, 0]));
    expected.insert(
        at + 1,
        (0x1007, vec![255, 0, 0, 0, 0, 0, 255, 255, 0, 0, 10, 0]),
    );
    assert_records(&sample, &expected);
}

#[test]
fn a_frame_border_shares_the_checksum_with_its_fill() {
    use crate::chart::FrameFill;
    let mut sample = Sample::open(FAMILIES, 1);
    sample.set(PlotChange::Line(
        LineTarget::Chart,
        red(Some(12_700), LineDash::Solid),
    ));
    // The fill reader accepts the stream only with a valid checksum.
    let details = sample.chart().details;
    assert_eq!(details.chart_fill, Some(FrameFill::Background));
    let records = sample.records();
    let frame = index(&records, 0x1032);
    assert_eq!(
        records[frame + 2].1,
        [255, 0, 0, 0, 0, 0, 0, 0, 0, 0, 10, 0]
    );
    let shape = frame + index(&records[frame..].to_vec(), SHAPE);
    assert!(
        stream(&records[shape].1)
            .contains("<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"FF0000\"/>")
    );
}

#[test]
fn a_classic_line_needs_a_palette_color_and_width() {
    let sample = Sample::open("poi/test-data/spreadsheet/50939.xls", 2);
    let refuse = |change| {
        super::plot_replacement(
            &sample.package,
            &sample.stream,
            &sample.location,
            PlotChange::Line(LineTarget::Plot, change),
        )
        .unwrap_err()
        .to_string()
    };
    assert!(refuse(red(Some(19_050), LineDash::Solid)).contains("palette color"));
    assert!(refuse(red(None, LineDash::LongDash)).contains("long dashes"));
}

#[test]
fn an_empty_stream_gives_way_to_the_classic_records() {
    use crate::chart::FrameFill;
    // Excel shows automatic lines and fills while the checksum of an empty
    // stream matches the classic records.
    let line = |target| PlotChange::Line(target, red(Some(25_400), LineDash::Solid));
    let fill = FrameFill::Solid(Color::new(255, 255, 0));
    for (change, owner, context) in [
        (line(LineTarget::Chart), 0x1032, 0),
        (line(LineTarget::MajorGridlines(1)), 0x1021, 1),
        (line(LineTarget::Axis(1)), 0x1021, 0),
        (
            PlotChange::Line(LineTarget::Chart, LineChange::None),
            0x1032,
            0,
        ),
        (PlotChange::ChartFill(fill), 0x1032, 0),
    ] {
        let mut sample = Sample::open("ole/xls/WithThreeCharts.xls", 3);
        let before = sample.records();
        let start = match owner {
            0x1032 => index(&before, owner),
            _ => before
                .iter()
                .position(|r| r.0 == 0x101d && r.1[0] == 1)
                .unwrap(),
        };
        let shape = before[start..]
            .iter()
            .position(|r| r.0 == SHAPE && r.1[12] == context)
            .unwrap();
        assert_eq!(before[start + shape].1.len(), 24);
        sample.set(change);
        let after = sample.records();
        assert_eq!(after[start + shape].1[12..14], [context, 0]);
        assert_eq!(after[start + shape].1[16..], [0; 8]);
        let changed = before.iter().zip(&after).filter(|(a, b)| a != b).count();
        assert_eq!(changed, 2);
    }
}
