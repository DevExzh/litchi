use super::*;
use crate::chart::wire::record;

#[test]
fn series_without_a_format_take_the_automatic_marker_of_their_position() {
    let mut marker = [0; 20];
    marker[8..12].copy_from_slice(&[2, 0, 1, 0]);
    let mut stream = Vec::new();
    let mut push = |kind, data: &[u8]| stream.extend(record(kind, data).unwrap());
    for _ in 0..3 {
        push(SERIES, &[0; 12]);
        push(BEGIN, &[]);
        push(SER_TO_CRT, &[0, 0]);
        push(END, &[]);
    }
    push(CHART_FORMAT, &[0; 20]);
    push(BEGIN, &[]);
    push(DATA_FORMAT, &[0, 0, 0, 0, 0xfd, 0xff, 0, 0]);
    push(BEGIN, &[]);
    push(MARKER_FORMAT, &marker);
    push(END, &[]);
    push(END, &[]);
    let records = ranges_with(&stream, 100).unwrap();
    let details = project(&stream, &records);
    let symbols: Vec<u16> = details.iter().map(|d| d.marker.unwrap().0).collect();
    assert_eq!(symbols, [2, 1, 3]);
    assert!(details.iter().all(|d| d.inherited && d.marker_auto));
}
