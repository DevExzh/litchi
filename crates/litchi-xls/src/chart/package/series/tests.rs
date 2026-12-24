use super::*;
use crate::chart::wire::record;

#[test]
fn inherited_automatic_markers_follow_the_plot_order() {
    let mut marker = [0; 20];
    marker[8..12].copy_from_slice(&[2, 0, 1, 0]);
    let mut stream = Vec::new();
    let mut push = |kind, data: &[u8]| stream.extend(record(kind, data).unwrap());
    // The last series has no DataFormat and follows its position.
    for (index, order) in [(0, Some(1)), (1, Some(0)), (2, Some(11)), (3, None)] {
        push(SERIES, &[0; 12]);
        push(BEGIN, &[]);
        if let Some(order) = order {
            push(DATA_FORMAT, &[255, 255, index, 0, order, 0, 0, 0]);
            push(BEGIN, &[]);
            push(END, &[]);
        }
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
    assert_eq!(symbols, [1, 2, 3, 4]);
    assert!(details.iter().all(|d| d.inherited && d.marker_auto));
}
