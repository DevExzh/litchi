//! Marker offsets use pixels in VML and EMUs in the worksheet and drawing.
use super::*;

const PARTS: [&str; 2] = ["xl/worksheets/sheet1.xml", "xl/drawings/drawing1.xml"];
const VML: &str = "xl/drawings/vmlDrawing1.vml";

// Zero-based column, horizontal pixels, row, vertical pixels.
type Corner = [u32; 4];

fn marker([col, dx, row, dy]: Corner) -> String {
    format!(
        "<xdr:col>{col}</xdr:col><xdr:colOff>{}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{}</xdr:rowOff>",
        dx * 9525,
        dy * 9525
    )
}

fn vml(from: Corner, to: Corner) -> String {
    let coords = from
        .into_iter()
        .chain(to)
        .map(|n| n.to_string())
        .collect::<Vec<_>>();
    format!("<x:Anchor>{}</x:Anchor>", coords.join(", "))
}

fn object(from: Corner, to: Corner) -> File {
    let mut file = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    let start = [1, 0, 1, 0];
    let end = [6, 0, 7, 0];
    for part in PARTS {
        file = worksheet::change_part(&file, part, |s| {
            s.replace(&marker(start), &marker(from))
                .replace(&marker(end), &marker(to))
        });
    }
    worksheet::change_part(&file, VML, |s| s.replace(&vml(start, end), &vml(from, to)))
}

fn assert_frame(file: &File, from: Corner, to: Corner) {
    for part in PARTS {
        let body = xml(file, &format!("/{part}"));
        for corner in [from, to] {
            assert!(
                body.contains(&marker(corner)),
                "expected {corner:?} in {part}"
            );
        }
    }
    assert!(xml(file, &format!("/{VML}")).contains(&vml(from, to)));
}

const C3: Corner = [2, 0, 2, 0];

#[test]
fn insert_row_at_a_partial_end_in_a_tall_row() {
    let file = object(C3, [4, 0, 5, 50])
        .set("/Sheet1/row[6]", props! {Key::wire("height")=>"45pt"})
        .unwrap();
    for book in [&file, &placement(&file, false)] {
        let moved = run(
            book,
            r#"[{"command":"add","parent":"/Sheet1","type":"row","index":5}]"#,
            BatchMode::Atomic,
        );
        assert_frame(&moved, C3, [4, 0, 6, 30]);
    }
}

#[test]
fn insert_column_at_a_partial_end_in_a_wide_column() {
    let file = object(C3, [5, 120, 5, 0])
        .set("/Sheet1/col[F]", props! {Key::wire("width")=>20})
        .unwrap();
    for book in [&file, &placement(&file, false)] {
        let moved = run(
            book,
            r#"[{"command":"add","parent":"/Sheet1","type":"column","index":5}]"#,
            BatchMode::Atomic,
        );
        assert_frame(&moved, C3, [6, 56, 5, 0]);
    }
}

#[test]
fn delete_row_before_a_shorter_row() {
    let file = object(C3, [4, 0, 5, 16])
        .set("/Sheet1/row[7]", props! {Key::wire("height")=>"3pt"})
        .unwrap();
    let moved = file.remove("/Sheet1/row[6]").unwrap();
    assert_frame(&moved, C3, [4, 0, 6, 12]);
}

#[test]
fn shift_start_into_a_shorter_row_or_narrower_column() {
    let file = object([2, 0, 7, 15], [4, 0, 9, 9])
        .set("/Sheet1/row[7]", props! {Key::wire("height")=>"3pt"})
        .unwrap();
    let moved = run(
        &file,
        &format!("[{}]", UP.replace("B1", "A2:L2")),
        BatchMode::Atomic,
    );
    // Excel keeps the 15-pixel offset but measures from the four-pixel edge.
    assert_frame(&moved, [2, 0, 6, 15], [4, 0, 8, 14]);

    let file = object([7, 15, 2, 0], [9, 9, 4, 0])
        .set("/Sheet1/col[G]", props! {Key::wire("width")=>1})
        .unwrap();
    let moved = run(
        &file,
        &format!("[{}]", LEFT.replace("A2", "B1:B12")),
        BatchMode::Atomic,
    );
    assert_frame(&moved, [6, 15, 2, 0], [8, 58, 4, 0]);
}

#[test]
fn exact_edge_offsets_do_not_move_past_the_boundary() {
    let end = [5, 64, 5, 20];
    let file = object(C3, end)
        .set("/Sheet1/row[6]", props! {Key::wire("height")=>"45pt"})
        .unwrap()
        .set("/Sheet1/col[F]", props! {Key::wire("width")=>20})
        .unwrap();
    let moved = run(
        &file,
        r#"[{"command":"add","parent":"/Sheet1","type":"row","index":5},{"command":"add","parent":"/Sheet1","type":"column","index":5}]"#,
        BatchMode::Atomic,
    );
    assert_frame(&moved, C3, end);
}

#[test]
fn grouped_deletions_keep_the_same_size_as_individual_deletions() {
    let file = object(C3, [4, 0, 5, 50])
        .set("/Sheet1/row[6]", props! {Key::wire("height")=>"45pt"})
        .unwrap();
    let single = file
        .remove("/Sheet1/row[1]")
        .unwrap()
        .remove("/Sheet1/row[5]")
        .unwrap();
    let cmds = r#"[{"command":"remove","path":"/Sheet1/row[1]"},{"command":"remove","path":"/Sheet1/row[5]"}]"#;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let grouped = run(&file, cmds, mode);
        assert_eq!(
            xml(&grouped, "/xl/drawings/drawing1.xml"),
            xml(&single, "/xl/drawings/drawing1.xml")
        );
        assert_frame(&grouped, [2, 0, 1, 0], [4, 0, 6, 10]);
    }
}
