//! PPTX table replay around the decoded-string and history limits.
use super::*;

/// A producer can supply a slide whose grid already exceeds the string
/// budget used when appending the next drawing.
fn grids(rows: &[usize], trailing_box: bool) -> File {
    grids_after(deck(), rows, trailing_box)
}

/// Replace the table of `source` with grids of ten columns.
fn grids_after(mut source: File, rows: &[usize], trailing_box: bool) -> File {
    if trailing_box {
        source = source
            .add(
                SLIDE,
                NewNode::wire("shape")
                    .prop(Key::wire("width"), "3in")
                    .prop(Key::wire("height"), "1in")
                    .prop(Key::wire("text"), "After"),
            )
            .unwrap()
            .file;
    }
    rewrite(&source, |xml| {
        let start = xml.find("<p:graphicFrame ").unwrap();
        let end = xml.find("</p:graphicFrame>").unwrap() + "</p:graphicFrame>".len();
        let frame = &xml[start..end];
        let grid = &frame[frame.find("<a:tblGrid>").unwrap()..frame.find("</a:tbl>").unwrap()];
        let cols = r#"<a:gridCol w="200000"/>"#.repeat(10);
        let cells = "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>λ</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>".repeat(10);
        let row = format!(r#"<a:tr h="350000">{cells}</a:tr>"#);
        let mut frames = String::new();
        for (i, &n) in rows.iter().enumerate() {
            let part = frame
                .replace(r#"id="2""#, &format!(r#"id="{}""#, i + 20))
                .replace("Table 1", &format!("Table {}", i + 1))
                .replace(
                    r#"cx="8229600" cy="741680""#,
                    &format!(r#"cx="2000000" cy="{}""#, 350000 * n),
                )
                .replace(
                    grid,
                    &format!("<a:tblGrid>{cols}</a:tblGrid>{}", row.repeat(n)),
                );
            frames.push_str(&part);
        }
        xml.replace(frame, &frames)
    })
}

#[test]
fn budget_decoded_grid_strings_before_the_next_drawing() {
    for (rows, trailing_box, omitted) in [
        (&[900][..], true, Some(1)),
        (&[880], true, None),
        (&[1000], false, None),
        (&[1000, 2], false, Some(1)),
        (&[500, 500], false, None),
        (&[500, 500, 500], false, Some(2)),
        (&[300, 300, 300], true, Some(3)),
    ] {
        let source = grids(rows, trailing_box);
        let result = replay(&source);
        let kept = rows.len() - usize::from(omitted.is_some());
        assert!(result.get(&format!("{SLIDE}/table[{}]", kept + 1)).is_err());
        if kept != 0 {
            assert!(
                result.get(&format!("{SLIDE}/table[{kept}]")).is_ok(),
                "{rows:?}"
            );
        }
        if trailing_box {
            assert_eq!(
                result
                    .get("/slide[1]/shape[1]")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("After")
            );
        }
        let warnings = table_warnings(&source);
        assert_eq!(warnings.len(), usize::from(omitted.is_some()), "{rows:?}");
        if let Some(index) = omitted {
            assert!(
                warnings[0].contains(&format!("omitted 1 table, first at {SLIDE}/table[{index}]"))
            );
        }
    }
}

#[test]
fn table_prefix_accepts_the_exact_string_limit() {
    // The blank slide and this grid leave 851 decoded bytes before the
    // append. Exercise the inclusive boundary with multibyte cell text.
    let input = grids(&[893], true);
    for padding in [851, 852] {
        let source = rewrite(&input, |xml| {
            xml.replacen(">λ<", &format!(">{}λ<", "x".repeat(padding)), 1)
        });
        assert_eq!(replay(&source).get(TABLE).is_ok(), padding == 851);
    }
}

/// The deck of the grids with a text box ahead of its table.
fn boxed(text: &str, format: &[(&'static str, &str)]) -> File {
    let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
    let slide = NewNode::wire("slide").prop(Key::wire("layout"), "Blank");
    let mut node = NewNode::wire("shape")
        .prop(Key::wire("width"), "3in")
        .prop(Key::wire("height"), "1in")
        .prop(Key::wire("text"), text);
    for (key, value) in format {
        node = node.prop(Key::wire(*key), *value);
    }
    let file = blank.add("/", slide).unwrap().file;
    let file = file.add(SLIDE, node).unwrap().file;
    let table = NewNode::wire("table").prop(Key::wire("data"), "A,B;C,D");
    rewrite(&file.add(SLIDE, table).unwrap().file, |xml| {
        // The grids look for the frame of a deck without a box.
        let at = xml.find("<p:graphicFrame ").unwrap();
        xml[..at].to_owned() + &xml[at..].replacen(r#"id="3""#, r#"id="2""#, 1)
    })
}

/// Each line of a box repeats its formatting, which the dump writes once.
#[test]
fn formatting_repeated_on_every_line_counts_before_the_next_drawing() {
    let font = &[("font", "Arial"), ("color", "336699")][..];
    let link = &[("link", "https://example.org/")][..];
    for (lines, format, kept, omitted) in [
        (2000, font, 400, 600),
        // Links are set after the last append, so these lines still fit
        // at 800 rows. The text alone reaches the limit at 850.
        (1000, link, 800, 850),
        (300, &[("list", "bullet")][..], 850, 870),
    ] {
        let source = boxed(&vec!["x"; lines].join("\n"), format);
        for rows in [kept, omitted] {
            let file = grids_after(source.clone(), &[rows], true);
            assert_eq!(replay(&file).get(TABLE).is_ok(), rows == kept, "{format:?}");
            assert_eq!(table_warnings(&file).len(), usize::from(rows != kept));
        }
    }
}

#[test]
fn a_long_formatted_placeholder_does_not_displace_a_small_table() {
    let slide = NewNode::wire("slide")
        .prop(Key::wire("layout"), "Title and Content")
        .prop(Key::wire("text"), vec!["x"; 1300].join("\n"));
    let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
    let mut file = blank.add("/", slide).unwrap().file;
    for (key, value) in [("font", "Arial"), ("color", "336699")] {
        let props = litchi_ops::Props::new().with(Key::wire(key), value);
        file = file.set("/slide[1]/shape[2]", props).unwrap();
    }
    let table = NewNode::wire("table").prop(Key::wire("data"), "A,B");
    let after = NewNode::wire("shape")
        .prop(Key::wire("width"), "3in")
        .prop(Key::wire("height"), "1in");
    let file = file.add(SLIDE, table).unwrap().file;
    let file = file.add(SLIDE, after).unwrap().file;
    assert!(table_warnings(&file).is_empty());
    assert!(replay(&file).get(TABLE).is_ok());
}

/// The last byte that the dump admits replays, and one more does not: with
/// this byte in the table the replay itself refuses the next drawing.
#[test]
fn tables_beside_formatted_boxes_reach_the_exact_string_limit() {
    let mixed = [
        ("name", "A & B"),
        ("link", "https://example.org/?a=1&b=2"),
        ("tooltip", "more \"text\""),
        ("lineSpacing", "1.5x"),
    ];
    let shape = [
        ("fill", "#FF0000"),
        ("bold", "true"),
        ("geometry", "ellipse"),
    ];
    for (text, format, rows, length) in [
        ("a\nb\u{b}c & d\n\n".repeat(20), &mixed[..], 881, 27369),
        ("λ".to_owned(), &shape[..], 892, 4156),
    ] {
        let source = grids_after(boxed(&text, format), &[rows], true);
        let pad = |n: usize| {
            rewrite(&source, |xml| {
                xml.replacen(
                    ">λ</a:t></a:r></a:p></a:txBody><a:tcPr/>",
                    &format!(">{}</a:t></a:r></a:p></a:txBody><a:tcPr/>", "x".repeat(n)),
                    1,
                )
            })
        };
        assert!(replay(&pad(length)).get(TABLE).is_ok());
        assert!(replay(&pad(length + 1)).get(TABLE).is_err());
        let mut items = pad(length).dump().unwrap().into_items();
        for item in &mut items {
            if item.kind.as_deref() == Some("table")
                && let Some(props) = &mut item.props
            {
                *props = std::mem::take(props)
                    .into_iter()
                    .map(|(key, value)| match value.as_text() {
                        Some(data) if key.as_str() == "data" => (key, format!("x{data}").into()),
                        _ => (key, value),
                    })
                    .collect();
            }
        }
        let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
        assert!(blank.batch(&items, BatchMode::Atomic).is_err());
    }
}

#[test]
fn uniform_run_properties_count_in_each_cell_before_a_later_append() {
    for mark in [r#"b="1""#, r#"sz="2400""#] {
        for rows in [750, 800] {
            let source = rewrite(&grids(&[rows], true), |xml| {
                xml.replace("<a:r>", &format!("<a:r><a:rPr {mark}/>"))
            });
            let output = replay(&source);
            assert_eq!(output.get(TABLE).is_ok(), rows == 750);
            assert_eq!(table_warnings(&source).len(), usize::from(rows == 800));
            assert!(output.get("/slide[1]/shape[1]").is_ok());
        }
    }
}

/// An atomic replay adds adjacent boxes at once and reads the slide before
/// them only. Best effort reads it, and retains it, for each box.
#[test]
fn tables_ahead_of_many_boxes_replay_in_both_modes() {
    for (rows, count, length) in [(600, 75, 20_000), (700, 6, 190_000), (850, 200, 50)] {
        let text = "w".repeat(length);
        let boxes = (0..count).map(|_| {
            let mut item = litchi_ops::BatchItem::new("add");
            item.parent = Some(SLIDE.into());
            item.kind = Some("shape".into());
            item.props = Some(
                litchi_ops::Props::new()
                    .with(Key::wire("width"), "3in")
                    .with(Key::wire("height"), "1in")
                    .with(Key::wire("text"), text.as_str()),
            );
            item
        });
        let file = deck().batch(boxes, BatchMode::Atomic).unwrap().into_file();
        let file = grids_after(file, &[rows], false);
        assert!(replay(&file).get(TABLE).is_err(), "{rows}");
        assert_eq!(table_warnings(&file).len(), 1);
    }
}
