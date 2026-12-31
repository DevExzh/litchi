//! PPTX table replay around the string and history limits.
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
        (&[1000, 2][..], false, Some(1)),
        (&[300, 300, 300], true, Some(1)),
        (&[300, 300, 300, 1], false, Some(1)),
        (&[450, 450], false, None),
        (&[450, 450], true, Some(1)),
    ] {
        let source = grids(rows, trailing_box);
        let (result, warnings) = replay_with_warnings(&source);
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
        assert_eq!(warnings.len(), usize::from(omitted.is_some()), "{rows:?}");
        if let Some(index) = omitted {
            assert!(
                warnings[0].contains(&format!("omitted 1 table, first at {SLIDE}/table[{index}]"))
            );
        }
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
    let font = [("font", "Arial"), ("color", "336699")];
    let source = boxed(&["x"; 2000].join("\n"), &font);
    for (rows, kept) in [(400, true), (600, false)] {
        let file = grids_after(source.clone(), &[rows], true);
        let (result, warnings) = replay_with_warnings(&file);
        assert_eq!(result.get(TABLE).is_ok(), kept);
        assert_eq!(warnings.len(), usize::from(!kept));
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

/// A replay adds the slides in order, so a jump to a later one always fails.
#[test]
fn a_failing_slide_jump_only_leaves_out_the_tables_beyond_the_limit() {
    let link = litchi_ops::Props::new().with(Key::wire("link"), "slide[2]");
    let source = boxed("Go", &[])
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .set("/slide[1]/shape[1]", link)
        .unwrap();
    let dump = grids_after(source, &[300, 300, 300], true).dump().unwrap();
    assert!(messages(dump.warnings())[0].contains("omitted 1 table,"));
    let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
    let commit = blank.batch(dump.items(), BatchMode::BestEffort).unwrap();
    let failed = |r: &&litchi_ops::ItemResult| matches!(r, litchi_ops::ItemResult::Failed(_));
    assert_eq!(commit.value().iter().filter(failed).count(), 1);
    assert!(commit.file().get("/slide[1]/table[2]").is_ok());
}

/// Both modes add consecutive unlinked boxes together. When individual
/// linked boxes fill the history, the table behind them still fits.
#[test]
fn tables_ahead_of_many_boxes_replay_in_both_modes() {
    for (linked, plain, length, behind, kept) in [
        (20, 20, 50, false, true),
        (25, 25, 50, false, true),
        (24, 26, 50, true, true),
        (0, 6, 220_000, false, true),
        (45, 5, 50, true, false),
    ] {
        let text = "w".repeat(length);
        let boxes = (0..linked + plain).map(|i| {
            let mut item = litchi_ops::BatchItem::new("add");
            item.parent = Some(SLIDE.into());
            item.kind = Some("shape".into());
            let mut props = litchi_ops::Props::new()
                .with(Key::wire("width"), "3in")
                .with(Key::wire("height"), "1in")
                .with(Key::wire("text"), text.as_str());
            if i < linked {
                props = props.with(Key::wire("link"), "https://example.org/");
            }
            item.props = Some(props);
            item
        });
        let mut file = deck().batch(boxes, BatchMode::Atomic).unwrap().into_file();
        if behind {
            let table = NewNode::wire("table")
                .prop(Key::wire("data"), "a,b;c,d")
                .prop(Key::wire("name"), "Behind");
            file = file.add(SLIDE, table).unwrap().file;
        }
        let file = rewrite(&file, |xml| {
            xml.replace(">a<", &format!(">{}<", "x".repeat(3 << 20)))
        });
        let (result, warnings) = replay_with_warnings(&file);
        assert_eq!(
            result.get(TABLE).is_ok(),
            kept || behind,
            "{linked} {plain}"
        );
        assert_eq!(warnings.len(), usize::from(!kept));
        let xml = slide(&result);
        let tables = usize::from(kept) + usize::from(behind);
        assert_eq!(xml.matches("<p:graphicFrame").count(), tables);
        assert_eq!(xml.matches(&"x".repeat(3 << 20)).count(), tables);
        assert_eq!(xml.matches(&text).count(), linked + plain);
        if behind {
            assert!(xml.contains(r#"name="Behind""#));
        }
    }
}
