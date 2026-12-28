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

/// The jump leads to a later slide, so a replay sets it behind the last one.
#[test]
fn a_slide_jump_stays_beside_the_tables_that_fit() {
    let link = litchi_ops::Props::new().with(Key::wire("link"), "slide[2]");
    let source = boxed("Go", &[])
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .set("/slide[1]/shape[1]", link)
        .unwrap();
    let dump = grids_after(source, &[300, 300, 300], true).dump().unwrap();
    assert!(messages(dump.warnings())[0].contains("omitted 1 table,"));
    for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
        let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
        let commit = blank.batch(dump.items(), mode).unwrap();
        let failed = |r: &&litchi_ops::ItemResult| matches!(r, litchi_ops::ItemResult::Failed(_));
        assert_eq!(commit.value().iter().filter(failed).count(), 0);
        assert!(commit.file().get("/slide[1]/table[2]").is_ok());
        assert!(slide(commit.file()).contains("hlinksldjump"));
    }
}

/// An atomic replay adds adjacent boxes without a link at once. Best effort
/// reads the slide, and retains it, for each box. An equal table behind the
/// boxes costs less and is the one to keep.
#[test]
fn tables_ahead_of_many_boxes_replay_in_both_modes() {
    for (linked, plain, length, kept) in [
        (20, 20, 50, true),
        (25, 25, 50, false),
        (24, 26, 50, false),
        (0, 6, 220_000, false),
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
        let behind = linked == 24;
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
        if behind {
            let xml = slide(&result);
            assert_eq!(xml.matches("<p:graphicFrame").count(), 1);
            assert!(xml.contains(r#"name="Behind""#));
        }
    }
}

#[test]
fn linked_shapes_leave_room_for_a_table() {
    let file = deck()
        .add(
            SLIDE,
            NewNode::wire("shape")
                .prop(Key::wire("width"), "3in")
                .prop(Key::wire("height"), "1in")
                .prop(Key::wire("link"), "https://example.org/")
                .prop(Key::wire("text"), "Note"),
        )
        .unwrap()
        .file;
    let make = |copies| {
        rewrite(&file, |xml| {
            let start = xml.find("<p:sp ").unwrap();
            let end = xml.find("</p:sp>").unwrap() + 7;
            let shapes = (0..copies)
                .map(|i| xml[start..end].replace(r#"id="3""#, &format!(r#"id="{}""#, i + 3)))
                .collect::<String>();
            xml.replace(&xml[start..end], &shapes)
                .replace(">a<", &format!(">{}<", "x".repeat(1 << 20)))
        })
    };
    // An item of its own for each link would not leave room for the table.
    for (count, deferred) in [(50, true), (100, false)] {
        let source = make(count);
        let dump = source.dump().unwrap();
        let links = dump.items().iter().filter(|item| {
            let props = item.props.as_ref();
            props.is_some_and(|props| props.get(Key::wire("link")).is_some())
        });
        let own = links.clone().filter(|item| item.kind.is_none()).count();
        assert_eq!((links.count(), own != 0), (count, deferred));
        let (output, warnings) = replay_with_warnings(&source);
        assert!(output.get(TABLE).is_ok() && warnings.is_empty());
    }
}

#[test]
fn uniform_run_properties_yield_before_the_texts_of_a_large_grid() {
    for (rows, mark, kept) in [(750, r#"sz="2400""#, true), (800, r#"b="1""#, false)] {
        let source = rewrite(&grids(&[rows], true), |xml| {
            xml.replace("<a:r>", &format!("<a:r><a:rPr {mark}/>"))
        });
        let (output, warnings) = replay_with_warnings(&source);
        assert_eq!(warnings.is_empty(), kept, "{warnings:?}");
        assert!(output.get(TABLE).is_ok());
        assert_eq!(slide(&output).matches(mark).count() >= rows * 10, kept);
        assert!(output.get("/slide[1]/shape[1]").is_ok());
    }
}
