//! Body edits keep each reference and its separate story together.
#![cfg(feature = "doc")]

use litchi_doc::body_text::{CommentUpdate, FieldInsert, StoryParagraph};
use litchi_doc::{BookmarkEntry, Builder, CpRange, Package};
use litchi_ops::{BatchMode, File, ItemResult, batch, open_bytes};

fn source() -> File {
    let mut builder = Builder::new();
    builder.add_paragraph("Top").unwrap();
    let table = builder.add_table_in_flow(2, 1).unwrap();
    builder.set_table_cell_text(table, 0, 0, "Alpha").unwrap();
    builder.set_table_cell_text(table, 1, 0, "Beta").unwrap();
    builder.add_paragraph("End").unwrap();
    // The first letter of the paragraph and of each table row.
    let anchors = [(0, "Top"), (4, "Alpha"), (11, "Beta")];
    for (at, label) in anchors {
        builder.add_bookmark(BookmarkEntry::new(label, at, at + 1));
    }
    let package = builder.build().unwrap();
    let mut edit = package.edit().unwrap();
    for (at, label) in anchors.into_iter().rev() {
        let field = FieldInsert::new(" QUOTE test ", "test");
        edit.insert_field(at + 3, &field, &[]).unwrap();
        let mut note = StoryParagraph::default();
        note.text = label;
        note.field = Some(&field);
        edit.insert_note(at + 3, false, &note).unwrap();
        edit.insert_note(at + 3, true, &note).unwrap();
        edit.insert_comment(
            CpRange::new(at, at + 2).unwrap(),
            CommentUpdate {
                text: Some(label),
                author: Some(label),
                ..Default::default()
            },
        )
        .unwrap();
    }
    open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap()
}

fn run(file: &File, items: &str, labels: &[&str], names: &[&str]) {
    let ops = batch::from_bytes(items.as_bytes(), &batch::SourceLimits::default()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = batch::Options::new()
            .mode(mode)
            .unsupported(batch::Unsupported::Warn);
        let applied = file.batch_with(&ops, &options).unwrap();
        for result in applied.value() {
            if let ItemResult::Failed(e) = result {
                panic!("{items}: {e}")
            }
        }
        let undo = applied.patch().inverse().apply(applied.file()).unwrap();
        assert!(undo.to_bytes().unwrap() == file.to_bytes().unwrap());
        let saved = Package::from_bytes(&applied.file().to_bytes().unwrap()).unwrap();
        let doc = saved.document();
        let text = doc.text().unwrap().encode_utf16().collect::<Vec<_>>();
        let comments = doc.comments().unwrap();
        assert_eq!(comments.len(), labels.len(), "{items}");
        let mut tags = std::collections::HashSet::new();
        for (c, &label) in comments.iter().zip(labels) {
            assert_eq!(c.author, label);
            assert_eq!(c.text.trim_end(), label);
            assert!(tags.insert(c.bookmark_tag.unwrap()));
            let start = c.range_start.unwrap() as usize;
            assert_eq!(c.range_end, Some(c.reference_position));
            assert_eq!(
                String::from_utf16(&text[start..start + 2]).unwrap(),
                &label[..2]
            );
            assert_eq!(text[c.reference_position as usize], 5);
        }
        for notes in [doc.footnotes().unwrap(), doc.endnotes().unwrap()] {
            assert_eq!(notes.len(), labels.len());
            for (note, &label) in notes.iter().zip(labels) {
                assert!(note.text.contains(label), "{}", note.text);
                assert_eq!(text[note.reference_position as usize], 2);
            }
        }
        assert_eq!(doc.fields().unwrap().len(), labels.len() * 3);
        let bookmarks = doc.bookmarks().unwrap();
        assert_eq!(bookmarks.len(), names.len());
        for (mark, &name) in bookmarks.iter().zip(names) {
            assert_eq!(mark.name, name);
            let range = mark.start as usize..mark.end as usize;
            assert_eq!(String::from_utf16(&text[range]).unwrap(), &name[..1]);
        }
    }
}

#[test]
fn reorder_rows_and_duplicate_their_notes_but_not_bookmark_names() {
    let source = source();
    let order = &["Top", "Beta", "Alpha"];
    run(
        &source,
        r#"[{"command":"swap","path":"/body/tbl[1]/tr[1]","path2":"/body/tbl[1]/tr[2]"}]"#,
        order,
        order,
    );
    run(
        &source,
        r#"[{"command":"move","path":"/body/tbl[1]/tr[1]","index":1},
        {"command":"add","parent":"/body/tbl[1]","from":"/body/tbl[1]/tr[2]","index":0}]"#,
        &["Top", "Alpha", "Beta", "Alpha"],
        order,
    );
    run(
        &source,
        r#"[{"command":"remove","path":"/body/tbl[1]"}]"#,
        &["Top"],
        &["Top"],
    );
}

#[test]
fn paragraph_and_whole_table_references_travel_with_their_hosts() {
    let source = source();
    let order = &["Alpha", "Beta", "Top"];
    for command in [
        r#"[{"command":"move","path":"/body/tbl[1]","index":0}]"#,
        r#"[{"command":"move","path":"/body/p[1]","index":2}]"#,
    ] {
        run(&source, command, order, order);
    }
    let names = &["Top", "Alpha", "Beta"];
    run(
        &source,
        r#"[{"command":"add","parent":"/body","from":"/body/tbl[1]","index":0}]"#,
        &["Alpha", "Beta", "Top", "Alpha", "Beta"],
        names,
    );
    run(
        &source,
        r#"[{"command":"add","parent":"/body","from":"/body/p[1]"}]"#,
        &["Top", "Alpha", "Beta", "Top"],
        names,
    );
    run(
        &source,
        r#"[{"command":"remove","path":"/body/p[1]"},{"command":"remove","path":"/body/tbl[1]"}]"#,
        &[],
        &[],
    );
}

#[test]
fn picture_copies_survive_removal_of_the_original_anchor() {
    use litchi_doc::writer::{FloatingPosition, Picture};
    use litchi_ops::{NewNode, Placement};
    let png = include_bytes!("../../../test-data/officecli/examples/word/pictures-logo.png");
    let image = Picture::new(png.to_vec()).unwrap();
    let mut b = Builder::new();
    b.add_paragraph("Before").unwrap();
    b.insert_picture(image.clone()).unwrap();
    b.insert_floating_picture(image, FloatingPosition::new(720, 0))
        .unwrap();
    b.add_paragraph("After").unwrap();
    let file = open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap();
    for (path, floating) in [("/body/p[2]", false), ("/body/p[3]", true)] {
        let copied = file.add("/body", NewNode::copy_from(path)).unwrap().file;
        let mut before = None;
        for (state, n) in [
            (copied.clone(), 3),
            (copied.move_to("/body/p[5]", Placement::Start).unwrap(), 3),
            (copied.remove(path).unwrap(), 2),
        ] {
            let p = Package::from_bytes(&state.to_bytes().unwrap()).unwrap();
            let d = p.document();
            let runs = d
                .paragraphs()
                .unwrap()
                .into_iter()
                .flat_map(|p| p.runs().unwrap())
                .filter(|r| r.image().is_some())
                .collect::<Vec<_>>();
            assert_eq!(runs.len(), n);
            for r in runs {
                assert!(d.image_data(r.image().unwrap()).unwrap().data().unwrap() == png);
            }
            let shapes = d.shape_positions();
            if floating && n == 3 {
                assert_eq!(shapes.len(), 2);
                assert_ne!(shapes[0].spa.shape_id, shapes[1].spa.shape_id);
                if let Some(id) = before {
                    assert_eq!(shapes[0].spa.shape_id, id);
                }
                before = Some(shapes[1].spa.shape_id);
            } else {
                assert_eq!(shapes.len(), 1);
            }
        }
    }
}

#[test]
fn first_block_in_second_section_follows_the_break() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let moved = file
        .move_to(
            "/body/tbl[1]",
            litchi_ops::Placement::before("/body/p[7]").unwrap(),
        )
        .unwrap();
    let doc = Package::from_bytes(&moved.to_bytes().unwrap())
        .unwrap()
        .document();
    let table = doc.tables().unwrap().remove(0);
    assert_eq!(
        table.cp_range().unwrap().start(),
        doc.sections()[1].start_cp
    );
    // The break now stands alone before the moved table.
    let error = moved
        .add("/body", litchi_ops::NewNode::copy_from("/body/p[7]"))
        .unwrap_err();
    assert!(error.message().contains("section break"), "{error}");
}

#[test]
fn copied_word_reply_points_to_the_copy_even_after_moving_it() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/word/word-review-controls.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let copied = file
        .add("/body", litchi_ops::NewNode::copy_from("/body/p[6]"))
        .unwrap();
    for file in [
        &copied.file,
        &copied
            .file
            .move_to("/body/p[10]", litchi_ops::Placement::Start)
            .unwrap_or_else(|e| panic!("{e}")),
    ] {
        let doc = Package::from_bytes(&file.to_bytes().unwrap())
            .unwrap()
            .document();
        let comments = doc.comments().unwrap();
        assert_eq!(comments.len(), 4);
        for i in [0, 2] {
            assert_eq!(
                comments[i + 1].extended_metadata.unwrap().parent_index,
                Some(i)
            );
            assert_eq!(comments[i].range_start, comments[i + 1].range_start);
            assert!(comments[i + 1].text.contains("MODERN_REPLY_003"));
        }
        assert_ne!(comments[0].bookmark_tag, comments[2].bookmark_tag);
    }
}

#[test]
fn removing_the_last_note_and_comment_keeps_the_required_mark() {
    let mut builder = Builder::new();
    builder.add_paragraph("Top").unwrap();
    let package = builder.build().unwrap();
    let mut edit = package.edit().unwrap();
    let mut note = StoryParagraph::default();
    note.text = "Footnote";
    edit.insert_note(3, false, &note).unwrap();
    edit.insert_comment(
        CpRange::new(0, 1).unwrap(),
        CommentUpdate {
            author: Some("May"),
            text: Some("Review"),
            ..Default::default()
        },
    )
    .unwrap();
    let package = edit.commit().unwrap().into_package();
    let mut edit = package.edit().unwrap();
    edit.remove_paragraph(litchi_core::Position::new(0))
        .unwrap();
    let saved = edit.commit().unwrap().into_package().document();
    assert_eq!(saved.text().unwrap(), "\r");
    assert_eq!(saved.comment_count(), 0);
    assert_eq!(saved.footnote_count(), 0);
}

#[test]
fn plain_paragraphs_can_still_move_beside_long_bookmarks_and_fields() {
    let bytes = include_bytes!("../../../test-data/ole/doc/watermark.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    for (changed, end) in [
        (file.swap("/body/p[1]", "/body/p[2]").unwrap(), 415),
        (file.move_to("/body/p[1]", 1usize).unwrap(), 415),
        (file.remove("/body/p[1]").unwrap(), 367),
    ] {
        let document = Package::from_bytes(&changed.to_bytes().unwrap())
            .unwrap()
            .document();
        let names = document.bookmarks().unwrap();
        assert_eq!((names[0].start, names[0].end), (0, end));
    }
    let bytes = include_bytes!("../../../test-data/microsoft-office/word/word-math-navigation.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let swapped = file.swap("/body/p[7]", "/body/p[8]").unwrap();
    let doc = Package::from_bytes(&swapped.to_bytes().unwrap())
        .unwrap()
        .document();
    assert_eq!(
        doc.fields().unwrap().len(),
        Package::from_bytes(bytes)
            .unwrap()
            .document()
            .fields()
            .unwrap()
            .len()
    );
}
