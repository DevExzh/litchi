//! A displayed run can span several stored character property groups.

use super::{BatchMode, Builder, Props, layout, open_bytes, reopen, set};
use litchi_doc::writer::{CharacterFormatting, FootnoteEntry, ParagraphFormatting};
use litchi_ops::File;

const CELL: &str = "/body/tbl[1]/tr[1]/tc[1]";
const PARAGRAPH: &str = "/body/p[1]";
const TARGETS: [&str; 4] = ["/footnote[1]", "/endnote[1]", CELL, PARAGRAPH];

fn mixed(joined: bool) -> File {
    let mut builder = Builder::new();
    let runs = [false, true].map(|bold| {
        let mut format = CharacterFormatting {
            bold: bold.then_some(true),
            ..Default::default()
        };
        if joined {
            format.bold = Some(true);
            format.italic = Some(bold);
        }
        (
            String::from(if bold { "bold" } else { "plain 🐦 " }),
            format,
        )
    });
    let runs = runs.to_vec();
    builder
        .add_paragraph_runs(runs.clone(), ParagraphFormatting::default())
        .unwrap();
    builder.add_paragraph("notes").unwrap();
    builder.add_footnote(FootnoteEntry::new(15, "", 1).with_runs(runs.clone()));
    builder.add_endnote(FootnoteEntry::new(17, "", 1).with_runs(runs.clone()));
    let table = builder.add_table(1, 2).unwrap();
    builder
        .set_table_cell_paragraph_runs(table, 0, 0, runs, ParagraphFormatting::default())
        .unwrap();
    builder
        .set_table_cell_text(table, 0, 1, "neighbor")
        .unwrap();
    let source = layout::built(builder);
    if !joined {
        return source;
    }
    // Model a file already saved with italic before bold on the left
    // and bold before italic on the right. Both halves now read alike.
    let mut bytes = source.to_bytes().unwrap();
    let before = [6, 0x35, 8, 1, 0x36, 8, 0];
    while let Some(i) = bytes.windows(before.len()).position(|b| b == before) {
        bytes[i + 1..i + 7].copy_from_slice(&[0x36, 8, 1, 0x35, 8, 1]);
    }
    open_bytes(bytes).unwrap()
}

type TextRun = (String, Vec<(String, String)>);

fn text_runs(file: &File, path: &str) -> Vec<TextRun> {
    let paragraph = if path.starts_with(PARAGRAPH) {
        PARAGRAPH.to_owned()
    } else {
        format!("{path}/p[1]")
    };
    file.get(&paragraph)
        .unwrap()
        .view()
        .children()
        .map(|child| {
            let node = child.unwrap();
            let view = node.view();
            let text = view.text().unwrap().unwrap().into_owned();
            let format = view
                .format()
                .unwrap()
                .map(|p| (p.key().to_owned(), p.to_string()))
                .collect();
            (text, format)
        })
        .filter(|(text, _)| !text.is_empty())
        .collect()
}

fn sequence(source: &File, path: &str, values: &[(&str, &str)]) {
    let original = source.to_bytes().unwrap();
    let mut single = reopen(source);
    let mut items = Vec::new();
    for &(key, value) in values {
        let props = Props::from_wire([(key, value)]);
        let item = set(path, props.clone());
        let commit = single
            .apply(&item)
            .unwrap_or_else(|e| panic!("{path} {key} {e}"));
        assert!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == single.to_bytes().unwrap()
        );
        single = reopen(commit.file());
        let bytes = single.to_bytes().unwrap();
        assert!(single.set(path, props).unwrap().to_bytes().unwrap() == bytes);
        items.push(item);
        let batch = source.batch(&items, BatchMode::Atomic).unwrap();
        let runs = text_runs(&single, path);
        assert_eq!(runs, text_runs(&reopen(batch.file()), path), "{path} {key}");
        assert_eq!(
            runs.iter()
                .map(|(text, _)| text.as_str())
                .collect::<String>(),
            "plain 🐦 bold"
        );
        for (_, format) in runs {
            let actual = format
                .iter()
                .find(|(k, _)| k == key)
                .map(|(_, v)| v.as_str());
            assert_eq!(actual.unwrap_or("false"), value, "{path} {key}");
        }
        assert!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == original
        );
    }
}

#[test]
fn formatting_remains_editable_after_adjacent_runs_join() {
    let source = mixed(false);
    for path in TARGETS {
        sequence(
            &source,
            path,
            &[
                ("italic", "true"),
                ("bold", "true"),
                ("size", "15pt"),
                ("color", "#112233"),
                ("underline", "double"),
                ("size", "11pt"),
                ("bold", "false"),
                ("bold", "true"),
            ],
        );
    }
}

#[test]
fn stored_property_order_does_not_block_a_joined_run() {
    let source = mixed(true);
    for path in TARGETS {
        assert_eq!(text_runs(&source, path).len(), 1);
        sequence(
            &source,
            path,
            &[("size", "15pt"), ("italic", "false"), ("italic", "true")],
        );
    }
    sequence(
        &source,
        "/body/p[1]/r[1]",
        &[("strike", "true"), ("highlight", "yellow"), ("kern", "24")],
    );
}

#[test]
fn mixed_sequences_match_at_every_prefix() {
    use proptest::{
        collection, sample,
        strategy::{Strategy, ValueTree},
        test_runner::TestRunner,
    };
    let source = mixed(false);
    let choices = sample::select(vec![
        ("bold", "true"),
        ("italic", "false"),
        ("size", "11pt"),
        ("underline", "wave"),
        ("color", "#112233"),
        ("bold", "false"),
        ("italic", "true"),
        ("size", "18pt"),
        ("underline", "double"),
    ]);
    let mut rng = TestRunner::deterministic();
    for len in 6..=10 {
        let values = collection::vec(choices.clone(), len)
            .new_tree(&mut rng)
            .unwrap()
            .current();
        for path in TARGETS {
            sequence(&source, path, &values);
        }
    }
}

#[test]
fn inherited_and_direct_bold_remain_editable_after_they_agree() {
    use litchi_doc::{StyleKind, writer::StyleDefinition};
    let mut builder = Builder::new();
    let style = builder
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Bold")
                .with_base_style(0)
                .with_property_sets(vec![vec![], vec![0x35, 8, 1]]),
        )
        .unwrap();
    let off = CharacterFormatting {
        bold: Some(false),
        italic: Some(true),
        ..Default::default()
    };
    builder
        .add_paragraph_runs(
            vec![
                ("plain 🐦 ".to_owned(), CharacterFormatting::default()),
                ("bold".to_owned(), off),
            ],
            ParagraphFormatting {
                style_index: Some(style),
                ..Default::default()
            },
        )
        .unwrap();
    sequence(
        &layout::built(builder),
        PARAGRAPH,
        &[("bold", "true"), ("bold", "false"), ("bold", "true")],
    );
}
