//! Batches that write more text than one native XLS patch can hold.
#![cfg(feature = "xls")]

use litchi_ops::{BatchMode, File, Key, props};

const CELL: usize = 32_767;
const ROWS: usize = 40;

fn blank() -> File {
    let mut builder = litchi_xls::Builder::new();
    builder.add_worksheet("Data").unwrap();
    litchi_ops::open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap()
}

fn path(row: usize) -> String {
    format!("/sheet[1]/A{}", row + 1)
}

fn text(row: usize, unit: char) -> String {
    let mut text = format!("{row}-");
    let used = text.len();
    text.extend(std::iter::repeat_n(unit, CELL - used));
    text
}

fn write(file: &File, unit: char) -> litchi_ops::transaction::Commit {
    file.edit(|edit| {
        for row in 0..ROWS {
            edit.set(
                path(row).as_str(),
                props! { Key::wire("value") => text(row, unit) },
            )?;
        }
        Ok::<_, litchi_ops::Error>(())
    })
    .unwrap()
}

fn assert_texts(file: &File, unit: char) {
    let reopened = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    for row in [0, 1, ROWS / 2, ROWS - 1] {
        let node = reopened.get(path(row).as_str()).unwrap();
        assert_eq!(
            node.view().text().unwrap().as_deref(),
            Some(text(row, unit).as_str())
        );
    }
}

/// New and replaced texts, among them characters that grow inside JSON.
#[test]
fn long_texts_continue_in_a_new_native_run_and_undo_exactly() {
    let mut file = blank();
    for unit in ['t', '"', '漢', 'z'] {
        let before = file.to_bytes().unwrap();
        let commit = write(&file, unit);
        assert_eq!(commit.diagnostics().operations(), ROWS);
        assert!(commit.diagnostics().commits() > 1);
        assert_texts(commit.file(), unit);
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), before);
        file = commit.into_file();
    }
}

/// A dump lists row heights before values, so all values share one run.
#[test]
fn a_dump_of_a_text_heavy_sheet_with_row_heights_replays() {
    let filled = write(&blank(), 't').into_file();
    let source = filled
        .edit(|edit| {
            for row in 1..=ROWS {
                edit.set(
                    format!("/sheet[1]/row[{row}]").as_str(),
                    props! { Key::wire("height") => "20pt" },
                )?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap()
        .into_file();
    let dump = source.dump().unwrap();
    let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_texts(replay.file(), 't');
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
}

/// Short texts and numbers still share runs of the native change limit.
#[test]
fn many_short_values_do_not_add_native_runs() {
    let commit = blank()
        .edit(|edit| {
            for row in 0..4_000 {
                edit.set(
                    path(row).as_str(),
                    props! { Key::wire("value") => row as f64 + 0.5 },
                )?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
}
