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

fn commits(file: &File, texts: impl Iterator<Item = String>) -> (usize, File) {
    let commit = file
        .edit(|edit| {
            for (row, text) in texts.enumerate() {
                edit.set(path(row).as_str(), props! { Key::wire("value") => text })?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    (commit.diagnostics().commits(), commit.into_file())
}

/// Texts that fit one native patch stay in one run, whether they are all
/// different or all the same.
#[test]
fn texts_that_fit_one_patch_do_not_add_native_runs() {
    let distinct = (0..2_048).map(|row| format!("{row:06}{}", "x".repeat(294)));
    assert_eq!(commits(&blank(), distinct).0, 1);
    let repeated = (0..4_000).map(|_| "y".repeat(250));
    assert_eq!(commits(&blank(), repeated).0, 1);
}

/// The patch repeats the sheet name in every operation.
#[test]
fn a_long_sheet_name_counts_toward_the_patch() {
    let name = "漢".repeat(31);
    let file = blank()
        .edit(|edit| edit.set("/sheet[1]", props! { Key::wire("name") => name.as_str() }))
        .unwrap()
        .into_file();
    let (_, file) = commits(&file, (0..4_000).map(|row| format!("old {row}")));
    let (count, file) = commits(
        &file,
        (0..4_000).map(|row| format!("{row:06}{}", "x".repeat(294))),
    );
    assert!(count > 1);
    let reopened = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    for row in [0, 1_999, 2_000, 3_999] {
        let text = reopened.get(path(row).as_str()).unwrap();
        let text = text.view().text().unwrap().unwrap();
        assert!(text.starts_with(&format!("{row:06}x")), "{row}");
    }
}

/// A divided run fills each patch: about 5 MB of new text takes few commits.
#[test]
fn a_divided_run_fills_each_native_patch() {
    let texts = (0..170).map(|row| format!("{row:05} {}", "text ".repeat(5_998)));
    let (count, _) = commits(&blank(), texts);
    assert!((2..=6).contains(&count), "{count}");
}

/// A refused command after a long run names its own item and changes nothing.
#[test]
fn a_failure_after_a_divided_run_keeps_its_item() {
    let file = blank();
    let before = file.to_bytes().unwrap();
    let error = file
        .edit(|edit| {
            for row in 0..ROWS {
                edit.set(
                    path(row).as_str(),
                    props! { Key::wire("value") => text(row, 't') },
                )?;
            }
            edit.set(
                path(ROWS).as_str(),
                props! { Key::wire("value") => "t".repeat(CELL + 1) },
            )
        })
        .unwrap_err();
    assert_eq!(error.item(), Some(ROWS));
    assert_eq!(file.to_bytes().unwrap(), before);
}
