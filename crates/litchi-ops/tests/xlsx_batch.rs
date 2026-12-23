//! XLSX batch replay and single-command equivalence.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::batch::Options;
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{BatchItem, EditOptions, File, ItemResult, Key, Props, create, props};

fn set(path: String, props: impl litchi_ops::IntoProps<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_props(props).unwrap());
    item
}

fn compare(source: &File, commands: &[BatchItem<'_>], options: &Options) {
    let mut current = source.clone();
    let batch = source.batch_with(commands, options).unwrap();
    assert_eq!(batch.value().len(), commands.len());
    for (index, (item, actual)) in commands.iter().zip(batch.value()).enumerate() {
        match (current.apply_with(item, options), actual) {
            (Ok(one), ItemResult::Applied(result)) => {
                assert_eq!(result.changed, one.value().changed, "item {index}");
                assert_eq!(result.path, one.value().path, "item {index}");
                assert_eq!(result.warnings.len(), one.value().warnings.len());
                current = one.into_file();
            },
            (Err(error), ItemResult::Failed(failure)) => {
                assert_eq!(failure.item(), Some(index));
                assert_eq!(failure.code(), error.code());
                assert_eq!(failure.message(), error.message());
            },
            _ => panic!("different result for item {index}"),
        }
    }
    let bytes = current.to_bytes().unwrap();
    assert_eq!(batch.file().to_bytes().unwrap(), bytes);
    let undo = batch.patch().inverse().apply(batch.file()).unwrap();
    assert_eq!(undo.to_bytes().unwrap(), source.to_bytes().unwrap());
    assert_eq!(
        batch.patch().apply(&undo).unwrap().to_bytes().unwrap(),
        bytes
    );
}

#[test]
fn mixed_rows_and_values_share_one_worksheet_history() {
    let file = create(FileFormat::Xlsx).unwrap();
    let commands: Vec<_> = (1..=128)
        .flat_map(|row| {
            [
                set(
                    format!("/Sheet1/row[{row}]"),
                    props! {Key::wire("height") => 20 + row % 5},
                ),
                set(
                    format!("/Sheet1/A{row}"),
                    props! {Key::wire("value") => row},
                ),
            ]
        })
        .collect();
    compare(&file, &commands[..12], &Options::new());
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(512 * 1024)
        .unwrap()
        .build()
        .unwrap();
    let options = Options::new().edit_options(EditOptions::new().semantic_limits(limits));
    let book = file.batch_with(&commands, &options).unwrap().into_file();
    let dump = book.dump().unwrap();
    let replay = file.batch_with(dump.items(), &options).unwrap();
    assert_eq!(replay.file().to_bytes().unwrap(), book.to_bytes().unwrap());
    compare(&book, &commands[..12], &options);
}
