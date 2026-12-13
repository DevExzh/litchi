use litchi::{BatchItem, File, Props};

pub const COLUMNS: usize = 10;

// The normal per-part event ceiling applies when the benchmark reopens the sheets.
pub fn sheet_size(count: usize) -> usize {
    (count / 2).min(100_000)
}

pub fn edits(count: usize) -> Vec<BatchItem<'static>> {
    (0..100)
        .map(|i| {
            let index = i * (count - 1) / 99;
            let per_sheet = sheet_size(count);
            let (sheet, cell) = (index / per_sheet + 1, index % per_sheet);
            let row = cell / COLUMNS + 1;
            let column = char::from(b'A' + (cell % COLUMNS) as u8);
            let mut item = BatchItem::new("set");
            item.path = Some(format!("/sheet[{sheet}]/{column}{row}").into());
            item.props = Some(Props::from_wire([("value", format!("-{}", index + 1))]));
            item
        })
        .collect()
}

pub fn chained(file: &File, edits: &[BatchItem<'_>]) -> File {
    edits.iter().fold(file.clone(), |file, item| {
        file.set(item.path.as_deref().unwrap(), item.props.clone().unwrap())
            .unwrap()
    })
}

pub fn transaction(file: &File, edits: &[BatchItem<'_>]) -> File {
    file.edit(|tx| {
        for item in edits {
            tx.set(item.path.as_deref().unwrap(), item.props.clone().unwrap())?;
        }
        Ok(())
    })
    .unwrap()
    .into_file()
}
