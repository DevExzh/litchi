//! Editable storage beyond the first row strip of Pages and Keynote tables.
#![cfg(any(feature = "pages", feature = "keynote"))]

use litchi_ops::{File, Key, NewNode, open_bytes, props};

fn check(file: File, parent: &str, cols: &str) -> litchi_ops::Result<()> {
    let added = file.add(
        parent,
        NewNode::wire("tbl")
            .prop(Key::wire("rows"), 300)
            .prop(Key::wire(cols), 3),
    )?;
    let text = format!("{}/tr[257]/tc[1]", added.path);
    let number = format!("{}/tr[300]/tc[2]", added.path);
    let source = added.file.to_bytes()?;
    let changed = added.file.edit(|tx| {
        tx.set(&text, props! {Key::wire("text") => "second strip"})?;
        tx.set(&number, props! {Key::wire("value") => 17})
    })?;
    let reopened = open_bytes(changed.file().to_bytes()?)?;
    for (path, value) in [(&text, "second strip"), (&number, "17")] {
        assert_eq!(
            reopened.get(path)?.view().text()?.as_deref(),
            Some(value),
            "{path}"
        );
    }
    assert!(
        reopened
            .get(&number)?
            .view()
            .format()?
            .any(|prop| prop.key() == "type" && prop.value().to_string() == "number")
    );
    assert_eq!(
        changed
            .patch()
            .inverse()
            .apply(changed.file())?
            .to_bytes()?,
        source
    );
    Ok(())
}

#[test]
#[cfg(feature = "pages")]
fn pages_body_tables() -> litchi_ops::Result<()> {
    check(
        litchi_ops::create(litchi_core::FileFormat::Pages)?,
        "/body",
        "columns",
    )?;
    let bytes = include_bytes!("../../../test-data/iwork/pages/body-table-read-native.pages");
    check(open_bytes(bytes.to_vec())?, "/body", "columns")
}

#[test]
#[cfg(feature = "keynote")]
fn keynote_slide_table() -> litchi_ops::Result<()> {
    let bytes = include_bytes!("../../../test-data/iwork/keynote/slide-table-read-native.key");
    check(open_bytes(bytes.to_vec())?, "/slide[1]", "cols")
}
