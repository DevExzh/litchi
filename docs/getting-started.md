# Getting started

> [!WARNING]
> Litchi is under active development. The API may change without notice and
> is not recommended for production use yet.

## Add the crate

Enable the formats your application uses. No formats are enabled by default.

```toml
[dependencies]
litchi = { version = "0", features = ["docx", "xlsx", "pptx"] }
```

The crates.io release can lag behind the repository. To use the development
version:

```toml
[dependencies]
litchi = { git = "https://github.com/DevExzh/litchi.git", features = ["docx"] }
```

[Cargo features and requirements](features.md) lists every format and
capability flag, and the system packages that the iWork formats and font
discovery need.

## Open a file

`litchi::open` detects the format from the file's content and returns a
`File`; [the file name only matters in a few
cases](guide/reading.md#what-the-file-name-changes). Reads that every format shares are methods
on `File`; reads that belong to one family of formats go through a view:
`document()`, `presentation()` or `workbook()`.

```rust
fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    println!("format: {:?}, family: {:?}", file.format(), file.family());
    println!("{}", file.text()?);

    if let Some(metadata) = file.metadata()? {
        println!("title: {:?}", metadata.title);
    }

    for paragraph in file.document()?.paragraphs()? {
        println!("{}", paragraph.text()?);
    }
    Ok(())
}
```

Presentations and workbooks work the same way:

```rust
fn main() -> litchi::Result<()> {
    let deck = litchi::open("../../test-data/ooxml/pptx/SmartArt.pptx")?;
    let presentation = deck.presentation()?;
    println!("{} slides", presentation.slide_count()?);
    for slide in presentation.slides()? {
        println!("{}", slide.text()?);
    }

    let book = litchi::open("../../test-data/ooxml/xlsx/ExcelTables.xlsx")?;
    println!("sheets: {:?}", book.workbook()?.worksheet_names()?);
    Ok(())
}
```

## Make an edit

A `File` never changes. Every write returns a new `File`, and saving
publishes it atomically.

```rust
use litchi::{NewNode, props};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/documentProperties.docx")?;
    let file = file.set("/body/p[1]", props! { litchi::keys::TEXT => "Revised text" })?;
    let added = file.add("/body", NewNode::new(litchi::ElementKind::Paragraph).prop(litchi::keys::TEXT, "Appendix"))?;
    added.file.save_as(std::env::temp_dir().join("report-revised.docx"))?;
    Ok(())
}
```

## Next steps

- [Reading files](guide/reading.md): paths, queries, views and format handles.
- [Editing and transactions](guide/editing.md): every write verb, transactions,
  patches and batches.
- [Errors and limits](guide/errors-and-limits.md): error codes and read limits.
